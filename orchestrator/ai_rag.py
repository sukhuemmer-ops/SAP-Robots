"""
YCONN AI-RAG Engine
===================
Indexiert die YCONN-Codebasis (Python, JS, HTML, bat) in ChromaDB
und ermoeglicht semantische Suche fuer den lokalen LLM (Ollama).

Abhaengigkeiten:
    pip install chromadb sentence-transformers

Verwendung (aus main.py):
    from ai_rag import YconnRag
    rag = YconnRag()          # einmalig beim Start
    rag.index_codebase()      # nach Aenderungen an Dateien
    ctx = rag.search("wie funktioniert BBG-Berechnung", k=5)
"""
from __future__ import annotations

import ast
import hashlib
import logging
import pathlib
import re
import time
from typing import List, Tuple

log = logging.getLogger("yconn.rag")

# Verzeichnis fuer ChromaDB-Daten (neben orchestrator/)
_ORC_DIR  = pathlib.Path(__file__).parent
_PROJ_DIR = _ORC_DIR.parent
_DB_DIR   = _ORC_DIR / "ai_chromadb"

# Dateitypen die indexiert werden
_INCLUDE_SUFFIXES = {".py", ".js", ".html", ".bat", ".txt", ".md", ".json"}
# Verzeichnisse die uebersprungen werden
_EXCLUDE_DIRS = {
    ".venv", "__pycache__", ".git", "node_modules",
    "ai_chromadb", ".claude", "dist", "build",
}
# Einzelne Dateien die uebersprungen werden (zu gross / irrelevant)
_EXCLUDE_FILES = {"orchestrator.db", "package-lock.json"}

# Chunk-Groessen
_CHUNK_CHARS    = 1200   # Zeichen pro Chunk (bei nicht-Python-Dateien)
_CHUNK_OVERLAP  = 150    # Ueberlappung zwischen Chunks

COLLECTION_NAME = "yconn_codebase"


class YconnRag:
    """Kapselt ChromaDB-Zugriff und Embedding-Erzeugung."""

    def __init__(self):
        self._chroma = None
        self._col    = None
        self._ef     = None   # embedding function
        self._ready  = False

    # ------------------------------------------------------------------ #
    #  Lazy-Init: erst beim ersten Aufruf laden                           #
    # ------------------------------------------------------------------ #
    def _init(self):
        if self._ready:
            return
        try:
            import chromadb
            from chromadb.utils import embedding_functions
            _DB_DIR.mkdir(parents=True, exist_ok=True)
            self._chroma = chromadb.PersistentClient(path=str(_DB_DIR))
            self._ef = embedding_functions.SentenceTransformerEmbeddingFunction(
                model_name="all-MiniLM-L6-v2"
            )
            self._col = self._chroma.get_or_create_collection(
                name=COLLECTION_NAME,
                embedding_function=self._ef,
                metadata={"hnsw:space": "cosine"},
            )
            self._ready = True
            log.info("RAG bereit. Kollektion: %d Dokumente.", self._col.count())
        except ImportError as e:
            raise RuntimeError(
                f"Fehlende Pakete: {e}. Bitte 'pip install chromadb sentence-transformers' ausfuehren."
            ) from e

    # ------------------------------------------------------------------ #
    #  Status                                                             #
    # ------------------------------------------------------------------ #
    def status(self) -> dict:
        try:
            self._init()
            return {
                "ready": True,
                "doc_count": self._col.count(),
                "db_path": str(_DB_DIR),
            }
        except Exception as e:
            return {"ready": False, "error": str(e)}

    # ------------------------------------------------------------------ #
    #  Indexierung                                                        #
    # ------------------------------------------------------------------ #
    def index_codebase(self, force: bool = False) -> dict:
        """
        Liest alle relevanten Dateien aus dem YCONN-Projektverzeichnis,
        zerlegt sie in Chunks und speichert Embeddings in ChromaDB.

        force=True: alle Dokumente neu laden (auch unveraenderte)
        """
        self._init()
        t0 = time.time()
        files = list(self._collect_files())
        log.info("Indexiere %d Dateien...", len(files))

        added = updated = skipped = 0
        for fpath in files:
            try:
                text = fpath.read_text(encoding="utf-8", errors="replace")
            except Exception:
                continue
            if not text.strip():
                continue

            chunks = self._chunk_file(fpath, text)
            for chunk_id, (chunk_text, meta) in enumerate(chunks):
                doc_id  = self._doc_id(fpath, chunk_id)
                content_hash = hashlib.md5(chunk_text.encode()).hexdigest()

                if not force:
                    existing = self._col.get(ids=[doc_id], include=["metadatas"])
                    if existing["ids"] and existing["metadatas"][0].get("hash") == content_hash:
                        skipped += 1
                        continue

                meta["hash"] = content_hash
                self._col.upsert(
                    ids=[doc_id],
                    documents=[chunk_text],
                    metadatas=[meta],
                )
                if existing["ids"] if not force else False:
                    updated += 1
                else:
                    added += 1

        elapsed = round(time.time() - t0, 1)
        result = {
            "files": len(files),
            "added": added,
            "updated": updated,
            "skipped": skipped,
            "total_docs": self._col.count(),
            "elapsed_s": elapsed,
        }
        log.info("Indexierung abgeschlossen: %s", result)
        return result

    # ------------------------------------------------------------------ #
    #  Semantische Suche                                                  #
    # ------------------------------------------------------------------ #
    def search(self, query: str, k: int = 6) -> List[Tuple[str, dict]]:
        """
        Sucht die k aehnlichsten Chunks zur Anfrage.
        Gibt Liste von (text, metadata) zurueck.
        """
        self._init()
        if self._col.count() == 0:
            return []
        results = self._col.query(
            query_texts=[query],
            n_results=min(k, self._col.count()),
            include=["documents", "metadatas", "distances"],
        )
        out = []
        for doc, meta, dist in zip(
            results["documents"][0],
            results["metadatas"][0],
            results["distances"][0],
        ):
            if dist < 1.2:   # Cosine-Distanz < 1.2 = relevant
                out.append((doc, meta))
        return out

    def build_context(self, query: str, k: int = 6) -> str:
        """Baut den RAG-Kontext-String fuer den Systemprompt."""
        hits = self.search(query, k=k)
        if not hits:
            return ""
        parts = ["### Relevante YCONN-Codeausschnitte:\n"]
        for doc, meta in hits:
            rel_path = meta.get("rel_path", "?")
            parts.append(f"**Datei:** `{rel_path}`\n```\n{doc.strip()}\n```\n")
        return "\n".join(parts)

    # ------------------------------------------------------------------ #
    #  Interne Hilfsmethoden                                              #
    # ------------------------------------------------------------------ #
    def _collect_files(self) -> List[pathlib.Path]:
        files = []
        for fpath in _PROJ_DIR.rglob("*"):
            if not fpath.is_file():
                continue
            # Ausschluss-Verzeichnisse
            if any(ex in fpath.parts for ex in _EXCLUDE_DIRS):
                continue
            if fpath.name in _EXCLUDE_FILES:
                continue
            if fpath.suffix.lower() not in _INCLUDE_SUFFIXES:
                continue
            # Sehr grosse Dateien ueberspringen (>500 KB)
            try:
                if fpath.stat().st_size > 500_000:
                    continue
            except OSError:
                continue
            files.append(fpath)
        return sorted(files)

    def _chunk_file(self, fpath: pathlib.Path, text: str) -> List[Tuple[str, dict]]:
        """Zerlegt eine Datei in Chunks. Python-Dateien werden nach Funktionen/Klassen aufgeteilt."""
        rel = str(fpath.relative_to(_PROJ_DIR)).replace("\\", "/")
        base_meta = {"rel_path": rel, "suffix": fpath.suffix.lower()}

        if fpath.suffix.lower() == ".py":
            return self._chunk_python(text, base_meta)
        else:
            return self._chunk_text(text, base_meta)

    def _chunk_python(self, text: str, meta: dict) -> List[Tuple[str, dict]]:
        """Teilt Python-Code nach Top-Level-Funktionen/-Klassen auf."""
        chunks = []
        try:
            tree = ast.parse(text)
            lines = text.splitlines(keepends=True)
            for node in ast.walk(tree):
                if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                    # nur Top-Level (col_offset == 0)
                    if node.col_offset != 0:
                        continue
                    start = node.lineno - 1
                    end   = node.end_lineno
                    chunk_text = "".join(lines[start:end])
                    if len(chunk_text.strip()) < 30:
                        continue
                    chunk_meta = {**meta, "name": node.name, "line_start": start + 1}
                    chunks.append((chunk_text[:_CHUNK_CHARS * 2], chunk_meta))
        except SyntaxError:
            pass

        # Falls kein AST-Chunk → Text-Fallback
        if not chunks:
            return self._chunk_text(text, meta)
        return chunks

    def _chunk_text(self, text: str, meta: dict) -> List[Tuple[str, dict]]:
        """Teilt Text in ueberlappende Chunks fester Groesse."""
        chunks = []
        start = 0
        idx   = 0
        while start < len(text):
            end  = start + _CHUNK_CHARS
            chunk = text[start:end]
            if chunk.strip():
                chunk_meta = {**meta, "chunk_idx": idx}
                chunks.append((chunk, chunk_meta))
            start = end - _CHUNK_OVERLAP
            idx  += 1
        return chunks or [(text[:_CHUNK_CHARS], {**meta, "chunk_idx": 0})]

    @staticmethod
    def _doc_id(fpath: pathlib.Path, chunk_id: int) -> str:
        key = f"{fpath}::{chunk_id}"
        return hashlib.md5(key.encode()).hexdigest()


# Singleton-Instanz fuer den Orchestrator
_rag_instance: YconnRag | None = None

def get_rag() -> YconnRag:
    global _rag_instance
    if _rag_instance is None:
        _rag_instance = YconnRag()
    return _rag_instance
