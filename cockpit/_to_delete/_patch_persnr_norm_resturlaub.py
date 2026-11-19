import io

path = "personal-resturlaub.html"
with io.open(path, "r", encoding="utf-8") as f:
    content = f.read()

edits = []

# 0) Denselben Normalisierungs-Helfer wie in personal-kalkulation.html ergänzen, damit
#    Personalnummern mit/ohne führende Nullen (z.B. "00382938" aus der ETR-Datei vs. "382938"
#    aus den Stammdaten) konsistent auf denselben Schlüssel abgebildet werden.
old0 = """let STAMM_MAP={};  // pers_nr -> stammdaten row"""
new0 = """let STAMM_MAP={};  // pers_nr -> stammdaten row

// Personalnummer normalisieren: führende Nullen entfernen (analog zu personal-kalkulation.html),
// damit z.B. "00382938" (ETR-Datei, textformatiert) und "382938" (Stammdaten, als Zahl eingelesen)
// auf denselben Schlüssel abgebildet werden und der ETR-Abgleich nicht still fehlschlägt.
function normPn(v){
  const s = String(v==null?'':v).trim();
  return s.replace(/^0+(?=\\d)/, '');
}"""
edits.append((old0, new0))

old1 = """      rec.rows.forEach(s=>{
        const key=String(s.pers_nr||s.persNr||'').trim();
        if(key) STAMM_MAP[key]=s;
      });"""
new1 = """      rec.rows.forEach(s=>{
        const key=normPn(s.pers_nr||s.persNr);
        if(key) STAMM_MAP[key]=s;
      });"""
edits.append((old1, new1))

old2 = """  ROWS=((RU_ETR_MONTHLY&&RU_ETR_MONTHLY.rows)||[]).map(r=>{
    const pn=String(r.pers_nr||'').trim();
    const s=STAMM_MAP[pn]||{};"""
new2 = """  ROWS=((RU_ETR_MONTHLY&&RU_ETR_MONTHLY.rows)||[]).map(r=>{
    const pn=normPn(r.pers_nr);
    const s=STAMM_MAP[pn]||{};"""
edits.append((old2, new2))

applied = 0
for i, (old, new) in enumerate(edits, 1):
    cnt = content.count(old)
    if cnt != 1:
        raise SystemExit(f"Edit #{i}: expected 1 occurrence, found {cnt}")
    content = content.replace(old, new)
    applied += 1

with io.open(path, "w", encoding="utf-8") as f:
    f.write(content)

print(f"Applied {applied} edits successfully.")
