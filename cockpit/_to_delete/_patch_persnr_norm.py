import io

path = "personal-kalkulation.html"
with io.open(path, "r", encoding="utf-8") as f:
    content = f.read()

edits = []

# 0) Gemeinsamer Normalisierungs-Helfer fuer Personalnummern. Grund: In der ETR JahrSaldo-Datei
#    ist PERSONALNUMMER textformatiert und behaelt fuehrende Nullen ("00382938"), waehrend dieselbe
#    Personalnummer in der Stammdaten-Datei haeufig als Zahl vorliegt und die fuehrenden Nullen beim
#    Excel-Einlesen unwiderruflich verliert ("382938"). Ohne Normalisierung landen solche Mitarbeiter
#    unter zwei verschiedenen Schluesseln in STAMM_MAP vs. RU_RAW_DATA/RST_DATA/UE_RAW_DATA/BS_DATA/
#    BW_DATA, der ETR-Abgleich (useEtrUrl) schlaegt dann still fehl und die Rueckstellung wird fuer
#    genau diese Person mit einem falschen Fallback-Wert berechnet.
old0 = """let RU_RAW_DATA = {};         // pers_nr → months[0..11] Resturlaub-Tage aus ETR_ResturlaubJahrSaldo (monatlich, neues HR-Format)"""
new0 = """let RU_RAW_DATA = {};         // pers_nr → months[0..11] Resturlaub-Tage aus ETR_ResturlaubJahrSaldo (monatlich, neues HR-Format)

// Personalnummer normalisieren: führende Nullen entfernen, damit z.B. "00382938" (ETR-Datei,
// textformatiert) und "382938" (Stammdaten-Datei, als Zahl eingelesen) auf denselben Schlüssel
// abgebildet werden. Ohne dies können ETR-Import und Stammdaten für dieselbe Person unter
// verschiedenen Keys landen und der Resturlaub-Abgleich (useEtrUrl) schlägt still fehl.
function normPn(v){
  const s = String(v==null?'':v).trim();
  return s.replace(/^0+(?=\\d)/, '');
}"""
edits.append((old0, new0))

# 1) loadStamm(): STAMM_MAP-Schlüssel normalisieren
old1 = """    if(rec&&rec.rows){
      rec.rows.forEach(s=>{
        const k=String(s.pers_nr||'').trim();
        if(k) STAMM_MAP[k]=s;
      });
    }"""
new1 = """    if(rec&&rec.rows){
      rec.rows.forEach(s=>{
        const k=normPn(s.pers_nr);
        if(k) STAMM_MAP[k]=s;
      });
    }"""
edits.append((old1, new1))

# 2) loadResturlaubData(): RST_DATA-Schlüssel (altes Einzelstichtag-Format) normalisieren
old2 = """      rec.rows.forEach(r=>{
        const k=String(r.pers_nr||'').trim();
        if(k) RST_DATA[k]=r;
      });"""
new2 = """      rec.rows.forEach(r=>{
        const k=normPn(r.pers_nr);
        if(k) RST_DATA[k]=r;
      });"""
edits.append((old2, new2))

# 3) loadResturlaubData(): RU_RAW_DATA-Schlüssel (ETR JahrSaldo) normalisieren
old3 = """      etrRec.rows.forEach(r=>{
        const k=String(r.pers_nr||'').trim();
        if(k&&Array.isArray(r.months)) RU_RAW_DATA[k]=r.months;
      });"""
new3 = """      etrRec.rows.forEach(r=>{
        const k=normPn(r.pers_nr);
        if(k&&Array.isArray(r.months)) RU_RAW_DATA[k]=r.months;
      });"""
edits.append((old3, new3))

# 4) loadUeberstundenData(): UE_RAW_DATA-Schlüssel (beide Quellen: 'data' und Datei-Fallback) normalisieren
old4 = """      dataRec.rows.forEach(r=>{
        const k=String(r.pers_nr||'').trim();
        if(k&&Array.isArray(r.months)) UE_RAW_DATA[k]=r.months;
      });"""
new4 = """      dataRec.rows.forEach(r=>{
        const k=normPn(r.pers_nr);
        if(k&&Array.isArray(r.months)) UE_RAW_DATA[k]=r.months;
      });"""
edits.append((old4, new4))

old5 = """        rawRows.slice(1).filter(r=>r&&r[0]!=null&&String(r[0]).trim()).forEach(r=>{
          const k=String(r[0]).trim().replace(/\\.0$/,'');
          if(!k) return;"""
new5 = """        rawRows.slice(1).filter(r=>r&&r[0]!=null&&String(r[0]).trim()).forEach(r=>{
          const k=normPn(String(r[0]).trim().replace(/\\.0$/,''));
          if(!k) return;"""
edits.append((old5, new5))

# 5) parsePersonalXlsx(): BS_DATA/BW_DATA-Schlüssel normalisieren
old6 = """          const persNr=String(r[2]).trim().replace(/\\.0$/,'');
          if(!persNr||persNr==='0') continue;"""
new6 = """          const persNr=normPn(String(r[2]).trim().replace(/\\.0$/,''));
          if(!persNr||persNr==='0') continue;"""
edits.append((old6, new6))

# 6) loadStammdaten(): pers_nr direkt bei der Quelle normalisieren, damit auch persistierte
#    Stammdaten (dbPut('stammdaten','data',...)) bereits normalisiert gespeichert werden.
old7 = """    const p = {kst, pers_nr:String(row[cols.pers_nr]||'').trim(), art:String(row[cols.art]||'').trim()};"""
new7 = """    const p = {kst, pers_nr:normPn(row[cols.pers_nr]), art:String(row[cols.art]||'').trim()};"""
edits.append((old7, new7))

# 7) parseEtrJahrSaldo(): pers_nr bereits beim Einlesen der ETR-Datei normalisieren (zusätzliche
#    Absicherung, falls die Datei selbst inkonsistent formatierte Personalnummern enthält).
old8 = """    const pn  = String(row[colPers]||'').trim();
    if(!pn) continue;
    if(!acc[pn]) acc[pn] = new Array(12).fill(null);"""
new8 = """    const pn  = normPn(row[colPers]);
    if(!pn) continue;
    if(!acc[pn]) acc[pn] = new Array(12).fill(null);"""
edits.append((old8, new8))

# 8) recalc(): den Lookup-Schlüssel pn normalisieren, mit dem BS_DATA/RST_DATA/RU_RAW_DATA/
#    UE_RAW_DATA/BW_DATA[m] abgefragt werden — das ist die eigentliche Stelle, an der der
#    Personalnummer-Formatunterschied bisher zum stillen Fallback auf die falsche Berechnungs-
#    methode geführt hat.
old9 = """    const pn=String(s.pers_nr||'').trim();
    if(!pn) return;"""
new9 = """    const pn=normPn(s.pers_nr);
    if(!pn) return;"""
edits.append((old9, new9))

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
