/* ─────────────────────────────────────────────────────────────────────────────
 * YCONN · Zentraler AG-SV-Faktor für Personal-Rückstellungen (BuKrs 0435)
 * Eingebunden in: personal-stammdaten, personal-resturlaub, personal-ueberstunden,
 *                 personal-kalkulation  → EINE Formel für alle Module.
 *
 * Fachvorgabe 10/2026 – Grenzbetrachtung:
 *   Die laufenden Gehälter sind bereits verbeitragt. Auf Sonderzahlungen
 *   (Resturlaub, Überstunden, Bonus) fällt AG-SV nur in den Zweigen an,
 *   in denen das JAHRES-Brutto unter der BBG liegt.
 *     Brutto <  BBG KV/PV (69.750)              → KV+Zusatz-KV+PV+RV+AV  (2026: 1,2115)
 *     BBG KV/PV ≤ Brutto < BBG RV/AV (101.400)  → RV+AV                  (2026: 1,1060)
 *     Brutto ≥ BBG RV/AV                        → kein AG-SV             (1,0000)
 *
 * Der Faktor wird LIVE aus dem Bruttogehalt der Stammdaten berechnet.
 * Das gespeicherte Feld "Zusatz SV" dient nur als Fallback (kein Bruttogehalt).
 * ─────────────────────────────────────────────────────────────────────────── */
(function(global){
  const CFG_KEY = 'pers_kalk_sv_config';
  const DEFAULTS = {
    2025:{kv_ag:7.30,kv_zusatz:1.25,rv_ag:9.30,av_ag:1.30,pv_ag:1.80,bbg_kv:66150,bbg_pv:66150,bbg_rv:96600,bbg_av:96600},
    2026:{kv_ag:7.30,kv_zusatz:1.45,rv_ag:9.30,av_ag:1.30,pv_ag:1.80,bbg_kv:69750,bbg_pv:69750,bbg_rv:101400,bbg_av:101400}
  };

  function periodYear(){
    try{ const p=JSON.parse(localStorage.getItem('yconn_global_period')||'null'); if(p&&p.jahr) return parseInt(p.jahr); }catch(_){}
    return new Date().getFullYear();
  }

  // SV-Konfiguration (Personal-Rückstellungen → Konfiguration) für das Jahr
  function svConfig(year){
    const y = year || periodYear();
    const base = DEFAULTS[y] || DEFAULTS[2026];
    let saved = {};
    try{ const all=JSON.parse(localStorage.getItem(CFG_KEY)||'{}'); saved = all[y] || all[2026] || {}; }catch(_){}
    const cfg = Object.assign({}, base, saved);
    ['kv_ag','kv_zusatz','rv_ag','av_ag','pv_ag','bbg_kv','bbg_pv','bbg_rv','bbg_av']
      .forEach(k=>{ cfg[k]=parseFloat(cfg[k]); if(isNaN(cfg[k])) cfg[k]=base[k]; });
    return cfg;
  }

  // AG-SV-Satz (Dezimal, z.B. 0.2115) nach Grenzbetrachtung
  function svSatzGrenz(bruttoJahr, cfg){
    cfg = cfg || svConfig();
    const b = parseFloat(bruttoJahr)||0;
    let satz = 0;
    if(b < cfg.bbg_kv) satz += cfg.kv_ag + cfg.kv_zusatz;
    if(b < cfg.bbg_pv) satz += cfg.pv_ag;
    if(b < cfg.bbg_rv) satz += cfg.rv_ag;
    if(b < cfg.bbg_av) satz += cfg.av_ag;
    return satz/100;
  }

  // Faktor aus Jahresbrutto (null = kein Bruttogehalt)
  function svFaktorAusBrutto(bruttoJahr, cfg){
    const b = parseFloat(bruttoJahr)||0;
    if(b<=0) return null;
    return 1 + svSatzGrenz(b, cfg);
  }

  // Faktor für einen Stammdatensatz: live aus Bruttogehalt, sonst gespeichertes "Zusatz SV"
  // Rückgabe null, wenn weder Brutto noch Zusatz-SV vorhanden.
  function svFaktorMA(s, cfg){
    if(!s) return null;
    const f = svFaktorAusBrutto(s.bruttogehalt, cfg);
    if(f!==null) return f;
    const z = parseFloat(s.zusatz_sv||s.zusatzSv||s.zussv);
    if(z && z>=1) return Math.min(z, 1.30);
    return null;
  }

  global.YSV = { svConfig, svSatzGrenz, svFaktorAusBrutto, svFaktorMA };
})(window);
