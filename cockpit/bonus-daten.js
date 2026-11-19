/* ─────────────────────────────────────────────────────────────────────────────
 * YCONN · Bonus/Tantieme-Liste (BuKrs 0435) – zentrale Quelle für alle Module
 * Eingebunden in: personal-stammdaten, personal-ueberstunden, personal-kalkulation
 *
 * Die Bonusliste wird ÜBER die Stammdaten gelegt (Feld tantieme, erfolgsbeteiligung=0).
 * Mitarbeiter, die nicht in der Liste stehen → Bonus 0.
 * Quelle: 1) zuletzt per „Bonus aus Excel importieren“ geladene Liste (IndexedDB stammdaten/bonus)
 *         2) sonst Standardliste unten (Tantieme/Bonus AT, Betr. Jahresverrechnung, Stand 08/2026)
 * Damit bleibt der Bonus auch nach einem erneuten Stammdaten-Import erhalten.
 * ─────────────────────────────────────────────────────────────────────────── */
(function(global){
  const BONUS_DEFAULT = {
    name: 'Tantieme/Bonus AT 08/2026 (Standard)',
    werte: {
      '998957': 20000.00, '370568': 11084.78, '998965': 33200.00, '998949': 15944.40,
      '998956': 10000.00, '998969':  8874.00, '364916': 10200.00, '998958': 10000.00,
      '740127': 11000.00, '382938':  3000.00, '998981': 30000.00, '701238': 18000.00,
      '13641':  11000.00, '998950':  9270.00, '357089': 10691.00, '627577': 10162.00,
      '998940': 44000.00
    } // Summe 266.426,18 €
  };
  const norm = v => String(v==null?'':v).trim().replace(/\.0$/,'').replace(/^0+(?=\d)/,'');

  // Bonusliste holen: gespeicherter Import (rec.werte) oder Standard
  function liste(bonusRec){
    return (bonusRec && bonusRec.werte && Object.keys(bonusRec.werte).length) ? bonusRec : BONUS_DEFAULT;
  }

  // Bonus auf Stammdatenzeilen anwenden (in-place). Rückgabe: Anzahl geänderter Zeilen.
  function anwenden(rows, bonusRec){
    const w = liste(bonusRec).werte;
    let n = 0;
    (rows||[]).forEach(r=>{
      const v = Math.round((w[norm(r.pers_nr)]||0)*100)/100;
      if((parseFloat(r.tantieme)||0)!==v || (parseFloat(r.erfolgsbeteiligung)||0)!==0) n++;
      r.tantieme = v;
      r.erfolgsbeteiligung = 0;
    });
    return n;
  }

  function summe(bonusRec){
    return Object.values(liste(bonusRec).werte).reduce((a,b)=>a+(parseFloat(b)||0),0);
  }

  global.YBONUS = { BONUS_DEFAULT, liste, anwenden, summe, norm };
})(window);
