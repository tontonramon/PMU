// Moteur d'analyse des paris (partagé par la page web, l'application Android et le script paris.js).
// Principe : probabilités du marché (cotes) légèrement corrigées par la forme et les gains,
// puis modèle de Plackett-Luce pour estimer, pour chaque pari et chaque formule (nombre de chevaux joués),
// la probabilité de réussite, le rapport probable et l'indice (gain moyen espéré pour 1 € misé).
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ParisCore = factory();
})(typeof self !== "undefined" ? self : this, function () {

  const CFG = {
    wF: 0.3, wG: 0.1,     // poids forme / gains
    tilt: 0.5,            // correction du marché (0 = marché pur ; au-delà de 1 les écarts deviennent irréalistes)
    minProba: 0.04,       // pour désigner le « meilleur pari » : réussite d'au moins 4 fois sur 100
    toutes: false,        // true : étudier tous les paris même s'ils ne sont pas proposés sur la course
  };

  // kind : gagnant | place1 | place2 | deux4 | ordre | set ; m = nombre de chevaux de la combinaison ;
  // t = prélèvement approximatif ; ks = nombres de chevaux jouables (formules) ; min = partants minimum
  const PARIS = {
    SIMPLE_GAGNANT:  { nom: "Simple gagnant",  kind: "gagnant", t: .25, ks: [1],       min: 2 },
    SIMPLE_PLACE:    { nom: "Simple placé",    kind: "place1",  t: .25, ks: [1],       min: 4 },
    COUPLE_GAGNANT:  { nom: "Couplé gagnant",  kind: "set",   m: 2, t: .28, ks: [2, 3, 4], min: 3 },
    COUPLE_ORDRE:    { nom: "Couplé ordre",    kind: "ordre", m: 2, t: .28, ks: [2],       min: 3, ordre: true },
    COUPLE_PLACE:    { nom: "Couplé placé",    kind: "place2",  t: .28, ks: [2],       min: 8 },
    DEUX_SUR_QUATRE: { nom: "2 sur 4",         kind: "deux4",   t: .30, ks: [2],       min: 6 },
    TRIO:            { nom: "Trio",            kind: "set",   m: 3, t: .30, ks: [3, 4, 5], min: 5 },
    TIERCE_DESORDRE: { nom: "Tiercé désordre", kind: "set",   m: 3, t: .30, ks: [3, 4, 5], min: 4 },
    TIERCE_ORDRE:    { nom: "Tiercé ordre",    kind: "ordre", m: 3, t: .30, ks: [3],       min: 4, ordre: true },
    QUARTE_DESORDRE: { nom: "Quarté+ désordre",kind: "set",   m: 4, t: .30, ks: [4, 5, 6], min: 5 },
    QUARTE_ORDRE:    { nom: "Quarté+ ordre",   kind: "ordre", m: 4, t: .30, ks: [4],       min: 5, ordre: true },
    QUINTE_DESORDRE: { nom: "Quinté+ désordre",kind: "set",   m: 5, t: .30, ks: [5, 6, 7], min: 6 },
    QUINTE_ORDRE:    { nom: "Quinté+ ordre",   kind: "ordre", m: 5, t: .30, ks: [5],       min: 6, ordre: true },
  };
  // codes de l'API PMU -> paris étudiés
  const ALIAS = {
    SIMPLE_GAGNANT: ["SIMPLE_GAGNANT"], SIMPLE_PLACE: ["SIMPLE_PLACE"],
    COUPLE_GAGNANT: ["COUPLE_GAGNANT"], COUPLE_PLACE: ["COUPLE_PLACE"], COUPLE_ORDRE: ["COUPLE_ORDRE"],
    TRIO: ["TRIO"], TIERCE: ["TIERCE_ORDRE", "TIERCE_DESORDRE"],
    QUARTE: ["QUARTE_ORDRE", "QUARTE_DESORDRE"], QUARTE_PLUS: ["QUARTE_ORDRE", "QUARTE_DESORDRE"],
    QUINTE: ["QUINTE_ORDRE", "QUINTE_DESORDRE"], QUINTE_PLUS: ["QUINTE_ORDRE", "QUINTE_DESORDRE"],
    DEUX_SUR_QUATRE: ["DEUX_SUR_QUATRE"], "2_SUR_4": ["DEUX_SUR_QUATRE"],
  };
  const PAR_DEFAUT = ["SIMPLE_GAGNANT", "SIMPLE_PLACE", "COUPLE_GAGNANT", "COUPLE_ORDRE", "COUPLE_PLACE"];

  // ---------- forme ----------
  const PTS = { 1: 10, 2: 8, 3: 6, 4: 4, 5: 2 };
  function forme(m) {
    m = (m || "").replace(/\([^)]*\)/g, "");
    const t = [...m.matchAll(/([0-9]+|[A-Za-z])([a-z])/g)].slice(0, 5);
    if (!t.length) return 0;
    return t.reduce((s, x) => s + (/^\d+$/.test(x[1]) ? (PTS[+x[1]] || 0) : 0), 0) / t.length;
  }

  // ---------- Plackett-Luce ----------
  function perms(a) { if (a.length <= 1) return [a]; return a.flatMap((x, i) => perms([...a.slice(0, i), ...a.slice(i + 1)]).map(r => [x, ...r])); }
  function comb(a, m) {
    if (m === 0) return [[]];
    if (a.length < m) return [];
    return [...comb(a.slice(1), m - 1).map(r => [a[0], ...r]), ...comb(a.slice(1), m)];
  }
  function seq(order, p) { let rest = 1, pr = 1; for (const i of order) { if (rest <= 1e-12) return 0; pr *= p[i] / rest; rest -= p[i]; } return pr; }
  const ensemble = (p, S) => perms(S).reduce((t, o) => t + seq(o, p), 0);   // S = les |S| premiers, ordre indifférent
  function dansTop(p, idx, m) {                                              // idx dans les m premiers
    let total = 0;
    (function rec(used, d, pr, rest) {
      if (d === m) return;
      for (let i = 0; i < p.length; i++) {
        if (used.has(i)) continue;
        const q = pr * p[i] / rest;
        if (i === idx) { total += q; continue; }
        used.add(i); rec(used, d + 1, q, rest - p[i]); used.delete(i);
      }
    })(new Set(), 0, 1, 1);
    return total;
  }
  function deuxDansTop(p, a, b, m) {                                         // a et b tous deux dans les m premiers
    let total = 0;
    (function rec(used, d, pr, rest, fa, fb) {
      if (fa && fb) { total += pr; return; }
      if (d === m) return;
      for (let i = 0; i < p.length; i++) {
        if (used.has(i)) continue;
        const q = pr * p[i] / rest;
        used.add(i); rec(used, d + 1, q, rest - p[i], fa || i === a, fb || i === b); used.delete(i);
      }
    })(new Set(), 0, 1, 1, false, false);
    return total;
  }

  // événements gagnants d'une formule : liste de [probabilité modèle, probabilité marché]
  function evenements(spec, pr, pm, picks, n) {
    const mp = n >= 8 ? 3 : 2;                                               // nombre de places payées
    switch (spec.kind) {
      case "gagnant": return [[pr[picks[0]], pm[picks[0]]]];
      case "place1": return [[dansTop(pr, picks[0], mp), dansTop(pm, picks[0], mp)]];
      case "place2": return [[deuxDansTop(pr, picks[0], picks[1], 3), deuxDansTop(pm, picks[0], picks[1], 3)]];
      case "deux4": return [[deuxDansTop(pr, picks[0], picks[1], 4), deuxDansTop(pm, picks[0], picks[1], 4)]];
      case "ordre": { const o = picks.slice(0, spec.m); return [[seq(o, pr), seq(o, pm)]]; }
      case "set": return comb(picks, spec.m).map(S => [ensemble(pr, S), ensemble(pm, S)]);
    }
    return [];
  }

  function disponibles(c, n) {
    const set = new Set(); let pmu = false;
    for (const raw of (c.paris || [])) {
      const k = String(raw).toUpperCase().replace(/^E_/, "");
      if (ALIAS[k]) { pmu = true; ALIAS[k].forEach(x => set.add(x)); }
    }
    if (!pmu) PAR_DEFAUT.forEach(x => set.add(x));
    if (CFG.toutes) Object.keys(PARIS).forEach(x => set.add(x));
    return { liste: Object.keys(PARIS).filter(k => set.has(k) && n >= PARIS[k].min), source: pmu ? "pmu" : "estimee" };
  }

  // ---------- analyse d'une course : c = { runners:[{n,nom,cote,gains,musique}], paris?:[codes] } ----------
  function analyser(c) {
    const R = c.runners, n = R.length;
    if (n < 2) return null;
    const sp = R.reduce((s, r) => s + 1 / r.cote, 0);
    const pm = R.map(r => (1 / r.cote) / sp);                                // marché
    const f = R.map(r => forme(r.musique)), mg = Math.max(...R.map(r => r.gains)) || 1;
    const g = R.map(r => r.gains / mg * 10);
    const mf = f.reduce((a, b) => a + b, 0) / n, mgm = g.reduce((a, b) => a + b, 0) / n;
    let pr = R.map((_, i) => pm[i] * Math.exp(CFG.tilt * (CFG.wF * (f[i] - mf) + CFG.wG * (g[i] - mgm)) / 10 * 5));
    const sm = pr.reduce((a, b) => a + b, 0); pr = pr.map(x => x / sm);      // modèle
    const rang = R.map((_, i) => i).sort((a, b) => pr[b] - pr[a]);           // chevaux classés par le modèle
    const dispo = disponibles(c, n);
    const tous = [];
    for (const key of dispo.liste) {
      const spec = PARIS[key];
      for (const k of spec.ks) {
        if (k > n) continue;
        const picks = rang.slice(0, k);
        const ev = evenements(spec, pr, pm, picks, n).filter(e => e[1] > 0);
        if (!ev.length) continue;
        const phit = ev.reduce((s, e) => s + e[0], 0);
        const retour = ev.reduce((s, e) => s + e[0] * (1 - spec.t) / e[1], 0);
        const nums = picks.map(i => R[i].n);
        tous.push({ pari: key, nom: spec.nom, k, ordre: !!spec.ordre,
          chevaux: spec.ordre ? nums : [...nums].sort((a, b) => a - b),
          combinaisons: ev.length, proba: phit, rapport: phit > 0 ? retour / phit : 0, indice: retour / ev.length });
      }
    }
    const ok = tous.filter(x => x.proba >= CFG.minProba).sort((a, b) => b.indice - a.indice || b.proba - a.proba);
    const meilleur = ok[0] || tous.find(x => x.pari === "SIMPLE_GAGNANT") || tous[0] || null;
    const arr = (x, d) => +x.toFixed(d);
    const fmt = x => ({ ...x, proba: arr(x.proba, 5), rapport: arr(x.rapport, 2), indice: arr(x.indice, 3) });
    return { source: dispo.source, meilleur: meilleur && fmt(meilleur), tous: tous.map(fmt) };
  }

  return { analyser, CFG, PARIS, forme };
});
