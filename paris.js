// Script Node : lit courses.json, analyse tous les paris de chaque course avec paris-core.js
// et écrit paris.json.   Usage :  node paris.js            (paris proposés par le PMU sur chaque course)
//                                node paris.js --tous      (étudie aussi les paris non confirmés : tiercé, quarté, quinté, 2 sur 4...)
const fs = require("fs");
const core = require("./paris-core.js");
if (process.argv.includes("--tous")) core.CFG.toutes = true;

const J = JSON.parse(fs.readFileSync("courses.json", "utf8"));
const out = { date: J.date, courses: {} };
for (const c of J.courses) {
  const a = core.analyser(c);
  if (!a || !a.meilleur) continue;
  out.courses[c.key] = a;
  const b = a.meilleur;
  console.log(`${c.key} ${c.hippo} ${c.heure} [${a.source}] : ${b.nom} ${b.chevaux.join(b.ordre ? "-" : "·")} ` +
    `(${b.combinaisons} comb.)  réussite ${(b.proba * 100).toFixed(1)} %  rapport ≈ ${b.rapport} €  indice ${b.indice}  | ${a.tous.length} formules étudiées`);
}
fs.writeFileSync("paris.json", JSON.stringify(out));
console.log(Object.keys(out.courses).length + " courses analysées -> paris.json");
