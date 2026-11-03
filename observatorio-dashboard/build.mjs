// Gera dist/observatorio.html: um único arquivo, sem dependência de internet.
import { readFileSync, writeFileSync, mkdirSync } from "node:fs";
const read = p => readFileSync(new URL("./node_modules/" + p, import.meta.url), "utf8");
// "</script" dentro do código inline fecharia a tag antes da hora
const safe = js => js.replace(/<\/script/gi, "<\\/script");
const xlsx = safe(read("xlsx/dist/xlsx.full.min.js"));
const chart = safe(read("chart.js/dist/chart.umd.js"));
let html = readFileSync(new URL("./src/app.html", import.meta.url), "utf8");
for (const [ph, code] of [["/*__XLSX__*/", xlsx], ["/*__CHARTJS__*/", chart]]) {
  if (!html.includes(ph)) throw new Error("placeholder ausente: " + ph);
  html = html.replace(ph, () => code);
}
mkdirSync(new URL("./dist/", import.meta.url), { recursive: true });
writeFileSync(new URL("./dist/observatorio.html", import.meta.url), html);
console.log(`dist/observatorio.html gerado (${(html.length / 1024).toFixed(0)} KB)`);
