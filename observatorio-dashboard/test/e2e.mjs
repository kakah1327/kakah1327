// Teste ponta a ponta: abre dist/observatorio.html via file://, carrega a planilha
// sintética e confere os números contra o gabarito gerado por gen-sample.mjs.
import { createRequire } from "node:module";
import { readFileSync, mkdirSync } from "node:fs";
const require = createRequire(import.meta.url);
let playwright;
try { playwright = require("playwright"); } catch { playwright = require("/opt/node22/lib/node_modules/playwright"); }

const here = p => new URL(p, import.meta.url).pathname;
const truth = JSON.parse(readFileSync(here("./sample-truth.json"), "utf8"));
mkdirSync(here("./out/"), { recursive: true });

const errors = [];
let failed = 0;
const check = (name, ok, extra = "") => { console.log(`${ok ? "OK  " : "FAIL"} ${name}${extra ? " — " + extra : ""}`); if (!ok) failed++; };
const num = s => parseInt(String(s).replace(/\D/g, ""), 10);

const browser = await playwright.chromium.launch();
async function run(file, { screenshots = false, colorScheme = "light" } = {}) {
  const page = await browser.newPage({ viewport: { width: 1360, height: 900 }, colorScheme });
  page.on("pageerror", e => errors.push(`[${file}] pageerror: ${e.message}`));
  page.on("console", m => { if (m.type() === "error") errors.push(`[${file}] console: ${m.text()}`); });
  // nenhuma requisição de rede deve sair do arquivo
  page.on("request", r => { if (!r.url().startsWith("file:") && !r.url().startsWith("blob:") && !r.url().startsWith("data:")) errors.push(`[${file}] rede: ${r.url()}`); });
  await page.goto("file://" + here("../dist/observatorio.html"));
  const t0 = Date.now();
  await page.setInputFiles("#file", here("./" + file));
  await page.waitForSelector("#app:not([hidden])", { timeout: 60000 });
  const ms = Date.now() - t0;
  console.log(`\n== ${file}: carregado e renderizado em ${ms} ms`);

  const st = await page.evaluate(() => ({
    rows: __obs.rows.length,
    any: __obs.rows.filter(r => r.anyAlert).length,
    opCom: __obs.rows.filter(r => r.opCom).length,
    pend: __obs.rows.filter(r => r.pend).length,
    noDate: __obs.rows.filter(r => !r.d).length,
    flags: __obs.flags.map(f => f.col),
    colmap: __obs.colmap,
  }));
  check("total de linhas", st.rows === truth.n, `${st.rows} vs ${truth.n}`);
  check("e-mails com algum alerta", st.any === truth.anyAlert, `${st.any} vs ${truth.anyAlert}`);
  check("oportunidade de comunicação", st.opCom === truth.opCom, `${st.opCom} vs ${truth.opCom}`);
  check("pendentes de análise", st.pend === truth.pend, `${st.pend} vs ${truth.pend}`);
  check("linhas sem data (usa Created como alternativa → 0)", st.noDate === 0, String(st.noDate));
  check("7 colunas Alerta_* detectadas", st.flags.length === 7, st.flags.join(", "));
  check("Status_Resolucao com prefixo OData mapeado", st.colmap.statusRes === "OData_1.Status_Resolucao", st.colmap.statusRes);

  const kpis = await page.$$eval("#kpis .value", els => els.map(e => e.textContent));
  check("KPI total na tela", num(kpis[0]) === truth.n, kpis.join(" | "));

  // Filtro por fornecedor
  await page.selectOption('select[data-dim="fornecedor"]', "Atento");
  const fN = await page.evaluate(() => __obs.filtered.length);
  check("filtro Fornecedor = Atento", fN === truth.byForn.Atento, `${fN} vs ${truth.byForn.Atento}`);
  if (screenshots) await page.screenshot({ path: here(`./out/1-geral-${colorScheme}.png`), fullPage: true });

  // Filtro de período
  await page.click("#btnReset");
  await page.fill("#fFrom", "2026-08-01");
  await page.dispatchEvent("#fFrom", "change");
  await page.fill("#fTo", "2026-08-31");
  await page.dispatchEvent("#fTo", "change");
  const ago = await page.evaluate(() => __obs.filtered.every(r => r.dk >= "2026-08-01" && r.dk <= "2026-08-31") && __obs.filtered.length > 0);
  check("filtro de período agosto/2026", ago);
  await page.click("#btnReset");

  for (const tab of ["pessoas", "temas", "detalhe"]) {
    await page.click(`.tab[data-tab="${tab}"]`);
    await page.waitForTimeout(150);
    if (screenshots) await page.screenshot({ path: here(`./out/${tab}-${colorScheme}.png`), fullPage: true });
  }
  const supBars = await page.evaluate(() => { document.querySelector('.tab[data-tab="pessoas"]').click(); return document.querySelectorAll("#barSup .hbar").length; });
  check("ranking de supervisores tem barras", supBars > 0, String(supBars));
  const opBars = await page.$$eval("#barOp .hbar", e => e.length);
  check("ranking de operadores limitado a 15", opBars > 0 && opBars <= 15, String(opBars));
  // e-mail de operador em maiúsculas deve ser agrupado com o minúsculo
  const upperOps = await page.evaluate(() => __obs.rows.some(r => /[A-Z]/.test(r.operador) && r.operador.includes("@")));
  check("e-mails de operador normalizados para minúsculas", !upperOps);

  await page.click('.tab[data-tab="detalhe"]');
  await page.fill("#q", "segunda via");
  await page.waitForTimeout(400);
  const info = await page.textContent("#pageInfo");
  check("busca no detalhe retorna resultados", /e-mails/.test(info) && num(info.split("·")[1]) > 0, info);
  const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#btnCsv")]);
  const csvPath = here(`./out/export-${file}.csv`);
  await dl.saveAs(csvPath);
  const csvLines = readFileSync(csvPath, "utf8").trim().split(/\r\n/).length - 1;
  check("CSV exportado = linhas da busca", csvLines === num(info.split("·")[1]), `${csvLines}`);

  // Tema escuro
  await page.click("#btnTheme");
  await page.click('.tab[data-tab="geral"]');
  await page.waitForTimeout(150);
  if (screenshots) await page.screenshot({ path: here(`./out/1-geral-toggle.png`), fullPage: true });
  await page.close();
}

await run("sample.xlsx", { screenshots: true });
await run("sample.csv");
// Celular
const mobile = await browser.newPage({ viewport: { width: 390, height: 844 } });
await mobile.goto("file://" + here("../dist/observatorio.html"));
await mobile.setInputFiles("#file", here("./sample.xlsx"));
await mobile.waitForSelector("#app:not([hidden])", { timeout: 60000 });
const overflow = await mobile.evaluate(() => document.documentElement.scrollWidth > innerWidth + 1);
check("sem rolagem horizontal no celular", !overflow);
await mobile.screenshot({ path: here("./out/mobile.png"), fullPage: false });
await mobile.close();
await browser.close();

check("sem erros de console/rede", errors.length === 0, errors.slice(0, 5).join(" | "));
console.log(failed ? `\n${failed} verificação(ões) falharam` : "\nTodas as verificações passaram");
process.exit(failed ? 1 : 0);
