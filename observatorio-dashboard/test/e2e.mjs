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

// Painel gerado pelo atualizar_painel.py (dados embutidos), a partir de xlsx e de csv
const { execFileSync } = await import("node:child_process");
for (const src of ["sample.xlsx", "sample.csv"]) {
  const out = here(`./out/painel-${src}.html`);
  const log = execFileSync("python3", ["-I", here("../dist/atualizar_painel.py"), "--planilha", here("./" + src), "--saida", out, "--nao-abrir"], { encoding: "utf8" });
  console.log(`\n== painel gerado de ${src}: ${log.trim().split("\n").find(l => l.startsWith("OK"))}`);
  const pg = await browser.newPage({ viewport: { width: 1360, height: 900 } });
  pg.on("pageerror", e => errors.push(`[painel ${src}] pageerror: ${e.message}`));
  pg.on("console", m => { if (m.type() === "error") errors.push(`[painel ${src}] console: ${m.text()}`); });
  pg.on("request", r => { if (!/^(file|blob|data):/.test(r.url())) errors.push(`[painel ${src}] rede: ${r.url()}`); });
  const t0 = Date.now();
  await pg.goto("file://" + out);
  await pg.waitForSelector("#app:not([hidden])", { timeout: 60000 });
  console.log(`   aberto já com dados em ${Date.now() - t0} ms`);
  const st = await pg.evaluate(() => ({ rows: __obs.rows.length, any: __obs.rows.filter(r => r.anyAlert).length, opCom: __obs.rows.filter(r => r.opCom).length, pend: __obs.rows.filter(r => r.pend).length, noDate: __obs.rows.filter(r => !r.d).length, meta: document.querySelector("#fileMeta").textContent }));
  check(`[painel ${src}] total`, st.rows === truth.n, `${st.rows}`);
  check(`[painel ${src}] com alerta`, st.any === truth.anyAlert, `${st.any} vs ${truth.anyAlert}`);
  check(`[painel ${src}] oportunidade comunicação`, st.opCom === truth.opCom, `${st.opCom}`);
  check(`[painel ${src}] pendentes`, st.pend === truth.pend, `${st.pend}`);
  check(`[painel ${src}] datas válidas`, st.noDate === 0, String(st.noDate));
  check(`[painel ${src}] mostra data de atualização`, /atualizado em \d{2}\/\d{2}\/\d{4}/.test(st.meta), st.meta);
  await pg.selectOption('select[data-dim="fornecedor"]', "Atento");
  check(`[painel ${src}] filtro funciona`, (await pg.evaluate(() => __obs.filtered.length)) === truth.byForn.Atento);
  if (src === "sample.xlsx") {
    await pg.click("#btnReset");
    await pg.screenshot({ path: here("./out/painel-geral.png"), fullPage: true });
    await pg.click('.tab[data-tab="pessoas"]'); await pg.waitForTimeout(100);
    await pg.screenshot({ path: here("./out/painel-pessoas.png"), fullPage: true });
    await pg.emulateMedia({ colorScheme: "dark" }); await pg.click('.tab[data-tab="geral"]'); await pg.waitForTimeout(100);
    await pg.screenshot({ path: here("./out/painel-dark.png"), fullPage: false });
  }
  await pg.close();
}
await browser.close();

// Regressão: o script deve ler o caminho do config.ini mesmo com "%" no valor
{
  const { mkdtempSync, copyFileSync, writeFileSync, existsSync } = await import("node:fs");
  const { join } = await import("node:path");
  const { tmpdir } = await import("node:os");
  const { execFileSync } = await import("node:child_process");
  const dir = mkdtempSync(join(tmpdir(), "obs-cfg-"));
  for (const f of ["observatorio.html", "atualizar_painel.py"]) copyFileSync(here("../dist/" + f), join(dir, f));
  const pasta = join(dir, "dados 100%");
  (await import("node:fs")).mkdirSync(pasta);
  copyFileSync(here("./sample.csv"), join(pasta, "Observatorio export.csv"));
  writeFileSync(join(dir, "config.ini"), readFileSync(here("../dist/config.ini"), "utf8").replace(/^planilha = .*$/m, `planilha = ${pasta}`).replace(/^abrir_ao_final = .*$/m, "abrir_ao_final = nao"));
  let ok = false, msg = "";
  try { msg = execFileSync("python3", ["-I", join(dir, "atualizar_painel.py")], { encoding: "utf8", stdio: "pipe" }); ok = existsSync(join(dir, "painel_observatorio.html")); }
  catch (e) { msg = String(e.stderr || e.message).trim().split("\n").pop(); }
  check("script lê caminho do config.ini (com % no valor)", ok, msg.trim().split("\n").pop());
}

check("sem erros de console/rede", errors.length === 0, errors.slice(0, 5).join(" | "));
console.log(failed ? `\n${failed} verificação(ões) falharam` : "\nTodas as verificações passaram");
process.exit(failed ? 1 : 0);
