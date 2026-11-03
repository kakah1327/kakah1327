// Gera uma planilha SINTÉTICA no mesmo formato da exportação do SharePoint
// (mesmos nomes de coluna vistos no arquivo real). Nenhum dado real.
import XLSX from "xlsx";
import { writeFileSync } from "node:fs";

const N = +(process.argv[2] || 25000);
let seed = 42;
const rnd = () => ((seed = (seed * 1664525 + 1013904223) >>> 0) / 4294967296);
const pick = (arr, w) => {
  if (!w) return arr[Math.floor(rnd() * arr.length)];
  const t = w.reduce((a, b) => a + b, 0); let x = rnd() * t;
  for (let i = 0; i < arr.length; i++) { x -= w[i]; if (x <= 0) return arr[i]; }
  return arr[arr.length - 1];
};

const supervisores = Array.from({ length: 14 }, (_, i) => `SUPERVISOR TESTE ${String.fromCharCode(65 + i)}`);
const operadores = Array.from({ length: 220 }, (_, i) => ({
  email: i % 3 ? `operador${i}@telefonica.com` : `ab${100000 + i}@br.atento.com`,
  sup: supervisores[i % supervisores.length],
  forn: i % 3 ? "Vivo" : "Atento",
  modelo: i % 2 ? "Home Office" : "Presencial",
  bias: 0.5 + rnd(), // operadores com taxas de alerta diferentes
}));
const temas = ["Segunda Via de Fatura", "Nenhum", "Contestação", "Cancelamento", "Portabilidade"];
const motivos = ["Segunda via de fatura", "Envio de chips", "Atualização cadastral", "Contestação de valores", "Suporte técnico", "Acesso Vivo Gestão", "Cancelamento de linha"];
const alertasP = ["Nenhum", "Oportunidade de Comunicação", "Protocolo Não Informado", "Anexo Ausente", "Reincidência", "Desvio de Portal"];
const opComs = ["Nenhuma", "Erro de concordância nominal", "Problema de pontuação", "Erro ortográfico", "Texto genérico"];

// Colunas na mesma ordem do arquivo real (A..BV)
const COLS = ["FileSystemObjectType", "Id", "ServerRedirectedEmbedUri", "ServerRedirectedEmbedUrl", "ContentTypeId", "Title", "ComplianceAssetId",
  "OData__ColorTag", "ID_EMAIL", "Data_Email", "Remetente", "Assunto", "Corpo_Email", "Conversation_ID", "Operador", "Motivo_Contato", "Resumo_IA",
  "Status_Resolucao_IA", "Tipo_Resposta", "OData_1.Status_Resolucao", "Oportunidade_Qualidade", "Email_Cliente", "Motivo_Contato_Detalhado",
  "Protocolo", "Tema_Portal", "Email_Operador", "Supervisor", "Email_Supervisor", "Grupo_Operador", "Coordenador", "Site", "Modelo_Trabalho",
  "Fornecedor", "Status_Autorizacao", "Reprocessar_IA", "Alertas_Identificados", "Alerta_Anexo", "Alerta_Reincidencia", "Alerta_Desvio",
  "Alerta_Portal", "Alerta_Principal", "Alerta_Protocolo", "Alerta_Texto_Generico", "Alerta_Comunicacao", "Oportunidade_Comunicacao",
  "Ultima_Resposta_Operador", "Modified", "Status_Validacao_AlarmeMostrarma", "Retratacao_Realizada", "Data_Validacao", "Data_Disparo_Alerta",
  "Status_Feedback", "Prazo_Resposta_Horas", "Motivo_Falso_Positivo", "Tempo_Resposta_Horas", "SLA_Cumprido", "Data_Escalacao",
  "Supervisor_Notificado", "Status_Retorno", "Data_Revisao_Focal", "Necessita_Revisao_Focal", "Parecer_Focal", "ID2", "Created", "AuthorId",
  "EditorId", "OData__UIVersionString", "Attachments", "GUID"];

const start = Date.UTC(2026, 6, 1); // 01/07/2026
const days = 120;
const rows = [];
const truth = { n: N, anyAlert: 0, opCom: 0, pend: 0, nenhumAlertaPrincipal: 0, semData: 0, byForn: {} };
for (let i = 0; i < N; i++) {
  const op = rnd() < 0.02 ? null : pick(operadores);
  const dayOff = Math.floor(rnd() * days);
  const ms = start + dayOff * 86400000 + Math.floor((7 + rnd() * 13) * 3600000);
  const serial = ms / 86400000 + 25569;
  const pend = rnd() < 0.12;
  const bias = op ? op.bias : 1;
  const ap = rnd() < 0.35 * bias ? pick(alertasP.slice(1), [5, 2, 2, 1, 1]) : "Nenhum";
  const oc = rnd() < 0.25 * bias ? pick(opComs.slice(1), [4, 3, 2, 1]) : "Nenhuma";
  const fl = {
    Alerta_Anexo: ap === "Anexo Ausente" || rnd() < 0.02,
    Alerta_Reincidencia: ap === "Reincidência",
    Alerta_Desvio: ap === "Desvio de Portal",
    Alerta_Portal: rnd() < 0.03,
    Alerta_Protocolo: ap === "Protocolo Não Informado",
    Alerta_Texto_Generico: rnd() < 0.05,
    Alerta_Comunicacao: oc !== "Nenhuma",
  };
  const r = {};
  for (const c of COLS) r[c] = null;
  Object.assign(r, {
    FileSystemObjectType: 0, Id: i + 1, ID2: i + 1,
    ContentTypeId: "0x0100TESTE", Title: "Assunto de teste " + i,
    Data_Email: i % 997 === 0 ? null : +serial.toFixed(5), // algumas linhas sem data
    Created: +(serial + 0.01).toFixed(5), Modified: +(serial + 0.2).toFixed(5),
    Remetente: "caixa-teste@exemplo.com.br",
    Assunto: pick(["Re: Fatura", "Segunda via de fatura", "Solicitação de chip", "Atendimento Empresas", "Contestação"]) + " #" + i,
    Operador: pend ? "Não identificado" : (op ? op.email.split("@")[0] : "Não identificado"),
    Motivo_Contato: pend ? "Análise pendente" : pick(motivos),
    Resumo_IA: pend ? "Item recebido e aguardando análise" : "Cliente solicita " + pick(motivos).toLowerCase() + ".",
    Tipo_Resposta: pend ? "Pendente" : pick(["Resolutiva", "Informativa", "Encaminhamento"]),
    "OData_1.Status_Resolucao": pend ? "Indeterminado" : pick(["Resolvido", "Não resolvido", "Indeterminado"], [6, 2, 1]),
    Oportunidade_Qualidade: pend ? "Aguardando análise" : pick(["Nenhuma", "Empatia", "Clareza"]),
    Email_Cliente: rnd() < 0.5 ? "Indeterminado" : `cliente${i}@empresa-teste.com.br`,
    Motivo_Contato_Detalhado: "Cliente solicitou " + pick(motivos).toLowerCase() + " (registro sintético).",
    Tema_Portal: pick(temas, [5, 4, 1, 0.5, 0.5]),
    Email_Operador: op ? (i % 7 === 0 ? op.email.toUpperCase() : op.email) : "Não Localizado",
    Supervisor: op ? op.sup : "Não Localizado",
    Modelo_Trabalho: op ? op.modelo : "Não Localizado",
    Fornecedor: op ? op.forn : "Não Localizado",
    Status_Autorizacao: pick(["Atendido", "Necessita Atualização Cadastral", "Indeterminado"], [7, 2, 1]),
    Reprocessar_IA: "Em Processamento",
    Alerta_Principal: ap,
    Oportunidade_Comunicacao: oc,
    AuthorId: 14, EditorId: 14, OData__UIVersionString: "24.0", Attachments: false, GUID: "00000000-0000-0000-0000-" + String(i).padStart(12, "0"),
  });
  for (const [k, v] of Object.entries(fl)) r[k] = v ? "Sim" : "Não";
  rows.push(r);

  // gabarito, calculado de forma independente do app
  const any = ap !== "Nenhum" || Object.values(fl).some(Boolean);
  if (any) truth.anyAlert++;
  if (oc !== "Nenhuma") truth.opCom++;
  if (pend) truth.pend++;
  if (ap === "Nenhum") truth.nenhumAlertaPrincipal++;
  if (r.Data_Email === null) truth.semData++;
  const f = r.Fornecedor; truth.byForn[f] = (truth.byForn[f] || 0) + 1;
}

const ws = XLSX.utils.json_to_sheet(rows, { header: COLS });
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, "OBSERVATÓRIO_WHIPER_MAIL");
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["x"]]), "Planilha1");
const out = new URL("./sample.xlsx", import.meta.url);
writeFileSync(out, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
writeFileSync(new URL("./sample-truth.json", import.meta.url), JSON.stringify(truth, null, 2));
// CSV com ; e Windows-1252 não é gerado aqui; CSV UTF-8 para testar o caminho de CSV:
writeFileSync(new URL("./sample.csv", import.meta.url), "﻿" + XLSX.utils.sheet_to_csv(ws, { FS: ";" }));
console.log(`sample.xlsx: ${N} linhas, ${COLS.length} colunas`, truth);
