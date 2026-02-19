const SPREADSHEET_ID = "1Cc19Y8oZSeazj2Hws2VeUH0XPacgqQSslux1puIvCdA";
const SHEET_NAME = "Presencial 14/3";
const HEADER_ROW = 1;
const COLS = 6;

const EVENT_NAME = "Treinamento Presencial";
const EVENT_DATE = "14/03";

const PRICE_DEFAULT = 97;
const PRICE_KIWIFY = 87;

function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("Dashboard Leads")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet_() {
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActive();
}

function getOverviewData() {
  const rows = readLeads_();
  const meta = getSheetMeta_();
  if (rows.length === 0) return emptyOverview_(meta);

  const statusCounts = {};
  const responsavelCounts = {};
  let confirmado = 0;
  let analisando = 0;
  let naoAtendeu = 0;
  let naoVai = 0;
  let ligouSim = 0;
  let saldo = 0;
  let convidados = 0;

  rows.forEach((row) => {
    const statusKey = normalizeStatus_(row.status);
    if (statusKey === "LEAD CONFIRMADO") {
      confirmado += 1;
      saldo += calcValor_(row.observacao);
    }
    if (statusKey === "ANALISANDO") analisando += 1;
    if (statusKey === "NAO ATENDEU") naoAtendeu += 1;
    if (statusKey === "NAO VAI NO EVENTO") naoVai += 1;

    convidados += extractGuests_(row.observacao);

    const ligouKey = normalizeYesNo_(row.ligou);
    if (ligouKey === "SIM") ligouSim += 1;

    const statusLabel = row.status ? row.status : "Sem status";
    statusCounts[statusLabel] = (statusCounts[statusLabel] || 0) + 1;

    const respLabel = row.responsavel ? row.responsavel : "Sem responsavel";
    responsavelCounts[respLabel] = (responsavelCounts[respLabel] || 0) + 1;
  });

  const totalLeads = rows.length;
  const ligouNao = totalLeads - ligouSim;

  return {
    meta: meta,
    kpis: {
      totalLeads: totalLeads,
      confirmado: confirmado,
      analisando: analisando,
      naoAtendeu: naoAtendeu,
      naoVai: naoVai,
      ligouSim: ligouSim,
      ligouNao: ligouNao,
      saldo: saldo,
      convidados: convidados,
    },
    charts: {
      statusDistribution: toDistribution_(statusCounts, "status"),
      responsavelDistribution: toDistribution_(responsavelCounts, "responsavel"),
      ligouSplit: { sim: ligouSim, nao: ligouNao },
    },
    table: rows,
  };
}

function getEventosData() {
  const rows = readLeads_();
  const meta = getSheetMeta_();
  if (rows.length === 0) return emptyEventos_(meta);

  let confirmado = 0;
  let analisando = 0;
  let naoAtendeu = 0;
  let naoVai = 0;
  let ligouSim = 0;
  let saldo = 0;
  let convidados = 0;

  rows.forEach((row) => {
    const statusKey = normalizeStatus_(row.status);
    if (statusKey === "LEAD CONFIRMADO") {
      confirmado += 1;
      saldo += calcValor_(row.observacao);
    }
    if (statusKey === "ANALISANDO") analisando += 1;
    if (statusKey === "NAO ATENDEU") naoAtendeu += 1;
    if (statusKey === "NAO VAI NO EVENTO") naoVai += 1;

    convidados += extractGuests_(row.observacao);

    const ligouKey = normalizeYesNo_(row.ligou);
    if (ligouKey === "SIM") ligouSim += 1;
  });

  const totalLeads = rows.length;
  const ligouNao = totalLeads - ligouSim;

  return {
    event: {
      nome: EVENT_NAME,
      data: EVENT_DATE,
    },
    meta: meta,
    kpis: {
      totalLeads: totalLeads,
      confirmado: confirmado,
      analisando: analisando,
      naoAtendeu: naoAtendeu,
      naoVai: naoVai,
      ligouSim: ligouSim,
      ligouNao: ligouNao,
      saldo: saldo,
      convidados: convidados,
    },
    table: [
      {
        evento: EVENT_NAME,
        data: EVENT_DATE,
        totalLeads: totalLeads,
        confirmado: confirmado,
        analisando: analisando,
        naoAtendeu: naoAtendeu,
        naoVai: naoVai,
        ligouSim: ligouSim,
        ligouNao: ligouNao,
        convidados: convidados,
      },
    ],
  };
}

function getPagamentosData() {
  const rows = readLeads_();
  const meta = getSheetMeta_();
  if (rows.length === 0) return emptyPagamentos_(meta);

  const pagamentos = [];
  let totalReceber = 0;
  let totalConfirmados = 0;
  let totalKiwify = 0;
  let totalNormal = 0;

  rows.forEach((row) => {
    const statusKey = normalizeStatus_(row.status);
    if (statusKey !== "LEAD CONFIRMADO") return;

    const valor = calcValor_(row.observacao);
    const isKiwify = valor === PRICE_KIWIFY;

    totalConfirmados += 1;
    totalReceber += valor;
    if (isKiwify) {
      totalKiwify += 1;
    } else {
      totalNormal += 1;
    }

    pagamentos.push({
      nome: row.nome,
      responsavel: row.responsavel,
      status: row.status,
      observacao: row.observacao,
      valor: valor,
      tipo: isKiwify ? "Kiwify" : "Padrao",
    });
  });

  const ticketMedio = totalConfirmados > 0 ? totalReceber / totalConfirmados : 0;

  return {
    meta: meta,
    kpis: {
      totalReceber: totalReceber,
      totalConfirmados: totalConfirmados,
      totalKiwify: totalKiwify,
      totalNormal: totalNormal,
      ticketMedio: ticketMedio,
    },
    table: pagamentos,
  };
}

function readLeads_() {
  const sheet = getSpreadsheet_().getSheetByName(SHEET_NAME);
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW) return [];

  const values = sheet
    .getRange(HEADER_ROW, 1, lastRow - HEADER_ROW + 1, COLS)
    .getValues();

  values.shift();

  const rows = [];
  values.forEach((row) => {
    const status = toString_(row[0]);
    const responsavel = toString_(row[1]);
    const nome = toString_(row[2]);
    const telefone = toString_(row[3]);
    const ligou = toString_(row[4]);
    const observacao = toString_(row[5]);

    if (!status && !responsavel && !nome && !telefone && !ligou && !observacao) {
      return;
    }

    rows.push({
      status: status,
      responsavel: responsavel,
      nome: nome,
      telefone: telefone,
      ligou: ligou,
      observacao: observacao,
    });
  });

  return rows;
}

function toDistribution_(counts, keyName) {
  return Object.keys(counts)
    .map((key) => {
      const obj = {};
      obj[keyName] = key;
      obj.count = counts[key];
      return obj;
    })
    .sort((a, b) => b.count - a.count);
}

function emptyOverview_(meta) {
  return {
    meta: meta || getSheetMeta_(),
    kpis: {
      totalLeads: null,
      confirmado: null,
      analisando: null,
      naoAtendeu: null,
      naoVai: null,
      ligouSim: null,
      ligouNao: null,
      saldo: null,
      convidados: null,
    },
    charts: {
      statusDistribution: [],
      responsavelDistribution: [],
      ligouSplit: { sim: 0, nao: 0 },
    },
    table: [],
  };
}

function emptyEventos_(meta) {
  return {
    event: {
      nome: EVENT_NAME,
      data: EVENT_DATE,
    },
    meta: meta || getSheetMeta_(),
    kpis: {
      totalLeads: null,
      confirmado: null,
      analisando: null,
      naoAtendeu: null,
      naoVai: null,
      ligouSim: null,
      ligouNao: null,
      saldo: null,
      convidados: null,
    },
    table: [],
  };
}

function emptyPagamentos_(meta) {
  return {
    meta: meta || getSheetMeta_(),
    kpis: {
      totalReceber: null,
      totalConfirmados: null,
      totalKiwify: null,
      totalNormal: null,
      ticketMedio: null,
    },
    table: [],
  };
}

function getSheetMeta() {
  return getSheetMeta_();
}

function getSheetMeta_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_NAME);
  return {
    lastUpdated: ss.getLastUpdated ? ss.getLastUpdated().getTime() : Date.now(),
    lastRow: sheet ? sheet.getLastRow() : 0,
  };
}

function toString_(value) {
  if (value === null || typeof value === "undefined") return "";
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      "yyyy-MM-dd"
    );
  }
  return String(value).trim();
}

function normalizeStatus_(value) {
  return stripAccents_(String(value || "").trim()).toUpperCase();
}

function normalizeYesNo_(value) {
  const key = stripAccents_(String(value || "").trim()).toUpperCase();
  if (key === "SIM" || key === "S") return "SIM";
  if (key === "NAO" || key === "N") return "NAO";
  return "";
}

function normalizeText_(value) {
  return stripAccents_(String(value || "").trim()).toUpperCase();
}

function stripAccents_(value) {
  return value.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}


function calcValor_(observacao) {
  const key = normalizeText_(observacao);
  return key.indexOf("KIWIFY") !== -1 ? PRICE_KIWIFY : PRICE_DEFAULT;
}

function extractGuests_(observacao) {
  const raw = String(observacao || "");
  if (!raw.trim()) return 0;
  const key = normalizeText_(raw);
  const match = key.match(/(\\d+)\\s*(PARTICIPACAO|CONVIDAD)/);
  if (match) return parseInt(match[1], 10) || 0;
  if (key.indexOf("CONVIDADO") !== -1 || key.indexOf("PARTICIPACAO") !== -1) return 1;
  return 0;
}
