// ===== CONFIGURAÇÃO =====
const SUPABASE_URL = "https://emnolyehrgcowvprqpnq.supabase.co"; // sua Project URL, sem barra no final
// A chave não fica escrita no código. Ela é lida das Propriedades do script
// (Configurações do projeto > Propriedades do script > nome: SERVICE_ROLE_KEY).
const SERVICE_ROLE_KEY = PropertiesService.getScriptProperties().getProperty("SERVICE_ROLE_KEY");

// A sincronização automática reenvia só os últimos X dias de cada aba.
// Para recarregar o histórico inteiro, rode a função syncCompleto à mão.
const DIAS_JANELA = 45;

function seg(t) { return Math.round((Date.now() - t) / 1000); }

const CONFIG = [
  {
    sheetName: "Chamadas Recebidas",
    table: "chamadas_recebidas",
    columns: {
      data: {header: "Data", type: "date"},
      agente: {header: "Atendente", type: "text"},
      contato: {header: "Contato", type: "text"},
      setor: {header: "Setor", type: "text"},
      status: {header: "Status da Chamada", type: "text"},
      quem_desligou: {header: "Quem Desligou", type: "text"},
      transfer_de: {header: "Recebeu transferência de", type: "text"},
      transfer_para: {header: "Transferiu para", type: "text"},
      tempo_espera: {header: "Tempo em espera", type: "duration"},
      tempo_ligacao: {header: "Tempo em ligação", type: "duration"}
    }
  },
  {
    sheetName: "Chamadas Realizadas",
    table: "chamadas_realizadas",
    columns: {
      data: {header: "Data Início", type: "date"},
      destino: {header: "Destino", type: "text"},
      agente: {header: "Atendente", type: "text"},
      setor: {header: "Setor", type: "text"},
      status: {header: "Status da Chamada", type: "text"},
      transfer_para: {header: "Transferiu para", type: "text"},
      tempo_ligacao: {header: "Tempo em ligação", type: "duration"}
    }
  },
  {
    sheetName: "Chat",
    table: "chat",
    columns: {
      data: {header: "data", type: "date"},
      agente: {header: "agente", type: "text"},
      setor: {header: "Setor", type: "text"}
    }
  },
  {
    sheetName: "Performance Chat",
    table: "chat_performance",
    columns: {
      data: {header: "data", type: "date"},
      agente: {header: "Atendente", type: "text"},
      setor: {header: "setor", type: "text"},
      conversas_sat: {header: "Conversas com satisfação", type: "number"},
      satisfacao_media: {header: "Satisfação média", type: "number"},
      total: {header: "Total", type: "number"},
      tma: {header: "TMA", type: "duration"},
      tme_resposta: {header: "TME 1ª Resposta", type: "duration"}
    }
  },
  {
    // A pergunta que antes se chamava "nota" (escala 1 a 5) agora se chama "satisfação"
    // (escala 1 a 10) na planilha. Guardamos o valor dela na MESMA coluna "nota" do Supabase.
    // Duas perguntas novas: "resolução" (Sim/Não) e "nps" (1 a 10).
    sheetName: "Satisfação",
    table: "satisfacao",
    columns: {
      data: {header: "data", type: "date"},
      agente: {header: "agente", type: "text"},
      setor: {header: "setor", type: "text"},
      canal: {header: "canal", type: "text"},
      nota: {header: "satisfação", type: "number"},
      resolucao: {header: "resolução", type: "text"},
      nps: {header: "nps", type: "number"}
    }
  },
  {
    sheetName: "Monitoria",
    table: "monitoria",
    columns: {
      data: {header: "data", type: "date"},
      agente: {header: "agente", type: "text"},
      setor: {header: "setor", type: "text"},
      nota: {header: "nota", type: "number"},
      canal: {header: "canal", type: "text"}
    }
  },
  {
    sheetName: "Pausa",
    table: "pausas",
    columns: {
      data: {header: "data", type: "date"},
      agente: {header: "agente", type: "text"},
      setor: {header: "setor", type: "text"},
      tipo: {header: "pausa", type: "text"},
      duracao: {header: "duracao", type: "duration"}
    }
  }
];

// ===== FUNÇÕES QUE VOCÊ RODA OU COLOCA NO GATILHO =====

// GATILHO 1: envia as abas ao Supabase (só os últimos DIAS_JANELA dias)
function syncSupabase() {
  escreverLog(enviarAbas(DIAS_JANELA));
}

// Rodar À MÃO quando precisar recarregar TODO o histórico das abas
function syncCompleto() {
  escreverLog(enviarAbas(null));
}

// GATILHO 2: conferência dos protocolos + envio dos protocolos ao Supabase
function syncProtocolos() {
  const linhas = [];
  let t = Date.now();
  conferirProtocolos().forEach(l => { linhas.push(l); Logger.log(l); });
  linhas.push("Tempo da conferência: " + seg(t) + "s");
  t = Date.now();
  enviarProtocolosSupabase().forEach(l => { linhas.push(l); Logger.log(l); });
  linhas.push("Tempo do envio de protocolos: " + seg(t) + "s");
  escreverLog(linhas);
}

// Mantida para rodar tudo de uma vez à mão (NÃO use no gatilho)
function syncAll() {
  syncSupabase();
  syncProtocolos();
}

// ===== ENVIO DAS ABAS =====

function enviarAbas(dias) {
  if (!SERVICE_ROLE_KEY) return ["ERRO: chave SERVICE_ROLE_KEY não cadastrada nas Propriedades do script"];
  const resultados = [];
  const tipo = dias ? "últimos " + dias + " dias" : "histórico completo";
  CONFIG.forEach(cfg => {
    const t = Date.now();
    try {
      const count = syncSheet(cfg, dias);
      resultados.push("OK: " + cfg.sheetName + " (" + count + " linhas, " + tipo + ", " + seg(t) + "s)");
    } catch (e) {
      resultados.push("ERRO em " + cfg.sheetName + ": " + e.message);
    }
    Logger.log(resultados[resultados.length - 1]);
  });
  return resultados;
}

// Menu na planilha para rodar a conferência na hora, sem esperar o gatilho
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Protocolos")
    .addItem("Conferir agora", "conferirProtocolosManual")
    .addToUi();
}

function conferirProtocolosManual() {
  const linhas = conferirProtocolos();
  escreverLog(linhas);
  SpreadsheetApp.getActiveSpreadsheet().toast(linhas.join("\n"), "Protocolos", 10);
}

// Grava o resultado na aba "Log_Sync" de uma vez só
function escreverLog(linhas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Log_Sync") || ss.insertSheet("Log_Sync");
  const dados = [["--- Execução em " + new Date().toLocaleString("pt-BR") + " ---"]].concat(linhas.map(l => [l]));
  logSheet.getRange(logSheet.getLastRow() + 1, 1, dados.length, 1).setValues(dados);
}

// Busca a aba ignorando maiúsculas/minúsculas e espaços extras
function findSheetCaseInsensitive(nomeProcurado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const alvo = nomeProcurado.trim().toLowerCase();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === alvo) {
      return sheets[i];
    }
  }
  return null;
}

// dias = número -> envia só os últimos X dias; dias = null -> envia tudo
function syncSheet(cfg, dias) {
  const sheet = findSheetCaseInsensitive(cfg.sheetName);
  if (!sheet) throw new Error("Aba não encontrada (verifique o nome exato na planilha): " + cfg.sheetName);

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0; // só cabeçalho, sem linhas de dado

  const headers = data[0];
  const rows = data.slice(1);

  const headerIndex = {};
  headers.forEach((h, i) => { headerIndex[String(h).trim().toLowerCase()] = i; });

  const records = rows
    .filter(r => r.some(v => v !== "" && v !== null))
    .map(r => {
      const obj = {};
      Object.keys(cfg.columns).forEach(col => {
        const def = cfg.columns[col];
        const idx = headerIndex[def.header.trim().toLowerCase()];
        const raw = idx !== undefined ? r[idx] : null;
        obj[col] = convertValue(raw, def.type);
      });
      return obj;
    });

  let desdeIso = null;
  let envio = records;
  if (dias) {
    const corte = new Date();
    corte.setHours(0, 0, 0, 0);
    corte.setDate(corte.getDate() - dias);
    desdeIso = corte.toISOString();
    envio = records.filter(r => r.data && r.data >= desdeIso);
  }

  deleteRows(cfg.table, desdeIso);
  if (envio.length > 0) {
    insertInBatches(cfg.table, envio, 1000);
  }
  return envio.length;
}

function convertValue(value, type) {
  if (value === "" || value === null || value === undefined) return null;
  if (type === "date") {
    const d = (value instanceof Date) ? value : new Date(value);
    return isNaN(d.getTime()) ? null : d.toISOString();
  }
  if (type === "number") {
    const n = parseFloat(String(value).replace(",", "."));
    return isNaN(n) ? null : n;
  }
  if (type === "duration") {
    if (typeof value === "number") return value;
    const s = String(value).trim();
    const m = s.match(/^(\d{1,3}):(\d{2}):(\d{2})$/);
    if (m) return (Number(m[1]) * 3600) + (Number(m[2]) * 60) + Number(m[3]);
    const m2 = s.match(/^(\d{1,3}):(\d{2})$/);
    if (m2) return (Number(m2[1]) * 60) + Number(m2[2]);
    const n = parseFloat(s.replace(",", "."));
    return isNaN(n) ? null : n;
  }
  return String(value);
}

// desde = null -> apaga a tabela inteira
// desde = valor -> apaga só as linhas com coluna >= desde (coluna padrão: "data")
function deleteRows(table, desde, coluna) {
  const filtro = desde ? (coluna || "data") + "=gte." + encodeURIComponent(desde) : "id=gt.0";
  const resp = UrlFetchApp.fetch(SUPABASE_URL + "/rest/v1/" + table + "?" + filtro, {
    method: "delete",
    headers: {
      "apikey": SERVICE_ROLE_KEY,
      "Authorization": "Bearer " + SERVICE_ROLE_KEY
    },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() >= 300) {
    throw new Error("Falha ao apagar " + table + ": " + resp.getContentText());
  }
}

// Envia em lotes, 5 lotes ao mesmo tempo
function insertInBatches(table, records, batchSize) {
  const reqs = [];
  for (let i = 0; i < records.length; i += batchSize) {
    reqs.push({
      url: SUPABASE_URL + "/rest/v1/" + table,
      method: "post",
      contentType: "application/json",
      headers: {
        "apikey": SERVICE_ROLE_KEY,
        "Authorization": "Bearer " + SERVICE_ROLE_KEY,
        "Prefer": "return=minimal"
      },
      payload: JSON.stringify(records.slice(i, i + batchSize)),
      muteHttpExceptions: true
    });
  }
  for (let i = 0; i < reqs.length; i += 5) {
    UrlFetchApp.fetchAll(reqs.slice(i, i + 5)).forEach(resp => {
      if (resp.getResponseCode() >= 300) {
        throw new Error("Falha ao inserir em " + table + ": " + resp.getContentText());
      }
    });
  }
}

// ===== PROTOCOLOS: CONFERÊNCIA ENTRE EXTRAÇÕES =====

const PROTOCOLOS = {
  abaDados: "PROTOCOLOS",
  abaSaldo: "SALDO PROTOCOLOS",
  abaMovimento: "MOVIMENTO PROTOCOLOS",
  cortes: ["10/11/2026", "11/11/2026"],
  diasAlerta: 30
};

function _chaveData(d) {
  const z = n => (n < 10 ? "0" : "") + n;
  return z(d.getDate()) + "/" + z(d.getMonth() + 1) + "/" + d.getFullYear();
}
function _paraData(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (v === "" || v === null || v === undefined) return null;
  const m = String(v).trim().match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
  const d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}
function _dias(de, ate) {
  if (!de || !ate) return null;
  const a = new Date(ate.getFullYear(), ate.getMonth(), ate.getDate());
  const b = new Date(de.getFullYear(), de.getMonth(), de.getDate());
  return Math.max(0, Math.round((a - b) / 86400000));
}

// Lógica pura: recebe os valores da aba (com cabeçalho) e devolve saldo, movimento e avisos.
// setoresAgente (opcional): mapa nome do agente -> setor fixo (coluna "Setor fixo" da aba DE-PARA).
// Quando o agente está no mapa, o setor dele vale no lugar do setor que veio na aba PROTOCOLOS.
function processarProtocolos(values, cfg, setoresAgente) {
  setoresAgente = setoresAgente || {};
  const idx = {};
  values[0].forEach((h, i) => { idx[String(h).trim().toLowerCase()] = i; });
  ["data_extracao", "numero_protocolo", "status", "criado_em", "agente", "setor", "categoria"].forEach(c => {
    if (idx[c] === undefined) throw new Error("Coluna não encontrada na aba " + cfg.abaDados + ": " + c);
  });

  const fotos = {};      // chave dd/mm/aaaa -> {data, mapa: numero -> protocolo}
  let ignoradas = 0, duplicadas = 0;
  values.slice(1).forEach(r => {
    const dx = _paraData(r[idx.data_extracao]);
    const num = String(r[idx.numero_protocolo] === null ? "" : r[idx.numero_protocolo]).trim();
    if (!dx || !num) { if (r.some(v => v !== "" && v !== null)) ignoradas++; return; }
    const k = _chaveData(dx);
    if (!fotos[k]) fotos[k] = { data: new Date(dx.getFullYear(), dx.getMonth(), dx.getDate()), mapa: new Map() };
    if (fotos[k].mapa.has(num)) { duplicadas++; return; }
    fotos[k].mapa.set(num, {
      numero: num,
      status: String(r[idx.status]).trim(),
      criado: _paraData(r[idx.criado_em]),
      agente: String(r[idx.agente]).trim(),
      setor: setoresAgente[_protoChaveNome(String(r[idx.agente]))] || String(r[idx.setor] || "").trim() || "Sem setor",
      categoria: String(r[idx.categoria]).trim()
    });
  });

  const chaves = Object.keys(fotos).sort((a, b) => fotos[a].data - fotos[b].data);
  const saldo = [], movimento = [], avisos = [];
  const limite = _paraData(cfg.limiteSaneamento);

  chaves.forEach((k, i) => {
    const foto = fotos[k];
    const corte = i === 0 || cfg.cortes.indexOf(k) !== -1;
    const ant = i > 0 ? fotos[chaves[i - 1]].mapa : null;
    const st = {};
    const S = s => st[s] || (st[s] = { anterior: 0, novos: 0, tin: 0, tout: 0, fechados: 0, saldo: 0, mais: 0, somaDias: 0, nDias: 0 });

    if (!corte) ant.forEach(p => { S(p.setor).anterior++; });

    let antigosNoCorte = 0;
    foto.mapa.forEach(p => {
      const s = S(p.setor);
      s.saldo++;
      const d = _dias(p.criado, foto.data);
      if (d !== null) { s.somaDias += d; s.nDias++; if (d > cfg.diasAlerta) s.mais++; }
      if (corte) {
        if (i > 0 && limite && p.criado && p.criado <= new Date(limite.getTime() + 86399999)) antigosNoCorte++;
        return;
      }
      const pa = ant.get(p.numero);
      if (!pa) {
        s.novos++;
        movimento.push([foto.data, p.numero, "Novo", p.setor, "", p.agente, p.categoria, p.criado, d]);
      } else if (pa.setor !== p.setor) {
        s.tin++; S(pa.setor).tout++;
        movimento.push([foto.data, p.numero, "Transferido", p.setor, pa.setor, p.agente, p.categoria, p.criado, d]);
      }
    });

    if (!corte) {
      ant.forEach(pa => {
        if (!foto.mapa.has(pa.numero)) {
          S(pa.setor).fechados++;
          movimento.push([foto.data, pa.numero, "Fechado", pa.setor, "", pa.agente, pa.categoria, pa.criado, _dias(pa.criado, foto.data)]);
        }
      });
    }
    if (antigosNoCorte > 0) avisos.push("ALERTA: corte de " + k + " ainda tem " + antigosNoCorte + " protocolos criados até " + cfg.limiteSaneamento);

    Object.keys(st).sort().forEach(nome => {
      const s = st[nome];
      const base = s.anterior + s.novos + s.tin;
      const confere = corte ? "" : (s.anterior + s.novos + s.tin - s.tout - s.fechados === s.saldo ? "OK" : "Diferença");
      saldo.push([
        foto.data, corte ? "Corte" : "Conferência", nome,
        corte ? "" : s.anterior, corte ? "" : s.novos, corte ? "" : s.tin, corte ? "" : s.tout, corte ? "" : s.fechados,
        s.saldo, s.mais, s.nDias ? Math.round(s.somaDias / s.nDias * 10) / 10 : "",
        corte || base === 0 ? "" : s.fechados / base, confere
      ]);
    });
  });

  if (ignoradas) avisos.push("Aviso: " + ignoradas + " linhas sem data_extracao ou numero_protocolo foram ignoradas");
  if (duplicadas) avisos.push("Aviso: " + duplicadas + " protocolos repetidos na mesma extração foram ignorados");
  return { saldo, movimento, avisos, extracoes: chaves };
}

// Lê a aba PROTOCOLOS, faz a conferência e reescreve as abas de saldo e movimento.
// Devolve as linhas que vão para o Log_Sync.
function conferirProtocolos() {
  try {
    const aba = findSheetCaseInsensitive(PROTOCOLOS.abaDados);
    if (!aba) return ["ERRO em Protocolos: aba não encontrada: " + PROTOCOLOS.abaDados];
    const values = aba.getDataRange().getValues();
    if (values.length < 2) return ["OK: Protocolos (aba vazia, nada a conferir)"];

    const r = processarProtocolos(values, PROTOCOLOS, _protoSetoresAgente());

    escreverTabela(PROTOCOLOS.abaSaldo,
      ["data_extracao", "tipo", "setor", "saldo_anterior", "novos", "transferidos_entrada",
       "transferidos_saida", "fechados", "saldo_atual", "pendentes_mais_" + PROTOCOLOS.diasAlerta + "_dias",
       "tempo_medio_em_aberto_dias", "taxa_fechamento", "conferencia"],
      r.saldo,
      {1: "dd/mm/yyyy", 12: "0.0%"});

    escreverTabela(PROTOCOLOS.abaMovimento,
      ["data_extracao", "numero_protocolo", "movimento", "setor", "setor_anterior", "agente",
       "categoria", "criado_em", "dias_em_aberto"],
      r.movimento,
      {1: "dd/mm/yyyy", 2: "@", 8: "dd/mm/yyyy hh:mm"});

    const ultima = r.extracoes[r.extracoes.length - 1];
    const daUltima = r.saldo.filter(l => _chaveData(l[0]) === ultima);
    const soma = c => daUltima.reduce((t, l) => t + (Number(l[c]) || 0), 0);
    const tipo = daUltima.length ? daUltima[0][1] : "";
    let msg = "OK: Protocolos (" + r.extracoes.length + " extrações; última " + ultima + " [" + tipo + "]: saldo " + soma(8);
    if (tipo === "Conferência") msg += ", novos " + soma(4) + ", fechados " + soma(7) + ", transferidos " + soma(5);
    msg += ")";
    if (daUltima.some(l => l[12] === "Diferença")) msg += " — ATENÇÃO: saldo não fecha em algum setor";
    return [msg].concat(r.avisos);
  } catch (e) {
    return ["ERRO em Protocolos: " + e.message];
  }
}

function escreverTabela(nomeAba, cabecalho, linhas, formatos) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = findSheetCaseInsensitive(nomeAba);
  if (!aba) aba = ss.insertSheet(nomeAba);
  aba.clearContents();
  const dados = [cabecalho].concat(linhas);
  aba.getRange(1, 1, dados.length, cabecalho.length).setValues(dados);
  aba.getRange(1, 1, 1, cabecalho.length).setFontWeight("bold");
  aba.setFrozenRows(1);
  if (linhas.length) {
    Object.keys(formatos).forEach(col => {
      aba.getRange(2, Number(col), linhas.length, 1).setNumberFormat(formatos[col]);
    });
  }
}

function testarChave() {
  const k = PropertiesService.getScriptProperties().getProperty("SERVICE_ROLE_KEY") || "";
  Logger.log("Tamanho: " + k.length);
  Logger.log("Começa com: " + k.substring(0, 10));
  Logger.log("Tem espaço ou quebra de linha: " + /\s/.test(k));
  Logger.log("Tem aspas: " + /["']/.test(k));
  const resp = UrlFetchApp.fetch(SUPABASE_URL + "/rest/v1/chat?select=id&limit=1", {
    headers: { "apikey": k.trim(), "Authorization": "Bearer " + k.trim() },
    muteHttpExceptions: true
  });
  Logger.log("Resposta do Supabase: " + resp.getResponseCode() + " " + resp.getContentText().substring(0, 150));
}
