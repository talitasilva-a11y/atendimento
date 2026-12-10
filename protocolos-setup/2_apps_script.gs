// ============================================================
// PROTOCOLOS -> SUPABASE
//
// Como instalar (não precisa apagar nada do script atual):
//   1. No editor do Apps Script, clique no "+" ao lado de "Arquivos" > Script,
//      dê o nome "ProtocolosSupabase" e cole TODO este conteúdo.
//   2. No arquivo principal, dentro da função syncAll, logo abaixo da linha
//        conferirProtocolos().forEach(l => { resultados.push(l); Logger.log(l); });
//      acrescente esta linha:
//        enviarProtocolosSupabase().forEach(l => { resultados.push(l); Logger.log(l); });
//   3. Salve e execute syncAll uma vez.
//
// O que faz: envia ao Supabase a extração MAIS RECENTE da aba PROTOCOLOS e o conteúdo
// das abas SALDO PROTOCOLOS e MOVIMENTO PROTOCOLOS. O nome do agente vai como o nome
// curto da aba DE-PARA (e o setor da coluna "Setor fixo", se preenchida), mesmo que na aba PROTOCOLOS esteja o nome completo do sistema. Só reenvia quando algo mudou na
// planilha, para não regravar ~22 mil linhas a cada hora.
// Para forçar um reenvio, execute a função reenviarProtocolosSupabase.
// ============================================================

const PROTO_SUPABASE = {
  tabelaProtocolos: "protocolos",
  tabelaSaldo: "protocolos_saldo",
  tabelaMovimento: "protocolos_movimento",
  propriedade: "PROTO_SUPABASE_ASSINATURA",
  propriedadeDesde: "PROTO_SUPABASE_ULTIMA_ENVIADA",
  lote: 1000
};

// Registra no log quanto tempo cada etapa levou, para saber onde o envio demora.
function _protoEtapa(t0, nome) {
  Logger.log("Protocolos (Supabase) — " + nome + ": " + Math.round((Date.now() - t0) / 1000) + "s");
}

function enviarProtocolosSupabase(forcar) {
  const t0 = Date.now();
  try {
    if (!SERVICE_ROLE_KEY) return ["ERRO em Protocolos (Supabase): chave SERVICE_ROLE_KEY não cadastrada"];
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    // Guarda as datas já convertidas: a mesma data se repete em milhares de linhas.
    const cacheDia = {}, cacheDiaHora = {};
    const chave = v => v instanceof Date ? v.getTime() : String(v);
    const dia = v => {
      const k = chave(v);
      if (!(k in cacheDia)) { const d = _paraData(v); cacheDia[k] = d ? Utilities.formatDate(d, tz, "yyyy-MM-dd") : null; }
      return cacheDia[k];
    };
    const diaHora = v => {
      const k = chave(v);
      if (!(k in cacheDiaHora)) { const d = _paraData(v); cacheDiaHora[k] = d ? Utilities.formatDate(d, tz, "yyyy-MM-dd'T'HH:mm:ss") : null; }
      return cacheDiaHora[k];
    };
    const texto = v => (v === "" || v === null || v === undefined) ? null : String(v).trim();
    const numero = v => {
      if (v === "" || v === null || v === undefined) return null;
      const t = String(v).trim();
      const n = typeof v === "number" ? v : parseFloat(t.indexOf(",") !== -1 ? t.replace(/\./g, "").replace(",", ".") : t);
      return isNaN(n) ? null : n;
    };
    const inteiro = v => { const n = numero(v); return n === null ? null : Math.round(n); };
    // Troca o nome que vem do sistema pelo nome curto da aba DE-PARA (coluna A -> coluna B).
    // Se a aba não existir ou o nome não estiver nela, mantém o nome como está.
    const curtos = _protoNomesCurtos();
    const agente = v => { const t = texto(v); return t === null ? null : (curtos[_protoChaveNome(t)] || t.replace(/\s+/g, " ")); };
    // Setor fixo do agente (coluna "Setor fixo" da aba DE-PARA). Se estiver preenchido, vale no lugar
    // do setor que vem do sistema. Vazio = mantém o setor da planilha.
    const setoresAgente = _protoSetoresAgente();
    const setorDe = (vAgente, vSetor) => {
      const t = texto(vAgente);
      return (t !== null && setoresAgente[_protoChaveNome(t)]) || texto(vSetor) || "Sem setor";
    };

    // ---- aba PROTOCOLOS: só a extração mais recente ----
    const abaDados = findSheetCaseInsensitive(PROTOCOLOS.abaDados);
    if (!abaDados) return ["ERRO em Protocolos (Supabase): aba não encontrada: " + PROTOCOLOS.abaDados];
    const dados = _protoLerAba(abaDados);
    _protoEtapa(t0, "leitura da aba " + PROTOCOLOS.abaDados + " (" + dados.linhas.length + " linhas)");
    if (!dados.linhas.length) return ["OK: Protocolos (Supabase): aba vazia, nada enviado"];
    ["data_extracao", "numero_protocolo", "status", "criado_em", "agente", "setor", "categoria"].forEach(c => {
      if (dados.idx[c] === undefined) throw new Error("coluna não encontrada na aba " + PROTOCOLOS.abaDados + ": " + c);
    });
    let ultima = null;
    dados.linhas.forEach(r => { const d = dia(r[dados.idx.data_extracao]); if (d && (!ultima || d > ultima)) ultima = d; });
    if (!ultima) return ["ERRO em Protocolos (Supabase): nenhuma data_extracao válida na aba " + PROTOCOLOS.abaDados];

    const vistos = {};
    const protocolos = [];
    dados.linhas.forEach(r => {
      if (dia(r[dados.idx.data_extracao]) !== ultima) return;
      const num = texto(r[dados.idx.numero_protocolo]);
      if (!num || vistos[num]) return;
      vistos[num] = true;
      protocolos.push({
        data_extracao: ultima,
        numero_protocolo: num,
        status: texto(r[dados.idx.status]),
        criado_em: diaHora(r[dados.idx.criado_em]),
        agente: agente(r[dados.idx.agente]),
        setor: setorDe(r[dados.idx.agente], r[dados.idx.setor]),
        categoria: texto(r[dados.idx.categoria])
      });
    });
    _protoEtapa(t0, "preparo dos protocolos (" + protocolos.length + ")");

    // ---- aba SALDO PROTOCOLOS ----
    const saldo = [];
    const abaSaldo = findSheetCaseInsensitive(PROTOCOLOS.abaSaldo);
    if (abaSaldo) {
      const s = _protoLerAba(abaSaldo);
      const col = nome => s.idx[nome];
      const colPend = Object.keys(s.idx).filter(k => k.indexOf("pendentes_mais_") === 0)[0];
      s.linhas.forEach(r => {
        const d = dia(r[col("data_extracao")]);
        if (!d) return;
        saldo.push({
          data_extracao: d,
          tipo: texto(r[col("tipo")]),
          setor: texto(r[col("setor")]) || "Sem setor",
          saldo_anterior: inteiro(r[col("saldo_anterior")]),
          novos: inteiro(r[col("novos")]),
          transferidos_entrada: inteiro(r[col("transferidos_entrada")]),
          transferidos_saida: inteiro(r[col("transferidos_saida")]),
          fechados: inteiro(r[col("fechados")]),
          saldo_atual: inteiro(r[col("saldo_atual")]),
          pendentes_mais_30_dias: colPend ? inteiro(r[s.idx[colPend]]) : null,
          tempo_medio_em_aberto_dias: numero(r[col("tempo_medio_em_aberto_dias")]),
          taxa_fechamento: numero(r[col("taxa_fechamento")])
        });
      });
    }

    // ---- aba MOVIMENTO PROTOCOLOS ----
    const movimento = [];
    const abaMov = findSheetCaseInsensitive(PROTOCOLOS.abaMovimento);
    if (abaMov) {
      const m = _protoLerAba(abaMov);
      const col = nome => m.idx[nome];
      m.linhas.forEach(r => {
        const d = dia(r[col("data_extracao")]);
        if (!d) return;
        movimento.push({
          data_extracao: d,
          numero_protocolo: texto(r[col("numero_protocolo")]),
          movimento: texto(r[col("movimento")]),
          setor: setorDe(r[col("agente")], r[col("setor")]),
          setor_anterior: texto(r[col("setor_anterior")]),
          agente: agente(r[col("agente")]),
          categoria: texto(r[col("categoria")]),
          criado_em: diaHora(r[col("criado_em")]),
          dias_em_aberto: inteiro(r[col("dias_em_aberto")])
        });
      });
    }
    _protoEtapa(t0, "preparo de saldo (" + saldo.length + ") e movimento (" + movimento.length + ")");

    // ---- só reenvia se algo mudou desde o último envio ----
    const props = PropertiesService.getScriptProperties();
    const assinatura = _protoAssinatura([protocolos, saldo, movimento]);
    const resumo = "extração " + ultima.split("-").reverse().join("/") + ": " + protocolos.length +
      " protocolos, " + saldo.length + " linhas de saldo, " + movimento.length + " de movimento";
    if (!forcar && props.getProperty(PROTO_SUPABASE.propriedade) === assinatura) {
      return ["OK: Protocolos (Supabase): sem mudança, nada reenviado (" + resumo + ", " + Math.round((Date.now() - t0) / 1000) + "s)"];
    }

    // Saldo e movimento: reenvia só a partir da última extração já enviada.
    // No primeiro envio (ou com forcar) manda o histórico inteiro.
    const desde = forcar ? null : props.getProperty(PROTO_SUPABASE.propriedadeDesde);
    const recentes = lista => desde ? lista.filter(l => l.data_extracao >= desde) : lista;

    // Se falhar no meio, nada é gravado e a próxima execução tenta de novo.
    props.deleteProperty(PROTO_SUPABASE.propriedade);
    deleteRows(PROTO_SUPABASE.tabelaProtocolos, null);
    _protoEtapa(t0, "apagou " + PROTO_SUPABASE.tabelaProtocolos);
    if (protocolos.length) insertInBatches(PROTO_SUPABASE.tabelaProtocolos, protocolos, PROTO_SUPABASE.lote);
    _protoEtapa(t0, "inseriu " + PROTO_SUPABASE.tabelaProtocolos);
    [[PROTO_SUPABASE.tabelaSaldo, saldo],
     [PROTO_SUPABASE.tabelaMovimento, movimento]].forEach(par => {
      const envio = recentes(par[1]);
      deleteRows(par[0], desde, "data_extracao");
      _protoEtapa(t0, "apagou " + par[0]);
      if (envio.length) insertInBatches(par[0], envio, PROTO_SUPABASE.lote);
      _protoEtapa(t0, "inseriu " + par[0] + " (" + envio.length + ")");
    });
    props.setProperty(PROTO_SUPABASE.propriedade, assinatura);
    props.setProperty(PROTO_SUPABASE.propriedadeDesde, ultima);

    const modo = desde ? "a partir de " + desde.split("-").reverse().join("/") : "histórico completo";
    return ["OK: Protocolos (Supabase): enviado, " + modo + " (" + resumo + ", " + Math.round((Date.now() - t0) / 1000) + "s)"];
  } catch (e) {
    return ["ERRO em Protocolos (Supabase): " + e.message + " (após " + Math.round((Date.now() - t0) / 1000) + "s)"];
  }
}
// Força o reenvio de TUDO (útil depois de recriar as tabelas no Supabase,
// alterar extrações antigas ou mudar as datas de corte).
function reenviarProtocolosSupabase() {
  const linhas = enviarProtocolosSupabase(true);
  linhas.forEach(l => Logger.log(l));
  escreverLog(linhas);
  return linhas;
}

function _protoLerAba(aba) {
  const values = aba.getDataRange().getValues();
  const idx = {};
  if (!values.length) return { idx: idx, linhas: [] };
  values[0].forEach((h, i) => { idx[String(h).trim().toLowerCase()] = i; });
  const linhas = values.slice(1).filter(r => r.some(v => v !== "" && v !== null));
  return { idx: idx, linhas: linhas };
}

function _protoChaveNome(nome) {
  return String(nome).replace(/\s+/g, " ").trim().toLowerCase();
}

// Lê a aba DE-PARA: coluna A = nome no sistema, coluna B = nome curto.
function _protoNomesCurtos() {
  const mapa = {};
  const aba = findSheetCaseInsensitive("DE-PARA");
  if (!aba) return mapa;
  aba.getDataRange().getValues().slice(1).forEach(r => {
    const sistema = String(r[0] === null ? "" : r[0]).trim();
    const curto = String(r[1] === null || r[1] === undefined ? "" : r[1]).trim();
    if (sistema && curto) mapa[_protoChaveNome(sistema)] = curto;
  });
  return mapa;
}

// Lê a coluna "Setor fixo" da aba DE-PARA (procurada pelo título, em qualquer posição).
// Só os agentes com essa coluna preenchida são afetados; todos os outros seguem o setor do protocolo.
// Chave = nome no sistema (coluna A) ou nome curto (coluna B).
function _protoSetoresAgente() {
  const mapa = {};
  const aba = findSheetCaseInsensitive("DE-PARA");
  if (!aba) return mapa;
  const valores = aba.getDataRange().getValues();
  if (!valores.length) return mapa;
  const col = valores[0].map(h => String(h).trim().toLowerCase()).indexOf("setor fixo");
  if (col === -1) return mapa;
  valores.slice(1).forEach(r => {
    const setor = String(r[col] === null || r[col] === undefined ? "" : r[col]).trim();
    if (!setor) return;
    [r[0], r[1]].forEach(n => {
      const nome = String(n === null || n === undefined ? "" : n).trim();
      if (nome) mapa[_protoChaveNome(nome)] = setor;
    });
  });
  return mapa;
}

function _protoAssinatura(obj) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(obj), Utilities.Charset.UTF_8);
  return bytes.map(b => ("0" + ((b + 256) % 256).toString(16)).slice(-2)).join("");
}
