// ============================================================
// PLANILHA — carregamento e indexação de colunas
// ============================================================
function carregarPlanilha() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pulses 2.0");
  if (!planilha) throw new Error("Aba 'Pulses 2.0' nao encontrada.");

  const dados     = planilha.getDataRange().getValues();
  const cabecalho = dados[0];

  const idx = {
    IDX_ANO:        cabecalho.indexOf("Ano"),
    IDX_MES:        cabecalho.indexOf("Mes"),
    IDX_AREA:       cabecalho.indexOf("Qual sua area?"),
    IDX_SENTIMENTO: cabecalho.indexOf("Como você se sentiu esse mês?"),
    IDX_LIDERANCA:  cabecalho.indexOf("Como está a relação com a sua liderança esse mês?"),
    IDX_TIME:       cabecalho.indexOf("Qual seu sentimento desse mês quanto ao time?"),
    IDX_AI_TEMPO:   cabecalho.indexOf("O uso de IA ajudou você a ganhar tempo ou otimizar tarefas no último mês?"),
    IDX_AI_QUAL:    cabecalho.indexOf("O uso de IA melhorou a qualidade ou o resultado das suas entregas?"),
    IDX_NPS:        cabecalho.indexOf("De 0 a 10, o quanto você recomendaria CondoConta como um bom lugar para trabalhar?"),
    IDX_COMENTARIO: cabecalho.indexOf("👉 Conta pra gente: o que motivou sua nota e o que faria sua experiência no CondoConta ser ainda melhor?"),
  };

  if (idx.IDX_ANO === -1 || idx.IDX_MES === -1 || idx.IDX_AREA === -1) {
    throw new Error("Colunas essenciais nao encontradas. Cabecalho: " + JSON.stringify(cabecalho));
  }

  Logger.log("IDX_COMENTARIO: " + idx.IDX_COMENTARIO);
  return { dados, idx };
}


// ============================================================
// CONTEXTO TEMPORAL — fonte única de data/mês para todo o projeto
// ============================================================
function calcularContextoTemporal() {
  const hoje     = new Date();
  const anoAtual = hoje.getFullYear();
  const mesAtual = hoje.getMonth() + 1; // mês corrente, 1-indexed

  // Mês de referência = último mês completo (o que o relatório reporta)
  const mesRef  = mesAtual === 1 ? 12 : mesAtual - 1;
  const anoRef  = mesAtual === 1 ? anoAtual - 1 : anoAtual;

  // Mês anterior ao de referência (comparação no e-mail)
  const mesAnterior = mesRef === 1 ? 12 : mesRef - 1;
  const anoAnterior = mesRef === 1 ? anoRef - 1 : anoRef;

  const nomeMes = new Date(anoRef, mesRef - 1, 1)
    .toLocaleDateString("pt-BR", { month: "long", year: "numeric" });

  return { anoAtual, mesAtual, mesRef, anoRef, mesAnterior, anoAnterior, nomeMes };
}


// ============================================================
// PERÍODOS E ÁREAS (últimos 3 meses + agrupamento por área)
// ============================================================
function calcularPeriodosEAreas(dados, idx) {
  const { anoAtual, mesAtual } = calcularContextoTemporal();

  const periodos = [3, 2, 1].map(n => {
    let mes = mesAtual - n;
    let ano = anoAtual;
    if (mes <= 0) { mes += 12; ano -= 1; }
    const label = new Date(ano, mes - 1, 1).toLocaleDateString("pt-BR", { month: "long", year: "numeric" });
    return { mes, ano, label };
  });

  const linhasPorPeriodo = periodos.map(p =>
    dados.slice(1).filter(l => Number(l[idx.IDX_ANO]) === p.ano && Number(l[idx.IDX_MES]) === p.mes)
  );

  const linhasAno = dados.slice(1).filter(l => Number(l[idx.IDX_ANO]) === anoAtual);

  const todasAreas = new Set();
  linhasPorPeriodo.forEach(linhas =>
    linhas.forEach(l => {
      const area = normalizarArea(String(l[idx.IDX_AREA] || "").trim());
      if (area) todasAreas.add(area);
    })
  );

  Logger.log("Periodos: "         + periodos.map(p => p.label).join(", "));
  Logger.log("Areas: "            + [...todasAreas].join(", "));
  Logger.log("Linhas ano atual: " + linhasAno.length);

  return { periodos, linhasPorPeriodo, todasAreas, linhasAno };
}


// ============================================================
// CÁLCULO DOS INDICADORES
// ============================================================
function calcularPulse(linhas, idx) {
  const total = linhas.length;

  const media = (tipo, idxCol) => {
    const valores = linhas.map(l => converterEscala(l[idxCol], tipo)).filter(v => v !== null);
    return valores.length ? (valores.reduce((a, b) => a + b, 0) / valores.length) : 0;
  };

  const mediaSentimento = media("sentimento", idx.IDX_SENTIMENTO);
  const mediaLideranca  = media("lideranca",  idx.IDX_LIDERANCA);
  const mediaTime       = media("time",       idx.IDX_TIME);
  const mediaAiTempo    = media("ai_tempo",   idx.IDX_AI_TEMPO);
  const mediaAiQual     = media("ai_qual",    idx.IDX_AI_QUAL);
  const mediaAi         = (mediaAiTempo + mediaAiQual) / 2;

  let promotores = 0, neutrosNps = 0, detratores = 0;
  linhas.forEach(l => {
    const nota = Number(l[idx.IDX_NPS]);
    if (nota >= 9)      promotores++;
    else if (nota >= 7) neutrosNps++;
    else                detratores++;
  });
  const nps = Math.round(((promotores - detratores) / total) * 100);

  const areas = {};
  linhas.forEach(l => {
    const area = normalizarArea(String(l[idx.IDX_AREA] || "").trim());
    if (!area) return;
    if (!areas[area]) areas[area] = { sentimento: [], lideranca: [], time: [] };
    const s  = converterEscala(l[idx.IDX_SENTIMENTO], "sentimento");
    const ld = converterEscala(l[idx.IDX_LIDERANCA],  "lideranca");
    const t  = converterEscala(l[idx.IDX_TIME],       "time");
    if (s  !== null) areas[area].sentimento.push(s);
    if (ld !== null) areas[area].lideranca.push(ld);
    if (t  !== null) areas[area].time.push(t);
  });

  const mediaArr = arr => arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : 0;

  const rankingAreas = Object.entries(areas).map(([nome, v]) => {
    const s  = mediaArr(v.sentimento);
    const ld = mediaArr(v.lideranca);
    const t  = mediaArr(v.time);
    const score = (ld * 5 + s * 3 + t * 2) / 10;
    const respostas = Math.max(v.sentimento.length, v.lideranca.length, v.time.length);
    return { nome, score: Math.round(score * 100) / 100, s, ld, t, respostas };
  }).sort((a, b) => b.score - a.score);

  return {
    total, mediaSentimento, mediaLideranca, mediaTime,
    mediaAi, mediaAiTempo, mediaAiQual,
    nps, promotores, neutrosNps, detratores,
    rankingAreas
  };
}


// ============================================================
// CONVERSOR DE ESCALA (texto → 1–5)
// ============================================================
function converterEscala(valor, tipo) {
  if (!valor) return null;
  const texto = String(valor).split("|").pop().trim().toLowerCase();

  const mapas = {
    sentimento: { "muito bem": 5, "bem": 4, "neutro": 3, "mal": 2, "muito mal": 1 },
    lideranca:  { "muito boa": 5, "boa": 4, "neutro": 3, "ruim": 2, "muito ruim": 1 },
    time:       { "muito bom": 5, "bom": 4, "neutro": 3, "ruim": 2, "muito ruim": 1 },
    ai_tempo:   { "ajudou muito": 5, "ajudou moderadamente": 4, "neutro": 3, "ajudou pouco": 2, "não ajudou": 1 },
    ai_qual:    { "melhorou muito": 5, "melhorou moderadamente": 4, "neutro": 3, "melhorou moderadamenta": 2, "não melhorou": 1 }
  };

  const mapa = mapas[tipo];
  if (!mapa) return null;
  return mapa[texto] !== undefined ? mapa[texto] : null;
}


// ============================================================
// HELPERS COMPARTILHADOS
// ============================================================

// Para adicionar novos agrupamentos, basta inserir mais entradas aqui
function normalizarArea(area) {
  const mapa = {
    "Controlling": "Finance",
    "Implantação": "Customer Success"
  };
  return mapa[area] || area;
}

function fmt(n) { return n.toFixed(2); }
