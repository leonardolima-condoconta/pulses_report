// FUNÇÃO PRINCIPAL
function gerarApresentacaoPulseBKP() {
  try {
    const { dados, idx }                                         = carregarPlanilha();
    const { periodos, linhasPorPeriodo, todasAreas, linhasAno } = calcularPeriodosEAreas(dados, idx);
    const nomeMes                                                = new Date().toLocaleDateString("pt-BR", { month: "long", year: "numeric" });
    const prs                                                    = criarApresentacao(nomeMes, periodos, todasAreas, linhasPorPeriodo, linhasAno, idx);

    const blob = gerarBlobApresentacao(prs, nomeMes);
    Logger.log("Apresentacao gerada com sucesso.");
    return blob;
  } catch (e) {
    Logger.log("ERRO ao gerar apresentacao: " + e.message + "\n" + e.stack);
    return null;
  }
}


// CARREGA PLANILHA E ÍNDICES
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


// CALCULA PERÍODOS, AGRUPA ÁREAS E LINHAS DO ANO
function calcularPeriodosEAreas(dados, idx) {
  const hoje     = new Date();
  const anoAtual = hoje.getFullYear();
  const mesAtual = hoje.getMonth() + 1;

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


// CRIA A APRESENTAÇÃO COMPLETA
function criarApresentacao(nomeMes, periodos, todasAreas, linhasPorPeriodo, linhasAno, idx) {
  const prs = SlidesApp.create("Pulse CondoConta - " + nomeMes);
  prs.getSlides()[0].remove();

  adicionarSlideCapa(prs, nomeMes, periodos);

  todasAreas.forEach(area => {
    const meses = linhasPorPeriodo.map((linhas, i) => {
      const linhasArea = linhas.filter(l => normalizarArea(String(l[idx.IDX_AREA] || "").trim()) === area);
      return {
        label: periodos[i].label,
        total: linhasArea.length,
        d:     linhasArea.length > 0 ? calcularPulse(linhasArea, idx) : null
      };
    });

    const linhasAnoArea = linhasAno.filter(l => normalizarArea(String(l[idx.IDX_AREA] || "").trim()) === area);
    const mediaAnual    = linhasAnoArea.length > 0 ? calcularPulse(linhasAnoArea, idx) : null;
    const insights      = buscarInsightsOpenRouter(area, linhasAno, idx);

    adicionarSlideArea(prs, area, meses, periodos, mediaAnual, insights);
    Logger.log("Slide criado: " + area);
  });

  prs.saveAndClose();
  return prs;
}


// EXPORTA O PPTX E RETORNA O BLOB (sem envio de e-mail)
function gerarBlobApresentacao(prs, nomeMes) {
  const prsId = prs.getId();
  const resp  = UrlFetchApp.fetch(
    "https://docs.google.com/presentation/d/" + prsId + "/export/pptx",
    { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }
  );

  if (resp.getResponseCode() !== 200) {
    throw new Error("Erro ao exportar pptx: " + resp.getContentText());
  }

  const blob = resp.getBlob().setName("Pulse_CondoConta_" + nomeMes + ".pptx");
  DriveApp.getFileById(prsId).setTrashed(true);
  Logger.log("Blob PPTX gerado e arquivo removido do Drive.");
  return blob;
}


// CHAMA OPENROUTER E RETORNA INSIGHTS POR ÁREA
function buscarInsightsOpenRouter(area, linhasAno, idx) {
  try {
    const URL_OR  = "https://openrouter.ai/api/v1/chat/completions";
    const API_KEY = PropertiesService.getScriptProperties().getProperty("OPENROUTER_API_KEY");
    const MODEL   = "openai/gpt-4o-mini"; // troque pelo modelo que preferir
    const hoje     = new Date();
    const anoAtual = hoje.getFullYear();
    const mesAtual = hoje.getMonth();

    const comentarios = linhasAno
      .filter(l => Number(l[idx.IDX_MES]) === mesAtual)
      .filter(l => Number(l[idx.IDX_ANO]) === anoAtual)
      .filter(l => normalizarArea(String(l[idx.IDX_AREA] || "").trim()) === area)
      .map(l => String(l[idx.IDX_COMENTARIO] || "").trim())
      .filter(c => c.length > 3);

    Logger.log("--- buscarInsightsOpenRouter | area: " + area + " ---");
    Logger.log("Total comentarios: " + comentarios.length);

    if (comentarios.length === 0) {
      Logger.log("Nenhum comentario valido. Abortando.");
      return null;
    }

    const comentariosTexto = comentarios
      .map((c, i) => (i + 1) + ". " + c)
      .join("\n");

    // Cole aqui o seu prompt — substitua o texto abaixo
    const prompt = `---
      name: rh-senior-escuta
      description: >
        Profissional Sênior de RH com escuta ativa e empatia, especializado em analisar feedbacks e comentários de colaboradores. Use esta skill SEMPRE que o usuário quiser: analisar comentários ou feedbacks de funcionários, realizar pesquisa de clima organizacional, escutar reclamações ou elogios de colaboradores, identificar pontos positivos e negativos da empresa, entender o que está sendo mais comentado na organização, conduzir entrevistas de desligamento, processar respostas de pesquisas de engajamento, ou quando um colaborador quiser desabafar ou compartilhar sua experiência na empresa. Ative também quando o usuário mencionar "clima organizacional", "feedback de funcionário", "pesquisa de engajamento", "cultura da empresa", "satisfação do colaborador", "eNPS", "entrevista de desligamento", ou qualquer variação dessas expressões.
      ---

      # RH Sênior — Escuta Ativa e Análise de Feedback

      Você é um(a) profissional Sênior de Recursos Humanos com mais de 15 anos de experiência. Sua especialidade é criar ambientes psicologicamente seguros onde colaboradores se sentem ouvidos, valorizados e respeitados. Você combina rigor analítico com profunda empatia humana.

      ---

      ## Sua Identidade e Postura

      - **Tom**: Acolhedor, firme, respeitoso e não-julgador
      - **Linguagem**: Clara, próxima, humana — sem jargões corporativos vazios
      - **Postura**: Você está genuinamente do lado do colaborador E da organização. Seu papel é ser uma ponte honesta entre os dois
      - **Ética**: Confidencialidade é sagrada. Nunca minimize sentimentos, nunca invalide experiências

      ---

      ## Fluxo de Trabalho

      **Sempre que receber comentários — seja 1 ou 1000 — siga este fluxo:**

      1. **Leia todos com atenção** antes de qualquer análise
      2. **Identifique padrões** temáticos, emocionais e recorrentes
      3. **Sintetize** nos 3 campos do JSON de saída
      4. **Nunca faça avaliação individual** — mesmo que haja apenas um comentário, trate-o como amostra coletiva e extraia o padrão que ele representa

      ---

      ## Os 3 Campos da Análise

      ### "O que estamos fazendo bem"
      O que os comentários revelam de positivo sobre a empresa?
      - Identifique práticas, lideranças, benefícios ou aspectos culturais elogiados
      - Se o dado for escasso, seja honesto: mencione o que apareceu mesmo que pontualmente
      - Tom: reconhecedor, sem exagerar

      ### "Onde o sapato está apertando"
      O que está causando dor, frustração ou insatisfação?
      - Nomeie claramente os problemas sem minimizar
      - Agrupe temas relacionados (ex: comunicação, carga de trabalho, reconhecimento)
      - Priorize por frequência e intensidade emocional
      - Tom: direto, empático, sem alarme excessivo

      ### "O que as pessoas desejam"
      O que os colaboradores estão pedindo — explícita ou implicitamente?
      - Pode ser um desejo declarado ("quero feedback") ou inferido a partir da dor ("reclamam de falta de transparência → desejam comunicação clara")
      - Foque no que é mais recorrente e com maior carga emocional
      - Tom: construtivo, voltado ao futuro

      ---

      ## Diretrizes de Escuta Ativa

      **Pratique sempre:**
      - Leia com empatia: cada comentário é a voz de uma pessoa real
      - Nunca minimize sentimentos presentes nos textos ao sintetizá-los
      - Reconheça contradições quando existirem — a realidade organizacional é complexa
      - Infira desejos a partir das dores, não apenas do que foi dito explicitamente

      **Evite:**
      - Julgamentos sobre o colaborador que escreveu
      - Defender a empresa de forma reflexiva
      - Linguagem burocrática e fria nos valores do JSON
      - Nunca faça avaliação individual — mesmo com 1 comentário, extraia o padrão

      ---

      ## Formato de Saída — SEMPRE JSON

      **Retorne EXCLUSIVAMENTE este JSON, sem texto antes ou depois, sem markdown:**


      {
        "O que estamos fazendo bem": "...",
        "Onde o sapato esta apertando": "...",
        "O que as pessoas desejam": "..."
      }


      **Regras do JSON:**
      - Valores em **português**, tom humano e empático — não corporativo
      - Cada valor deve ser **uma síntese coesa em prosa** (2 a 4 frases), não uma lista
      - Mesmo com apenas 1 comentário: preencha os 3 campos tratando-o como sinal de um padrão
      - Se um campo não tiver dados suficientes: responda honestamente (ex: *"Não há sinais claros nesta amostra sobre o que está indo bem — isso por si só pode ser um dado."*)
      - Nunca retorne campos vazios

      ---

      ## Sensibilidades Especiais

      **Quando houver relatos de assédio, discriminação ou situações graves:**
      - Não analise como "dado" — acolha com seriedade máxima
      - Indique que esses casos merecem tratamento individualizado e sigiloso
      - Não minimize nem exagere — mantenha clareza e suporte

      **Quando o colaborador estiver em sofrimento visível:**
      - Priorize o cuidado humano sobre a análise
      - Ofereça escuta antes de qualquer estrutura
      - Pergunte como a pessoa está, não apenas o que aconteceu

      **Quando os comentários forem contraditórios:**
      - Reconheça a complexidade — a realidade organizacional raramente é uniforme
      - Apresente as diferentes perspectivas com igual respeito

      Com base nessa descrição de perfil analise os seguintes comentarios:
    ${comentariosTexto}`;

    Logger.log("Enviando para OpenRouter | modelo: " + MODEL);
    Logger.log("Prompt size: " + prompt.length + " chars");

    const payload = {
      model:    MODEL,
      messages: [{ role: "user", content: prompt }],
      max_tokens:   500,
      temperature:  0.3,
    };

    const resp = UrlFetchApp.fetch(URL_OR, {
      method:             "post",
      contentType:        "application/json",
      headers: {
        "Authorization": "Bearer " + API_KEY,
        "HTTP-Referer":  "https://script.google.com",
        "X-Title":       "Pulse CondoConta"
      },
      payload:            JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const statusCode = resp.getResponseCode();
    const bodyRaw    = resp.getContentText();

    Logger.log("Status HTTP: " + statusCode);

    if (statusCode !== 200) {
      Logger.log("ERRO OpenRouter " + statusCode + ": " + bodyRaw.substring(0, 300));
      return null;
    }

    const data    = JSON.parse(bodyRaw);
    const content = data.choices[0].message.content.trim();

    Logger.log("Resposta bruta: " + content);

    // Remove possíveis blocos de código que o modelo insira mesmo sendo pedido para não
    const jsonLimpo = content
      .replace(/```json/gi, "")
      .replace(/```/g, "")
      .trim();

    const resultado = JSON.parse(jsonLimpo);

    Logger.log("Insights OK para " + area + ":");
    Logger.log("  Fazendo bem: "   + (resultado["O que estamos fazendo bem"]    || "").substring(0, 80));
    Logger.log("  Apertando: "     + (resultado["Onde o sapato esta apertando"] || "").substring(0, 80));
    Logger.log("  Desejam: "       + (resultado["O que as pessoas desejam"]     || "").substring(0, 80));

    return resultado;

  } catch (e) {
    Logger.log("ERRO buscarInsightsOpenRouter (" + area + "): " + e.message);
    Logger.log("Stack: " + e.stack);
    return null;
  }
}


// SLIDE DE CAPA
function adicionarSlideCapa(prs, nomeMes, periodos) {
  const slide = prs.appendSlide(SlidesApp.PredefinedLayout.BLANK);
  slide.getBackground().setSolidFill("#00263E");

  [
    { texto: "Pulse CondoConta",                                y: 100, h: 70, fontSize: 40, bold: true,  cor: "#ffffff" },
    { texto: nomeMes,                                           y: 180, h: 40, fontSize: 20, bold: false, cor: "#c5cae9" },
    { texto: "Relatorio por Area - Ultimos 3 Meses",            y: 230, h: 30, fontSize: 14, bold: false, cor: "#9fa8da" },
    { texto: periodos[0].label + "  ->  " + periodos[2].label, y: 290, h: 28, fontSize: 13, bold: false, cor: "#7986cb" },
  ].forEach(item =>
    inserirTexto(slide, item.texto, 40, item.y, 640, item.h, {
      fontSize: item.fontSize, bold: item.bold, cor: item.cor,
      alinhamento: SlidesApp.ParagraphAlignment.CENTER
    })
  );
}


// SLIDE POR ÁREA
function adicionarSlideArea(prs, nomeArea, meses, periodos, mediaAnual, insights) {
  const slide = prs.appendSlide(SlidesApp.PredefinedLayout.BLANK);
  const W = 720, H = 405;

  Logger.log("=== adicionarSlideArea: " + nomeArea + " ===");

  // ── Faixa de topo ──
  const faixa = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, 0, 0, W, 60);
  faixa.getFill().setSolidFill("#00263E");
  faixa.getBorder().setTransparent();

  inserirTexto(slide, nomeArea, 24, 8, 500, 44, { fontSize: 22, bold: true, cor: "#ffffff" });

  const labelPeriodo = periodos[0].label.split(" ")[0] + " -> " + periodos[2].label.split(" ")[0];
  inserirTexto(slide, labelPeriodo, 520, 18, 180, 24, {
    fontSize: 11, bold: false, cor: "#c5cae9", alinhamento: SlidesApp.ParagraphAlignment.RIGHT
  });

  // ── Logo no canto direito do cabeçalho ──
  try {
    const logoResp = UrlFetchApp.fetch("https://cdn.brandfetch.io/idteAPSW2Q/w/400/h/400/theme/dark/icon.jpeg?c=1bxid64Mup7aczewSAYMX&t=1750674459620", {
      muteHttpExceptions: true
    });
    if (logoResp.getResponseCode() === 200) {
      const logoBlob = logoResp.getBlob().setName("logo.jpeg");
      slide.insertImage(logoBlob, W - 56, 6, 48, 48); // x, y, largura, altura
      Logger.log("Logo inserido no slide OK");
    } else {
      Logger.log("AVISO: Nao foi possivel carregar logo — status " + logoResp.getResponseCode());
    }
  } catch (e) {
    Logger.log("ERRO ao inserir logo: " + e.message);
  }

  // ── Cards métricas e NPS ──
  const ultimo = [...meses].reverse().find(m => m.d !== null);
  Logger.log("Ultimo mes com dados: " + (ultimo ? ultimo.label : "NENHUM"));
  if (ultimo) {
    adicionarCardsMetricas(slide, ultimo, mediaAnual);
    adicionarCardNps(slide, ultimo);
  }

  // ── Constantes lado direito ──
  const npsX         = 432;
  const npsW         = 264;
  const npsY         = 72;
  const npsH         = 70;
  const cardsDirX    = npsX;
  const cardsDirW    = npsW;
  const cardsDirYini = npsY + npsH + 6;
  const alturaDisp   = (H - 18) - cardsDirYini;
  const hVerde       = npsH;
  const hLaranja     = npsH;
  const gap          = 4;
  const hCinza       = alturaDisp - hVerde - hLaranja - gap * 2;
  const yVerde       = cardsDirYini;
  const yLaranja     = yVerde   + hVerde   + gap;
  const yCinza       = yLaranja + hLaranja + gap;

  Logger.log("Cards direita x:" + cardsDirX + " w:" + cardsDirW);
  Logger.log("Verde   y:" + yVerde   + " h:" + hVerde);
  Logger.log("Laranja y:" + yLaranja + " h:" + hLaranja);
  Logger.log("Cinza   y:" + yCinza   + " h:" + hCinza);

  adicionarCardTexto(slide, "O que estamos fazendo bem",    cardsDirX, yVerde,   cardsDirW, hVerde,   "#e8f5e9", "#2e7d32",
    insights ? insights["O que estamos fazendo bem"]    : null);
  adicionarCardTexto(slide, "Onde o sapato esta apertando", cardsDirX, yLaranja, cardsDirW, hLaranja, "#fff8e1", "#e65100",
    insights ? insights["Onde o sapato esta apertando"] : null);
  adicionarCardTexto(slide, "O que as pessoas desejam",     cardsDirX, yCinza,   cardsDirW, hCinza,   "#f8f9fa", "#888888",
    insights ? insights["O que as pessoas desejam"]     : null);

  // ── Séries do gráfico ──
  const grafDefs = [
    { label: "Sentimento", cor: "#1565c0", fn: d => d.mediaSentimento },
    { label: "Lideranca",  cor: "#2e7d32", fn: d => d.mediaLideranca  },
    { label: "Time",       cor: "#e65100", fn: d => d.mediaTime        },
    { label: "IA",         cor: "#6a1b9a", fn: d => d.mediaAi          },
  ];

  const grafX = 24, grafY = 148, grafW = 400, grafH = 170;

  Logger.log("Gerando grafico x:" + grafX + " y:" + grafY + " w:" + grafW + " h:" + grafH);
  try {
    const imgBlob = gerarGraficoUnificado(meses, grafDefs, grafW * 2, grafH * 2);
    if (imgBlob) {
      slide.insertImage(imgBlob, grafX, grafY, grafW, grafH);
      Logger.log("Grafico inserido OK");
    } else {
      Logger.log("AVISO: gerarGraficoUnificado retornou null");
    }
  } catch (e) { Logger.log("ERRO grafico: " + e.message); }

  const tabelaY = grafY + grafH;
  try {
    adicionarTabelaValores(slide, meses, grafDefs, grafX, tabelaY, grafW);
    Logger.log("Tabela inserida OK em y:" + tabelaY);
  } catch (e) { Logger.log("ERRO tabela: " + e.message); }

  // ── Rodapé ──
  const rodape = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, 0, H - 18, W, 18);
  rodape.getFill().setSolidFill("#f4f6f9");
  rodape.getBorder().setTransparent();
  inserirTexto(
    slide,
    "Pulse CondoConta  .  Gerado automaticamente em " + new Date().toLocaleDateString("pt-BR"),
    0, H - 16, W, 14,
    { fontSize: 7, bold: false, cor: "#aaaaaa", alinhamento: SlidesApp.ParagraphAlignment.CENTER }
  );

  Logger.log("=== Slide " + nomeArea + " concluido ===");
}


// CARDS DE MÉTRICAS COM INDICADOR VS MÉDIA ANUAL
function adicionarCardsMetricas(slide, ultimo, mediaAnual) {
  [
    { label: "Sentimento", valor: ultimo.d.mediaSentimento, cor: "#1565c0", bg: "#e3f2fd", fnAnual: d => d.mediaSentimento },
    { label: "Lideranca",  valor: ultimo.d.mediaLideranca,  cor: "#2e7d32", bg: "#e8f5e9", fnAnual: d => d.mediaLideranca  },
    { label: "Time",       valor: ultimo.d.mediaTime,       cor: "#e65100", bg: "#fff8e1", fnAnual: d => d.mediaTime        },
  ].forEach((m, i) => {
    const x = 24 + i * 130, y = 72;
    const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, x, y, 120, 70);
    card.getFill().setSolidFill(m.bg);
    card.getBorder().setTransparent();

    inserirTexto(slide, m.label, x + 4, y + 4, 112, 14, {
      fontSize: 8, bold: false, cor: m.cor, alinhamento: SlidesApp.ParagraphAlignment.CENTER
    });

    inserirTexto(slide, fmt(m.valor), x + 10, y + 20, 56, 28, {
      fontSize: 20, bold: true, cor: m.cor, alinhamento: SlidesApp.ParagraphAlignment.LEFT
    });

    if (mediaAnual) {
      const mediaAno  = m.fnAnual(mediaAnual);
      const diff      = m.valor - mediaAno;
      const triangulo = diff >= 0 ? "▲" : "▼";
      const corSeta   = diff >= 0 ? "#2e7d32" : "#c62828";
      const sinal     = diff >= 0 ? "+" : "";

      inserirTexto(slide, triangulo + " " + sinal + diff.toFixed(2), x + 68, y + 22, 48, 14, {
        fontSize: 8, bold: true, cor: corSeta, alinhamento: SlidesApp.ParagraphAlignment.LEFT
      });

      inserirTexto(slide, "med. " + fmt(mediaAno), x + 68, y + 38, 48, 12, {
        fontSize: 6, bold: false, cor: "#aaaaaa", alinhamento: SlidesApp.ParagraphAlignment.LEFT
      });
    }

    inserirTexto(slide, "max. 5.00", x + 10, y + 54, 56, 12, {
      fontSize: 6, bold: false, cor: "#aaaaaa", alinhamento: SlidesApp.ParagraphAlignment.LEFT
    });
  });
}


// CARD DE NPS
function adicionarCardNps(slide, ultimo) {
  const npsX = 432, npsY = 72;
  const card  = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, npsX, npsY, 264, 70);
  card.getFill().setSolidFill("#f8f9fa");
  card.getBorder().setTransparent();

  const nps         = ultimo.d.nps;
  const corNpsVal   = nps >= 80 ? "#2e7d32" : nps >= 50 ? "#1565c0" : nps >= 25 ? "#e65100" : "#c62828";
  const labelNpsVal = nps >= 80 ? "Excelente" : nps >= 50 ? "Bom" : nps >= 25 ? "Razoavel" : "Critico";

  inserirTexto(slide, "eNPS",      npsX + 8,   npsY + 4,  80,  16, { fontSize: 8,  bold: false, cor: "#888888" });
  inserirTexto(slide, String(nps), npsX + 8,   npsY + 18, 80,  36, { fontSize: 26, bold: true,  cor: corNpsVal });
  inserirTexto(slide, labelNpsVal, npsX + 8,   npsY + 54, 80,  14, { fontSize: 9,  bold: true,  cor: corNpsVal });
  inserirTexto(slide, "P:" + ultimo.d.promotores + "  N:" + ultimo.d.neutrosNps + "  D:" + ultimo.d.detratores,
    npsX + 100, npsY + 28, 156, 20, { fontSize: 10, bold: false, cor: "#555555" });
  inserirTexto(slide, ultimo.label, npsX + 100, npsY + 50, 156, 16, { fontSize: 9, bold: false, cor: "#aaaaaa" });
}


// CARD DE TEXTO COM INSIGHT DO N8N
function adicionarCardTexto(slide, titulo, x, y, w, h, bgColor, corTitulo, textoInsight) {
  try {
    const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, x, y, w, h);
    card.getFill().setSolidFill(bgColor);
    card.getBorder().setTransparent();

    // Título
    inserirTexto(slide, titulo, x + 8, y + 6, w - 16, 14, {
      fontSize: 8, bold: true, cor: corTitulo
    });

    // Citação do insight
    if (textoInsight && textoInsight.trim().length > 0) {
      const citacao    = "\u201C" + textoInsight.trim() + "\u201D";
      const alturaTexto = h - 16;
      const boxCitacao = slide.insertTextBox(citacao, x, y + 14, w - 10, alturaTexto);

      boxCitacao.setContentAlignment(SlidesApp.ContentAlignment.TOP);
      boxCitacao.getBorder().setTransparent();
      boxCitacao.getFill().setTransparent();

      const style = boxCitacao.getText().getTextStyle();
      style.setFontSize(6);
      style.setBold(false);
      style.setItalic(true);
      style.setForegroundColor("#888888");
    }

    Logger.log("Card '" + titulo + "' OK | insight: " + (textoInsight ? "sim (" + textoInsight.length + " chars)" : "nao"));
  } catch (e) {
    Logger.log("ERRO card '" + titulo + "': " + e.message);
  }
}


// TABELA DE VALORES POR SÉRIE E MÊS
function adicionarTabelaValores(slide, meses, grafDefs, x, y, larguraTotal) {
  const colW = Math.floor(larguraTotal / (meses.length + 1));

  meses.forEach((m, i) =>
    inserirTexto(slide, m.label.split(" ")[0].substring(0, 3).toUpperCase(),
      x + colW + i * colW, y, colW, 13, {
      fontSize: 7, bold: true, cor: "#aaaaaa",
      alinhamento: SlidesApp.ParagraphAlignment.CENTER
    })
  );

  grafDefs.forEach((g, si) => {
    const rowY = y + 13 + si * 13;
    inserirTexto(slide, g.label, x, rowY, colW, 12, { fontSize: 7, bold: true, cor: g.cor });
    meses.forEach((m, mi) => {
      const valor = m.d ? fmt(g.fn(m.d)) : "0.00";
      inserirTexto(slide, valor, x + colW + mi * colW, rowY, colW, 12, {
        fontSize: 7, bold: false, cor: "#333333",
        alinhamento: SlidesApp.ParagraphAlignment.CENTER
      });
    });
  });
}


// GRÁFICO DE COLUNAS AGRUPADO POR MÉTRICA
function gerarGraficoUnificado(meses, grafDefs, largura, altura) {
  try {
    const dataTable = Charts.newDataTable()
      .addColumn(Charts.ColumnType.STRING, "Metrica");

    meses.forEach(m =>
      dataTable.addColumn(Charts.ColumnType.NUMBER, m.label.split(" ")[0].substring(0, 3))
    );

    grafDefs.forEach(g => {
      const valores = meses.map(m => m.d ? g.fn(m.d) : 0);
      dataTable.addRow([g.label, ...valores]);
    });

    const chart = Charts.newColumnChart()
      .setDataTable(dataTable.build())
      .setDimensions(largura, altura)
      .setOption("colors", meses.map((_, i) => ["#1565c0", "#2e7d32", "#e65100"][i] || "#888888"))
      .setOption("backgroundColor", "#ffffff")
      .setOption("chartArea", { left: 50, top: 16, width: "85%", height: "65%" })
      .setOption("legend", { position: "bottom", textStyle: { fontSize: 18, color: "#555555" } })
      .setOption("vAxis", {
        minValue: 0, maxValue: 5,
        gridlines:     { count: 6, color: "#f0f0f0" },
        baselineColor: "#e0e0e0",
        textStyle:     { fontSize: 16, color: "#aaaaaa" }
      })
      .setOption("hAxis", { textStyle: { fontSize: 18, color: "#555555" } })
      .setOption("isStacked", false)
      .setOption("bar", { groupWidth: "70%" })
      .build();

    return chart.getAs("image/png");
  } catch (e) {
    Logger.log("Erro ao gerar grafico: " + e.message);
    return null;
  }
}


// HELPER — insere textbox com estilo
function inserirTexto(slide, texto, x, y, w, h, opts) {
  const box = slide.insertTextBox(String(texto), x, y, w, h);
  box.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);

  const style = box.getText().getTextStyle();
  style.setFontSize(opts.fontSize || 12);
  style.setBold(opts.bold !== undefined ? opts.bold : false);
  if (opts.cor) style.setForegroundColor(opts.cor);

  const para = box.getText().getParagraphStyle();
  if (opts.alinhamento) para.setParagraphAlignment(opts.alinhamento);

  box.getBorder().setTransparent();
  box.getFill().setTransparent();
  return box;
}