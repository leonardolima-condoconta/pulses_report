// ============================================================
// ENTRADA — envio do relatório por e-mail
// ============================================================
function enviarRelatorioPulse() {
  const { dados, idx } = carregarPlanilha();

  const hoje        = new Date();
  const anoAtual    = hoje.getFullYear();
  const mesAtual    = hoje.getMonth(); // 0-indexed — confere com os dados da planilha

  const mesAnterior = mesAtual === 1 ? 12 : mesAtual - 1;
  const anoAnterior = mesAtual === 1 ? anoAtual - 1 : anoAtual;

  const linhas = dados.slice(1).filter(l =>
    Number(l[idx.IDX_ANO]) === anoAtual && Number(l[idx.IDX_MES]) === mesAtual
  );

  const linhasMesAnterior = dados.slice(1).filter(l =>
    Number(l[idx.IDX_ANO]) === anoAnterior && Number(l[idx.IDX_MES]) === mesAnterior
  );

  const nomeMes   = hoje.toLocaleDateString("pt-BR", { month: "long", year: "numeric" });
  const corpoHtml = linhas.length === 0
    ? montarEmailVazioP(nomeMes)
    : montarEmailPulse(linhas, nomeMes, linhasMesAnterior.length, idx);

  const blobPptx = gerarApresentacaoPulse();
  const opcoes   = { htmlBody: corpoHtml, name: "Relatorio Pulse" };
  if (blobPptx) opcoes.attachments = [blobPptx];

  // GmailApp.sendEmail("rodrigo.catarcione@condoconta.com.br", ...opcoes);
  GmailApp.sendEmail(
    "leonardo.lima@condoconta.com.br",
    `Relatorio Pulse - ${nomeMes}`,
    "Seu cliente de e-mail nao suporta HTML.",
    opcoes
  );
}


// ============================================================
// HTML DO E-MAIL
// ============================================================
function montarEmailPulse(linhas, nomeMes, totalMesAnterior, idx) {
  const d = calcularPulse(linhas, idx);

  const variacaoRespostas = d.total - totalMesAnterior;
  const variacaoPct = totalMesAnterior === 0
    ? null
    : Math.round((variacaoRespostas / totalMesAnterior) * 100);

  const tagVariacao = (() => {
    if (variacaoPct === null) return `<span style="font-size:11px;color:#aaa;">sem dados anteriores</span>`;
    const cor   = variacaoRespostas >= 0 ? "#2e7d32" : "#c62828";
    const seta  = variacaoRespostas >= 0 ? "&#9650;" : "&#9660;";
    const sinal = variacaoRespostas >= 0 ? "+" : "";
    return `<span style="font-size:12px;font-weight:700;color:${cor};">${seta} ${sinal}${variacaoRespostas} (${sinal}${variacaoPct}% vs mes anterior)</span>`;
  })();

  const linhasRanking = d.rankingAreas.slice(0, 100).map((area, i) => {
    const medalCor = i === 0 ? "#b8860b" : i === 1 ? "#888" : i === 2 ? "#a0522d" : "#ccc";
    return `
      <tr>
        <td style="padding:10px 12px;border-bottom:1px solid #f0f0f0;text-align:center;">
          <span style="font-size:13px;font-weight:700;color:${medalCor};">#${i + 1}</span>
        </td>
        <td style="padding:10px 12px;border-bottom:1px solid #f0f0f0;color:#333;font-size:13px;">${area.nome}</td>
        <td style="padding:10px 12px;border-bottom:1px solid #f0f0f0;text-align:center;font-size:13px;font-weight:600;color:#555;">${area.respostas}</td>
        <td style="padding:10px 12px;border-bottom:1px solid #f0f0f0;width:140px;">${barraScore(area.score)}</td>
        <td style="padding:10px 12px;border-bottom:1px solid #f0f0f0;font-size:11px;color:#aaa;white-space:nowrap;">
          L:${fmt(area.ld)} &nbsp; S:${fmt(area.s)} &nbsp; T:${fmt(area.t)}
        </td>
      </tr>`;
  }).join("");

  return `
<!DOCTYPE html>
<html lang="pt-BR">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f6f9;font-family:'Helvetica Neue',Helvetica,Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f6f9;padding:32px 16px;">
<tr><td align="center">
<table width="640" cellpadding="0" cellspacing="0" style="max-width:640px;width:100%;">

<!-- CABECALHO -->
  <tr>
    <td style="background:#00263E;border-radius:12px 12px 0 0;padding:32px 36px;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td valign="middle">
            <p style="margin:0;color:rgba(255,255,255,0.6);font-size:12px;letter-spacing:1px;text-transform:uppercase;">Relatorio Mensal</p>
            <h1 style="margin:8px 0 4px;color:#fff;font-size:22px;font-weight:700;">Pulse CondoConta</h1>
            <p style="margin:0;color:rgba(255,255,255,0.75);font-size:14px;">${nomeMes}</p>
          </td>
          <td valign="middle" style="text-align:right;width:120px;">
            <img src="https://cdn.brandfetch.io/idteAPSW2Q/w/400/h/400/theme/dark/icon.jpeg?c=1bxid64Mup7aczewSAYMX&t=1750674459620" width="80" height="80" alt="Logo CondoConta" style="display:block;border:0;border-radius:8px;">
          </td>
        </tr>
      </table>
    </td>
  </tr>

<!-- MEDIAS GERAIS -->
  <tr>
    <td style="background:#fff;padding:24px 30px 16px;">
      <h2 style="margin:0 0 16px;font-size:13px;color:#00263E;font-weight:700;text-transform:uppercase;letter-spacing:.5px;">Medias Gerais</h2>

      <table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:12px;">
        <tr>
          <td>
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:16px 20px;">
              <table width="100%" cellpadding="0" cellspacing="0">
                <tr>
                  <td valign="middle">
                    <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Total de Respostas</p>
                    <p style="margin:4px 0 0;font-size:32px;font-weight:700;color:#00263E;line-height:1;">${d.total}</p>
                  </td>
                  <td valign="middle" style="text-align:right;">
                    <p style="margin:0;font-size:11px;color:#aaa;">vs mes anterior (${totalMesAnterior} respostas)</p>
                    <p style="margin:6px 0 0;">${tagVariacao}</p>
                  </td>
                </tr>
              </table>
            </div>
          </td>
        </tr>
      </table>

      <table width="580" cellpadding="0" cellspacing="0" style="border-collapse:separate;border-spacing:0;">
        <tr>
          <td width="180" valign="top" style="padding-right:10px;">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Sentimento</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#1565c0;line-height:1;">${fmt(d.mediaSentimento)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
          <td width="180" valign="top" style="padding-right:10px;">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Lideranca</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#1565c0;line-height:1;">${fmt(d.mediaLideranca)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
          <td width="180" valign="top">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Time</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#1565c0;line-height:1;">${fmt(d.mediaTime)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
        </tr>
      </table>
    </td>
  </tr>

<!-- MEDIAS IA -->
  <tr>
    <td style="background:#fff;padding:12px 30px 24px;">
      <h2 style="margin:0 0 16px;font-size:13px;color:#00263E;font-weight:700;text-transform:uppercase;letter-spacing:.5px;">Uso de IA</h2>
      <table width="580" cellpadding="0" cellspacing="0" style="border-collapse:separate;border-spacing:0;">
        <tr>
          <td width="180" valign="top" style="padding-right:10px;">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Media Geral IA</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#00263E;line-height:1;">${fmt(d.mediaAi)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
          <td width="180" valign="top" style="padding-right:10px;">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Ganho de Tempo</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#00263E;line-height:1;">${fmt(d.mediaAiTempo)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
          <td width="180" valign="top">
            <div style="background:#f8f9fa;border:1px solid #e8e8e8;border-radius:10px;padding:14px 10px;width:180px;height:100px;box-sizing:border-box;text-align:center;">
              <p style="margin:0;font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.5px;">Qualidade Entregas</p>
              <p style="margin:10px 0 4px;font-size:28px;font-weight:700;color:#00263E;line-height:1;">${fmt(d.mediaAiQual)}</p>
              <p style="margin:0;font-size:11px;color:#aaa;">de 5.00</p>
            </div>
          </td>
        </tr>
      </table>
    </td>
  </tr>

  <tr><td style="background:#fff;padding:0 30px;"><hr style="border:none;border-top:1px solid #eee;margin:0;"></td></tr>

<!-- NPS -->
  <tr>
    <td style="background:#fff;padding:24px 30px;">
      <h2 style="margin:0 0 16px;font-size:13px;color:#00263E;font-weight:700;text-transform:uppercase;letter-spacing:.5px;">eNPS</h2>
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td width="130" valign="middle" style="text-align:center;">
            <table cellpadding="0" cellspacing="0" style="margin:0 auto;">
              <tr>
                <td style="width:100px;height:100px;border-radius:50%;border:3px solid ${corNps(d.nps)};background:#f8f9fa;text-align:center;vertical-align:middle;">
                  <p style="margin:0;font-size:30px;font-weight:700;color:${corNps(d.nps)};line-height:1;">${d.nps}</p>
                  <p style="margin:2px 0 0;font-size:10px;color:#aaa;line-height:1;">NPS</p>
                </td>
              </tr>
            </table>
            <p style="margin:8px 0 0;font-size:12px;font-weight:700;color:${corNps(d.nps)};text-align:center;">${labelNps(d.nps)}</p>
          </td>
          <td style="padding-left:24px;" valign="middle">
            <table width="100%" cellpadding="0" cellspacing="0">
              <tr>
                <td style="padding:5px 0;font-size:13px;color:#2e7d32;">Promotores (9-10)</td>
                <td style="text-align:right;font-weight:700;color:#2e7d32;">${d.promotores}</td>
              </tr>
              <tr>
                <td style="padding:5px 0;font-size:13px;color:#e65100;">Neutros (7-8)</td>
                <td style="text-align:right;font-weight:700;color:#e65100;">${d.neutrosNps}</td>
              </tr>
              <tr>
                <td style="padding:5px 0;font-size:13px;color:#c62828;">Detratores (0-6)</td>
                <td style="text-align:right;font-weight:700;color:#c62828;">${d.detratores}</td>
              </tr>
              <tr>
                <td colspan="2" style="padding-top:10px;font-size:11px;color:#aaa;">
                  Formula: ((Promotores - Detratores) / Total) x 100
                </td>
              </tr>
            </table>
          </td>
        </tr>
      </table>
    </td>
  </tr>

  <tr><td style="background:#fff;padding:0 30px;"><hr style="border:none;border-top:1px solid #eee;margin:0;"></td></tr>

<!-- RANKING DE AREAS -->
  <tr>
    <td style="background:#fff;border-radius:0 0 12px 12px;padding:24px 30px 32px;">
      <h2 style="margin:0 0 4px;font-size:13px;color:#00263E;font-weight:700;text-transform:uppercase;letter-spacing:.5px;">Ranking de Areas</h2>
      <p style="margin:0 0 16px;font-size:12px;color:#aaa;">Score = (Lideranca x 5 + Sentimento x 3 + Time x 2) / 10</p>
      <table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #f0f0f0;border-radius:8px;overflow:hidden;">
        <thead>
          <tr style="background:#f8f9fa;">
            <th style="padding:8px 12px;text-align:center;font-size:11px;color:#888;font-weight:600;">#</th>
            <th style="padding:8px 12px;text-align:left;font-size:11px;color:#888;font-weight:600;">AREA</th>
            <th style="padding:8px 12px;text-align:center;font-size:11px;color:#888;font-weight:600;">RESPOSTAS</th>
            <th style="padding:8px 12px;text-align:left;font-size:11px;color:#888;font-weight:600;">SCORE</th>
            <th style="padding:8px 12px;text-align:left;font-size:11px;color:#888;font-weight:600;">DETALHE</th>
          </tr>
        </thead>
        <tbody>${linhasRanking}</tbody>
      </table>
    </td>
  </tr>

<!-- RODAPE -->
  <tr>
    <td style="padding:16px 0 0;text-align:center;">
      <p style="margin:0;font-size:12px;color:#aaa;">
        Relatorio gerado automaticamente &middot; CondoConta &middot; ${new Date().toLocaleDateString("pt-BR")}
      </p>
    </td>
  </tr>

</table>
</td></tr>
</table>
</body>
</html>`;
}


// ============================================================
// EMAIL VAZIO
// ============================================================
function montarEmailVazioP(nomeMes) {
  return `
<!DOCTYPE html>
<html lang="pt-BR">
<head><meta charset="UTF-8"></head>
<body style="margin:0;padding:0;background:#f4f6f9;font-family:'Helvetica Neue',Helvetica,Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f6f9;padding:32px 16px;">
<tr><td align="center">
<table width="640" cellpadding="0" cellspacing="0" style="max-width:640px;width:100%;">
  <tr>
    <td style="background:#00263E;border-radius:12px 12px 0 0;padding:32px 36px;">
      <p style="margin:0;color:rgba(255,255,255,0.6);font-size:12px;text-transform:uppercase;">Relatorio Mensal</p>
      <h1 style="margin:8px 0 4px;color:#fff;font-size:22px;font-weight:700;">Pulse CondoConta</h1>
      <p style="margin:0;color:rgba(255,255,255,0.75);font-size:14px;">${nomeMes}</p>
    </td>
  </tr>
  <tr>
    <td style="background:#fff;border-radius:0 0 12px 12px;padding:48px 36px;text-align:center;">
      <div style="font-size:48px;line-height:1;margin-bottom:16px;">&#9993;</div>
      <h2 style="margin:0 0 8px;color:#333;font-size:20px;">Nenhuma resposta registrada</h2>
      <p style="margin:0;color:#888;font-size:15px;line-height:1.6;">
        Nao foram encontradas respostas para <strong>${nomeMes}</strong>.<br>
        Verifique se as colunas Ano e Mes estao preenchidas corretamente.
      </p>
    </td>
  </tr>
  <tr>
    <td style="padding:16px 0 0;text-align:center;">
      <p style="margin:0;font-size:12px;color:#aaa;">
        Relatorio gerado automaticamente &middot; CondoConta &middot; ${new Date().toLocaleDateString("pt-BR")}
      </p>
    </td>
  </tr>
</table>
</td></tr>
</table>
</body>
</html>`;
}


// ============================================================
// HELPERS DE APRESENTAÇÃO DO E-MAIL
// ============================================================
function barraScore(score) {
  const pct = Math.round((score / 5) * 100);
  const cor = score >= 4 ? "#2e7d32" : score >= 3 ? "#1565c0" : "#c62828";
  return `
    <div style="display:flex;align-items:center;gap:8px;">
      <div style="flex:1;background:#f0f0f0;border-radius:4px;height:8px;min-width:80px;">
        <div style="background:${cor};border-radius:4px;height:8px;width:${pct}%;"></div>
      </div>
      <span style="font-size:13px;font-weight:700;color:${cor};width:28px;text-align:right;">${fmt(score)}</span>
    </div>`;
}

function corNps(nps) {
  return nps >= 80 ? "#2e7d32" : nps >= 50 ? "#1565c0" : nps >= 25 ? "#e65100" : "#c62828";
}

function labelNps(nps) {
  return nps >= 80 ? "Excelente" : nps >= 50 ? "Bom" : nps >= 25 ? "Razoavel" : "Critico";
}
