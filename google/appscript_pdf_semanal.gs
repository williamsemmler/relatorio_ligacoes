// ============================================================
// Apps Script — Gerador de PDF Semanal CDR  (módulo específico)
// Adicione este arquivo ao MESMO projeto de appscript_comum.gs
// (Extensões → Apps Script → + Arquivo → Script)
//
// As funções utilitárias (pad, numFromCell, fmtSeg, parseDados,
// blocoNumeroExterno, chartImgBase64, urlBarHoras, urlDoughnutTipo,
// urlDoughnutDisp, tabelaRamais) e as constantes FOLDER_ID /
// SPREADSHEET_ID vêm de appscript_comum.gs. Este arquivo declara
// APENAS o que é exclusivo do semanal.
//
// Execução manual:
//   gerarPDFSemanalSuporte()   → gera PDF do Suporte (retorna URL)
//   gerarPDFSemanalNOC()       → gera PDF do NOC (retorna URL)
//   gerarPDFSemanalTodos()     → gera os dois (retorna array de URLs)
//
// Automação semanal:
//   enviarRelatoriosSemanais() → gera os PDFs e envia por e-mail
//   criarGatilhoSemanal()      → agenda o envio toda segunda (rode UMA vez)
// ============================================================

// Aba única do período semanal — deve bater com o destino
// configurado no n8n (workflow semanal). Todos os setores
// compartilham esta aba; a coluna "setor" identifica cada linha.
const ABA_SEMANAL = 'semanal';

const SETORES_SEMANAL = [
  { chave: 'suporte', nome: 'Suporte Técnico' },
  { chave: 'noc',     nome: 'NOC'             },
];

// ------------------------------------------------------------
// ENTRADAS MANUAIS
// ------------------------------------------------------------
function gerarPDFSemanalSuporte() {
  var f = gerarPDFSemanal('suporte');
  return f ? f.getUrl() : null;
}
function gerarPDFSemanalNOC() {
  var f = gerarPDFSemanal('noc');
  return f ? f.getUrl() : null;
}
function gerarPDFSemanalTodos() {
  return SETORES_SEMANAL.map(function(s) {
    var f = gerarPDFSemanal(s.chave);
    return f ? f.getUrl() : null;
  });
}

// ------------------------------------------------------------
// AUTOMAÇÃO SEMANAL
// ------------------------------------------------------------

function enviarRelatoriosSemanais() {
  var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');

  SETORES_SEMANAL.forEach(function(setor) {
    var cfg = DESTINATARIOS_EMAIL[setor.chave];
    if (!cfg || !cfg.destinatarios || cfg.destinatarios.length === 0) {
      Logger.log('[' + setor.nome + '] Sem destinatários configurados. Pulando.');
      return;
    }

    var arquivo = gerarPDFSemanal(setor.chave);
    if (!arquivo) {
      Logger.log('[' + setor.nome + '] Sem dados na planilha. E-mail não enviado.');
      return;
    }

    var assunto = 'Relatório Semanal de Ligações — ' + setor.nome;

    MailApp.sendEmail({
      to:          cfg.destinatarios.join(','),
      cc:          (cfg.cc || []).join(','),
      subject:     assunto + ' — semana até ' + hoje,
      htmlBody:    '<p>Olá,</p>'
                 + '<p>Segue em anexo o <b>Relatório Semanal de Ligações — ' + setor.nome + '</b>'
                 + ' referente à semana encerrada em <b>' + hoje + '</b>.</p>'
                 + '<p>Acesse também pelo link: <a href="' + arquivo.getUrl() + '">'
                 + arquivo.getName() + '</a></p>'
                 + '<p style="color:#999;font-size:12px">Gerado automaticamente · Asterisk CDR</p>',
      attachments: [arquivo.getBlob()],
    });

    Logger.log('[' + setor.nome + '] E-mail enviado → ' + cfg.destinatarios.join(', '));
  });
}

// Cria (ou recria) o gatilho semanal: toda segunda-feira entre 07h e 08h.
// Execute esta função UMA ÚNICA VEZ no editor do Apps Script.
function criarGatilhoSemanal() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'enviarRelatoriosSemanais') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('enviarRelatoriosSemanais')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();
  Logger.log('Gatilho criado: enviarRelatoriosSemanais roda toda segunda-feira entre 07h e 08h.');
}

// ------------------------------------------------------------
// GERAÇÃO DO PDF — lê a última linha da aba semanal do setor
// ------------------------------------------------------------
function gerarPDFSemanal(setorChave) {
  const setor = SETORES_SEMANAL.find(s => s.chave === setorChave);
  if (!setor) throw new Error('Setor "' + setorChave + '" não configurado em SETORES_SEMANAL.');

  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Planilha não encontrada. Preencha SPREADSHEET_ID ou abra via Extensões → Apps Script.');

  const sheet = ss.getSheetByName(ABA_SEMANAL);
  if (!sheet) throw new Error('Aba "' + ABA_SEMANAL + '" não encontrada.');

  const row = getUltimaLinhaSetor(sheet, setorChave, 35);
  if (!row) { Logger.log('Sem dados do setor "' + setorChave + '" na aba "' + ABA_SEMANAL + '".'); return; }

  const dados = parseDados(row);   // reutiliza função do arquivo diário

  // Campos exclusivos do semanal: volume por dia da semana (Seg..Dom)
  dados.diasSemanaLabels  = parseJson(row[28], []);
  dados.diasSemana        = parseJson(row[29], []);
  dados.diasSemanaEntrada = parseJson(row[30], []);
  dados.diasSemanaSaida   = parseJson(row[31], []);
  dados.diasSemanaInterno = parseJson(row[32], []);

  const html  = buildHTMLSemanal(dados);

  const htmlBlob = Utilities.newBlob(html, MimeType.HTML, 'tmp_cdr_semanal.html');
  const tmpFile  = DriveApp.createFile(htmlBlob);
  const pdfBlob  = tmpFile.getAs(MimeType.PDF)
                          .setName('CDR_Semanal_' + dados.setor + '_' + dados.data_iso + '.pdf');

  const destino = FOLDER_ID ? DriveApp.getFolderById(FOLDER_ID) : DriveApp.getRootFolder();
  const pdfFile = destino.createFile(pdfBlob);
  tmpFile.setTrashed(true);

  Logger.log('PDF gerado (' + setor.nome + '): ' + pdfFile.getUrl());
  return pdfFile;
}

// ------------------------------------------------------------
// GRÁFICO — Volume por Dia da Semana (exclusivo do semanal)
// Rótulos fixos (Seg..Dom) vindos do Code Node em diasSemanaLabels.
// ------------------------------------------------------------
function urlBarDiaSemana(dias, labels) {
  const max   = Math.max(...dias, 1);
  const cores = dias.map(v => v === max ? '#4361ee' : 'rgba(67,97,238,0.35)');
  return chartImgBase64({
    type: 'bar',
    data: { labels: labels, datasets: [{ label: 'Ligações', data: dias, backgroundColor: cores, borderRadius: 4 }] },
    options: {
      legend: { display: false },
      plugins: { legend: { display: false } },
      scales: {
        y: { beginAtZero: true, grid: { color: '#f5f5f5' }, ticks: { stepSize: 1 } },
        x: { grid: { display: false } }
      }
    }
  }, 900, 240);
}

// ------------------------------------------------------------
// HTML SEMANAL — igual ao diário, com título e subtítulo do
// gráfico de horas ajustados para o contexto semanal.
// Reutiliza: fmtSeg, urlBarHoras, urlDoughnutTipo,
//            urlDoughnutDisp, tabelaRamais (do arquivo diário).
// ------------------------------------------------------------
function buildHTMLSemanal(d) {
  const imgHoras      = urlBarHoras(d.horas);
  const imgDiaSemana  = urlBarDiaSemana(d.diasSemana, d.diasSemanaLabels);
  const imgTipo       = urlDoughnutTipo(d.entradaTotal, d.saidaTotal, d.internoTotal);
  const imgDisp       = urlDoughnutDisp(d.atendidas, d.naoAtendidas);

  return '<!DOCTYPE html>'
  + '<html lang="pt-BR"><head><meta charset="UTF-8"><style>'
  + '*{margin:0;padding:0;box-sizing:border-box}'
  + 'body{font-family:Arial,Helvetica,sans-serif;background:#f0f2f5;color:#1a1a2e;font-size:13px}'

  + 'header{background:linear-gradient(135deg,#0f0c29,#302b63,#24243e);color:#fff;'
  +        'padding:22px 32px;display:flex;justify-content:space-between;align-items:flex-end}'
  + 'header h1{font-size:20px;font-weight:700;letter-spacing:-.2px}'
  + 'header p{font-size:11px;opacity:.65;margin-top:4px}'
  + '.badge{background:rgba(255,255,255,.12);border-radius:8px;padding:8px 18px;text-align:right}'
  + '.badge span{font-size:11px;opacity:.8}'
  + '.badge strong{display:block;font-size:24px;font-weight:800}'

  + '.wrap{padding:22px 26px}'

  + '.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:18px}'
  + '.kpi{background:#fff;border-radius:10px;padding:16px;box-shadow:0 1px 4px rgba(0,0,0,.07);border-left:4px solid var(--c,#4361ee)}'
  + '.kpi.g{--c:#2dc653}.kpi.r{--c:#e63946}.kpi.p{--c:#7b2d8b}'
  + '.kpi label{font-size:8px;text-transform:uppercase;letter-spacing:.7px;color:#999;font-weight:700}'
  + '.kpi .v{font-size:26px;font-weight:800;margin:6px 0 3px;line-height:1}'
  + '.kpi .s{font-size:10px;color:#bbb}'

  + '.tipo-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:18px}'
  + '.tipo-card{background:#fff;border-radius:10px;padding:14px 16px;box-shadow:0 1px 4px rgba(0,0,0,.07);border-top:4px solid var(--tc)}'
  + '.tipo-card.e{--tc:#4361ee}.tipo-card.s{--tc:#f4a261}.tipo-card.i{--tc:#2dc653}'
  + '.tipo-card label{font-size:8px;text-transform:uppercase;letter-spacing:.7px;color:#999;font-weight:700}'
  + '.tipo-card .v{font-size:22px;font-weight:800;margin:5px 0 5px}'
  + '.tipo-card .sub{font-size:11px;color:#888;line-height:2}'

  + '.card{background:#fff;border-radius:10px;padding:18px 20px;box-shadow:0 1px 4px rgba(0,0,0,.07);margin-bottom:16px}'
  + '.card-title{font-size:9px;font-weight:700;color:#999;text-transform:uppercase;'
  +             'letter-spacing:.8px;margin-bottom:14px;padding-bottom:7px;border-bottom:1px solid #f0f0f0}'

  + '.row2{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:16px}'
  + '.row2 .card{margin-bottom:0}'
  + '.pagina2{page-break-before:always;break-before:page}'
  + 'img.chart{width:100%;height:auto;display:block}'
  + 'footer{text-align:center;font-size:10px;color:#bbb;padding:16px 0 22px}'
  + '</style></head><body>'

  + '<header>'
  +   '<div><h1>Relatório Semanal de Ligações — ' + d.setorNome + '</h1><p>' + d.data + '</p></div>'
  +   '<div class="badge"><span>Taxa de Atendimento</span><strong>' + d.pct + '%</strong></div>'
  + '</header>'

  + '<div class="wrap">'

  + '<div class="kpis">'
  +   '<div class="kpi"><label>Total de Ligações</label><div class="v">' + d.total + '</div><div class="s">no período</div></div>'
  +   '<div class="kpi g"><label>Atendidas</label><div class="v">' + d.atendidas + '</div><div class="s">' + d.pct + '% do total</div></div>'
  +   '<div class="kpi r"><label>Não Atendidas</label><div class="v">' + d.naoAtendidas + '</div><div class="s">' + (100 - d.pct) + '% do total</div></div>'
  +   '<div class="kpi p"><label>Entrada / Saída / Interno</label>'
  +     '<div class="v" style="font-size:18px">' + d.entradaTotal + ' · ' + d.saidaTotal + ' · ' + d.internoTotal + '</div>'
  +     '<div class="s">totais por tipo</div></div>'
  + '</div>'

  + '<div class="tipo-grid">'
  +   '<div class="tipo-card e"><label>Entrada</label><div class="v">' + d.entradaTotal + '</div>'
  +     '<div class="sub">Atendidas: <b>' + d.entradaAtend + '</b><br>'
  +     'Não atendidas: <b>' + d.entradaNaoAtend + '</b><br>'
  +     'Média de fala: <b>' + fmtSeg(d.entradaMedia) + '</b></div></div>'
  +   '<div class="tipo-card s"><label>Saída</label><div class="v">' + d.saidaTotal + '</div>'
  +     '<div class="sub">Atendidas: <b>' + d.saidaAtend + '</b><br>'
  +     'Não atendidas: <b>' + d.saidaNaoAtend + '</b><br>'
  +     'Média de fala: <b>' + fmtSeg(d.saidaMedia) + '</b></div></div>'
  +   '<div class="tipo-card i"><label>Interno</label><div class="v">' + d.internoTotal + '</div>'
  +     '<div class="sub">Atendidas: <b>' + d.internoAtend + '</b><br>'
  +     'Média de fala: <b>' + fmtSeg(d.internoMedia) + '</b></div></div>'
  + '</div>'

  + '<div class="row2">'
  +   '<div class="card"><div class="card-title">Número Externo que Mais Ligou (Entrada)</div>'
  +     blocoNumeroExterno(d.topEntradaNome, d.topEntradaNumero, d.topEntradaQtd)
  +   '</div>'
  +   '<div class="card"><div class="card-title">Número Externo Mais Ligado (Saída)</div>'
  +     blocoNumeroExterno(d.topSaidaNome, d.topSaidaNumero, d.topSaidaQtd)
  +   '</div>'
  + '</div>'

  + '<div class="card"><div class="card-title">Volume de Ligações por Hora (acumulado semanal)</div>'
  +   (imgHoras ? '<img class="chart" src="' + imgHoras + '">'
               : '<p style="color:#bbb;text-align:center;padding:20px">Gráfico indisponível</p>')
  + '</div>'

  + '</div>'// fim .wrap da página 1

  // ── PÁGINA 2 — Gráficos de distribuição + Ramais (sempre em nova folha) ──
  + '<div class="pagina2">'
  + '<header>'
  +   '<div><h1>Ramais — ' + d.setorNome + '</h1><p>' + d.data + '</p></div>'
  +   '<div class="badge"><span>Total de Ligações</span><strong>' + d.total + '</strong></div>'
  + '</header>'
  + '<div class="wrap">'

  + '<div class="card"><div class="card-title">Volume de Ligações por Dia da Semana (acumulado)</div>'
  +   (imgDiaSemana ? '<img class="chart" src="' + imgDiaSemana + '">'
                    : '<p style="color:#bbb;text-align:center;padding:20px">Gráfico indisponível</p>')
  + '</div>'

  + '<div class="row2">'
  +   '<div class="card"><div class="card-title">Por Tipo de Ligação</div>'
  +     (imgTipo ? '<img class="chart" src="' + imgTipo + '">' : '') + '</div>'
  +   '<div class="card"><div class="card-title">Atendidas vs Não Atendidas</div>'
  +     (imgDisp ? '<img class="chart" src="' + imgDisp + '">' : '') + '</div>'
  + '</div>'

  + '<div class="card">'
  +   '<div class="card-title">Ranking por volume total de chamadas (Entrada + Saída + Interno)</div>'
  +   tabelaRamais(d.ramais)
  + '</div>'
  + '</div>'
  + '<footer>Gerado automaticamente · Asterisk CDR</footer>'
  + '</div>'

  + '</body></html>';
}