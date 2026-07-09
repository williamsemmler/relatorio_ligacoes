// ============================================================
// Apps Script — Gerador de PDF Diário CDR  (v5 — módulo específico)
// Cole no MESMO projeto de appscript_comum.gs (Extensões → Apps
// Script → + Arquivo → Script). As funções utilitárias (parseDados,
// getUltimaLinhaSetor, fmtSeg, formatTelefone, blocoNumeroExterno,
// gráficos QuickChart, tabelaRamais) e as constantes FOLDER_ID /
// SPREADSHEET_ID vêm de lá — este arquivo só tem o que é exclusivo
// do período diário.
//
// Todos os setores (Suporte Técnico / NOC) do período diário
// compartilham a MESMA aba ("diario"), alimentada pelo n8n com
// uma linha por setor a cada execução. A coluna "setor" (1ª
// coluna) identifica a quem pertence cada linha.
//
// Execução manual:
//   gerarPDFDiarioSuporte()   → gera PDF do Suporte (retorna URL)
//   gerarPDFDiarioNOC()       → gera PDF do NOC (retorna URL)
//   gerarPDFDiarioTodos()     → gera os dois (retorna array de URLs)
//
// Automação diária:
//   enviarRelatoriosDiarios() → gera os PDFs e envia por e-mail
//   criarGatilhoDiario()      → agenda o envio diário (rode UMA vez)
// ============================================================

// Aba única do período diário — deve bater com o destino configurado no n8n.
const ABA_DIARIO = 'diario';

const SETORES_DIARIO = [
  { chave: 'suporte', nome: 'Suporte Técnico' },
  { chave: 'noc',     nome: 'NOC'             },
];

// ------------------------------------------------------------
// ENTRADAS MANUAIS — geram o PDF e retornam a URL no Drive
// ------------------------------------------------------------
function gerarPDFDiarioSuporte() {
  var f = gerarPDFDiario('suporte');
  return f ? f.getUrl() : null;
}
function gerarPDFDiarioNOC() {
  var f = gerarPDFDiario('noc');
  return f ? f.getUrl() : null;
}
function gerarPDFDiarioTodos() {
  return SETORES_DIARIO.map(function(s) {
    var f = gerarPDFDiario(s.chave);
    return f ? f.getUrl() : null;
  });
}

// ------------------------------------------------------------
// AUTOMAÇÃO DIÁRIA
// ------------------------------------------------------------

// Gera os PDFs de todos os setores e envia por e-mail.
// Chamada automaticamente pelo gatilho criado em criarGatilhoDiario().
function enviarRelatoriosDiarios() {
  var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');

  SETORES_DIARIO.forEach(function(setor) {
    var cfg = DESTINATARIOS_EMAIL[setor.chave];
    if (!cfg || !cfg.destinatarios || cfg.destinatarios.length === 0) {
      Logger.log('[' + setor.nome + '] Sem destinatários configurados. Pulando.');
      return;
    }

    var arquivo = gerarPDFDiario(setor.chave);
    if (!arquivo) {
      Logger.log('[' + setor.nome + '] Sem dados na planilha. E-mail não enviado.');
      return;
    }

    var assunto = 'Relatório Diário de Ligações — ' + setor.nome;

    MailApp.sendEmail({
      to:          cfg.destinatarios.join(','),
      cc:          (cfg.cc || []).join(','),
      subject:     assunto + ' — ' + hoje,
      htmlBody:    '<p>Olá,</p>'
                 + '<p>Segue em anexo o <b>Relatório Diário de Ligações — ' + setor.nome + '</b>'
                 + ' referente ao dia <b>' + hoje + '</b>.</p>'
                 + '<p>Acesse também pelo link: <a href="' + arquivo.getUrl() + '">'
                 + arquivo.getName() + '</a></p>'
                 + '<p style="color:#999;font-size:12px">Gerado automaticamente · Asterisk CDR</p>',
      attachments: [arquivo.getBlob()],
    });

    Logger.log('[' + setor.nome + '] E-mail enviado → ' + cfg.destinatarios.join(', '));
  });
}

// Cria (ou recria) o gatilho diário entre 07h e 08h.
// Execute esta função UMA ÚNICA VEZ no editor do Apps Script.
// Confirme depois em: Extensões → Apps Script → Gatilhos (ícone de relógio).
function criarGatilhoDiario() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'enviarRelatoriosDiarios') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('enviarRelatoriosDiarios')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();
  Logger.log('Gatilho criado: enviarRelatoriosDiarios roda diariamente entre 07h e 08h.');
}

// ------------------------------------------------------------
// GERAÇÃO DO PDF — lê a última linha da aba diária do setor
// ------------------------------------------------------------
function gerarPDFDiario(setorChave) {
  const setor = SETORES_DIARIO.find(s => s.chave === setorChave);
  if (!setor) throw new Error('Setor "' + setorChave + '" não configurado em SETORES_DIARIO.');

  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Planilha não encontrada. Preencha SPREADSHEET_ID ou abra via Extensões → Apps Script.');

  const sheet = ss.getSheetByName(ABA_DIARIO);
  if (!sheet) throw new Error('Aba "' + ABA_DIARIO + '" não encontrada.');

  const row = getUltimaLinhaSetor(sheet, setorChave, 30);
  if (!row) { Logger.log('Sem dados do setor "' + setorChave + '" na aba "' + ABA_DIARIO + '".'); return; }

  const dados = parseDados(row);
  const html  = buildHTMLDiario(dados);

  const htmlBlob = Utilities.newBlob(html, MimeType.HTML, 'tmp_cdr.html');
  const tmpFile  = DriveApp.createFile(htmlBlob);
  const pdfBlob  = tmpFile.getAs(MimeType.PDF)
                          .setName('CDR_' + dados.setor + '_' + dados.data_iso + '.pdf');

  const destino = FOLDER_ID ? DriveApp.getFolderById(FOLDER_ID) : DriveApp.getRootFolder();
  const pdfFile = destino.createFile(pdfBlob);
  tmpFile.setTrashed(true);

  Logger.log('PDF gerado (' + setor.nome + '): ' + pdfFile.getUrl());
  return pdfFile; // objeto DriveFile — use .getUrl() ou .getBlob() no chamador
}

// ------------------------------------------------------------
// MONTAGEM DO HTML COMPLETO — exclusivo do diário
// Reutiliza: fmtSeg, blocoNumeroExterno, urlBarHoras, urlDoughnutTipo,
//            urlDoughnutDisp, tabelaRamais (de appscript_comum.gs).
// ------------------------------------------------------------
function buildHTMLDiario(d) {
  const imgHoras = urlBarHoras(d.horas);
  const imgTipo  = urlDoughnutTipo(d.entradaTotal, d.saidaTotal, d.internoTotal);
  const imgDisp  = urlDoughnutDisp(d.atendidas, d.naoAtendidas);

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

  // Quebra de página: ramais sempre na segunda folha
  + '.pagina2{page-break-before:always;break-before:page}'

  + 'img.chart{width:100%;height:auto;display:block}'
  + 'footer{text-align:center;font-size:10px;color:#bbb;padding:16px 0 22px}'
  + '</style></head><body>'

  + '<header>'
  +   '<div><h1>Relatório Diário de Ligações — ' + d.setorNome + '</h1><p>' + d.data + '</p></div>'
  +   '<div class="badge"><span>Taxa de Atendimento</span><strong>' + d.pct + '%</strong></div>'
  + '</header>'

  + '<div class="wrap">'

  // KPIs globais
  + '<div class="kpis">'
  +   '<div class="kpi"><label>Total de Ligações</label><div class="v">' + d.total + '</div><div class="s">no período</div></div>'
  +   '<div class="kpi g"><label>Atendidas</label><div class="v">' + d.atendidas + '</div><div class="s">' + d.pct + '% do total</div></div>'
  +   '<div class="kpi r"><label>Não Atendidas</label><div class="v">' + d.naoAtendidas + '</div><div class="s">' + (100 - d.pct) + '% do total</div></div>'
  +   '<div class="kpi p"><label>Entrada / Saída / Interno</label>'
  +     '<div class="v" style="font-size:18px">' + d.entradaTotal + ' · ' + d.saidaTotal + ' · ' + d.internoTotal + '</div>'
  +     '<div class="s">totais por tipo</div></div>'
  + '</div>'

  // Detalhamento por tipo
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

  // Top números externos
  + '<div class="row2">'
  +   '<div class="card"><div class="card-title">Número Externo que Mais Ligou (Entrada)</div>'
  +     blocoNumeroExterno(d.topEntradaNome, d.topEntradaNumero, d.topEntradaQtd)
  +   '</div>'
  +   '<div class="card"><div class="card-title">Número Externo Mais Ligado (Saída)</div>'
  +     blocoNumeroExterno(d.topSaidaNome, d.topSaidaNumero, d.topSaidaQtd)
  +   '</div>'
  + '</div>'

  // Gráfico de horas
  + '<div class="card"><div class="card-title">Volume de Ligações por Hora</div>'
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

  // Gráficos de distribuição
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