// ============================================================
// Apps Script — Funções e constantes COMPARTILHADAS (CDR Asterisk)
// Cole no MESMO projeto de appscript_pdf_diario.gs, appscript_pdf_semanal.gs
// e appscript_pdf_mensal.gs (Extensões → Apps Script → + Arquivo → Script).
//
// Este arquivo concentra tudo que é IGUAL nos 3 relatórios: config
// de Drive/planilha, leitura de linha por setor, parsing de coluna,
// formatação de telefone/duração, gráficos (QuickChart) e a tabela
// de ranking de ramais. Nenhuma função aqui sabe se está gerando um
// relatório diário, semanal ou mensal.
//
// O que é específico de cada período (setores, e-mails, geração/
// envio, gatilho e o HTML do PDF) fica nos outros 3 arquivos.
// ============================================================

const FOLDER_ID      = 'SEU_FOLDER_ID_DRIVE'; // ID da pasta no Drive
const SPREADSHEET_ID = ''; // vazio = planilha vinculada; senão cole o ID

// ------------------------------------------------------------
// DESTINATÁRIOS DE E-MAIL POR SETOR
// Quem recebe é igual nos 3 períodos — o texto do assunto NÃO é
// (cada período monta o seu em enviarRelatoriosXxx()), por isso só
// destinatarios/cc ficam aqui. Preencha antes de rodar qualquer
// criarGatilhoXxx().
// ------------------------------------------------------------
const DESTINATARIOS_EMAIL = {
  suporte: {
    destinatarios: ['SEU_EMAIL_AQUI'],
    cc:            [],   // com cópia — deixe [] se não houver
  },
  noc: {
    destinatarios: ['SEU_EMAIL_AQUI'],
    cc:            [],
  },
};

// ------------------------------------------------------------
// Retorna a última linha pertencente ao setor informado dentro
// de uma aba compartilhada por vários setores (a coluna A tem o
// "chave" do setor). Lê a aba inteira de uma vez e varre de trás
// para frente — mais rápido do que buscar linha a linha.
// ------------------------------------------------------------
function getUltimaLinhaSetor(sheet, setorChave, numColunas) {
  const ultima = sheet.getLastRow();
  if (ultima < 2) return null;
  const valores = sheet.getRange(2, 1, ultima - 1, numColunas).getValues();
  for (var i = valores.length - 1; i >= 0; i--) {
    if (String(valores[i][0]) === setorChave) return valores[i];
  }
  return null;
}

// ------------------------------------------------------------
// LEITURA DAS COLUNAS DA PLANILHA
// Mapeamento direto da saída do Code Node (0-indexado) — igual
// nos 3 períodos até a coluna 27; a partir daí, diário não tem
// mais nada, semanal/mensal têm campos extras (dias_semana_*/
// dias_*) antes das 2 últimas colunas (ver parseDados abaixo).
//
//  0  setor                  12  saida_total
//  1  setor_nome             13  saida_atendidas
//  2  data                   14  saida_nao_atendidas
//  3  data_iso               15  saida_media_fala
//  4  total_geral            16  interno_total
//  5  total_atendidas        17  interno_atendidas
//  6  total_nao_atendidas    18  interno_media_fala
//  7  pct_atendimento        19  horas_json
//  8  entrada_total          20  horas_entrada_json
//  9  entrada_atendidas      21  horas_saida_json
// 10  entrada_nao_atendidas  22  horas_interno_json
// 11  entrada_media_fala     23  ramais_json
//                            24  top_entrada_numero
//                            25  top_entrada_qtd
//                            26  top_saida_numero
//                            27  top_saida_qtd
//
// Últimas 2 colunas SEMPRE (independem do período — no diário são
// 28/29; no semanal/mensal vêm depois dos campos dias_*/dias_semana_*,
// lidas por posição relativa ao fim da linha, não por índice fixo):
//   top_entrada_nome  (nome do contato no Contact Manager, ou vazio)
//   top_saida_nome
// ------------------------------------------------------------
function pad(n) { return String(n).padStart(2, '0'); }

// Recupera o número inteiro original de uma célula que o Sheets
// auto-converteu para Date (comum em colunas sem formato explícito).
// Fórmula: serial Sheets = dias desde 30/dez/1899 = epoch JS ajustado.
function numFromCell(val) {
  if (val instanceof Date) {
    var EPOCH = new Date(1899, 11, 30).getTime(); // Dec 30, 1899 no fuso do script
    return Math.round((val.getTime() - EPOCH) / 86400000);
  }
  return Number(val) || 0;
}

// Formata segundos inteiros em MM:SS ou HH:MM:SS.
// Aceita tanto número quanto Date (via numFromCell).
function fmtSeg(val) {
  var seg = Math.round(numFromCell(val));
  if (seg <= 0) return '00:00';
  var h = Math.floor(seg / 3600);
  var m = Math.floor((seg % 3600) / 60);
  var s = seg % 60;
  return h > 0 ? pad(h)+':'+pad(m)+':'+pad(s) : pad(m)+':'+pad(s);
}

function parseJson(val, fallback) {
  try { return JSON.parse(val); } catch(e) { return fallback; }
}

// Normaliza número externo bruto do CDR para um formato legível.
// O padrão é definido só pela quantidade de dígitos (sem interpretar
// DDD/prefixo), com base nos formatos observados no CDR:
//   8  dígitos → XXXX-XXXX
//   9  dígitos → XXXXX-XXXX
//   10 dígitos → (XX) XXXX-XXXX
//   11 dígitos → (XX) XXXXX-XXXX
//   12 dígitos → (XXX) XXXXX-XXXX
//   13 dígitos → +XX XX XXXXX-XXXX
// Exceção: números especiais 0800/0300/0500 (com ou sem o "0" inicial,
// que o CDR às vezes armazena sem ele) sempre viram "0800 XXX XXXX" —
// não seguem o padrão de DDD, então são tratados antes do switch.
// Qualquer outro tamanho: retorna os dígitos sem formatação (fallback seguro).
function formatTelefone(numero) {
  var d = String(numero || '').replace(/\D/g, '');

  var especial = d.match(/^0?(800|300|500)(\d{7})$/);
  if (especial) {
    return '0' + especial[1] + ' ' + especial[2].slice(0, 3) + ' ' + especial[2].slice(3);
  }

  switch (d.length) {
    case 8:  return d.replace(/(\d{4})(\d{4})/, '$1-$2');
    case 9:  return d.replace(/(\d{5})(\d{4})/, '$1-$2');
    case 10: return d.replace(/(\d{2})(\d{4})(\d{4})/, '($1) $2-$3');
    case 11: return d.replace(/(\d{2})(\d{5})(\d{4})/, '($1) $2-$3');
    case 12: return d.replace(/(\d{3})(\d{5})(\d{4})/, '($1) $2-$3');
    case 13: return d.replace(/(\d{2})(\d{2})(\d{5})(\d{4})/, '+$1 $2 $3-$4');
    default: return d || String(numero || '');
  }
}

// ------------------------------------------------------------
// BLOCO "NÚMERO EXTERNO" — nome (Contact Manager) em cima,
// telefone formatado embaixo. Sem contato salvo, mostra
// "Contato não salvo no banco" no lugar do nome. Sem nenhuma
// ligação no período, mostra "Sem dados." (numero vazio).
// ------------------------------------------------------------
function blocoNumeroExterno(nome, numero, qtd) {
  if (!numero) return '<p style="color:#bbb;font-size:12px">Sem dados.</p>';
  const linhaNome = nome
    ? '<div style="font-size:19px;font-weight:800;color:#1a1a2e">' + nome + '</div>'
    : '<div style="font-size:15px;font-weight:700;font-style:italic;color:#999">Contato não salvo no banco</div>';
  return linhaNome
    + '<div style="font-size:13px;color:#666;margin-top:2px">' + formatTelefone(numero) + '</div>'
    + '<div style="font-size:11px;color:#bbb;margin-top:3px">' + qtd + ' ligação(ões)</div>';
}

function parseDados(row) {
  return {
    setor:           String(row[0]),
    setorNome:       String(row[1]),
    data:            row[2] instanceof Date
                       ? Utilities.formatDate(row[2], Session.getScriptTimeZone(), 'dd/MM/yyyy')
                       : String(row[2]),
    data_iso:        row[3] instanceof Date
                       ? Utilities.formatDate(row[3], Session.getScriptTimeZone(), 'yyyy-MM-dd')
                       : String(row[3]),

    // Totais globais — numFromCell recupera o valor correto mesmo
    // que a célula tenha sido auto-formatada como Data pelo Sheets.
    total:           numFromCell(row[4]),
    atendidas:       numFromCell(row[5]),
    naoAtendidas:    numFromCell(row[6]),
    pct:             numFromCell(row[7]),

    // Por tipo
    entradaTotal:    numFromCell(row[8]),
    entradaAtend:    numFromCell(row[9]),
    entradaNaoAtend: numFromCell(row[10]),
    entradaMedia:    numFromCell(row[11]),  // segundos; formatado via fmtSeg() no buildHTML
    saidaTotal:      numFromCell(row[12]),
    saidaAtend:      numFromCell(row[13]),
    saidaNaoAtend:   numFromCell(row[14]),
    saidaMedia:      numFromCell(row[15]),
    internoTotal:    numFromCell(row[16]),
    internoAtend:    numFromCell(row[17]),
    internoMedia:    numFromCell(row[18]),

    // Volume por hora — array de 24 posições
    horas:           parseJson(row[19], new Array(24).fill(0)),

    // Ramais do setor
    ramais:          parseJson(row[23], []),

    // Top número externo (entrada/saída)
    topEntradaNumero: String(row[24] || ''),
    topEntradaQtd:    numFromCell(row[25]),
    topSaidaNumero:   String(row[26] || ''),
    topSaidaQtd:      numFromCell(row[27]),

    // Nome do contato (Contact Manager do Asterisk) — sempre as 2
    // últimas colunas da linha, período independente.
    topEntradaNome:   String(row[row.length - 2] || ''),
    topSaidaNome:     String(row[row.length - 1] || ''),
  };
}

// ------------------------------------------------------------
// GRÁFICOS — QuickChart.io (PNG embutido em base64 no HTML)
// Usa POST (config no corpo) em vez de GET (config na URL) para
// não esbarrar no limite de tamanho de URL do UrlFetchApp —
// gráficos com muitas barras (ex.: volume por dia no mensal, até
// 31 posições) geravam uma URL grande demais e falhavam com
// "Limit Exceeded: URLFetch URL Length".
// ------------------------------------------------------------
function chartImgBase64(config, w, h) {
  const options = {
    method:      'post',
    contentType: 'application/json',
    payload:     JSON.stringify({ chart: config, width: w, height: h, backgroundColor: 'white', format: 'png' }),
    muteHttpExceptions: true,
  };
  try {
    const bytes = UrlFetchApp.fetch('https://quickchart.io/chart', options).getBlob().getBytes();
    return 'data:image/png;base64,' + Utilities.base64Encode(bytes);
  } catch(e) {
    Logger.log('Erro no gráfico: ' + e);
    return '';
  }
}

function urlBarHoras(horas) {
  const labels = Array.from({length: 24}, (_, i) => pad(i) + 'h');
  const max    = Math.max(...horas, 1);
  const cores  = horas.map(v => v === max ? '#4361ee' : 'rgba(67,97,238,0.35)');
  return chartImgBase64({
    type: 'bar',
    data: { labels, datasets: [{ label: 'Ligações', data: horas, backgroundColor: cores, borderRadius: 4 }] },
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

function urlDoughnutTipo(entrada, saida, interno) {
  const labels = [], data = [], cores = [];
  if (entrada > 0) { labels.push('Entrada'); data.push(entrada); cores.push('#4361ee'); }
  if (saida   > 0) { labels.push('Saída');   data.push(saida);   cores.push('#f4a261'); }
  if (interno > 0) { labels.push('Interno'); data.push(interno); cores.push('#2dc653'); }
  return chartImgBase64({
    type: 'doughnut',
    data: { labels, datasets: [{ data, backgroundColor: cores, borderWidth: 3, borderColor: '#fff' }] },
    options: {
      cutout: '65%',
      plugins: {
        legend: { position: 'bottom' },
        datalabels: { color: '#fff', font: { weight: 'bold', size: 13 } }
      }
    }
  }, 360, 240);
}

function urlDoughnutDisp(atend, naoAtend) {
  return chartImgBase64({
    type: 'doughnut',
    data: {
      labels: ['Atendidas', 'Não Atendidas'],
      datasets: [{ data: [atend, naoAtend], backgroundColor: ['#2dc653','#e63946'], borderWidth: 3, borderColor: '#fff' }]
    },
    options: {
      cutout: '65%',
      plugins: {
        legend: { position: 'bottom' },
        datalabels: { color: '#fff', font: { weight: 'bold', size: 13 } }
      }
    }
  }, 360, 240);
}

// ------------------------------------------------------------
// TABELA DE RAMAIS
// Cada ramal tem: ramal, nome, entrada, entrada_atend, entrada_media,
//                 saida, saida_atend, saida_media, interno, interno_atend
// "nome" vem da tabela interna de ramais (nó "Ramais Equipe" no n8n);
// se vazio, exibe apenas o número do ramal.
// ------------------------------------------------------------
function tabelaRamais(ramais) {
  if (!ramais || ramais.length === 0) return '<p style="color:#bbb;font-size:12px;padding:8px 0">Sem dados.</p>';
  // Re-ordena por total (entrada+saída+interno) descrescente.
  // Garante ordem correta mesmo que o JSON venha com ordenação antiga.
  ramais = ramais.slice().sort(function(a, b) {
    return ((b.entrada||0)+(b.saida||0)+(b.interno||0)) -
           ((a.entrada||0)+(a.saida||0)+(a.interno||0));
  });
  const medals = ['🥇','🥈','🥉'];
  // Barra proporcional ao total de chamadas (entrada + saída + interno)
  const max = Math.max(...ramais.map(r => (r.entrada||0) + (r.saida||0) + (r.interno||0)), 1);

  return '<table style="width:100%;border-collapse:collapse">' +
    ramais.map((r, i) => {
      const tot  = (r.entrada||0) + (r.saida||0) + (r.interno||0);
      const pctB = Math.round(tot / max * 100);
      const pos  = i < 3
        ? medals[i]
        : '<span style="display:inline-block;width:22px;text-align:center;font-weight:700;color:#aaa">' + (i+1) + '</span>';
      const label = r.nome ? r.nome + ' (' + r.ramal + ')' : r.ramal;
      return '<tr style="border-bottom:1px solid #f5f5f5">'
        + '<td style="width:30px;font-size:14px;text-align:center;padding:7px 2px">' + pos + '</td>'
        + '<td style="font-weight:700;color:#1a1a2e;font-size:13px;padding:7px 8px;white-space:nowrap">' + label + '</td>'
        + '<td style="font-size:11px;color:#888;padding:7px 4px">'
        +   'Entrada: <b style="color:#4361ee">' + (r.entrada||0) + '</b>&nbsp;&nbsp;'
        +   'Saída: <b style="color:#f4a261">'   + (r.saida||0)   + '</b>&nbsp;&nbsp;'
        +   'Interno: <b style="color:#2dc653">'  + (r.interno||0) + '</b>'
        + '</td>'
        + '<td style="width:130px;padding:7px 8px">'
        +   '<div style="background:#f0f2f5;border-radius:4px;height:7px">'
        +     '<div style="background:#7b2d8b;width:' + pctB + '%;height:100%;border-radius:4px"></div>'
        +   '</div>'
        + '</td>'
        + '<td style="width:36px;text-align:right;font-weight:800;color:#7b2d8b;font-size:13px;padding:7px 4px">' + tot + '</td>'
        + '</tr>';
    }).join('') + '</table>';
}