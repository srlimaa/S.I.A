// ══════════════════════════════════════════════════════════════════════
// PERÍODOS LETIVOS — aba "Periodos" da planilha mestre e criação de novos períodos.
// ══════════════════════════════════════════════════════════════════════

// Converte o valor da aba "Periodos" para "AAAA.S".
// O Sheets pode transformar "2026.2" em data (fev/2026) ou número; aqui o MÊS da data é o próprio semestre.
function formatPeriodo_(val) {
  if (val instanceof Date) return val.getFullYear() + '.' + (val.getMonth() + 1);
  return formatSemestre(val);
}

// Grava uma linha na aba Periodos sempre como texto
function gravarPeriodo_(sh, periodo, id) {
  var r = sh.getLastRow() + 1;
  var rng = sh.getRange(r, 1, 1, 2);
  rng.setNumberFormat('@');
  rng.setValues([[periodo, id]]);
}

// ── Períodos letivos ─────────────────────────────────────────────────────────
// Aba "Periodos" (na planilha mestre): A-Período | B-ID da planilha
function getPeriodosSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName('Periodos');
  if (!sh) {
    sh = ss.insertSheet('Periodos');
    sh.getRange('A:B').setNumberFormat('@');        // texto puro: evita "2026.2" virar número/data
    sh.appendRow(['Período', 'ID da Planilha', 'Ocorrências UNILEÃO', 'Ocorrências UNIVS']);
    gravarPeriodo_(sh, PERIODO_INICIAL, SPREADSHEET_ID);
  }
  return sh;
}

// Tabela de períodos (A-D da aba "Periodos") guardada no cache por 5 min: evita abrir a planilha mestre a cada chamada.
// Quando um período é criado ou os links de ocorrências mudam, o cache é apagado (periodosInvalidar_).
var PER_CACHE_KEY = 'per_tab_v1', _perTab = null;
function periodosTabela_() {
  if (_perTab) return _perTab;
  var cache = CacheService.getScriptCache();
  try { var v = cache.get(PER_CACHE_KEY); if (v) { _perTab = JSON.parse(v); return _perTab; } } catch(e) {}
  var data = getPeriodosSheet_().getDataRange().getValues(), tab = [];
  for (var i = 1; i < data.length; i++) {
    tab.push({ p: formatPeriodo_(data[i][0]), id: String(data[i][1] || '').trim(), un: String(data[i][2] || '').trim(), uv: String(data[i][3] || '').trim() });
  }
  try { cache.put(PER_CACHE_KEY, JSON.stringify(tab), 300); } catch(e2) {}
  _perTab = tab;
  return tab;
}
function periodosInvalidar_() {
  _perTab = null;
  try { CacheService.getScriptCache().remove(PER_CACHE_KEY); } catch(e) {}
}

function getPeriodos() {
  try {
    var tab = periodosTabela_();
    var lista = [];
    for (var i = 0; i < tab.length; i++) {
      var p = tab[i].p;
      if (p && tab[i].id) lista.push(p);
    }
    lista.sort().reverse();                          // mais recente primeiro
    return lista;
  } catch(e) { return []; }
}

// Devolve a planilha do período (o ID nunca vai para o navegador)
function abrirPlanilhaPeriodo_(periodo) {
  if (!periodo) throw new Error('Nenhum período letivo selecionado.');
  var tab = periodosTabela_();
  for (var i = 0; i < tab.length; i++) {
    if (tab[i].p === String(periodo).trim() && tab[i].id) return SpreadsheetApp.openById(tab[i].id);
  }
  throw new Error('Período letivo "' + periodo + '" não encontrado.');
}

// Cria as abas de registro (com cabeçalho) que ainda não existirem na planilha do período
function prepararPlanilhaPeriodo_(ss) {
  var abas = [
    { nomes: ['Presencial'], cab: ['ID','Data','CPF','Nome Completo','Curso','Assunto','Semestre','IES','Colaborador','Data do Registro'] },
    { nomes: ['Ramal'],      cab: ['ID','Data','CPF','Nome Completo','Telefone','Assunto','Observação','Colaborador','Data do Registro'] },
    { nomes: ['Email','E-mail'], cab: ['ID','Data de Recebimento','CPF','Nome Completo','E-mail do Aluno','Assunto','Semestre','IES','Data de Retorno','Observação','Colaborador','Data do Registro'] },
    { nomes: ['Virtual'],    cab: ['ID','Data','Colaborador','Conversas Atribuídas','Conversas Fechadas','Registrado Por','Data do Registro'] }
  ];
  abas.forEach(function(a) {
    var existe = a.nomes.some(function(n) { return ss.getSheetByName(n); });
    if (!existe) {
      var sh = ss.insertSheet(a.nomes[0]);
      sh.appendRow(a.cab);
      sh.setFrozenRows(1);
    }
  });
}

function criarPeriodo(periodo, planilhaId, adminId) {
  try {
    if (!ehAdmin_(adminId)) return { success: false, message: 'Apenas Admin pode cadastrar períodos.' };
    periodo = String(periodo || '').trim();
    planilhaId = String(planilhaId || '').trim();
    // aceita também o link completo da planilha
    var m = planilhaId.match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (m) planilhaId = m[1];
    if (!/^\d{4}\.[12]$/.test(periodo))
      return { success: false, message: 'Formato do período inválido. Use AAAA.S (ex.: 2027.1).' };
    if (!planilhaId) return { success: false, message: 'Informe o ID da planilha.' };
    if (getPeriodos().indexOf(periodo) !== -1)
      return { success: false, message: 'Este período já está cadastrado.' };

    var ss;
    try { ss = SpreadsheetApp.openById(planilhaId); }
    catch(e) { return { success: false, message: 'Não foi possível abrir a planilha. Confira o ID e o acesso da conta que executa o script.' }; }

    prepararPlanilhaPeriodo_(ss);
    try { ccPrepararRegistros_(ss); } catch(e2) {}   // Call Center: cria na mesma planilha as abas CC_REGISTROS e CC_RESPONSAVEIS
    gravarPeriodo_(getPeriodosSheet_(), periodo, planilhaId);
    periodosInvalidar_();
    try { ccPerSheet_(); } catch(e3) {}             // garante as colunas E e F (Base Geral e Planilha Call Center) na aba Periodos
    return { success: true, periodo: periodo };
  } catch(e) { return { success: false, message: e.message }; }
}
