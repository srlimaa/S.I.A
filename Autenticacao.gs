// ══════════════════════════════════════════════════════════════════════
// AUTENTICAÇÃO — login (registro), login unificado e checagem de perfil Admin.
// ══════════════════════════════════════════════════════════════════════

// ── Login ────────────────────────────────────────────────────────────────────
function login(email, senha) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('Usuarios');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][2]).trim() === String(email).trim() &&
          String(data[i][3]).trim() === String(senha).trim()) {
        return { success: true, nome: data[i][1],
                 perfil: (String(data[i][4]).trim() === 'Atend' ? 'Colab' : data[i][4]), id: String(data[i][0]), email: String(data[i][2]).trim(),
                 avatar: { tipo: String(data[i][5] || '').trim(), valor: String(data[i][6] || '') } };
      }
    }
    return { success: false, message: 'E-mail ou senha incorretos.' };
  } catch(e) { return { success: false, message: 'Erro: ' + e.message }; }
}

function ehAdmin_(userId) {
  var data = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Usuarios').getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) return String(data[i][4]).trim() === 'Admin';
  }
  return false;
}

// ── Editar / excluir registros do histórico ─────────────────────────────────
// Admin altera qualquer registro; os demais perfis, apenas os próprios.
function usuarioPorId_(userId) {
  var data = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Usuarios').getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(userId))
      return { nome: String(data[i][1]).trim(), perfil: String(data[i][4]).trim() };
  }
  return null;
}

// Login único: valida e-mail/senha no cadastro de usuários do sistema de Atendimentos (aba "Usuarios").
// O acesso ao Call Center é liberado por usuário (coluna "CallCenter" = Sim/Não) e usa o mesmo nome, perfil e foto.
function loginUnificado(email, senha) {
  email = String(email == null ? '' : email).trim();
  senha = String(senha == null ? '' : senha).trim();
  var reg = null, cc = null, msg = '', ccErro = '';
  try {
    var r = login(email, senha);
    if (r && r.success) reg = r; else if (r && r.message) msg = r.message;
  } catch(e) { msg = 'Falha ao consultar o cadastro de usuários: ' + e.message; }
  if (!reg) return { success: false, message: msg || 'E-mail ou senha incorretos.' };
  try { cc = ccLoginInterno_(reg.email); }          // null = sem acesso ao Call Center
  catch(e2) { ccErro = e2.message; }
  return { success: true, registro: reg, cc: cc, ccErro: ccErro, sessao: sessaoCriar_(reg.email) };
}

// ── Sessão do sistema (guardada no navegador) ───────────────────────────────
// Depois do login, o navegador recebe um código de sessão (válido por 6 h, renovado a cada retomada).
// Ao recarregar a página, ele é usado em retomarSessao() para voltar logado, sem pedir a senha de novo.
function sessaoCriar_(email) {
  var t = Utilities.getUuid();
  CacheService.getScriptCache().put('ss_' + t, String(email), 21600);
  return t;
}

function regPorEmail_(email) {
  var em = String(email || '').trim().toLowerCase();
  var data = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Usuarios').getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim().toLowerCase() === em) {
      return { success: true, nome: data[i][1], perfil: (String(data[i][4]).trim() === 'Atend' ? 'Colab' : data[i][4]),
               id: String(data[i][0]), email: String(data[i][2]).trim(),
               avatar: { tipo: String(data[i][5] || '').trim(), valor: String(data[i][6] || '') } };
    }
  }
  return null;
}

function retomarSessao(tk) {
  try {
    tk = String(tk || '').trim();
    if (!tk) return { success: false };
    var cache = CacheService.getScriptCache();
    var email = ccRetry_(function() { return cache.get('ss_' + tk); });
    if (!email) return { success: false };                    // sessão realmente acabou (passou das 6 h)
    var reg = ccRetry_(function() { return regPorEmail_(email); });
    if (!reg) return { success: false };
    try { cache.put('ss_' + tk, email, 21600); } catch(e0) {}   // renova
    var cc = null, ccErro = '';
    try { cc = ccRetry_(function() { return ccLoginInterno_(reg.email); }); } catch(e) { ccErro = e.message; }
    return { success: true, registro: reg, cc: cc, ccErro: ccErro, sessao: tk };
  } catch(e) {
    // falha passageira do Google (DEADLINE_EXCEEDED etc.): avisa a tela para tentar de novo SEM apagar a sessão
    return { success: false, temp: ccTransit_(e) };
  }
}

function encerrarSessao(tk) {
  try { CacheService.getScriptCache().remove('ss_' + String(tk || '').trim()); } catch(e) {}
}
