// ══════════════════════════════════════════════════════════════════════
// INDICADORES — soma dos atendimentos por dia/atividade/colaborador.
// ══════════════════════════════════════════════════════════════════════

// ── Indicadores ───────────────────────────────────────────────────────────────
// Indicadores de UM período: as planilhas dele (registros, ocorrências, Call Center).
// incluirOutras = true: soma também as ocorrências (UNILEÃO/UNIVS) de planilhas de outros períodos cujas datas caem no semestre deste período
// (ex.: ocorrências antecipadas de 2027.1 lançadas em 2026.2 aparecem no 2026.2 pela data).
function indPeriodo_(periodo, incluirOutras) {
  try {
    var ss = abrirPlanilhaPeriodo_(periodo);
    var ind = {};
    var colaboradores = [];

    function addColab(c) {
      if (c && String(c).trim() && colaboradores.indexOf(String(c).trim()) === -1)
        colaboradores.push(String(c).trim());
    }
    function ensure(d, t) {
      if (!ind[d]) ind[d] = {};
      if (!ind[d][t]) ind[d][t] = {};
    }
    function toStr(val) {
      if (!val) return null;
      if (val instanceof Date)
        return ('0'+val.getDate()).slice(-2)+'/'+
               ('0'+(val.getMonth()+1)).slice(-2)+'/'+val.getFullYear();
      var s = String(val);
      if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;
      if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
        var p = s.split('-'); return p[2]+'/'+p[1]+'/'+p[0];
      }
      var d2 = new Date(val);
      if (!isNaN(d2.getTime()))
        return ('0'+d2.getDate()).slice(-2)+'/'+
               ('0'+(d2.getMonth()+1)).slice(-2)+'/'+d2.getFullYear();
      return s;
    }

    function lerManuais(ss) {
      var sh, dt, d, c, i;

      // PRESENCIAL — Data: col B (índice 1) | Colaborador: col I (índice 8)
      sh = ss.getSheetByName('Presencial');
      if (sh) {
        dt = sh.getDataRange().getValues();
        for (var i = 1; i < dt.length; i++) {
          if (!dt[i][0]) continue;
          d = toStr(dt[i][1]); c = String(dt[i][8]||'').trim();
          if (!d||!c) continue;
          addColab(c); ensure(d,'Presencial');
          ind[d]['Presencial'][c] = (ind[d]['Presencial'][c]||0) + 1;
        }
      }

      // RAMAL — Data: col B (índice 1) | Colaborador: col H (índice 7)
      sh = ss.getSheetByName('Ramal');
      if (sh) {
        dt = sh.getDataRange().getValues();
        for (var i = 1; i < dt.length; i++) {
          if (!dt[i][0]) continue;
          d = toStr(dt[i][1]); c = String(dt[i][7]||'').trim();
          if (!d||!c) continue;
          addColab(c); ensure(d,'Ramal');
          ind[d]['Ramal'][c] = (ind[d]['Ramal'][c]||0) + 1;
        }
      }

      // EMAIL — DataRetorno: col I (índice 8) | Colaborador: col K (índice 10)
      sh = ss.getSheetByName('Email') || ss.getSheetByName('E-mail');
      if (sh) {
        dt = sh.getDataRange().getValues();
        for (var i = 1; i < dt.length; i++) {
          if (!dt[i][0]) continue;
          d = toStr(dt[i][8]); c = String(dt[i][10]||'').trim();
          if (!d||!c) continue;
          addColab(c); ensure(d,'E-mail');
          ind[d]['E-mail'][c] = (ind[d]['E-mail'][c]||0) + 1;
        }
      }

      // VIRTUAL — Data: col B (índice 1) | Colaborador: col C (índice 2)
      //           Atribuídas: col D (índice 3) | Fechadas: col E (índice 4)
      sh = ss.getSheetByName('Virtual');
      if (sh) {
        dt = sh.getDataRange().getValues();
        for (var i = 1; i < dt.length; i++) {
          if (!dt[i][0]) continue;
          d = toStr(dt[i][1]); c = String(dt[i][2]||'').trim();
          var atrib = parseInt(dt[i][3])||0;
          var fech  = parseInt(dt[i][4])||0;
          if (!d||!c) continue;
          addColab(c);
          ensure(d,'Conversa Atribuída'); ensure(d,'Conversa Fechada');
          ind[d]['Conversa Atribuída'][c] = (ind[d]['Conversa Atribuída'][c]||0) + atrib;
          ind[d]['Conversa Fechada'][c]   = (ind[d]['Conversa Fechada'][c]||0)   + fech;
        }
      }


    }
    lerManuais(ss);
    var fontes = [];
    try { fontes = fontesPeriodos_(); } catch(ef) {}
    var avisos = [];

    // ── Planilhas de ocorrências/anexos (registro manual; só leitura) ──
    var canon = {}, ctx = null;
    try {
      colaboradores.forEach(function(n) { canon[normNome_(n)] = n; });
      try {
        var us = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Usuarios').getDataRange().getValues();
        for (var u = 1; u < us.length; u++) {
          var un = String(us[u][1]).trim(), uk = normNome_(un);
          if (un && !canon[uk]) canon[uk] = un;
        }
      } catch(eu) {}
      ctx = { ind: ind, addColab: addColab, ensure: ensure, canon: canon, avisos: avisos };
    } catch(ex0) { avisos.push('Erro ao preparar leitura externa: ' + ex0.message); }

    // planilhas de ocorrências/anexos (registro manual; só leitura)
    try {
      var links = getLinksPeriodo_(periodo), lidas = {};
      var janela = filtroSemestre_(periodo);
      var ler = function(id, linha, rot, filtro, semAviso) {
        id = String(id || '').trim();
        if (!ctx || !id) return;
        var k = id + '|' + linha;
        if (lidas[k]) return;                                   // a mesma planilha pode estar cadastrada em mais de um período
        lidas[k] = true;
        try {
          if (filtro && semAviso) lerOcorrCache_(id, linha, rot, ctx, filtro, periodo);   // planilhas de outros períodos: resultado guardado 5 min
          else lerOcorrenciasPlanilha_(id, linha, rot, ctx, filtro, semAviso);
        }
        catch(e1) { avisos.push('Não foi possível ler a planilha de ocorrências da ' + rot + (semAviso ? ' (outro período)' : '') + ': ' + e1.message); }
      };
      ler(links.unileao, 6, 'UNILEÃO', null, false);               // as do próprio período entram inteiras
      ler(links.univs, 8, 'UNIVS', null, false);
      fontes.forEach(function(f) {                                  // as dos outros períodos entram pela data
        if (f.periodo === String(periodo).trim()) return;
        if (!incluirOutras || !janela) return;
        ler(f.unileao, 6, 'UNILEÃO', janela, true);
        ler(f.univs, 8, 'UNIVS', janela, true);
      });
    } catch(ex) { avisos.push('Erro ao ler as planilhas de ocorrências: ' + ex.message); }

    // registros feitos no sistema de Call Center
    try { if (ctx) lerRegistrosCallCenter_(periodo, ctx); }
    catch(ex2) { avisos.push('Não foi possível ler os registros do Call Center: ' + ex2.message); }

    colaboradores.sort();
    return { indicadores: ind, colaboradores: colaboradores, avisos: avisos };
  } catch(e) {
    return { indicadores: {}, colaboradores: [], error: e.message };
  }
}

// todos = false: o período escolhido (+ ocorrências de outras planilhas pela data, ver indPeriodo_).
// todos = true (filtro Semestre): cada período separado em porPeriodo — o semestre de um registro é o do período em cuja planilha ele foi lançado.
function getIndicadores(periodo, todos) {
  if (!todos) return indPeriodo_(periodo, true);
  try {
    var por = {}, cols = {}, avisos = [], soma = {};
    fontesPeriodos_().forEach(function(f) {
      var r = indPeriodo_(f.periodo, false);
      if (r.error) { avisos.push('Período ' + f.periodo + ': ' + r.error); return; }
      por[f.periodo] = r.indicadores;
      (r.colaboradores || []).forEach(function(c) { cols[c] = 1; });
      (r.avisos || []).forEach(function(a) { avisos.push(a); });
      Object.keys(r.indicadores).forEach(function(d) {          // soma por data (usada só para as listas de datas/meses)
        if (!soma[d]) soma[d] = {};
        Object.keys(r.indicadores[d]).forEach(function(t) {
          if (!soma[d][t]) soma[d][t] = {};
          Object.keys(r.indicadores[d][t]).forEach(function(c) { soma[d][t][c] = (soma[d][t][c] || 0) + r.indicadores[d][t][c]; });
        });
      });
    });
    return { indicadores: soma, porPeriodo: por, colaboradores: Object.keys(cols).sort(), avisos: avisos };
  } catch(e) { return { indicadores: {}, colaboradores: [], error: e.message }; }
}

// Lê a planilha de ocorrências de OUTRO período (só as datas do semestre) e guarda o resultado no cache por 5 min.
function lerOcorrCache_(id, linha, rot, ctx, filtro, periodo) {
  var cache = CacheService.getScriptCache(), chave = 'ocx|' + id + '|' + linha + '|' + periodo, tmp = null;
  try { var v = cache.get(chave); if (v) tmp = JSON.parse(v); } catch(e) {}
  if (!tmp) {
    tmp = { ind: {}, cols: [] };
    var c2 = { canon: ctx.canon, avisos: [],
      addColab: function(c) { if (tmp.cols.indexOf(c) < 0) tmp.cols.push(c); },
      ensure: function(d, t) { if (!tmp.ind[d]) tmp.ind[d] = {}; if (!tmp.ind[d][t]) tmp.ind[d][t] = {}; } };
    c2.ind = tmp.ind;
    lerOcorrenciasPlanilha_(id, linha, rot, c2, filtro, true);
    try { var txt = JSON.stringify(tmp); if (txt.length < 90000) cache.put(chave, txt, 300); } catch(e2) {}
  }
  tmp.cols.forEach(function(c) { ctx.addColab(c); });
  Object.keys(tmp.ind).forEach(function(d) {
    Object.keys(tmp.ind[d]).forEach(function(t) {
      ctx.ensure(d, t);
      Object.keys(tmp.ind[d][t]).forEach(function(c) { ctx.ind[d][t][c] = (ctx.ind[d][t][c] || 0) + tmp.ind[d][t][c]; });
    });
  });
}

// Só o período (sem ocorrências de outras planilhas): o navegador chama um período por vez, em paralelo, para montar o filtro Semestre.
function getIndicadoresProprio(periodo) { return indPeriodo_(periodo, false); }
