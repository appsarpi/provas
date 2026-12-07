/**
 * Pedringlish — Provas de inglês
 * Backend da planilha "Provas — Aulas de Inglês".
 * O site do aluno (GitHub Pages) chama este Web App para:
 *   GET  ?codigo=XXXX        -> devolve a prova SEM o gabarito
 *   POST {codigo, aluno, respostas}  -> corrige, calcula o nível e grava em "Respostas"
 * O gabarito fica só na planilha; o aluno nunca recebe as respostas certas.
 */

const ABA_PROVAS = 'Provas';
const ABA_RESPOSTAS = 'Respostas';
const ABA_RASCUNHOS = 'Rascunhos';
const NIVEIS = ['A1', 'A2', 'B1', 'B2', 'C1'];
const CORTE = 0.6; // precisa acertar 60% das questões de um nível para "passar" por ele

function doGet(e) {
  const codigo = norm_(e && e.parameter && e.parameter.codigo);
  if (!codigo) return json_({ ok: true, servico: 'provas' });
  const prova = buscarProva_(codigo);
  if (!prova) return json_({ ok: false, erro: 'Código não encontrado. Confira com o professor.' });
  if (prova.status !== 'aberta') return json_({ ok: false, erro: 'Esta prova está fechada no momento.' });
  if (prova.dados.singleAttempt && jaRespondeu_(codigo)) {
    return json_({ ok: false, erro: 'Esta prova já foi respondida. Fale com o professor se precisar refazer.' });
  }
  const d = prova.dados;
  const nomeRasc = String(prova.aluno || (e.parameter.aluno || '')).trim();
  return json_({
    rascunho: nomeRasc ? lerRascunho_(prova.codigo, nomeRasc) : null,
    ok: true,
    prova: {
      codigo: prova.codigo,
      titulo: prova.titulo,
      tipo: prova.tipo,
      data: d.date || '',
      aluno: prova.aluno,
      instrucoes: d.instructions || '',
      etapas: !!d.staged,
      questoes: (d.questions || []).map(function (q) {
        return { id: q.id, type: q.type, prompt: q.prompt, context: q.context || '', options: q.options || [], etapa: d.staged ? (q.level || 'final') : '' };
      })
    }
  });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erro: 'Envio inválido.' }); }
  const codigo = norm_(body.codigo);
  const prova = buscarProva_(codigo);
  if (!prova || prova.status !== 'aberta') return json_({ ok: false, erro: 'Esta prova não está mais aberta.' });
  const nomeAluno = String(body.aluno || prova.aluno || '').trim().slice(0, 120);
  if (!nomeAluno) return json_({ ok: false, erro: 'Escreva o seu nome antes de enviar.' });
  const resp = body.respostas || {};
  if (body.acao === 'etapa') {
    // Diz só se o aluno continua para a próxima etapa (não revela quais questões acertou).
    const lv = String(body.nivel || '');
    let a = 0;
    (prova.dados.questions || []).forEach(function (q) {
      if (q.level === lv && q.type === 'mc' && resp[q.id] !== undefined && Number(resp[q.id]) === Number(q.answer)) a++;
    });
    return json_({ ok: true, continuar: a > (prova.dados.stopAt || 2) });
  }
  if (body.acao === 'rascunho') {
    salvarRascunho_(prova.codigo, nomeAluno, resp);
    return json_({ ok: true, salvo: true });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prova.dados.singleAttempt && jaRespondeu_(codigo)) {
      return json_({ ok: false, erro: 'Esta prova já foi respondida.' });
    }
    const r = corrigir_(prova.dados, resp);
    const nivel = prova.dados.placement ? (prova.dados.passAt ? nivelPorEtapas_(r.porNivel, prova.dados) : calcularNivel_(r.porNivel)) : '';
    const id = Utilities.getUuid().slice(0, 8);
    const aba = SpreadsheetApp.getActive().getSheetByName(ABA_RESPOSTAS);
    aba.appendRow([
      id,
      Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd HH:mm'),
      prova.codigo, prova.titulo, prova.tipo, nomeAluno, prova.clienteId,
      r.acertos, r.total, r.total ? Math.round(r.acertos / r.total * 100) : 0,
      nivel, JSON.stringify(resp).slice(0, 45000), JSON.stringify(r.detalhe).slice(0, 45000), ''
    ]);
    apagarRascunho_(prova.codigo, nomeAluno);
    const saida = { ok: true, enviado: true };
    if (prova.dados.showResult) {
      saida.acertos = r.acertos; saida.total = r.total;
      saida.nota = r.total ? Math.round(r.acertos / r.total * 100) : 0;
      if (nivel) { saida.nivel = nivel; saida.faixa = faixa_(nivel); }
    }
    return json_(saida);
  } finally {
    lock.releaseLock();
  }
}

function corrigir_(dados, resp) {
  let acertos = 0, total = 0;
  const porNivel = {}, detalhe = {};
  (dados.questions || []).forEach(function (q) {
    const pts = q.points === undefined ? 1 : Number(q.points) || 0;
    const dada = resp[q.id];
    let certo = null;
    if (q.type === 'mc') certo = dada !== undefined && dada !== '' && Number(dada) === Number(q.answer);
    else if (q.type === 'text') {
      const aceitas = [].concat(q.answer || []).map(norm_);
      certo = aceitas.indexOf(norm_(dada)) >= 0;
    }
    if (certo !== null && pts > 0) {
      total += pts;
      if (certo) acertos += pts;
      if (q.level) {
        porNivel[q.level] = porNivel[q.level] || { a: 0, t: 0 };
        porNivel[q.level].t += pts;
        if (certo) porNivel[q.level].a += pts;
      }
    }
    detalhe[q.id] = certo === null ? 'manual' : (certo ? 'certo' : 'errado');
  });
  detalhe._porNivel = porNivel;
  if (dados.staged && dados.stopAt !== undefined) {
    // Prova por etapas: só contam as etapas que o aluno chegou a fazer.
    acertos = 0; total = 0;
    for (let i = 0; i < NIVEIS.length; i++) {
      const n = porNivel[NIVEIS[i]];
      if (!n) continue;
      acertos += n.a; total += n.t;
      if (n.a <= dados.stopAt) break;
    }
  }
  return { acertos: acertos, total: total, porNivel: porNivel, detalhe: detalhe };
}

// Nível = último nível em sequência (A1, A2, B1...) em que o aluno acertou pelo menos 60%.
function calcularNivel_(porNivel) {
  let nivel = 'Iniciante';
  for (let i = 0; i < NIVEIS.length; i++) {
    const n = porNivel[NIVEIS[i]];
    if (!n || !n.t) continue;
    if (n.a / n.t >= CORTE) nivel = NIVEIS[i]; else break;
  }
  return nivel;
}

// Prova v2: passa o nível com passAt acertos (5/8); o resultado é o último nível passado em
// sequência; plusAt (4/8) no nível seguinte dá "+"; A1 com 3 ou 4 = "A1 em formação".
function nivelPorEtapas_(porNivel, d) {
  const a = function (l) { return (porNivel[l] || { a: 0 }).a; };
  if (a('A1') < d.passAt) return a('A1') > d.stopAt ? 'A1 em formação' : 'Iniciante';
  let i = 0, nivel = 'A1';
  for (; i < NIVEIS.length; i++) { if (a(NIVEIS[i]) >= d.passAt) nivel = NIVEIS[i]; else break; }
  if (i < NIVEIS.length && a(NIVEIS[i]) >= d.plusAt) nivel += '+';
  return nivel;
}
function faixa_(nivel) {
  const n = String(nivel);
  if (/^C/.test(n)) return 'avançado';
  if (/^B/.test(n)) return 'intermediário';
  if (n === 'A2+') return 'básico, entrando no intermediário';
  return 'básico';
}

function buscarProva_(codigo) {
  if (!codigo) return null;
  const linhas = SpreadsheetApp.getActive().getSheetByName(ABA_PROVAS).getDataRange().getValues();
  for (let i = 1; i < linhas.length; i++) {
    const l = linhas[i];
    if (norm_(l[0]) === codigo) {
      let dados = {};
      try { dados = JSON.parse(l[7] || '{}'); } catch (err) { dados = {}; }
      return {
        codigo: String(l[0]).trim().toUpperCase(), titulo: String(l[1] || ''), tipo: String(l[2] || ''),
        aluno: String(l[3] || ''), clienteId: String(l[4] || ''),
        status: norm_(l[5]) === 'fechada' ? 'fechada' : 'aberta', dados: dados
      };
    }
  }
  return null;
}

// Rascunhos: respostas salvas enquanto o aluno faz a prova, para continuar depois em qualquer aparelho.
function abaRascunhos_() {
  const ss = SpreadsheetApp.getActive();
  let aba = ss.getSheetByName(ABA_RASCUNHOS);
  if (!aba) {
    aba = ss.insertSheet(ABA_RASCUNHOS);
    aba.appendRow(['Chave', 'Código', 'Aluno', 'Atualizado em', 'Respostas (JSON)']);
  }
  return aba;
}
function chaveRascunho_(codigo, aluno) { return norm_(codigo) + '|' + norm_(aluno); }
function linhaRascunho_(aba, chave) {
  const col = aba.getRange(1, 1, Math.max(aba.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < col.length; i++) if (String(col[i][0]) === chave) return i + 1;
  return 0;
}
function lerRascunho_(codigo, aluno) {
  const aba = abaRascunhos_();
  const n = linhaRascunho_(aba, chaveRascunho_(codigo, aluno));
  if (!n) return null;
  try { return JSON.parse(aba.getRange(n, 5).getValue() || '{}'); } catch (err) { return null; }
}
function salvarRascunho_(codigo, aluno, resp) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = abaRascunhos_();
    const chave = chaveRascunho_(codigo, aluno);
    const linha = [chave, codigo, aluno, Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd HH:mm'), JSON.stringify(resp).slice(0, 45000)];
    const n = linhaRascunho_(aba, chave);
    if (n) aba.getRange(n, 1, 1, 5).setValues([linha]); else aba.appendRow(linha);
  } finally {
    lock.releaseLock();
  }
}
function apagarRascunho_(codigo, aluno) {
  const aba = abaRascunhos_();
  const n = linhaRascunho_(aba, chaveRascunho_(codigo, aluno));
  if (n) aba.deleteRow(n);
}

function jaRespondeu_(codigo) {
  const col = SpreadsheetApp.getActive().getSheetByName(ABA_RESPOSTAS).getRange('C:C').getValues();
  return col.some(function (c) { return norm_(c[0]) === codigo; });
}

function norm_(v) {
  return String(v === undefined || v === null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
