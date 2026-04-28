/**
 * WHO SAID THAT? — Google Apps Script Backend
 *
 * SETUP INSTRUCTIONS
 * ──────────────────
 * 1. Create a new Google Spreadsheet.
 * 2. Create these sheets (tabs) with these exact names:
 *      config          — A: key        B: value
 *      questions       — A: id         B: text
 *      players         — A: name       B: color    C: emoji  D: joined_at  E: is_host  F: survey_done
 *      survey_answers  — A: player     B: q_id     C: answer D: submitted_at
 *      guesses         — A: round  B: q_id  C: ans_idx  D: owner  E: guesser  F: guessed  G: correct  H: points  I: submitted_at
 * 3. Pre-populate the "questions" sheet (row 1 = header, data from row 2):
 *      1 | What is your biggest fear?
 *      2 | What is your guilty pleasure?
 *      3 | What's a weird habit you have?
 * 4. Set your spreadsheet ID below and deploy as a Web App:
 *      Deploy → New deployment → Web app
 *      Execute as: Me  |  Who has access: Anyone
 * 5. Use the deployment URL as the "Script URL" in the game.
 *
 * ROUND MODEL (v2)
 * ─────────────────
 * One round = one question. All players' answers to that question are shown at
 * once. Players drag-and-drop every person to the answer they think that person
 * gave. Correct non-self match = 100 pts.
 */

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE'; // <-- REPLACE THIS

// ─── helpers ────────────────────────────────────────────────────────────────

function ss() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function cfgGet(key) {
  const vals = ss().getSheetByName('config').getDataRange().getValues();
  for (const r of vals) if (r[0] === key) return r[1];
  return null;
}

function cfgSet(key, value) {
  const sh = ss().getSheetByName('config');
  const vals = sh.getDataRange().getValues();
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][0] === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}

function ok(data)  { return out(Object.assign({ ok: true }, data)); }
function err(msg)  { return out({ ok: false, error: msg }); }
function out(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── routing ────────────────────────────────────────────────────────────────

function doGet(e) {
  try {
    const a  = e.parameter.action;
    const sp = ss();
    if (a === 'state')     return ok(getState(sp));
    if (a === 'questions') return ok({ questions: getQuestions(sp) });
    if (a === 'round')     return ok(getRound(sp, +e.parameter.n));
    if (a === 'guesses')   return ok({ guesses: getGuesses(sp, +e.parameter.n) });
    if (a === 'scores')     return ok({ scores: getScores(sp) });
    if (a === 'allAnswers') return ok({ questions: getAllAnswers(sp) });
    return err('unknown action');
  } catch (ex) { return err(ex.message); }
}

function doPost(e) {
  try {
    const d  = JSON.parse(e.postData.contents);
    const sp = ss();
    if (d.action === 'join')   return ok(join(sp, d));
    if (d.action === 'survey') return ok(survey(sp, d));
    if (d.action === 'guess')  return ok(guess(sp, d));
    if (d.action === 'start')  return ok(start(sp, d));
    if (d.action === 'reveal') return ok(reveal(sp));
    if (d.action === 'next')   return ok(next(sp));
    if (d.action === 'reset')  return ok(reset(sp));
    return err('unknown action');
  } catch (ex) { return err(ex.message); }
}

// ─── read actions ───────────────────────────────────────────────────────────

function getState(sp) {
  return {
    phase:       cfgGet('phase') || 'waiting',
    round:       +(cfgGet('round') || 0),
    totalRounds: +(cfgGet('total_rounds') || 0),
    players:     getPlayers(sp),
  };
}

function getPlayers(sp) {
  return sp.getSheetByName('players')
    .getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({ name: r[0], color: r[1], emoji: r[2], isHost: r[4], surveyDone: r[5] }));
}

function getQuestions(sp) {
  return sp.getSheetByName('questions')
    .getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({ id: String(r[0]), text: r[1] }));
}

/**
 * Returns all answers for the round's question, in the pre-shuffled order.
 * `owner` is only populated when phase === 'reveal'.
 */
function getRound(sp, n) {
  const order = JSON.parse(cfgGet('round_order') || '[]');
  if (n < 1 || n > order.length) return { error: 'bad round' };
  const item  = order[n - 1]; // { qid, playerOrder: ["Carol","Alice","Bob",...] }
  const phase = cfgGet('phase');

  const qRows = sp.getSheetByName('questions').getDataRange().getValues();
  const qRow  = qRows.find(r => String(r[0]) === item.qid);

  const aRows = sp.getSheetByName('survey_answers').getDataRange().getValues();

  const answers = item.playerOrder.map((playerName, idx) => {
    const aRow = aRows.find(r => r[0] === playerName && String(r[1]) === item.qid);
    return {
      idx,
      text:  aRow ? aRow[2] : '(no answer)',
      owner: phase === 'reveal' ? playerName : null,
    };
  });

  return {
    round:        n,
    qid:          item.qid,
    questionText: qRow ? qRow[1] : '',
    answers,
  };
}

function getGuesses(sp, n) {
  return sp.getSheetByName('guesses')
    .getDataRange().getValues().slice(1)
    .filter(r => r[0] == n)
    .map(r => ({
      round:   +r[0],
      idx:     +r[2],
      owner:   r[3],
      guesser: r[4],
      guessed: r[5],
      correct: r[6],
      points:  +r[7],
    }));
}

function getAllAnswers(sp) {
  const questions = getQuestions(sp);
  const rows = sp.getSheetByName('survey_answers').getDataRange().getValues().slice(1).filter(r => r[0]);
  return questions
    .map(q => ({
      id: q.id, text: q.text,
      answers: rows
        .filter(r => String(r[1]) === q.id)
        .map(r => ({ player: r[0], answer: r[2] })),
    }))
    .filter(q => q.answers.length > 0);
}

function getScores(sp) {
  const scores = {};
  sp.getSheetByName('guesses')
    .getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .forEach(r => { scores[r[4]] = (scores[r[4]] || 0) + (+r[7] || 0); });
  return scores;
}

// ─── write actions ──────────────────────────────────────────────────────────

function join(sp, d) {
  if (!d.name) return { error: 'name required' };
  const sh   = sp.getSheetByName('players');
  const rows = sh.getDataRange().getValues();
  if (rows.slice(1).find(r => r[0] === d.name)) return { alreadyJoined: true };

  const idx    = rows.slice(1).filter(r => r[0]).length;
  const colors = ['#7c3aed','#ec4899','#ef4444','#f59e0b','#10b981','#3b82f6','#06b6d4','#8b5cf6','#f97316','#14b8a6'];
  const emojis = ['🦊','🐻','🐱','🐼','🦁','🐸','🦄','🐺','🐯','🦋'];
  const color  = colors[idx % colors.length];
  const emoji  = emojis[idx % emojis.length];
  const isHost = idx === 0;
  sh.appendRow([d.name, color, emoji, new Date().toISOString(), isHost, false]);
  return { color, emoji, isHost };
}

function survey(sp, d) {
  if (!d.name || !d.answers) return { error: 'missing data' };
  const sh   = sp.getSheetByName('survey_answers');
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length; i >= 2; i--) {
    if (rows[i - 1][0] === d.name) sh.deleteRow(i);
  }
  Object.entries(d.answers).forEach(([qid, ans]) => {
    sh.appendRow([d.name, qid, ans, new Date().toISOString()]);
  });
  const psh  = sp.getSheetByName('players');
  const prow = psh.getDataRange().getValues();
  for (let i = 0; i < prow.length; i++) {
    if (prow[i][0] === d.name) { psh.getRange(i + 1, 6).setValue(true); break; }
  }
  return {};
}

/**
 * d.guesses = [{ idx: 0, guessed: "Alice" }, { idx: 1, guessed: "Bob" }, ...]
 * One row per answer match. No points for correctly identifying your own answer.
 */
function guess(sp, d) {
  const { round, guesser, guesses } = d;
  const order = JSON.parse(cfgGet('round_order') || '[]');
  const item  = order[round - 1];
  if (!item) return { error: 'bad round' };

  const sh   = sp.getSheetByName('guesses');
  const rows = sh.getDataRange().getValues();
  // Remove previous guesses from this player for this round
  for (let i = rows.length; i >= 2; i--) {
    if (rows[i - 1][0] == round && rows[i - 1][4] === guesser) sh.deleteRow(i);
  }

  let total = 0;
  guesses.forEach(g => {
    const owner   = item.playerOrder[g.idx];
    const correct = g.guessed === owner;
    const points  = correct && guesser !== owner ? 100 : 0;
    total += points;
    sh.appendRow([round, item.qid, g.idx, owner, guesser, g.guessed, correct, points, new Date().toISOString()]);
  });

  return { totalPoints: total };
}

/**
 * One round per question that has at least 2 answers.
 * Stores a shuffled player order per question so answers are consistently
 * anonymised across all clients.
 */
function start(sp) {
  const qs      = getQuestions(sp);
  const allRows = sp.getSheetByName('survey_answers').getDataRange().getValues().slice(1).filter(r => r[0]);
  if (!allRows.length) return { error: 'No survey answers yet' };

  const roundOrder = [];
  for (const q of qs) {
    const players = allRows.filter(r => String(r[1]) === q.id).map(r => r[0]);
    if (players.length < 2) continue;
    // Fisher-Yates shuffle
    for (let i = players.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [players[i], players[j]] = [players[j], players[i]];
    }
    roundOrder.push({ qid: q.id, playerOrder: players });
  }

  if (!roundOrder.length) return { error: 'Not enough answers to start' };

  cfgSet('round_order',  JSON.stringify(roundOrder));
  cfgSet('total_rounds', roundOrder.length);
  cfgSet('round',        1);
  cfgSet('phase',        'playing');
  return { totalRounds: roundOrder.length };
}

function reveal(sp) {
  cfgSet('phase', 'reveal');
  return {};
}

function next(sp) {
  const cur   = +(cfgGet('round') || 1);
  const total = +(cfgGet('total_rounds') || 0);
  if (cur >= total) { cfgSet('phase', 'final'); return { phase: 'final' }; }
  cfgSet('round', cur + 1);
  cfgSet('phase', 'playing');
  return { round: cur + 1 };
}

function reset(sp) {
  cfgSet('phase',        'waiting');
  cfgSet('round',        0);
  cfgSet('total_rounds', 0);
  cfgSet('round_order',  '[]');
  const clear = name => {
    const sh = sp.getSheetByName(name);
    const n  = sh.getLastRow();
    if (n > 1) sh.deleteRows(2, n - 1);
  };
  clear('players');
  clear('guesses');
  clear('survey_answers');
  return {};
}
