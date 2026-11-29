// Checks every professions/*.js file has the same shape as nursing.js, so the site's tools work for every profession.
// Run: node tests/professions.js            (one file: node tests/professions.js pharmacy)
const fs = require('fs'), path = require('path');
const DIR = path.join(__dirname, '..', 'professions');
const LETTERS = ['DW', 'W7', 'W8D', 'W8T', 'W8A'], RP = ['DS', 'S9A', 'S10A', 'S10B', 'S11A', 'S11B', 'S12F'];
const BANKS = ['opening', 'empathy', 'explaining', 'checking', 'closing'], WHY = ['purpose', 'content', 'concise', 'genre', 'org', 'lang'];
const words = t => (String(t).match(/[A-Za-z0-9][A-Za-z0-9’'\-\/.,%]*/g) || []).length;
const only = process.argv[2];
let bad = 0, total = 0;
const files = fs.readdirSync(DIR).filter(f => f.endsWith('.js') && (!only || f === only + '.js'));
for (const f of files) {
  const id = f.replace(/\.js$/, ''), errs = [];
  global.window = {};
  try { require(path.join(DIR, f)) } catch (e) { errs.push('does not load: ' + e.message) }
  const P = (global.window.PROFESSIONS || {})[id];
  const E = (c, m) => { if (!c) errs.push(m) };
  if (P) {
    E(P.id === id, 'id must be "' + id + '"'); E(P.name && P.role, 'name and role are required');
    const letter = (L, where, needModel) => {
      E(L && L.title && L.type && L.short && L.reader && L.task, where + ': title, type, short, reader and task are required');
      if (!L) return;
      E(Array.isArray(L.notes) && L.notes.length >= 4, where + ': at least 4 groups of case notes');
      let n = 0, rel = { 1: 0, 0: 0, s: 0 };
      (L.notes || []).forEach(g => { E(g.h && Array.isArray(g.items) && g.items.length, where + ': each note group needs h and items');
        (g.items || []).forEach(it => { n++; E(typeof it[0] === 'string' && [1, 0, 's'].includes(it[1]), where + ': bad note ' + JSON.stringify(it).slice(0, 60)); rel[it[1]] = (rel[it[1]] || 0) + 1 }) });
      E(n >= 16, where + ': at least 16 case notes (' + n + ')'); E(rel[0] >= 1, where + ': at least one note to leave out');
      if (needModel) {
        const M = L.model; E(M, where + ': model letter missing'); if (!M) return;
        E(M.head && M.head.length >= 2 && M.date && /^Re: /.test(M.re) && /^Dear /.test(M.greet) && M.close && M.sign, where + ': model layout incomplete');
        const kinds = (M.parts || []).map(p => p[0]).join('');
        E(/^p[bcr]+x$/.test(kinds) && kinds.includes('r'), where + ': parts must run p … r … x (' + kinds + ')');
        const named = /^Dear (Mr|Mrs|Ms|Miss|Dr|Professor|Prof) /.test(M.greet);
        E(named ? M.close === 'Yours sincerely,' : M.close === 'Yours faithfully,', where + ': ' + M.greet + ' needs ' + (named ? 'Yours sincerely,' : 'Yours faithfully,'));
        const w = words((M.parts || []).map(p => p[1]).join(' '));
        E(w >= 175 && w <= 220, where + ': model body is ' + w + ' words (175–220)');
        E(M.why && WHY.every(k => M.why[k]), where + ': why needs ' + WHY.join(', '));
        E(!/\b(don’t|can’t|won’t|isn’t|doesn’t|didn’t|he’s|she’s|it’s|I’m)\b/i.test((M.parts || []).map(p => p[1]).join(' ')), where + ': contraction in the model letter');
      }
    };
    const rp = (R, where, warm) => {
      E(R && R.task && R.prep !== undefined && R.speak && R.cand && R.cand.setting && R.cand.patient && Array.isArray(R.cand.tasks), where + ': task, prep, speak and cand are required');
      if (!R) return;
      E(Array.isArray(R.cues) && R.cues.length >= 2 && R.cues.every((c, i) => typeof c[0] === 'number' && c[1] && (!i || c[0] > R.cues[i - 1][0]) && c[0] < (R.speak || 0)), where + ': cues must be [seconds, line] in order, within the speaking time');
      if (warm) return;
      E(['m', 'f'].includes(R.gender), where + ': gender m or f'); E(R.cand.tasks.length >= 4, where + ': at least 4 candidate tasks');
      E(R.inter && R.inter.who && R.inter.setting && R.inter.background && (R.inter.behave || []).length >= 3, where + ': interlocutor card incomplete');
      E(R.cues.length === 4, where + ': 4 cues');
    };
    LETTERS.forEach(k => letter((P.letters || {})[k], 'letters.' + k, true));
    E((P.letterTasks || []).length === 3 && P.letterTasks.every(t => t.subject && /Case notes:/.test(t.body)), 'letterTasks: 3 tasks with subject and "Case notes:" body');
    RP.forEach(k => rp((P.roleplays || {})[k], 'roleplays.' + k));
    E(BANKS.every(b => ((P.phrases || {})[b] || []).length >= 4), 'phrases: ' + BANKS.join(', ') + ' (4+ each)');
    [1, 2, 3, 4].forEach(m => { const M = (P.mocks || {})[m] || {};
      E((M.W || []).length === 1, 'mocks.' + m + ': one letter'); letter((M.W || [])[0], 'mocks.' + m + '.W', false);
      E((M.S || []).length === 3 && M.S[0].warm && M.S[0].practice, 'mocks.' + m + ': warm-up + 2 role-plays');
      (M.S || []).forEach((r, i) => rp(r, 'mocks.' + m + '.S' + i, i === 0)) });
  } else errs.push('does not register window.PROFESSIONS["' + id + '"]');
  total++; if (errs.length) bad++;
  console.log((errs.length ? '✗ ' : '✓ ') + id + (errs.length ? '\n   ' + errs.join('\n   ') : ''));
}
console.log(`${total - bad}/${total} profession files pass`);
process.exit(bad ? 1 : 0);
