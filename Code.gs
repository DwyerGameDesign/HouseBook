/**
 * The House Book — Google Apps Script backend
 * -------------------------------------------------------------
 * Paste this whole file into Extensions > Apps Script of a new Google Sheet.
 * Then run setup() once, and deploy as a Web app (see README).
 *
 * What it does:
 *  - Stores players, weeks, games, props and bets in tabs of this Sheet.
 *  - Serves the data to the House Book web page (doGet / doPost).
 *  - Every hour: pulls scores from ESPN, marks games final, settles props
 *    from ESPN box scores.
 *  - Every Tuesday and Wednesday morning: loads the new week's games and
 *    lines from ESPN and creates player props from Sleeper projections.
 *
 * ESPN and Sleeper endpoints used here are unofficial. If one changes,
 * the commish can still enter everything by hand in the web page.
 */

const TABS = {
  Settings: ['key', 'value'],
  Weeks:    ['key', 'label', 'bankroll'],
  Players:  ['id', 'name', 'order'],
  Games:    ['id', 'week', 'away', 'home', 'kickoff', 'spread', 'total', 'mlAway', 'mlHome', 'final', 'void', 'awayScore', 'homeScore', 'espn'],
  Props:    ['id', 'week', 'game', 'player', 'team', 'stat', 'line', 'actual', 'void'],
  Bets:     ['id', 'week', 'player', 'kind', 'ref', 'market', 'pick', 'odds', 'line', 'label', 'stake', 'at']
};
const NUM = ['order', 'bankroll', 'spread', 'total', 'mlAway', 'mlHome', 'awayScore', 'homeScore', 'line', 'actual', 'odds', 'stake', 'at'];
const BOOL = ['final', 'void'];
const STATS = ['Passing yards', 'Rushing yards', 'Receiving yards', 'Receptions', 'Passing TDs', 'Touchdowns', 'Rush + rec yards'];
const SLEEPER_TEAM_FIX = { WAS: 'WSH', JAC: 'JAX', LA: 'LAR' };
// site.api.espn.com returns 403 to Google Apps Script; the site.web.api host serves the same data.
const ESPN = 'https://site.web.api.espn.com/apis/site/v2/sports/football/nfl/';
const ESPN_ALT = 'https://site.api.espn.com/apis/site/v2/sports/football/nfl/';

/* ============================ SETUP ============================ */

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange('A:Z').setNumberFormat('@'); // keep everything as plain text (no auto dates)
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  const s = settings();
  if (s.familyPin === undefined) setSetting('familyPin', '');
  if (s.commishPin === undefined) setSetting('commishPin', '1234');
  if (s.week === undefined) setSetting('week', '');
  if (s.bankroll === undefined) setSetting('bankroll', '1000');

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncScores').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('rollover').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(6).create();
  ScriptApp.newTrigger('rollover').timeBased().onWeekDay(ScriptApp.WeekDay.WEDNESDAY).atHour(6).create();

  loadWeek(); // load the current NFL week right away
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🏈 House Book')
    .addItem('Load / refresh this week', 'loadWeek')
    .addItem('Update scores & settle now', 'syncScores')
    .addItem('Run setup again', 'setup')
    .addToUi();
}

/* ========================= SHEET HELPERS ========================= */

function sheet(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function rows(name) {
  const sh = sheet(name), cols = TABS[name];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, cols.length).getValues().map(r => {
    const o = {};
    cols.forEach((c, i) => {
      let v = r[i];
      if (NUM.indexOf(c) >= 0) v = (v === '' || v === null) ? null : Number(v);
      else if (BOOL.indexOf(c) >= 0) v = String(v).toUpperCase() === 'TRUE';
      else v = String(v);
      o[c] = v;
    });
    return o;
  }).filter(o => o[cols[0]] !== '');
}

function cell(v) { return v === null || v === undefined ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : '') : String(v); }

function insert(name, obj) {
  sheet(name).appendRow(TABS[name].map(c => cell(obj[c])));
}

function update(name, id, patch) {
  const sh = sheet(name), cols = TABS[name];
  const ids = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i < 0) return false;
  Object.keys(patch).forEach(k => {
    const c = cols.indexOf(k);
    if (c >= 0) sh.getRange(i + 2, c + 1).setValue(cell(patch[k]));
  });
  return true;
}

function remove(name, id) {
  const sh = sheet(name);
  const ids = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i >= 0) sh.deleteRow(i + 2);
}

function settings() {
  const o = {};
  rows('Settings').forEach(r => o[r.key] = r.value);
  return o;
}

function setSetting(key, value) {
  if (!update('Settings', key, { value: value })) insert('Settings', { key: key, value: value });
}

function uid(prefix) { return prefix + Utilities.getUuid().slice(0, 8); }

/* ============================ GRADING ============================ */

function profit(stake, odds) { return odds > 0 ? stake * odds / 100 : stake * 100 / Math.abs(odds); }

function grade(b, games, props) {
  if (b.kind === 'prop') {
    const p = props.find(x => x.id === b.ref);
    if (!p) return 'pending';
    if (p.void) return 'push';
    if (p.actual === null) return 'pending';
    if (p.actual === b.line) return 'push';
    return (p.actual > b.line) === (b.pick === 'over') ? 'win' : 'loss';
  }
  const g = games.find(x => x.id === b.ref);
  if (!g) return 'pending';
  if (g.void) return 'push';
  if (!g.final) return 'pending';
  const h = g.homeScore, a = g.awayScore;
  let d;
  if (b.market === 'spread') d = (h - a + b.line) * (b.pick === 'home' ? 1 : -1);
  else if (b.market === 'ml') d = (h - a) * (b.pick === 'home' ? 1 : -1);
  else d = (h + a - b.line) * (b.pick === 'over' ? 1 : -1);
  return d > 0 ? 'win' : d < 0 ? 'loss' : 'push';
}

function cashFor(player, week, bets, games, props, bankroll) {
  let cash = bankroll;
  bets.filter(b => b.player === player && b.week === week).forEach(b => {
    cash -= b.stake;
    const r = grade(b, games, props);
    if (r === 'win') cash += b.stake + profit(b.stake, b.odds);
    else if (r === 'push') cash += b.stake;
  });
  return Math.round(cash);
}

function isLocked(g) { return !g || g.final || g.void || Date.now() >= Date.parse(g.kickoff); }

/* ============================== API ============================== */

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function state() {
  const s = settings();
  return {
    week: s.week || '',
    weeks: rows('Weeks'),
    players: rows('Players').sort((a, b) => a.order - b.order),
    games: rows('Games'),
    props: rows('Props'),
    bets: rows('Bets'),
    now: Date.now()
  };
}

function doGet(e) {
  const s = settings();
  const pin = (e && e.parameter && e.parameter.pin) || '';
  if (s.familyPin && pin !== String(s.familyPin)) return json({ error: 'pin' });
  return json({ ok: true, state: state() });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ error: 'Bad request' }); }
  const s = settings();
  if (s.familyPin && String(body.pin || '') !== String(s.familyPin)) return json({ error: 'pin' });
  const commish = String(body.commishPin || '') === String(s.commishPin || '');
  const COMMISH_ONLY = ['commishCheck', 'final', 'reopen', 'voidGame', 'propResult', 'addProp', 'addGame', 'newWeek', 'delGame', 'delProp', 'delPlayer', 'loadWeek', 'syncNow'];
  if (COMMISH_ONLY.indexOf(body.action) >= 0 && !commish) return json({ error: 'Wrong commish PIN' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ error: 'Busy, try again' });
  try {
    const msg = handle(body, s);
    if (msg) return json({ error: msg });
    return json({ ok: true, state: state() });
  } catch (err) {
    return json({ error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function handle(b, s) {
  const games = rows('Games'), props = rows('Props'), bets = rows('Bets');
  const week = s.week;
  const num = v => (v === '' || v === null || v === undefined || isNaN(Number(v))) ? null : Number(v);
  switch (b.action) {
    case 'commishCheck': return null;

    case 'addPlayers': {
      const existing = rows('Players');
      const taken = existing.map(p => String(p.name).trim().toLowerCase());
      (b.names || []).map(n => String(n).trim().slice(0, 24)).filter(Boolean)
        .filter(n => taken.indexOf(n.toLowerCase()) < 0 && taken.push(n.toLowerCase()))
        .forEach((n, i) => insert('Players', { id: uid('u'), name: n, order: existing.length + i }));
      return null;
    }

    case 'placeBet': {
      const players = rows('Players');
      if (!players.some(p => p.id === b.player)) return 'Pick your name first';
      const stake = Math.floor(Number(b.stake));
      if (!(stake >= 1)) return 'Enter a stake';
      let g, odds = -110, line, label;
      if (b.kind === 'prop') {
        const p = props.find(x => x.id === b.ref);
        if (!p || p.void || p.actual !== null) return 'That prop is closed';
        if (['over', 'under'].indexOf(b.pick) < 0) return 'Bad pick';
        g = games.find(x => x.id === p.game);
        line = p.line;
        label = p.player + ' ' + b.pick + ' ' + p.line + ' ' + p.stat.toLowerCase();
      } else {
        g = games.find(x => x.id === b.ref);
        if (!g) return 'Game not found';
        if (b.market === 'spread') {
          if (['home', 'away'].indexOf(b.pick) < 0) return 'Bad pick';
          line = g.spread;
          const n = b.pick === 'home' ? g.spread : -g.spread;
          label = (b.pick === 'home' ? g.home : g.away) + ' ' + (n > 0 ? '+' + n : n === 0 ? 'PK' : n);
        } else if (b.market === 'ml') {
          if (['home', 'away'].indexOf(b.pick) < 0) return 'Bad pick';
          line = 0;
          odds = b.pick === 'home' ? g.mlHome : g.mlAway;
          if (!odds) return 'No moneyline posted';
          label = (b.pick === 'home' ? g.home : g.away) + ' to win';
        } else if (b.market === 'total') {
          if (['over', 'under'].indexOf(b.pick) < 0) return 'Bad pick';
          line = g.total;
          label = (b.pick === 'over' ? 'Over ' : 'Under ') + g.total + ' (' + g.away + '–' + g.home + ')';
        } else return 'Bad market';
      }
      if (isLocked(g)) return 'Kickoff passed. Bet locked.';
      const wk = rows('Weeks').find(w => w.key === g.week);
      const cash = cashFor(b.player, g.week, bets, games, props, wk ? wk.bankroll : 1000);
      if (stake > cash) return 'You only have ' + cash + ' coins';
      insert('Bets', { id: uid('b'), week: g.week, player: b.player, kind: b.kind === 'prop' ? 'prop' : 'game', ref: b.ref,
        market: b.kind === 'prop' ? 'prop' : b.market, pick: b.pick, odds: odds, line: line, label: label, stake: stake, at: Date.now() });
      return null;
    }

    case 'cancelBet': {
      const bet = bets.find(x => x.id === b.id);
      if (!bet) return null;
      const commish = String(b.commishPin || '') === String(s.commishPin || '');
      if (bet.player !== b.player && !commish) return 'Not your bet';
      const g = bet.kind === 'prop' ? games.find(x => x.id === (props.find(p => p.id === bet.ref) || {}).game) : games.find(x => x.id === bet.ref);
      if (isLocked(g) && !commish) return 'Too late, that game has started';
      remove('Bets', bet.id);
      return null;
    }

    case 'final': {
      const a = num(b.awayScore), h = num(b.homeScore);
      if (a === null || h === null) return 'Enter both scores';
      update('Games', b.id, { awayScore: a, homeScore: h, final: true });
      return null;
    }
    case 'reopen': update('Games', b.id, { final: false }); return null;
    case 'voidGame': update('Games', b.id, { void: true }); return null;
    case 'propResult': update('Props', b.id, { actual: num(b.actual) }); return null;
    case 'delProp':
      if (bets.some(x => x.ref === b.id)) { update('Props', b.id, { void: true }); return null; }
      remove('Props', b.id); return null;
    case 'delGame':
      if (bets.some(x => x.ref === b.id)) return 'Bets exist on this game. Enter a final instead.';
      remove('Games', b.id); return null;
    case 'delPlayer':
      if (bets.some(x => x.player === b.id)) return 'They have bets on the books';
      remove('Players', b.id); return null;

    case 'addProp': {
      const l = num(b.line);
      if (!b.game || !b.player || l === null) return 'Fill in game, player and line';
      const g = games.find(x => x.id === b.game);
      if (!g) return 'Game not found';
      insert('Props', { id: uid('p'), week: g.week, game: g.id, player: String(b.player).slice(0, 40), team: String(b.team || ''),
        stat: STATS.indexOf(b.stat) >= 0 ? b.stat : 'Passing yards', line: l, actual: null });
      return null;
    }
    case 'addGame': {
      if (!week) return 'Start a week first';
      if (!b.away || !b.home || b.away === b.home || !b.kickoff) return 'Pick two teams and a kickoff';
      insert('Games', { id: uid('g'), week: week, away: b.away, home: b.home, kickoff: new Date(b.kickoff).toISOString(),
        spread: num(b.spread) || 0, total: num(b.total) || 0, mlAway: num(b.mlAway) || 100, mlHome: num(b.mlHome) || -120, final: false });
      return null;
    }
    case 'newWeek': {
      const label = String(b.label || '').trim().slice(0, 30);
      if (!label) return 'Name the week';
      const key = new Date().getFullYear() + '-' + label.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/-+$/, '');
      if (!rows('Weeks').some(w => w.key === key)) insert('Weeks', { key: key, label: label, bankroll: Math.max(1, Math.floor(num(b.bankroll) || 1000)) });
      setSetting('week', key);
      return null;
    }
    case 'loadWeek': loadWeek(); return null;
    case 'syncNow': syncScores(); return null;
  }
  return 'Unknown action';
}

/* ========================== ESPN / SLEEPER ========================== */

function getJson(url) {
  let r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  // If ESPN blocks one host, try the other one before giving up.
  if (r.getResponseCode() !== 200 && url.indexOf(ESPN) === 0) {
    const alt = ESPN_ALT + url.slice(ESPN.length);
    const r2 = UrlFetchApp.fetch(alt, { muteHttpExceptions: true });
    if (r2.getResponseCode() === 200) r = r2;
  }
  if (r.getResponseCode() !== 200) throw new Error('Fetch failed ' + r.getResponseCode() + ' ' + url);
  return JSON.parse(r.getContentText());
}

function weekKey(year, type, n) { return year + (type === 3 ? '-post-' : '-week-') + n; }

/** Read one ESPN event into our game fields. */
function parseEvent(ev) {
  const c = ev.competitions[0];
  const home = c.competitors.find(x => x.homeAway === 'home');
  const away = c.competitors.find(x => x.homeAway === 'away');
  const g = {
    espn: String(ev.id),
    away: away.team.abbreviation, home: home.team.abbreviation,
    kickoff: new Date(ev.date).toISOString(),
    state: (ev.status && ev.status.type && ev.status.type.state) || 'pre',
    completed: !!(ev.status && ev.status.type && ev.status.type.completed),
    awayScore: away.score === undefined ? null : Number(away.score),
    homeScore: home.score === undefined ? null : Number(home.score)
  };
  const o = (c.odds || [])[0];
  if (o) {
    if (o.overUnder !== undefined) g.total = Number(o.overUnder);
    const det = String(o.details || '').trim(); // e.g. "CIN -9.5" or "EVEN"
    const m = det.match(/^([A-Z]{2,4})\s+(-?\d+(\.\d+)?)$/);
    if (m) {
      const n = Math.abs(Number(m[2]));
      g.spread = m[1] === g.home ? -n : n; // spread from the home team's view
    } else if (/EVEN|PK/i.test(det)) g.spread = 0;
    const ml = side => {
      const t = o[side + 'TeamOdds'];
      if (t && t.moneyLine !== undefined) return Number(t.moneyLine);
      try { return Number(String(o.moneyline[side].close.odds).replace('EVEN', '100')); } catch (e) { return null; }
    };
    const ma = ml('away'), mh = ml('home');
    if (ma && !isNaN(ma)) g.mlAway = ma;
    if (mh && !isNaN(mh)) g.mlHome = mh;
  }
  return g;
}

/** Load (or refresh) the current NFL week from ESPN, then add props from Sleeper. */
function loadWeek() {
  const sb = getJson(ESPN + 'scoreboard');
  const year = sb.season.year, type = sb.season.type, n = sb.week.number;
  if (type !== 2 && type !== 3) return; // preseason/offseason: nothing to do
  const key = weekKey(year, type, n);
  const s = settings();
  if (!rows('Weeks').some(w => w.key === key)) {
    insert('Weeks', { key: key, label: (type === 3 ? 'Playoffs round ' : 'Week ') + n, bankroll: Number(s.bankroll) || 1000 });
  }
  setSetting('week', key);

  const games = rows('Games');
  sb.events.forEach(ev => {
    const e = parseEvent(ev);
    const ex = games.find(g => g.espn === e.espn);
    if (!ex) {
      insert('Games', { id: 'g' + e.espn, week: key, away: e.away, home: e.home, kickoff: e.kickoff,
        spread: e.spread === undefined ? 0 : e.spread, total: e.total || 0, mlAway: e.mlAway || null, mlHome: e.mlHome || null,
        final: e.completed, awayScore: e.completed ? e.awayScore : null, homeScore: e.completed ? e.homeScore : null, espn: e.espn });
    } else if (!isLocked(ex)) {
      const patch = { kickoff: e.kickoff };
      ['spread', 'total', 'mlAway', 'mlHome'].forEach(k => { if (e[k] !== undefined && e[k] !== null) patch[k] = e[k]; });
      update('Games', ex.id, patch);
    }
  });
  try { generateProps(year, type, n, key); } catch (err) { console.log('Props skipped: ' + err); }
}

// Sleeper injury statuses for players who won't play (or very likely won't).
const OUT_STATUSES = ['Out', 'Doubtful', 'IR', 'PUP', 'NA', 'Sus', 'COV', 'DNR'];
// When picking a NEW prop we also skip Questionable players, so props go to players who are expected to suit up.
const SKIP_NEW = OUT_STATUSES.concat(['Questionable']);

// The auto prop slots per team: which stat, which positions, how to read the projection, and the minimum projection.
// `line` (optional) fixes the line instead of using the projection, e.g. 0.5 TDs = "will he score?".
const PROP_SLOTS = [
  { stat: 'Passing yards', pos: ['QB'], val: s => s.pass_yd, min: 170 },
  { stat: 'Passing TDs', pos: ['QB'], val: s => s.pass_td, min: 1 },
  { stat: 'Rushing yards', pos: ['RB'], val: s => s.rush_yd, min: 45 },
  { stat: 'Receiving yards', pos: ['WR', 'TE'], val: s => s.rec_yd, min: 55 },
  { stat: 'Receptions', pos: ['WR', 'TE'], val: s => s.rec, min: 3.5 },
  { stat: 'Touchdowns', pos: ['RB', 'WR', 'TE'], val: s => (s.rush_td || 0) + (s.rec_td || 0), min: 0.35, line: 0.5 }
];

/** Sleeper projections for a week, with each player's injury status. */
function sleeperProjections(year, type, n) {
  const st = type === 3 ? 'post' : 'regular';
  const url = 'https://api.sleeper.app/projections/nfl/' + year + '/' + n + '?season_type=' + st +
    '&position%5B%5D=QB&position%5B%5D=RB&position%5B%5D=WR&position%5B%5D=TE&order_by=pts_ppr';
  return getJson(url).map(r => {
    const p = r.player || {};
    return {
      name: ((p.first_name || '') + ' ' + (p.last_name || '')).trim(),
      pos: p.position || '',
      team: SLEEPER_TEAM_FIX[r.team] || r.team,
      inj: p.injury_status || '',
      s: r.stats || {}
    };
  }).filter(r => r.name && r.team);
}

/** The best healthy player for a team's prop slot, skipping anyone named in `skip`. */
function pickForSlot(proj, team, slot, skip) {
  return proj.filter(r => r.team === team && slot.pos.indexOf(r.pos) >= 0 && SKIP_NEW.indexOf(r.inj) < 0 &&
      (slot.val(r.s) || 0) >= slot.min && (!skip || skip.indexOf(norm(r.name)) < 0))
    .sort((a, b) => (slot.val(b.s) || 0) - (slot.val(a.s) || 0))[0];
}

function propLine(slot, r) { return slot.line !== undefined ? slot.line : Math.floor(slot.val(r.s) || 0) + 0.5; }

/** Create a few props per game from Sleeper projections (only for games not started and with no props yet). */
function generateProps(year, type, n, key) {
  const games = rows('Games').filter(g => g.week === key && !isLocked(g));
  const have = rows('Props');
  const todo = games.filter(g => !have.some(p => p.game === g.id));
  if (!todo.length) return;
  const proj = sleeperProjections(year, type, n);

  todo.forEach(g => {
    [g.away, g.home].forEach(t => PROP_SLOTS.forEach(slot => {
      const r = pickForSlot(proj, t, slot);
      if (r) insert('Props', { id: uid('p'), week: key, game: g.id, player: r.name, team: t, stat: slot.stat, line: propLine(slot, r), actual: null });
    }));
  });
}

/**
 * Hourly: pull props for players who are now Out / Doubtful / IR etc. (only for games that haven't kicked off).
 * A prop nobody bet on is deleted; one with bets is voided so everyone gets their coins back.
 * Auto slots (QB pass, RB rush, WR/TE rec) are refilled with the next healthy player on that team.
 */
function pullInjuredProps() {
  const key = settings().week;
  const m = String(key || '').match(/^(\d{4})-(week|post)-(\d+)$/);
  if (!m) return;
  const games = rows('Games').filter(g => g.week === key && !isLocked(g));
  if (!games.length) return;
  const props = rows('Props').filter(p => p.week === key && games.some(g => g.id === p.game));
  if (!props.length) return;
  const proj = sleeperProjections(Number(m[1]), m[2] === 'post' ? 3 : 2, Number(m[3]));
  const bets = rows('Bets');

  props.filter(p => !p.void && p.actual === null).forEach(p => {
    const r = proj.find(x => x.team === p.team && norm(x.name) === norm(p.player));
    if (!r || OUT_STATUSES.indexOf(r.inj) < 0) return;

    if (bets.some(b => b.ref === p.id)) update('Props', p.id, { void: true });
    else remove('Props', p.id);
    console.log('Pulled prop: ' + p.player + ' (' + r.inj + ') ' + p.stat);

    const slot = PROP_SLOTS.find(s => s.stat === p.stat);
    if (!slot) return; // a custom prop the commish added: just pull it
    const live = rows('Props').filter(x => x.game === p.game && x.team === p.team && x.stat === p.stat && !x.void);
    if (live.length) return; // that slot is already covered
    const used = rows('Props').filter(x => x.game === p.game && x.stat === p.stat).map(x => norm(x.player));
    const next = pickForSlot(proj, p.team, slot, used);
    if (next) insert('Props', { id: uid('p'), week: key, game: p.game, player: next.name, team: p.team, stat: slot.stat, line: propLine(slot, next), actual: null });
  });
}

/** Hourly: update scores/finals for the current week from ESPN, then settle props. */
function syncScores() {
  const s = settings();
  const key = s.week;
  if (!key) return;
  const m = key.match(/^(\d{4})-(week|post)-(\d+)$/);
  let events = [];
  if (m) {
    const sb = getJson(ESPN + 'scoreboard?dates=' + m[1] + '&seasontype=' + (m[2] === 'post' ? 3 : 2) + '&week=' + m[3]);
    events = sb.events || [];
  } else {
    events = getJson(ESPN + 'scoreboard').events || [];
  }
  const games = rows('Games');
  events.forEach(ev => {
    const e = parseEvent(ev);
    const g = games.find(x => x.espn === e.espn);
    if (!g || g.final) return;
    if (e.completed) update('Games', g.id, { awayScore: e.awayScore, homeScore: e.homeScore, final: true });
    else if (e.state === 'in') update('Games', g.id, { awayScore: e.awayScore, homeScore: e.homeScore });
    else if (!isLocked(g)) {
      const patch = {};
      ['spread', 'total', 'mlAway', 'mlHome'].forEach(k => { if (e[k] !== undefined && e[k] !== null) patch[k] = e[k]; });
      if (e.kickoff !== g.kickoff) patch.kickoff = e.kickoff;
      if (Object.keys(patch).length) update('Games', g.id, patch);
    }
  });
  try { pullInjuredProps(); } catch (err) { console.log('Injury check skipped: ' + err); }
  settleProps();
}

function norm(n) {
  return String(n).toLowerCase().replace(/[.'’]/g, '').replace(/\b(jr|sr|ii|iii|iv|v)\b/g, '').replace(/[^a-z ]/g, ' ').replace(/\s+/g, ' ').trim();
}

/** Settle open props whose game is final, using the ESPN box score. Players who didn't play are voided (push). */
function settleProps() {
  const games = rows('Games');
  const open = rows('Props').filter(p => p.actual === null && !p.void);
  const cache = {};
  open.forEach(p => {
    const g = games.find(x => x.id === p.game);
    if (!g || !g.final || !g.espn) return;
    if (!cache[g.espn]) {
      try { cache[g.espn] = getJson(ESPN + 'summary?event=' + g.espn); } catch (e) { cache[g.espn] = null; }
    }
    const sum = cache[g.espn];
    if (!sum || !sum.boxscore || !sum.boxscore.players) return;
    const val = (cat, label) => {
      let found = null;
      sum.boxscore.players.forEach(t => (t.statistics || []).forEach(c => {
        if (c.name !== cat) return;
        const i = (c.labels || []).indexOf(label);
        (c.athletes || []).forEach(a => {
          if (a.athlete && norm(a.athlete.displayName) === norm(p.player) && i >= 0) found = Number(String(a.stats[i]).split('/')[0]);
        });
      }));
      return found;
    };
    let v;
    switch (p.stat) {
      case 'Passing yards': v = val('passing', 'YDS'); break;
      case 'Passing TDs': v = val('passing', 'TD'); break;
      case 'Rushing yards': v = val('rushing', 'YDS'); break;
      case 'Receiving yards': v = val('receiving', 'YDS'); break;
      case 'Receptions': v = val('receiving', 'REC'); break;
      case 'Rush + rec yards': {
        const r = val('rushing', 'YDS'), c = val('receiving', 'YDS');
        v = (r === null && c === null) ? null : (r || 0) + (c || 0); break;
      }
      case 'Touchdowns': {
        const r = val('rushing', 'TD'), c = val('receiving', 'TD');
        v = (r === null && c === null) ? null : (r || 0) + (c || 0); break;
      }
    }
    if (v === null || v === undefined || isNaN(v)) {
      // Not in the box score. If they appear nowhere, they didn't play: void (stake returned).
      const appears = JSON.stringify(sum.boxscore.players).toLowerCase().indexOf(norm(p.player).split(' ').pop()) >= 0;
      if (!appears) update('Props', p.id, { void: true });
      else if (STATS.indexOf(p.stat) >= 0) update('Props', p.id, { actual: 0 }); // played but no stat line: 0
      return;
    }
    update('Props', p.id, { actual: v });
  });
}

/** Weekly: finish last week, then load the new one. Safe to run more than once. */
function rollover() {
  try { syncScores(); } catch (e) { console.log(e); }
  loadWeek();
}
