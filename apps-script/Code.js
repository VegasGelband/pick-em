/**
 * Pick 'Em — backend for the GitHub Pages site (index.html).
 *
 * - Players sign in with Google. The site sends the Google ID token once; we
 *   check it with Google, match the email to the "App Players" tab, and hand
 *   back our own long-lived session token so sign-in persists on the phone.
 * - Games, kickoff times, scores and winners come from ESPN's public NFL
 *   scoreboard feed, so nobody has to type in the schedule or results.
 * - Picks are saved one row per player per game in the "App Picks" tab.
 * - The first time it runs, it imports the season so far from the original
 *   "Pick 'Em" tab (see importFromSheet).
 *
 * Every call is a POST with a text/plain JSON body: { action, token, ... }.
 */

const SPREADSHEET_ID = '1APn-hZ2M7ijcGXQPtYXLoVRMMJq1OQ5wO0cjhkl-Tw8';
// The Google sign-in client ID (same value as in index.html) lives in cell D2 of
// the "App Players" tab, under a "Google client ID" label in D1, so it can be set
// without editing code.
function clientId_() {
  const v = String(ss_().getSheetByName(PLAYERS_TAB).getRange('D2').getValue() || '').trim();
  if (!v) throw new Error('Sign-in is not set up yet: put the Google client ID in cell D2 of the App Players tab.');
  return v;
}

const PLAYERS_TAB = 'App Players';
const PICKS_TAB = 'App Picks';
const LEGACY_TAB = "Pick 'Em";
const OU_TAB = 'Win-Loss O/U';
const DEFAULT_PLAYERS = ['Ben', 'Gaby', 'Pesh', 'Will', 'Vegas', 'James'];
const TZ = 'America/New_York';
// ESPN's public scoreboard. site.api.espn.com refuses Apps Script, so use the site.web host
// and keep the other as a fallback.
const ESPN = 'https://site.web.api.espn.com/apis/site/v2/sports/football/nfl/scoreboard';
const ESPN_ALT = 'https://site.api.espn.com/apis/site/v2/sports/football/nfl/scoreboard';

// Weeks the site lets you move between. seasontype 2 = regular season, 3 = playoffs.
const WEEKS = [];
for (let w = 1; w <= 18; w++) WEEKS.push({ type: 2, week: w, label: 'Week ' + w });
  [[1, 'Wild Card'], [2, 'Divisional'], [3, 'Conference'], [5, 'Super Bowl']]
  .forEach(([w, l]) => WEEKS.push({ type: 3, week: w, label: l }));
// Playoff picks are their own contest, worth more each round (same as the sheet's Points rows).
const PLAYOFF_POINTS = { 1: 1, 2: 2, 3: 3, 5: 4 };
// The original "Pick 'Em" tab is kept filled in by the app from this regular-season week on
// (picks, game rows and the Week row; the sheet's Total/Points formulas do the rest).
// Earlier weeks were filled in by hand and are left alone.
const MIRROR_FROM_WEEK = 15;
// Picks stay open until 10 minutes after the listed kickoff.
const LOCK_AFTER_MS = 10 * 60 * 1000;

// ---------------------------------------------------------------------------
// Web endpoints

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, app: "Pick 'Em API" });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const handlers = { signin: signIn_, emailcode: emailCode_, emailverify: emailVerify_, week: getWeek_, pick: savePick_, signout: signOut_, ou: getOU_, history: getHistory_, adv: getAdvanced_, season: getSeasonAdv_ };
    const fn = handlers[body.action];
    if (!fn) throw new Error('Unknown action.');
    return json_(Object.assign({ ok: true }, fn(body)));
  } catch (err) {
    const msg = String(err && err.message || err).replace(/^Exception:\s*/, '');
    return json_({ ok: false, error: msg, signedOut: /^Please sign in/.test(msg) });
  }
}

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

// ---------------------------------------------------------------------------
// Sign-in

function signIn_(body) {
  const cred = String(body.credential || '');
  if (!cred) throw new Error('Missing Google sign-in.');
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(cred), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Google sign-in could not be checked. Please try again.');
  const info = JSON.parse(res.getContentText());
  ensureSetup_();
  if (info.aud !== clientId_()) throw new Error('This sign-in is for a different app.');
  if (String(info.email_verified) !== 'true') throw new Error('Your Google email is not verified.');
  const email = String(info.email).toLowerCase();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const players = getPlayers_();
    let me = players.find((p) => p.email === email);
    if (!me) {
      // Not linked yet: link to the chosen name if nobody has claimed it.
      const want = String(body.claim || '').trim();
      const open = players.filter((p) => !p.email);
      const target = open.find((p) => p.name === want);
      if (!target) return { needsClaim: true, email, open: open.map((p) => p.name) };
      ss_().getSheetByName(PLAYERS_TAB).getRange(target.row, 2).setValue(email);
      me = Object.assign(target, { email });
    }
    const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    PropertiesService.getScriptProperties().setProperty('sess_' + token, JSON.stringify({ email, at: Date.now() }));
    return { token, name: me.name };
  } finally {
    lock.releaseLock();
  }
}

// Email sign-in for players without a Google account. Only addresses Vegas
// has typed into the "App Players" tab (column B, next to the name) can get a
// code, so strangers can't claim a name.
function emailCode_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please enter a valid email address.');
  ensureSetup_();
  const me = getPlayers_().find((p) => p.email === email);
  if (!me) throw new Error("That email isn't on the player list yet. Ask Vegas to add it.");
  const cache = CacheService.getScriptCache();
  if (cache.get('codeWait_' + email)) throw new Error('A code was just sent. Check your inbox (and spam), or try again in a minute.');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('code_' + email, JSON.stringify({ code, tries: 0 }), 600);
  cache.put('codeWait_' + email, '1', 60);
  MailApp.sendEmail({
    to: email,
    subject: "Your Pick 'Em code: " + code,
    body: 'Hi ' + me.name + ',\n\nYour Pick \'Em sign-in code is ' + code + '. It works for 10 minutes.\n\nIf you didn\'t ask for this, you can ignore it.',
    name: "Pick 'Em",
  });
  return { sent: true };
}

function emailVerify_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const code = String(body.code || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('code_' + email);
  if (!raw) throw new Error('That code has expired. Tap "Send code" to get a new one.');
  const rec = JSON.parse(raw);
  if (rec.code !== code) {
    rec.tries++;
    if (rec.tries >= 5) { cache.remove('code_' + email); throw new Error('Too many tries. Tap "Send code" to get a new one.'); }
    cache.put('code_' + email, JSON.stringify(rec), 600);
    throw new Error("That code doesn't match. Try again.");
  }
  cache.remove('code_' + email);
  const me = getPlayers_().find((p) => p.email === email);
  if (!me) throw new Error("That email isn't on the player list.");
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('sess_' + token, JSON.stringify({ email, at: Date.now() }));
  return { token, name: me.name };
}

function signOut_(body) {
  if (body.token) PropertiesService.getScriptProperties().deleteProperty('sess_' + body.token);
  return {};
}

/** Returns the signed-in player, or throws "Please sign in". */
function player_(token) {
  const raw = token && PropertiesService.getScriptProperties().getProperty('sess_' + token);
  if (!raw) throw new Error('Please sign in again.');
  const email = JSON.parse(raw).email;
  const me = getPlayers_().find((p) => p.email === email);
  if (!me) throw new Error('Please sign in again (your email is no longer in the player list).');
  return me;
}

function getPlayers_() {
  const sh = ensureSetup_().getSheetByName(PLAYERS_TAB);
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let r = 1; r < rows.length; r++) {
    const name = String(rows[r][0] || '').trim();
    if (name) out.push({ name, email: String(rows[r][1] || '').trim().toLowerCase(), row: r + 1 });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Week view: games + everyone's picks + standings

function getWeek_(body) {
  const me = player_(body.token);
  const players = getPlayers_().map((p) => p.name);
  const cur = currentWeek_();
  const season = cur.season;
  let type = +body.type || cur.type, week = +body.week || cur.week;
  if (!WEEKS.some((w) => w.type === type && w.week === week)) { type = cur.type; week = cur.week; }

  const picks = readPicks_().filter((p) => p.season === season);
  // Results for every week so far, every week anyone picked in, and the one being viewed.
  const keys = {};
  WEEKS.forEach((w) => { if (w.type < cur.type || (w.type === cur.type && w.week <= cur.week)) keys[w.type + '-' + w.week] = true; });
  picks.forEach((p) => (keys[p.type + '-' + p.week] = true));
  keys[type + '-' + week] = true;
  const games = loadWeeks_(season, Object.keys(keys));
  const viewKey = type + '-' + week;
  // Keep the original tab's Week rows current as games finish (at most every 10 minutes).
  const cache = CacheService.getScriptCache();
  if (!cache.get('sheetSynced')) {
    cache.put('sheetSynced', '1', 600);
    try { syncSheet_(season, games, picks); } catch (err) { console.error('Sheet sync failed: ' + (err && err.message || err)); }
  }

  const winner = {}, kick = {};
  const finished = []; // [{ id, key, regular }]
  Object.keys(games).forEach((k) => games[k].forEach((g) => {
    winner[g.id] = g.w; kick[g.id] = Date.parse(g.t);
    if (g.w) finished.push({ id: g.id, key: k, regular: k.charAt(0) === '2' });
  }));
  const stats = {}, mine = {};
  players.forEach((n) => {
    stats[n] = { name: n, w: 0, l: 0, t: 0, sk: 0, ww: 0, wl: 0, wsk: 0, made: 0, streak: 0, pp: 0, pw: 0, pl: 0 };
    mine[n] = {};
  });
  picks.forEach((p) => {
    const s = stats[p.player];
    if (!s) return;
    mine[p.player][p.gameId] = p.team;
    const inView = p.type + '-' + p.week === viewKey;
    if (inView) s.made++;
    const w = winner[p.gameId];
    if (!w || w === 'TIE') { if (w && p.type === 2) s.t++; return; }
    const ok = w === p.team;
    if (inView) s[ok ? 'ww' : 'wl']++;
    if (p.type === 2) s[ok ? 'w' : 'l']++;
    else { s[ok ? 'pw' : 'pl']++; if (ok) s.pp += PLAYOFF_POINTS[p.week] || 1; }
  });
  // Weeks where only a number was typed in the sheet count as that many wins.
  let manual = {};
  try { manual = manualScores_(); } catch (err) { console.error('Manual scores failed: ' + (err && err.message || err)); }
  players.forEach((n) => {
    Object.keys(manual[n] || {}).forEach((k) => {
      const m = manual[n][k], s = stats[n];
      s.w += m.w; s.l += m.l;
      if (k === viewKey) { s.ww += m.w; s.wl += m.l; }
    });
  });
  // Missed = finished games with no pick. Streak = run of rights (+) or wrongs (-) up to the latest finished pick.
  finished.sort((x, y) => kick[x.id] - kick[y.id]);
  players.forEach((n) => {
    const s = stats[n];
    finished.forEach((f) => {
      if (!mine[n][f.id] && !(manual[n] && manual[n][f.key])) { if (f.regular) s.sk++; if (f.key === viewKey) s.wsk++; }
    });
    for (let i = finished.length - 1; i >= 0; i--) {
      const pick = mine[n][finished[i].id], w = winner[finished[i].id];
      if (!pick || w === 'TIE') continue;
      const d = pick === w ? 1 : -1;
      if (s.streak && Math.sign(s.streak) !== d) break;
      s.streak += d;
    }
  });
  const playoffs = type === 3;
  const standings = players.map((n) => stats[n]).sort((a, b) => (playoffs ? b.pp - a.pp : 0) || b.w - a.w || a.l - b.l || a.name.localeCompare(b.name));

  const weekGames = games[viewKey] || [];
  const ids = {};
  weekGames.forEach((g) => (ids[g.id] = true));
  const weekPicks = {}; // gameId -> { player: team }
  picks.forEach((p) => {
    if (!ids[p.gameId]) return;
    (weekPicks[p.gameId] = weekPicks[p.gameId] || {})[p.player] = p.team;
  });

  return {
    me: me.name, players, season, type, week, now: Date.now(),
    current: { type: cur.type, week: cur.week },
    weeks: WEEKS, games: weekGames, picks: weekPicks, standings, playoffs, playoffPoints: PLAYOFF_POINTS,
  };
}

// ---------------------------------------------------------------------------
// Saving a pick (team '' clears it)

function savePick_(body) {
  const me = player_(body.token);
  const cur = currentWeek_();
  const type = +body.type, week = +body.week, gameId = String(body.gameId || ''), team = String(body.team || '');
  const game = (loadWeeks_(cur.season, [type + '-' + week])[type + '-' + week] || []).find((g) => g.id === gameId);
  if (!game) throw new Error('That game was not found.');
  if (Date.now() >= Date.parse(game.t) + LOCK_AFTER_MS || game.st === 'post') {
    throw new Error('Picks for that game locked 10 minutes after kickoff.');
  }
  if (team && team !== game.a.ab && team !== game.h.ab) throw new Error('Pick one of the two teams.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName(PICKS_TAB);
    const rows = sh.getDataRange().getValues();
    let row = -1;
    for (let r = rows.length - 1; r >= 1; r--) {
      if (String(rows[r][3]) === gameId && rows[r][4] === me.name && +rows[r][0] === cur.season) { row = r + 1; break; }
    }
    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    if (!team) { if (row > 0) sh.deleteRow(row); }
    else if (row > 0) sh.getRange(row, 6, 1, 3).setValues([[team, stamp, 'app']]);
    else sh.appendRow([cur.season, type, week, gameId, me.name, team, stamp, 'app']);
  } finally {
    lock.releaseLock();
  }
  try {
    const k = type + '-' + week, one = {};
    one[k] = loadWeeks_(cur.season, [k])[k];
    syncSheet_(cur.season, one, readPicks_().filter((p) => p.season === cur.season));
  } catch (err) { console.error('Sheet sync failed: ' + (err && err.message || err)); }
  return { gameId, team };
}

function readPicks_() {
  const rows = ensureSetup_().getSheetByName(PICKS_TAB).getDataRange().getValues();
  const out = [];
  for (let r = 1; r < rows.length; r++) {
    const x = rows[r];
    if (!x[3] || !x[5]) continue;
    out.push({ season: +x[0], type: +x[1], week: +x[2], gameId: String(x[3]), player: String(x[4]), team: String(x[5]) });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Advanced QB stats from rbsdm.com (built on nflverse play-by-play). The site's
// game files can't be read from the browser directly, so the app asks for them here.
// Only the quarterback numbers are passed on. Live games are cached 60 seconds,
// finished ones 6 hours.

function getAdvanced_(body) {
  player_(body.token);
  const id = String(body.game || '');
  if (!/^\d{4}_\d{2}_[A-Z]{2,3}_[A-Z]{2,3}$/.test(id)) throw new Error('Unknown game.');
  const cache = CacheService.getScriptCache();
  const hit = cache.get('adv_' + id);
  if (hit) return JSON.parse(hit);
  const res = UrlFetchApp.fetch('https://rbsdm.com/box_scores/games/' + id + '.json', { muteHttpExceptions: true, followRedirects: true });
  let out;
  if (res.getResponseCode() !== 200) out = { missing: true };
  else {
    const g = JSON.parse(res.getContentText());
    const num = (v) => (v == null || v === '' || isNaN(+v) ? null : +v);
    // Each row: name, team, plays, EPA/play, pct, color, total EPA, pct, color, aDoT, pct, color, CMP%, xCMP%, CPOE, pct, color, xQBR, pct, color
    const qbs = (g.qbs || []).map((r) => ({
      name: String(r[0] || ''), team: String(r[1] || ''), plays: num(r[2]),
      epa: num(r[3]), epaP: num(r[4]), tot: num(r[6]), adot: num(r[9]), adotP: num(r[10]),
      cmp: num(r[12]), xcmp: num(r[13]), cpoe: num(r[14]), cpoeP: num(r[15]), xqbr: num(r[17]), xqbrP: num(r[18]),
    }));
    // Team efficiency in this game: [label, format, away value, away pct, color, home value, home pct, color]
    const want = { 'EPA/Play': 'epa', 'Success Rate': 'sr', 'EPA/Dropback': 'epaDb', 'EPA/Rush': 'epaRush', 'Explosive Play Rate': 'expl' };
    const team = { away: {}, home: {} };
    (g.teamstats || []).forEach((r) => {
      const k = want[r[0]];
      if (!k) return;
      team.away[k] = num(r[2]); team.away[k + 'P'] = num(r[3]);
      team.home[k] = num(r[5]); team.home[k + 'P'] = num(r[6]);
    });
    out = { qbs, team, final: g.final === true, status: String(g.status || '') };
  }
  cache.put('adv_' + id, JSON.stringify(out), out.final ? 21600 : 60);
  return out;
}

/**
 * Season-to-date team offense/defense EPA per play (with league ranks) and QB efficiency, from rbsdm.com.
 * Regular season only. Cached 6 hours; rbsdm updates after games finish.
 */
function getSeasonAdv_(body) {
  player_(body.token);
  const season = +body.season;
  if (!(season >= 2002 && season <= 2100)) throw new Error('Unknown season.');
  const cache = CacheService.getScriptCache();
  const hit = cache.get('seasonAdv_' + season);
  if (hit) return JSON.parse(hit);
  const filters = { season_min: season, season_max: season, week_min: 1, week_max: 18, weeks_post_start: 'None', weeks_post_end: 'None',
    downs: [1, 2, 3, 4], quarters: [1, 2, 3, 4, 5], wp_filter: 0, exclude_turnovers: false, team_abbr: '', qb_min_plays: 100, qb_active_only: false };
  const reqs = ['offense', 'defense', 'quarterbacks'].map((e) => ({ url: 'https://rbsdm.com/api/' + e, method: 'post', contentType: 'application/json',
    payload: JSON.stringify(filters), muteHttpExceptions: true }));
  const res = UrlFetchApp.fetchAll(reqs);
  if (res.some((r) => r.getResponseCode() !== 200)) return { missing: true };
  const [off, def, qbs] = res.map((r) => JSON.parse(r.getContentText()).rows || []);
  const r3 = (v) => (v == null || isNaN(+v) ? null : Math.round(+v * 1000) / 1000);
  // Rank 1 = best: highest offense EPA, lowest EPA allowed on defense.
  const rank = (rows, key, desc, id) => {
    const sorted = rows.filter((r) => r[key] != null).slice().sort((a, b) => (desc ? b[key] - a[key] : a[key] - b[key]));
    const m = {}; sorted.forEach((r, i) => (m[id ? id(r) : r.team_abbr] = i + 1));
    return m;
  };
  const teams = {};
  const put = (rows, keys, desc) => keys.forEach(([src, dst]) => {
    const rk = rank(rows, src, desc);
    rows.forEach((r) => {
      const t = teams[r.team_abbr] = teams[r.team_abbr] || {};
      t[dst] = r3(r[src]); t[dst + 'R'] = rk[r.team_abbr] || null;
    });
  });
  put(off, [['off_epa', 'off'], ['off_pass_epa', 'offPass'], ['off_rush_epa', 'offRush'], ['off_suc', 'offSr']], true);
  put(def, [['def_epa', 'def'], ['def_pass_epa', 'defPass'], ['def_rush_epa', 'defRush'], ['def_suc', 'defSr']], false);
  // QB ranks only among regulars (200+ plays); part-timers still get their numbers.
  const regulars = qbs.filter((q) => +q.n_plays >= 200), pid = (q) => q.player_id;
  const epaR = rank(regulars, 'epa_per_play', true, pid), cpoeR = rank(regulars, 'cpoe', true, pid);
  const out = {
    season, nTeams: Object.keys(teams).length, nQbs: regulars.length, teams,
    qbs: qbs.map((q) => ({ name: String(q.name || ''), team: String(q.team_abbr || ''), plays: +q.n_plays || 0,
      epa: r3(q.epa_per_play), epaR: epaR[q.player_id] || null, cpoe: q.cpoe == null ? null : Math.round(q.cpoe * 10) / 10,
      cpoeR: cpoeR[q.player_id] || null, sr: r3(q.success_per_play) })),
  };
  cache.put('seasonAdv_' + season, JSON.stringify(out), 21600);
  return out;
}

// ---------------------------------------------------------------------------
// ESPN schedule & scores

/** { season, type, week } of the week ESPN calls current (cached 10 min). */
function currentWeek_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('curWeek');
  if (hit) return JSON.parse(hit);
  let res = UrlFetchApp.fetch(ESPN, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) res = UrlFetchApp.fetch(ESPN_ALT);
  const data = JSON.parse(res.getContentText());
  let type = +(data.season && data.season.type) || 2, week = +(data.week && data.week.number) || 1;
  const season = +(data.season && data.season.year) || new Date().getFullYear();
  if (type === 1) { type = 2; week = 1; }      // preseason → show week 1
  if (type === 4) { type = 3; week = 5; }      // offseason → Super Bowl
  if (type === 3 && week === 4) week = 5;      // Pro Bowl week → Super Bowl
  const out = { season, type, week };
  cache.put('curWeek', JSON.stringify(out), 600);
  return out;
}

/**
 * Loads several weeks at once. keys are "type-week". Finished weeks are kept
 * forever in Script Properties; live weeks are cached for 60 seconds.
 */
function loadWeeks_(season, keys) {
  const props = PropertiesService.getScriptProperties();
  const cache = CacheService.getScriptCache();
  const out = {}, need = [];
  keys.forEach((k) => {
    const id = 'wk_' + season + '_' + k;
    const hit = props.getProperty(id) || cache.get(id);
    if (hit) out[k] = JSON.parse(hit); else need.push(k);
  });
  if (!need.length) return out;
  const reqs = need.map((k) => {
    const [type, week] = k.split('-');
    return { url: ESPN + '?dates=' + season + '&seasontype=' + type + '&week=' + week, muteHttpExceptions: true };
  });
  UrlFetchApp.fetchAll(reqs).forEach((res, i) => {
    const k = need[i];
    if (res.getResponseCode() !== 200) res = UrlFetchApp.fetch(reqs[i].url.replace(ESPN, ESPN_ALT), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) { out[k] = []; return; }
    const games = parseGames_(JSON.parse(res.getContentText()));
    out[k] = games;
    const id = 'wk_' + season + '_' + k;
    const json = JSON.stringify(games);
    const done = games.length && games.every((g) => g.st === 'post');
    if (done) props.setProperty(id, json);
    else cache.put(id, json, 60);
  });
  return out;
}

function parseGames_(data) {
  const games = (data.events || []).map((ev) => {
    const c = (ev.competitions || [])[0] || {};
    const side = (ha) => {
      const x = (c.competitors || []).find((t) => t.homeAway === ha) || {};
      const t = x.team || {};
      const rec = ((x.records || []).find((r) => r.type === 'total') || (x.records || [])[0] || {}).summary || '';
      return {
        ab: t.abbreviation || '', name: t.shortDisplayName || t.name || '', loc: t.location || '',
        color: t.color ? '#' + t.color : '', logo: t.logo || '', score: x.score == null ? '' : String(x.score),
        rec, win: !!x.winner,
      };
    };
    const a = side('away'), h = side('home');
    const st = ((ev.status || {}).type || {});
    const state = st.state || 'pre'; // pre | in | post
    let w = '';
    if (state === 'post' && st.completed) w = a.win ? a.ab : h.win ? h.ab : 'TIE';
    if (/postponed|canceled|cancelled/i.test(st.name || '')) w = '';
    return {
      id: String(ev.id), t: ev.date, st: state, detail: st.shortDetail || '', w,
      tv: (((c.broadcasts || [])[0] || {}).names || []).join('/'), a, h,
    };
  });
  games.sort((x, y) => Date.parse(x.t) - Date.parse(y.t) || x.id.localeCompare(y.id));
  return games;
}

// ---------------------------------------------------------------------------
// Keeping the original "Pick 'Em" tab filled in

const AFC = ['BAL', 'BUF', 'CIN', 'CLE', 'DEN', 'HOU', 'IND', 'JAX', 'KC', 'LV', 'LAC', 'MIA', 'NE', 'NYJ', 'PIT', 'TEN'];

/** The tab's blocks in order: 18 regular weeks, then Wild Card, Divisional, Conference, Super Bowl. */
/**
 * Weekly numbers typed into the original tab for players who didn't type
 * picks that week (before the app took over). Returns
 * { player: { "2-5": { w, l } } }. Cached for 10 minutes.
 */
function manualScores_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('manualScores');
  if (hit) return JSON.parse(hit);
  const out = {};
  const sh = ss_().getSheetByName(LEGACY_TAB);
  if (sh) {
    const rows = sh.getDataRange().getDisplayValues();
    legacyBlocks_(rows).forEach((b) => {
      if (!b.key || b.key.charAt(0) !== '2' || +b.key.split('-')[1] >= MIRROR_FROM_WEEK || b.weekRow < 0) return;
      const count = (c) => { let k = 0; for (let g = b.header + 1; g < b.weekRow; g++) if (String(rows[g][c] || '').trim()) k++; return k; };
      let games = 0;
      Object.keys(b.players).forEach((n) => (games = Math.max(games, count(b.players[n]))));
      Object.keys(b.players).forEach((n) => {
        const score = parseFloat(rows[b.weekRow][b.players[n]]);
        if (!(score > 0) || count(b.players[n])) return;
        (out[n] = out[n] || {})[b.key] = { w: score, l: Math.max(0, games - score) };
      });
    });
  }
  cache.put('manualScores', JSON.stringify(out), 600);
  return out;
}

function legacyBlocks_(rows) {
  const order = WEEKS.map((w) => w.type + '-' + w.week);
  const blocks = [];
  rows.forEach((r, i) => {
    const a = norm_(r[0]), b = norm_(r[1]);
    if (!((a === 'away' && b === 'home') || (a === 'afc' && b === 'nfc'))) return;
    const players = {};
    for (let c = 3; c < r.length; c++) if (String(r[c]).trim()) players[String(r[c]).trim()] = c;
    let weekRow = -1;
    for (let j = i + 1; j < rows.length && j < i + 40; j++) {
      if (/^week$/i.test(String(rows[j][2]).trim())) { weekRow = j; break; }
      if (norm_(rows[j][0]) === 'away') break;
    }
    blocks.push({ key: order[blocks.length], header: i, weekRow, players, sb: a === 'afc' });
  });
  return blocks;
}

/**
 * Writes the app's picks into the original tab for the weeks it manages:
 * fills in empty game rows from the schedule, puts each pick under the
 * player's name (as the team's name, e.g. "Seahawks"), and sets the Week row
 * to each player's number of correct picks once games have finished. Only
 * changed cells are written. `games` is { "type-week": [games] }.
 */
function syncSheet_(season, games, picks) {
  const sh = ss_().getSheetByName(LEGACY_TAB);
  if (!sh) return;
  const rows = sh.getDataRange().getDisplayValues();
  const blocks = legacyBlocks_(rows);
  const byGame = {};
  picks.forEach((p) => ((byGame[p.gameId] = byGame[p.gameId] || {})[p.player] = p.team));
  const writes = [];
  const put = (r, c, v) => {
    const have = String((rows[r] || [])[c] == null ? '' : rows[r][c]).trim();
    if (have !== String(v)) { writes.push([r + 1, c + 1, v]); (rows[r] = rows[r] || [])[c] = String(v); }
  };

  blocks.forEach((b) => {
    const wk = games[b.key];
    if (!wk || !wk.length || b.weekRow < 0) return;
    const [type, week] = b.key.split('-').map(Number);
    if (type === 2 && week < MIRROR_FROM_WEEK) return;
    const used = {};
    const correct = {};
    Object.keys(b.players).forEach((n) => (correct[n] = 0));
    let anyFinal = false;
    wk.forEach((g) => {
      // Find this game's row, or claim the first empty one.
      let row = -1;
      for (let r = b.header + 1; r < b.weekRow; r++) {
        const x = teamAbbr_(rows[r][0]), y = teamAbbr_(rows[r][1]);
        if ((x === g.a.ab && y === g.h.ab) || (x === g.h.ab && y === g.a.ab)) { row = r; break; }
      }
      if (row < 0) {
        for (let r = b.header + 1; r < b.weekRow; r++) {
          if (!used[r] && !String(rows[r][0] || '').trim() && !String(rows[r][1] || '').trim()) { row = r; break; }
        }
        if (row < 0) return; // no room in this block
        let first = g.a, second = g.h;
        if (b.sb && AFC.indexOf(g.h.ab) >= 0) { first = g.h; second = g.a; } // AFC | NFC columns
        put(row, 0, first.name);
        put(row, 1, second.name);
      }
      used[row] = true;
      const name = { [g.a.ab]: g.a.name, [g.h.ab]: g.h.name };
      const gp = byGame[g.id] || {};
      Object.keys(b.players).forEach((n) => {
        const pick = gp[n] || '';
        put(row, b.players[n], pick ? name[pick] || pick : '');
        if (g.w && g.w !== 'TIE' && pick === g.w) correct[n]++;
      });
      if (g.w) anyFinal = true;
    });
    if (anyFinal) Object.keys(b.players).forEach((n) => put(b.weekRow, b.players[n], correct[n]));
  });
  writes.forEach(([r, c, v]) => sh.getRange(r, c).setValue(v));
  return writes.length;
}

/** Run from the editor to fill in the original tab right away. */
function syncSheet() {
  const season = currentWeek_().season;
  const keys = WEEKS.map((w) => w.type + '-' + w.week);
  const n = syncSheet_(season, loadWeeks_(season, keys), readPicks_().filter((p) => p.season === season));
  Logger.log('Updated ' + n + ' cells.');
}

// ---------------------------------------------------------------------------
// Past seasons (History page)
//
// importHistory() reads each old season's sheet and saves one row per player
// per season in the "App History" tab. It only trusts each week's score row
// ("Week" / "Week Score:"), not the typed picks, so jokes and typos don't
// matter. Weeks past the regular season (17 weeks before 2021, 18 after) count
// as playoffs; if the sheet has "Points" rows, the last one is the playoff
// score, otherwise it's one point per correct playoff pick.

const HISTORY_TAB = 'App History';
const HISTORY_SHEETS = {
  2014: '1oEQMrLpw1c04Fc_YK8i0d8KbRYkkO4uL1y3svurn-II',
  2015: '1DmyOgzXG-QwE7aPAvbbqtr40EqY2vBmgze07Hi293Fg',
  2017: '1TM4ssUxrcoepN71_TJOP8LkNfHWqCZzpkXL-1WTfJn8',
  2018: '1a8jAwKenl3ashojITrt0nFx6ZwFhYYM82Xo5LUSj_pU',
  2019: '1kEpKIiHVDDZrnDzDGOaoeRUBRWZJRyIEggfBrpmg3rU',
  2020: '11zEw4eK7cq55LSiZdGDlM1knP6l8IHV-YeLDfIBkADA',
  2021: '1apDaV3kjghQmUkc7Be9o7UopBjK8D8SpC191XgPlIjc',
  2022: '1jIJ1Uw8Tgwc_UDqJroGQw9Ca_oztQvMTe_wwHF9LaSA',
  2023: '1Po2DI4sYCEmnYJgGO2iiJhaymmiSWBqWoNTs1bXwQUk',
  2024: '1yhwD272DIzQLzMHcolUpqjH-9qy2YFu3Lbxxu5KD8sc',
  2025: '1blsLK5l03Z1s1tnfcUcMaboYeyjdm63u0xzGE9AivAY',
};
const HISTORY_HEAD = ['Season', 'Player', 'Wins', 'Losses', 'Weeks played', 'Best week', 'Best week #',
  'Playoff points', 'Playoff wins', 'Playoff losses', 'O/U right', 'O/U wrong'];

/**
 * Scores a season's win-total over/unders: { player: { right, wrong } }.
 * Each team's result comes from a "Final" column (O/U/push) or, failing
 * that, an "Actual" wins column compared to the line. Picks are read by
 * their first letter, so "O", "Over", "U" and "Under" all work.
 */
function parseOU_(rows, names) {
  const lower = names.map((n) => n.toLowerCase());
  let head = -1;
  for (let r = 0; r < Math.min(rows.length, 10) && head < 0; r++) {
    if ((rows[r] || []).filter((x) => lower.indexOf(String(x).trim().toLowerCase()) >= 0).length >= 2) head = r;
  }
  if (head < 0) return null;
  const h = rows[head].map((x) => String(x).trim());
  const lineCol = h.findIndex((x) => /^o\/?u$/i.test(x));
  // Result column: "Final O/U" (O/U letters) if present; otherwise a numeric
  // "Final Wins"/"Actual" column compared to the line.
  const finalCol = h.findIndex((x) => /final/i.test(x) && /o\/?u/i.test(x));
  const actualCol = h.findIndex((x, c) => c !== lineCol && (/actual/i.test(x) || (/final/i.test(x) && /win/i.test(x))));
  if (lineCol < 0 || (finalCol < 0 && actualCol < 0)) return null;
  // Each player's pick column is the first column after the line with their
  // name (later repeats are 1/0 scoring columns).
  const cols = {};
  h.forEach((x, c) => { const n = cap_(x); if (c > lineCol && lower.indexOf(x.toLowerCase()) >= 0 && !(n in cols)) cols[n] = c; });
  const out = {};
  Object.keys(cols).forEach((n) => (out[n] = { right: 0, wrong: 0 }));
  for (let r = head + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const line = parseFloat(row[lineCol]);
    if (!String(row[0] || '').trim() || isNaN(line)) continue;
    let result = '';
    const f = String(finalCol >= 0 ? row[finalCol] : '').trim().toUpperCase();
    if (f === 'O' || f === 'OVER') result = 'O';
    else if (f === 'U' || f === 'UNDER') result = 'U';
    else if (!f || finalCol < 0) {
      const actual = parseFloat(actualCol >= 0 ? row[actualCol] : '');
      if (!isNaN(actual) && actual !== line) result = actual > line ? 'O' : 'U';
    }
    if (!result) continue;
    Object.keys(cols).forEach((n) => {
      const pick = String(row[cols[n]] || '').trim().toUpperCase().charAt(0);
      if (pick !== 'O' && pick !== 'U') return;
      out[n][pick === result ? 'right' : 'wrong']++;
    });
  }
  return out;
}

// Same person, different name in old sheets.
const NAME_ALIASES = { gary: 'Gaby' };
function cap_(n) {
  n = String(n).trim();
  return NAME_ALIASES[n.toLowerCase()] || n.charAt(0).toUpperCase() + n.slice(1);
}

/** Parses one season's grid into { player: stats }. Exposed for testing. */
function parseSeason_(rows, year) {
  const regWeeks = year >= 2021 ? 18 : 17;
  const cell = (r, c) => String((rows[r] || [])[c] == null ? '' : rows[r][c]).trim();
  const labelAt = (r, re) => { for (let c = 0; c < 5; c++) if (re.test(cell(r, c))) return c; return -1; };

  // Player names from the first AWAY/HOME header.
  let names = [];
  for (let r = 0; r < rows.length && !names.length; r++) {
    const row = rows[r] || [];
    const h = row.findIndex((x) => /^home$/i.test(String(x).trim()));
    if (h > 0 && /^away$/i.test(String(row[h - 1]).trim())) {
      for (let c = h + 1; c < row.length; c++) if (String(row[c]).trim()) names.push(String(row[c]).trim().toLowerCase());
    }
  }
  if (!names.length) throw new Error('No AWAY/HOME header found.');

  const stats = {};
  const get = (n) => (stats[n] = stats[n] || { w: 0, l: 0, weeks: 0, best: -1, bestWeek: 0, pw: 0, pl: 0, pts: null });
  let start = 0, block = 0, lastPoints = null;
  for (let r = 0; r < rows.length; r++) {
    if (labelAt(r, /^points?\b/i) >= 0) lastPoints = r;
    if (labelAt(r, /^week(\s*score)?\s*:?$/i) < 0) continue;
    // Header = the row in this block with the most player names.
    let header = -1, bestHits = 0;
    for (let h = start; h < r; h++) {
      const hits = (rows[h] || []).filter((x) => names.indexOf(String(x).trim().toLowerCase()) >= 0).length;
      if (hits > bestHits) { bestHits = hits; header = h; }
    }
    const blockStart = start;
    start = r + 1;
    if (header < 0 || bestHits < Math.ceil(names.length / 2)) continue;
    block++;
    const cols = {};
    (rows[header] || []).forEach((x, c) => { if (String(x).trim() && names.indexOf(String(x).trim().toLowerCase()) >= 0) cols[cap_(x)] = c; });
    const playoff = block > regWeeks;
    // Games this week = the most picks anyone typed in.
    let gamesInBlock = 0;
    Object.keys(cols).forEach((n) => { let k = 0; for (let g = header + 1; g < r; g++) if (cell(g, cols[n])) k++; gamesInBlock = Math.max(gamesInBlock, k); });
    Object.keys(cols).forEach((n) => {
      const c = cols[n];
      const score = parseFloat(cell(r, c));
      if (isNaN(score)) return; // week not scored for this player
      let picks = 0;
      for (let g = header + 1; g < r; g++) if (cell(g, c)) picks++;
      let lost;
      if (picks) lost = Math.max(0, picks - score); // a game left blank is a miss, not a loss
      else {
        // No picks typed, only a weekly number: count it, with every other game as a loss.
        if (!(score > 0)) return;
        lost = Math.max(0, gamesInBlock - score);
      }
      const s = get(n);
      if (playoff) { s.pw += score; s.pl += lost; }
      else {
        s.w += score; s.l += lost; s.weeks++;
        if (score > s.best) { s.best = score; s.bestWeek = block; }
      }
    });
    void blockStart;
  }
  // Playoff points from the sheet's last Points row, when it has one.
  if (lastPoints !== null) {
    const hdr = (() => { for (let h = lastPoints; h >= 0; h--) { const hits = (rows[h] || []).filter((x) => names.indexOf(String(x).trim().toLowerCase()) >= 0).length; if (hits >= Math.ceil(names.length / 2)) return h; } return -1; })();
    if (hdr >= 0) (rows[hdr] || []).forEach((x, c) => {
      const n = cap_(x);
      const v = parseFloat(cell(lastPoints, c));
      if (stats[n] && !isNaN(v)) stats[n].pts = v;
    });
  }
  Object.keys(stats).forEach((n) => { if (stats[n].pts === null) stats[n].pts = stats[n].pw; });
  return stats;
}

/** Run from the editor: rebuilds the "App History" tab from the old seasons' sheets. */
function importHistory() {
  const out = [HISTORY_HEAD];
  const notes = [];
  Object.keys(HISTORY_SHEETS).forEach((year) => {
    try {
      const file = SpreadsheetApp.openById(HISTORY_SHEETS[year]);
      const sheets = file.getSheets();
      const sh = sheets.find((x) => /pick/i.test(x.getName())) || sheets[0];
      const stats = parseSeason_(sh.getDataRange().getDisplayValues(), +year);
      const ouTab = sheets.find((x) => /o\/u|over/i.test(x.getName()));
      const ou = ouTab ? parseOU_(ouTab.getDataRange().getDisplayValues(), Object.keys(stats).concat(['Gary'])) : null;
      const people = Object.keys(stats).concat(Object.keys(ou || {}).filter((n) => !stats[n]));
      people.forEach((n) => {
        const s = stats[n] || { w: 0, l: 0, weeks: 0, best: 0, bestWeek: 0, pts: 0, pw: 0, pl: 0 };
        const o = (ou || {})[n];
        out.push([+year, n, s.w, s.l, s.weeks, Math.max(0, s.best), s.bestWeek, s.pts, s.pw, s.pl, o ? o.right : '', o ? o.wrong : '']);
      });
      if (ou) notes.push(year + ' O/U: ' + Object.keys(ou).map((n) => n + ' ' + ou[n].right + '-' + ou[n].wrong).join(', '));
      notes.push(year + ': ' + Object.keys(stats).map((n) => n + ' ' + stats[n].w + '-' + stats[n].l + ' / ' + stats[n].pts + ' pts').join(', '));
    } catch (err) {
      notes.push(year + ': FAILED ' + (err && err.message || err));
    }
  });
  const ss = ss_();
  const sh = ss.getSheetByName(HISTORY_TAB) || ss.insertSheet(HISTORY_TAB);
  sh.clearContents();
  sh.getRange(1, 1, out.length, HISTORY_HEAD.length).setValues(out);
  sh.getRange(1, 1, 1, HISTORY_HEAD.length).setFontWeight('bold');
  sh.setFrozenRows(1);
  Logger.log(notes.join('\n'));
}

function getHistory_(body) {
  player_(body.token);
  const sh = ss_().getSheetByName(HISTORY_TAB);
  if (!sh) return { seasons: [] };
  const rows = sh.getDataRange().getValues().slice(1).filter((r) => r[0] && r[1]);
  return {
    seasons: rows.map((r) => ({
      season: +r[0], name: String(r[1]), w: +r[2] || 0, l: +r[3] || 0, weeks: +r[4] || 0,
      best: +r[5] || 0, bestWeek: +r[6] || 0, pts: +r[7] || 0, pw: +r[8] || 0, pl: +r[9] || 0,
      ou: r[10] === '' || r[10] == null ? null : +r[10], ouWrong: +r[11] || 0,
    })),
  };
}

// ---------------------------------------------------------------------------
// Season win-total over/unders (read-only, from the "Win-Loss O/U" tab)

function getOU_(body) {
  player_(body.token);
  const sh = ss_().getSheetByName(OU_TAB);
  if (!sh) throw new Error('No "' + OU_TAB + '" tab.');
  const rows = sh.getDataRange().getDisplayValues();
  const head = rows[0] || [];
  const finalCol = head.findIndex((h) => /final/i.test(h));
  const players = [];
  for (let c = 2; c < (finalCol < 0 ? head.length : finalCol); c++) {
    if (String(head[c]).trim()) players.push({ c, name: String(head[c]).trim() });
  }

  // Team records so far, from every regular-season week's results.
  const season = currentWeek_().season;
  const weeks = loadWeeks_(season, WEEKS.filter((w) => w.type === 2).map((w) => '2-' + w.week));
  const rec = {};
  Object.keys(weeks).forEach((k) => weeks[k].forEach((g) => {
    [g.a.ab, g.h.ab].forEach((ab) => (rec[ab] = rec[ab] || { w: 0, l: 0, t: 0, left: 0 }));
    if (g.st !== 'post') { rec[g.a.ab].left++; rec[g.h.ab].left++; return; }
    if (g.w === 'TIE') { rec[g.a.ab].t++; rec[g.h.ab].t++; return; }
    if (!g.w) return;
    const lose = g.w === g.a.ab ? g.h.ab : g.a.ab;
    rec[g.w].w++; rec[lose].l++;
  }));

  const score = {};
  players.forEach((p) => (score[p.name] = { name: p.name, right: 0, wrong: 0 }));
  const teams = [];
  for (let r = 1; r < rows.length; r++) {
    const name = String(rows[r][0] || '').trim();
    const line = parseFloat(rows[r][1]);
    if (!name || isNaN(line)) continue;
    const words = norm_(name).split(' ');
    const ab = teamAbbr_(words[words.length - 1]) || teamAbbr_(name);
    const t = rec[ab] || { w: 0, l: 0, t: 0, left: 0 };
    const wins = t.w + t.t / 2;
    let outcome = '';
    if (wins > line) outcome = 'O';
    else if (wins + t.left < line) outcome = 'U';
    else if (!t.left && wins === line) outcome = 'push';
    const played = t.w + t.l + t.t;
    const pace = played ? Math.round((wins / played) * 17 * 10) / 10 : null;
    const picks = {};
    players.forEach((p) => {
      const v = String(rows[r][p.c] || '').trim().toUpperCase();
      if (v !== 'O' && v !== 'U') return;
      picks[p.name] = v;
      if (outcome === 'O' || outcome === 'U') score[p.name][v === outcome ? 'right' : 'wrong']++;
    });
    teams.push({ ab, name, line, w: t.w, l: t.l, t: t.t, left: t.left, pace, outcome, picks });
  }
  const standings = players.map((p) => score[p.name]).sort((a, b) => b.right - a.right || a.wrong - b.wrong);
  return { players: players.map((p) => p.name), teams, standings };
}

// ---------------------------------------------------------------------------
// First-run setup + importing the season so far from the original tab

function ensureSetup_() {
  const ss = ss_();
  if (ss.getSheetByName(PLAYERS_TAB) && ss.getSheetByName(PICKS_TAB)) return ss;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (!ss.getSheetByName(PLAYERS_TAB)) {
      const sh = ss.insertSheet(PLAYERS_TAB);
      sh.getRange(1, 1, 1, 4).setValues([['Name', 'Google email', '', 'Google client ID']]).setFontWeight('bold');
      sh.getRange(2, 1, DEFAULT_PLAYERS.length, 1).setValues(DEFAULT_PLAYERS.map((n) => [n]));
      sh.setFrozenRows(1);
    }
    if (!ss.getSheetByName(PICKS_TAB)) {
      const sh = ss.insertSheet(PICKS_TAB);
      sh.getRange(1, 1, 1, 8).setValues([['Season', 'Season type', 'Week', 'Game ID', 'Player', 'Pick', 'Updated', 'Source']]).setFontWeight('bold');
      sh.setFrozenRows(1);
      SpreadsheetApp.flush();
      try { importFromSheet(); } catch (err) { console.error('Import failed: ' + (err && err.message || err)); }
    }
  } finally {
    lock.releaseLock();
  }
  return ss;
}

// Team names, nicknames and typos seen in the sheet → ESPN abbreviations.
const TEAM_ALIASES = {
  ARI: ['cardinals', 'cards', 'arizona'], ATL: ['falcons', 'atlanta'], BAL: ['ravens', 'baltimore'],
  BUF: ['bills', 'buffalo'], CAR: ['panthers', 'carolina'], CHI: ['bears', 'chicago', 'da bears'],
  CIN: ['bengals', 'cincy', 'cincinnati'], CLE: ['browns', 'cleveland'], DAL: ['cowboys', 'dallas', 'boys'],
  DEN: ['broncos', 'denver'], DET: ['lions', 'detroit'], GB: ['packers', 'gb', 'green bay', 'pack'],
  HOU: ['texans', 'houston'], IND: ['colts', 'indy', 'indianapolis'], JAX: ['jaguars', 'jags', 'jax', 'jacksonville'],
  KC: ['chiefs', 'kc', 'kansas city'], LV: ['raiders', 'vegas', 'las vegas'], LAC: ['chargers', 'bolts'],
  LAR: ['rams'], MIA: ['dolphins', 'fins', 'miami'], MIN: ['vikings', 'vikes', 'minnesota'],
  NE: ['patriots', 'pats', 'new england'], NO: ['saints', 'new orleans'], NYG: ['giants', 'g-men'],
  NYJ: ['jets'], PHI: ['eagles', 'philly', 'birds'], PIT: ['steelers', 'pittsburgh'],
  SF: ['49ers', 'niners', 'sf', 'san francisco'], SEA: ['seahawks', 'hawks', 'seattle'],
  TB: ['buccaneers', 'bucs', 'tampa', 'tampa bay'], TEN: ['titans', 'tennessee'],
  WSH: ['commanders', 'commies', 'washington', 'was'],
};

function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9 -]/g, '').replace(/\s+/g, ' ').trim(); }

function lev_(a, b) {
  const d = [];
  for (let i = 0; i <= a.length; i++) d[i] = [i];
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) {
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  }
  return d[a.length][b.length];
}

/** Abbreviation for a team name; with `only`, picks the closer of those teams (handles typos). */
function teamAbbr_(text, only) {
  const s = norm_(text);
  if (!s) return '';
  const pool = only || Object.keys(TEAM_ALIASES);
  let best = '', bestD = 99;
  pool.forEach((ab) => (TEAM_ALIASES[ab] || []).forEach((al) => {
    const d = s === al ? 0 : lev_(s, al);
    if (d < bestD) { bestD = d; best = ab; }
  }));
  return bestD <= 2 ? best : '';
}

/**
 * Copies picks from the original "Pick 'Em" tab into "App Picks". Each
 * AWAY/HOME block is one week, in order. Each pick is matched to one of the
 * two teams in its row (so "Hawks", "Commies" and small typos work); anything
 * that isn't a team ("oops", jokes) is skipped and logged. Safe to run again:
 * it never adds a pick that's already there.
 */
function importFromSheet() {
  const ss = ss_();
  const src = ss.getSheetByName(LEGACY_TAB);
  if (!src) throw new Error('No "' + LEGACY_TAB + '" tab.');
  const rows = src.getDataRange().getDisplayValues();
  const season = currentWeek_().season;

  // Find the week blocks.
  const blocks = [];
  rows.forEach((r, i) => {
    if (norm_(r[0]) === 'away' && norm_(r[1]) === 'home') blocks.push({ header: i, week: blocks.length + 1 });
  });
  const keys = blocks.filter((b) => b.week <= 18).map((b) => '2-' + b.week);
  const games = loadWeeks_(season, keys);

  const sh = ss.getSheetByName(PICKS_TAB);
  const have = {};
  readPicks_().forEach((p) => (have[p.gameId + '|' + p.player] = true));
  const out = [], skipped = [];
  const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');

  blocks.forEach((b) => {
    if (b.week > 18) return;
    const head = rows[b.header];
    const players = [];
    for (let c = 3; c < head.length; c++) if (String(head[c]).trim()) players.push({ c, name: String(head[c]).trim() });
    const wk = games['2-' + b.week] || [];
    for (let r = b.header + 1; r < rows.length; r++) {
      const row = rows[r];
      if (norm_(row[0]) === 'away' || /^week/i.test(String(row[0]).trim()) || /^(week|total)$/i.test(String(row[2]).trim())) break;
      const a = teamAbbr_(row[0]), h = teamAbbr_(row[1]);
      if (!a || !h) continue;
      const g = wk.find((x) => (x.a.ab === a && x.h.ab === h) || (x.a.ab === h && x.h.ab === a));
      if (!g) { skipped.push('Week ' + b.week + ': no ESPN game for ' + row[0] + ' @ ' + row[1]); continue; }
      players.forEach((p) => {
        const txt = String(row[p.c] || '').trim();
        if (!txt) return;
        const team = teamAbbr_(txt, [g.a.ab, g.h.ab]);
        if (!team) { skipped.push('Week ' + b.week + ' ' + p.name + ': "' + txt + '"'); return; }
        if (have[g.id + '|' + p.name]) return;
        have[g.id + '|' + p.name] = true;
        out.push([season, 2, b.week, g.id, p.name, team, stamp, 'sheet']);
      });
    }
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, 8).setValues(out);
  console.log('Imported ' + out.length + ' picks. Skipped ' + skipped.length + ':\n' + skipped.join('\n'));
  return { imported: out.length, skipped };
}

/** Run once from the editor to grant permissions and create the tabs. */
function authorize() {
  ensureSetup_();
  if (!readPicks_().length) importFromSheet(); // first run, or an earlier import failed
  Logger.log('Current week: ' + JSON.stringify(currentWeek_()));
  Logger.log('Players: ' + getPlayers_().map((p) => p.name + (p.email ? ' (' + p.email + ')' : '')).join(', '));
}

/** Clears cached ESPN data (finished weeks too). Run from the editor if a score looks stale. */
function clearCache() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).forEach((k) => { if (/^wk_/.test(k)) props.deleteProperty(k); });
  CacheService.getScriptCache().remove('curWeek');
}
