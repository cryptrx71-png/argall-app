// database.js — Pure JSON database, no native modules needed
// Data is stored in ./data/users.json and ./data/stats.json
const fs   = require('fs');
const path = require('path');
const bcrypt = require('bcryptjs');

const DATA_DIR   = process.env.DATA_DIR || path.join(__dirname, 'data');
const USERS_FILE = path.join(DATA_DIR, 'users.json');
const STATS_FILE = path.join(DATA_DIR, 'stats.json');

// ── Setup: create data folder if it doesn't exist ────────────────
if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

function readFile(file, fallback) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8')); }
  catch { return fallback; }
}
function writeFile(file, data) {
  fs.writeFileSync(file, JSON.stringify(data, null, 2), 'utf8');
}

// ── Seed default admin ────────────────────────────────────────────
const initUsers = readFile(USERS_FILE, null);
if (!initUsers) {
  const hash = bcrypt.hashSync('admin', 10);
  writeFile(USERS_FILE, [
    { id:1, username:'admin', password_hash:hash, role:'admin', active:1, created_at:Date.now() }
  ]);
  writeFile(STATS_FILE, {
    admin: defaultStats()
  });
  console.log('✅ Usuario admin creado (admin / admin) — cambia la contraseña en producción');
}

function defaultStats() {
  return {
    total_logins:0, last_login:null, login_history:[],
    business_name:null, excel_name:null, periods_analyzed:0,
    last_margen:0, last_ventas:0, total_ventas_acum:0,
    best_util:0, partners:[], first_period:null, last_period:null, last_analysis:null
  };
}

// ── Users ─────────────────────────────────────────────────────────
const Users = {
  _read() { return readFile(USERS_FILE, []); },
  _write(data) { writeFile(USERS_FILE, data); },

  getAll() {
    return this._read().map(({ password_hash, ...u }) => u);
  },
  getByUsername(username) {
    return this._read().find(u => u.username === username) || null;
  },
  create({ username, passwordHash, role = 'user', active = true }) {
    const users = this._read();
    const id    = (users.reduce((m, u) => Math.max(m, u.id), 0)) + 1;
    users.push({ id, username, password_hash:passwordHash, role, active:active?1:0, created_at:Date.now() });
    this._write(users);
    // init stats for new user
    const stats = readFile(STATS_FILE, {});
    if (!stats[username]) stats[username] = defaultStats();
    writeFile(STATS_FILE, stats);
  },
  update(username, { passwordHash, role, active }) {
    const users = this._read();
    const idx   = users.findIndex(u => u.username === username);
    if (idx < 0) return;
    if (passwordHash !== undefined) users[idx].password_hash = passwordHash;
    if (role         !== undefined) users[idx].role          = role;
    if (active       !== undefined) users[idx].active        = active ? 1 : 0;
    this._write(users);
  },
  delete(username) {
    const users = this._read().filter(u => u.username !== username);
    this._write(users);
    const stats = readFile(STATS_FILE, {});
    delete stats[username];
    writeFile(STATS_FILE, stats);
  },
};

// ── Stats ─────────────────────────────────────────────────────────
const Stats = {
  _read()      { return readFile(STATS_FILE, {}); },
  _write(data) { writeFile(STATS_FILE, data); },

  get(username) {
    const all = this._read();
    return all[username] || defaultStats();
  },
  getAll() {
    const all   = this._read();
    const users = readFile(USERS_FILE, []);
    return users.map(u => ({ username: u.username, ...(all[u.username] || defaultStats()) }));
  },
  trackLogin(username) {
    const all   = this._read();
    const st    = all[username] || defaultStats();
    const today = new Date().toISOString().slice(0, 10);
    const hist  = st.login_history || [];
    const entry = hist.find(h => h.date === today);
    if (entry) entry.count++;
    else hist.unshift({ date: today, count: 1 });
    st.login_history = hist.slice(0, 60);
    st.total_logins  = (st.total_logins || 0) + 1;
    st.last_login    = Date.now();
    all[username] = st;
    this._write(all);
  },
  updateBusiness(username, data) {
    const all = this._read();
    const st  = all[username] || defaultStats();
    Object.assign(st, {
      business_name:     data.businessName,
      excel_name:        data.excelName,
      periods_analyzed:  data.periodsAnalyzed,
      last_margen:       data.lastMargen,
      last_ventas:       data.lastVentas,
      total_ventas_acum: data.totalVentasAcum,
      best_util:         data.bestUtil,
      partners:          data.partners || [],
      first_period:      data.firstPeriod,
      last_period:       data.lastPeriod,
      last_analysis:     Date.now(),
    });
    all[username] = st;
    this._write(all);
  },
};

module.exports = { Users, Stats };
