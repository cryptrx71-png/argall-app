// src/api.js — HTTP client que reemplaza window.storage
// Toda la comunicación con el backend pasa por aquí

const BASE = import.meta.env.DEV ? 'http://localhost:3001' : '';

// Token management (localStorage está disponible fuera del artefacto)
export const Token = {
  get:    ()    => localStorage.getItem('argall_token'),
  set:    (t)   => localStorage.setItem('argall_token', t),
  clear:  ()    => localStorage.removeItem('argall_token'),
};

// Base fetch wrapper
async function req(method, url, body) {
  const headers = { 'Content-Type': 'application/json' };
  const token = Token.get();
  if (token) headers['Authorization'] = `Bearer ${token}`;

  const res = await fetch(`${BASE}${url}`, {
    method,
    headers,
    body: body ? JSON.stringify(body) : undefined,
  });

  if (res.status === 401) {
    Token.clear();
    window.location.reload(); // force re-login
    return;
  }

  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || `Error ${res.status}`);
  return data;
}

// ── Auth ──────────────────────────────────────────────────────────────────
export const Auth = {
  async login(username, password) {
    const data = await req('POST', '/api/auth/login', { username, password });
    Token.set(data.token);
    return data.user;
  },
  async me() {
    if (!Token.get()) return null;
    try { return await req('GET', '/api/auth/me'); }
    catch { Token.clear(); return null; }
  },
  logout() {
    Token.clear();
  },
};

// ── Users ─────────────────────────────────────────────────────────────────
export const UsersAPI = {
  getAll:          ()           => req('GET',    '/api/users'),
  create:          (data)       => req('POST',   '/api/users', data),
  update:          (username, d)=> req('PUT',    `/api/users/${username}`, d),
  delete:          (username)   => req('DELETE', `/api/users/${username}`),
};

// ── Stats ─────────────────────────────────────────────────────────────────
export const StatsAPI = {
  getAll:          ()           => req('GET',  '/api/stats'),
  get:             (username)   => req('GET',  `/api/stats/${username}`),
  updateExcel:     (username, d)=> req('POST', `/api/stats/${username}/excel`, d),
};
