// server.js — Argall backend (Express + SQLite)
require('dotenv').config();
const express = require('express');
const jwt     = require('jsonwebtoken');
const bcrypt  = require('bcryptjs');
const cors    = require('cors');
const path    = require('path');
const { Users, Stats } = require('./database');

const app        = express();
const PORT       = process.env.PORT || 3001;
const JWT_SECRET = process.env.JWT_SECRET || 'argall-dev-secret-CHANGE-IN-PRODUCTION';
const isProd     = process.env.NODE_ENV === 'production';

// ── Middleware ────────────────────────────────────────────────────────────
app.use(cors({ origin: isProd ? false : 'http://localhost:5173' }));
app.use(express.json({ limit: '2mb' }));

// Serve React build in production
if (isProd) {
  app.use(express.static(path.join(__dirname, 'dist')));
}

// ── Auth helpers ──────────────────────────────────────────────────────────
const signToken = (user) =>
  jwt.sign({ username: user.username, role: user.role }, JWT_SECRET, { expiresIn: '7d' });

const authMiddleware = (req, res, next) => {
  const header = req.headers.authorization;
  if (!header) return res.status(401).json({ error: 'Sin token de autenticación' });
  try {
    req.user = jwt.verify(header.split(' ')[1], JWT_SECRET);
    next();
  } catch {
    res.status(401).json({ error: 'Token inválido o expirado' });
  }
};

const adminOnly = (req, res, next) => {
  if (req.user?.role !== 'admin') return res.status(403).json({ error: 'Solo administradores' });
  next();
};

// ── Routes: Auth ──────────────────────────────────────────────────────────

// POST /api/auth/login
app.post('/api/auth/login', (req, res) => {
  const { username, password } = req.body;
  if (!username || !password)
    return res.status(400).json({ error: 'Usuario y contraseña requeridos' });

  const user = Users.getByUsername(username?.trim());
  if (!user || !user.active)
    return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });

  const valid = bcrypt.compareSync(password, user.password_hash);
  if (!valid)
    return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });

  Stats.trackLogin(user.username);
  const token = signToken(user);
  res.json({ token, user: { username: user.username, role: user.role, active: user.active } });
});

// GET /api/auth/me  — verify token and return current user
app.get('/api/auth/me', authMiddleware, (req, res) => {
  const user = Users.getByUsername(req.user.username);
  if (!user || !user.active) return res.status(401).json({ error: 'Sesión inválida' });
  res.json({ username: user.username, role: user.role, active: user.active });
});

// ── Routes: Users (admin only) ────────────────────────────────────────────

// GET /api/users
app.get('/api/users', authMiddleware, adminOnly, (req, res) => {
  res.json(Users.getAll());
});

// POST /api/users — create user
app.post('/api/users', authMiddleware, adminOnly, (req, res) => {
  const { username, password, role = 'user', active = true } = req.body;
  if (!username?.trim() || !password)
    return res.status(400).json({ error: 'Usuario y contraseña requeridos' });

  const exists = Users.getByUsername(username.trim());
  if (exists) return res.status(409).json({ error: 'Ese usuario ya existe' });

  const passwordHash = bcrypt.hashSync(password, 10);
  Users.create({ username: username.trim(), passwordHash, role });

  // Set active state if false
  if (!active) Users.update(username.trim(), { active: false });

  res.status(201).json({ ok: true });
});

// PUT /api/users/:username — update user
app.put('/api/users/:username', authMiddleware, adminOnly, (req, res) => {
  const { username } = req.params;
  const { password, role, active } = req.body;

  // Prevent deleting admin role from last admin
  if (username === 'admin' && role && role !== 'admin')
    return res.status(400).json({ error: 'No se puede cambiar el rol del admin principal' });

  const updates = {};
  if (password) updates.passwordHash = bcrypt.hashSync(password, 10);
  if (role !== undefined) updates.role = role;
  if (active !== undefined) updates.active = active;

  Users.update(username, updates);
  res.json({ ok: true });
});

// DELETE /api/users/:username — delete user
app.delete('/api/users/:username', authMiddleware, adminOnly, (req, res) => {
  const { username } = req.params;
  if (username === 'admin') return res.status(400).json({ error: 'No se puede eliminar al admin principal' });
  if (username === req.user.username) return res.status(400).json({ error: 'No puedes eliminarte a ti mismo' });
  Users.delete(username);
  res.json({ ok: true });
});

// ── Routes: Stats ─────────────────────────────────────────────────────────

// GET /api/stats — all stats (admin only)
app.get('/api/stats', authMiddleware, adminOnly, (req, res) => {
  res.json(Stats.getAll());
});

// GET /api/stats/:username — own stats or admin
app.get('/api/stats/:username', authMiddleware, (req, res) => {
  if (req.user.role !== 'admin' && req.user.username !== req.params.username)
    return res.status(403).json({ error: 'Sin permiso' });
  const st = Stats.get(req.params.username);
  res.json(st || {});
});

// POST /api/stats/:username/excel — update business stats after Excel load
app.post('/api/stats/:username/excel', authMiddleware, (req, res) => {
  if (req.user.role !== 'admin' && req.user.username !== req.params.username)
    return res.status(403).json({ error: 'Sin permiso' });
  Stats.updateBusiness(req.params.username, req.body);
  res.json({ ok: true });
});

// ── Catch-all for React Router (prod) ────────────────────────────────────
if (isProd) {
  app.get('*', (req, res) => {
    res.sendFile(path.join(__dirname, 'dist', 'index.html'));
  });
}

// ── Start ─────────────────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`🚀 Argall corriendo en http://localhost:${PORT}`);
  if (!isProd) console.log('   Frontend en http://localhost:5173 (npm run dev)');
  if (JWT_SECRET === 'argall-dev-secret-CHANGE-IN-PRODUCTION')
    console.warn('⚠️  Cambia JWT_SECRET en .env antes de hostear en producción!');
});
