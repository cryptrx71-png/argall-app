# Argall — Business Analytics Platform

Sistema de analytics para negocios. Backend real con Express + SQLite, frontend React + Vite.

---

## Requisitos

- **Node.js 18+** → https://nodejs.org
- **npm** (viene con Node.js)

Verifica que los tienes:
```bash
node --version   # debe ser v18 o superior
npm --version
```

---

## Instalación (primera vez)

```bash
# 1. Entra a la carpeta del proyecto
cd argall-app

# 2. Instala todas las dependencias
npm install

# 3. Crea tu archivo de configuración
cp .env.example .env
```

Abre `.env` y **cambia el `JWT_SECRET`** por una cadena larga aleatoria:
```env
PORT=3001
JWT_SECRET=pon-aqui-algo-largo-y-aleatorio-como-esto-abc123xyz789
```

---

## Desarrollo (en tu PC)

Necesitas **dos terminales**:

**Terminal 1 — Backend:**
```bash
node server.js
```

**Terminal 2 — Frontend:**
```bash
npx vite --port 5173
```

O todo junto con un solo comando:
```bash
npm run dev
```

Abre tu navegador en **http://localhost:5173**

**Credenciales por defecto:**
- Usuario: `admin`
- Contraseña: `admin`

> ⚠️ Cambia la contraseña del admin desde el panel antes de hostear.

---

## Build para producción

```bash
# Compila el frontend
npm run build

# Inicia el servidor (sirve frontend + API juntos)
NODE_ENV=production npm start
```

La app estará en **http://localhost:3001**

---

## Hostear online — Opciones

### Opción A: Railway (recomendado, gratis)

1. Crea cuenta en https://railway.app
2. Nuevo proyecto → "Deploy from GitHub"
3. Sube este proyecto a un repo de GitHub
4. Railway detecta Node.js automáticamente
5. Agrega las variables de entorno en el panel:
   - `NODE_ENV=production`
   - `JWT_SECRET=tu-secret-largo`
   - `PORT=3001`
6. En "Build Command": `npm install && npm run build`
7. En "Start Command": `node server.js`

### Opción B: Render (gratis con limitaciones)

1. Crea cuenta en https://render.com
2. New → Web Service → conecta tu repo
3. Build Command: `npm install && npm run build`
4. Start Command: `node server.js`
5. Agrega variables de entorno igual que Railway

### Opción C: VPS propio (DigitalOcean, Contabo, etc.)

```bash
# En el servidor
git clone tu-repo argall-app
cd argall-app
npm install
npm run build

# Instala PM2 para que corra siempre
npm install -g pm2
NODE_ENV=production JWT_SECRET=tu-secret pm2 start server.js --name argall
pm2 save
pm2 startup
```

Para acceder por dominio/IP sin el puerto, usa Nginx como reverse proxy:

```nginx
server {
    listen 80;
    server_name tu-dominio.com;

    location / {
        proxy_pass http://localhost:3001;
        proxy_http_version 1.1;
        proxy_set_header Upgrade $http_upgrade;
        proxy_set_header Connection 'upgrade';
        proxy_set_header Host $host;
        proxy_cache_bypass $http_upgrade;
    }
}
```

---

## Estructura del proyecto

```
argall-app/
├── server.js          ← Backend Express (API REST)
├── database.js        ← SQLite, tablas y helpers
├── argall.db          ← Base de datos (se crea sola)
├── .env               ← Variables de entorno (NO subir a git)
├── .env.example       ← Plantilla de variables
├── package.json       ← Dependencias
├── vite.config.js     ← Config del frontend
├── index.html         ← Entrada de Vite
└── src/
    ├── main.jsx       ← Entry point React
    ├── App.jsx        ← Toda la UI
    └── api.js         ← Cliente HTTP (habla con el backend)
```

---

## API Reference

| Método | Ruta | Descripción | Auth |
|--------|------|-------------|------|
| POST | `/api/auth/login` | Login, retorna JWT | ❌ |
| GET | `/api/auth/me` | Verifica token | ✅ |
| GET | `/api/users` | Lista usuarios | Admin |
| POST | `/api/users` | Crear usuario | Admin |
| PUT | `/api/users/:username` | Editar usuario | Admin |
| DELETE | `/api/users/:username` | Eliminar usuario | Admin |
| GET | `/api/stats` | Stats de todos | Admin |
| GET | `/api/stats/:username` | Stats de un usuario | ✅ |
| POST | `/api/stats/:username/excel` | Actualizar stats de negocio | ✅ |

---

## Seguridad antes de hostear

- [ ] Cambiar contraseña de `admin` desde el panel
- [ ] Cambiar `JWT_SECRET` en `.env` por algo aleatorio largo
- [ ] Agregar `.env` y `argall.db` a `.gitignore` si usas git
- [ ] Usar HTTPS (Railway/Render lo dan automático)

---

## Base de datos

SQLite, archivo local `argall.db`. Se crea automáticamente al primer inicio.

Para hacer backup simplemente copia el archivo `argall.db`.

Para ver los datos directamente puedes usar [DB Browser for SQLite](https://sqlitebrowser.org/) (gratis).

---

## Problemas comunes

**`better-sqlite3` falla al instalar:**
```bash
npm install --build-from-source better-sqlite3
```
Necesitas Python y build tools. En Windows instala "Windows Build Tools":
```bash
npm install -g windows-build-tools
```

**Puerto 3001 ocupado:**
Cambia `PORT=3002` en `.env`

**El frontend no conecta con el backend en desarrollo:**
Verifica que ambos estén corriendo y que `vite.config.js` tenga el proxy apuntando al puerto correcto.
