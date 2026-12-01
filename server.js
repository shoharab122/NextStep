require('dotenv').config();
const express = require('express');
const path = require('path');
const cors = require('cors');
const compression = require('compression');
const apiRoutes = require('./routes/api');

const app = express();
const PORT = process.env.PORT || 3001;
const PUBLIC_DIR = path.join(__dirname, 'routes', 'public');

// ---------------------------------------------------------------------------
// Proxy / basics
// ---------------------------------------------------------------------------
// Hosting platforms (Render, Railway, Heroku, Nginx...) sit behind a proxy.
// This makes req.ip the real visitor IP (so the per-IP rate limits work per
// visitor) and lets Express see https correctly.
app.set('trust proxy', 1);
app.disable('x-powered-by');

// ---------------------------------------------------------------------------
// One address for the whole site: nextstep-immigration.com -> www.
// (Good for Google: no duplicate site.) Change/disable with CANONICAL_HOST.
// ---------------------------------------------------------------------------
const CANONICAL_HOST = (process.env.CANONICAL_HOST || 'www.nextstep-immigration.com').toLowerCase();
const APEX_HOST = CANONICAL_HOST.replace(/^www\./, '');
app.use((req, res, next) => {
  const host = String(req.headers.host || '').toLowerCase().split(':')[0];
  if (CANONICAL_HOST !== 'off' && host === APEX_HOST && APEX_HOST !== CANONICAL_HOST) {
    return res.redirect(req.method === 'GET' || req.method === 'HEAD' ? 301 : 308, `https://${CANONICAL_HOST}${req.originalUrl}`);
  }
  next();
});

// ---------------------------------------------------------------------------
// Security headers (no visual/behaviour change for visitors)
// ---------------------------------------------------------------------------
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'SAMEORIGIN');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  res.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=(), payment=(), usb=()');
  // Google Sign-In opens a popup, so "allow-popups" is required.
  res.setHeader('Cross-Origin-Opener-Policy', 'same-origin-allow-popups');
  // Blocks clickjacking, plugin/Flash injection and <base>/form hijacking.
  // (Inline scripts stay allowed because the pages are built with them.)
  res.setHeader('Content-Security-Policy', "frame-ancestors 'self'; object-src 'none'; base-uri 'self'; form-action 'self'" + (req.secure ? '; upgrade-insecure-requests' : ''));
  if (req.secure) {
    res.setHeader('Strict-Transport-Security', 'max-age=31536000; includeSubDomains');
  }
  next();
});

// gzip every text response (HTML, CSS, JS, JSON, SVG).
app.use(compression({ threshold: 1024 }));

// ---------------------------------------------------------------------------
// CORS: only your own website may call the API from a browser.
// Add extra origins (comma separated) with ALLOWED_ORIGINS in .env.
// ---------------------------------------------------------------------------
const allowedOrigins = new Set([
  'https://www.nextstep-immigration.com',
  'https://nextstep-immigration.com',
  ...String(process.env.ALLOWED_ORIGINS || '').split(',').map((s) => s.trim().replace(/\/+$/, '')).filter(Boolean),
]);
app.use(cors({
  origin(origin, cb) {
    // No Origin header = same-site navigation, server-to-server, curl, etc.
    if (!origin) return cb(null, true);
    if (allowedOrigins.has(origin)) return cb(null, true);
    if (process.env.NODE_ENV !== 'production' && /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(origin)) return cb(null, true);
    return cb(null, false); // no CORS headers -> the browser blocks the foreign site
  },
}));

app.use(express.json({ limit: '200kb' }));
app.use(express.urlencoded({ extended: true, limit: '200kb' }));

// HTML must always be revalidated (so edits show up immediately), while
// images/fonts/css/js can be cached by the browser. ETags make repeat visits
// return a tiny "304 Not Modified" instead of the whole file.
function setStaticCacheHeaders(res, filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.html') {
    res.setHeader('Cache-Control', 'no-cache');
  } else if (['.jpg', '.jpeg', '.png', '.webp', '.gif', '.svg', '.ico', '.avif', '.woff', '.woff2', '.ttf'].includes(ext)) {
    res.setHeader('Cache-Control', 'public, max-age=2592000, stale-while-revalidate=86400'); // 30 days
  } else if (['.css', '.js'].includes(ext)) {
    res.setHeader('Cache-Control', 'public, max-age=86400, stale-while-revalidate=604800'); // 1 day
  } else if (['.xml', '.txt'].includes(ext)) {
    res.setHeader('Cache-Control', 'public, max-age=3600');
  }
}

// Serve static site (index.html, about.html, contact.html, admin.html, css/js)
app.use(express.static(PUBLIC_DIR, {
  etag: true,
  lastModified: true,
  dotfiles: 'ignore',
  setHeaders: setStaticCacheHeaders,
}));

// API routes (contact form, student applications, admin auth & dashboard, export)
app.use('/api', apiRoutes);

// Unknown API paths get a clean JSON 404.
app.use('/api', (req, res) => res.status(404).json({ error: 'Not found.' }));

// Fallback routes for direct page loads
function sendPage(file) {
  return (req, res) => {
    res.setHeader('Cache-Control', 'no-cache');
    res.sendFile(path.join(PUBLIC_DIR, file));
  };
}
app.get('/', sendPage('index.html'));
app.get('/about', sendPage('about.html'));
app.get('/contact', sendPage('contact.html'));
app.get('/admin', sendPage('admin.html'));
app.get('/employee', sendPage('employee.html'));

// Never leak stack traces / file paths to visitors.
app.use((err, req, res, next) => {
  if (res.headersSent) return next(err);
  const status = err.status || err.statusCode || 500;
  if (status >= 500) console.error('Unhandled error:', err.message);
  const message = status === 400 ? 'Invalid request.' : status === 413 ? 'Request is too large.' : status < 500 ? 'Request could not be processed.' : 'Something went wrong. Please try again later.';
  res.status(status).json({ error: message });
});

const server = app.listen(PORT, () => {
  console.log(`NextStep Immigration server running at http://localhost:${PORT}`);
});

// Reuse TCP connections between requests (must be longer than the proxy's
// idle timeout, otherwise the proxy occasionally sees a closed socket).
server.keepAliveTimeout = 65 * 1000;
server.headersTimeout = 66 * 1000;