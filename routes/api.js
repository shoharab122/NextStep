const express = require('express');
const { Pool } = require('pg');
const nodemailer = require('nodemailer');
const jwt = require('jsonwebtoken');
const bcrypt = require('bcryptjs');
const { OAuth2Client } = require('google-auth-library');
const multer = require('multer');
const { CloudinaryStorage } = require('multer-storage-cloudinary');
const cloudinary = require('cloudinary').v2;
const ExcelJS = require('exceljs');
const crypto = require('crypto');
// svg-captcha (npm i svg-captcha) draws the word as vector outlines. It is
// optional: if it isn't installed the server still starts and uses a built-in
// fallback drawing, so the login page never breaks.
let svgCaptcha = null;
try { svgCaptcha = require('svg-captcha'); }
catch (e) { console.warn('[captcha] svg-captcha not installed - using built-in fallback. Run: npm install svg-captcha'); }

const router = express.Router();

// Perf: whenever an admin successfully changes anything, drop the public
// cache so the website reflects it on the very next page load.
router.use((req, res, next) => {
  if (req.path.startsWith('/admin') || req.path.startsWith('/auth') || req.path.startsWith('/messages')) {
    res.set('Cache-Control', 'no-store');
  }
  if (req.method !== 'GET' && req.path.startsWith('/admin')) {
    res.on('finish', () => {
      if (res.statusCode < 400) publicCache.clear();
    });
  }
  next();
});

// ---------------------------------------------------------------------------
// Single shared PostgreSQL pool for the whole app (server.js reuses this —
// no more duplicate Pool instances).
// ---------------------------------------------------------------------------
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: process.env.DATABASE_URL && process.env.DATABASE_URL.includes('localhost')
    ? false
    : { rejectUnauthorized: false },
  // Perf: keep a small set of warm connections ready instead of reconnecting.
  max: Number(process.env.PG_POOL_MAX) || 10,
  idleTimeoutMillis: 30000,
  connectionTimeoutMillis: 10000,
  keepAlive: true,
});
// An idle client error (e.g. the DB restarts) must never crash the server.
pool.on('error', (err) => console.error('PostgreSQL pool error:', err.message));

// ---------------------------------------------------------------------------
// Perf: tiny in-memory cache for the PUBLIC read-only endpoints the homepage
// calls on every visit (events, destinations, success stories, settings, job
// posts). Saves a database round-trip per visitor. Any successful admin
// change clears it instantly, and entries expire after 60s anyway, so the
// public site never shows stale content for long.
// ---------------------------------------------------------------------------
const PUBLIC_CACHE_TTL_MS = 60 * 1000;
const publicCache = new Map(); // key -> { exp, data }

async function cachedPublic(key, loader) {
  const hit = publicCache.get(key);
  if (hit && hit.exp > Date.now()) return hit.data;
  const data = await loader();
  publicCache.set(key, { exp: Date.now() + PUBLIC_CACHE_TTL_MS, data });
  return data;
}

// ---------------------------------------------------------------------------
// Cloudinary + multer (certificate uploads)
// ---------------------------------------------------------------------------
cloudinary.config({
  cloud_name: process.env.CLOUDINARY_CLOUD_NAME,
  api_key: process.env.CLOUDINARY_API_KEY,
  api_secret: process.env.CLOUDINARY_API_SECRET,
});

const storage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-applications',
    resource_type: 'auto', // allows PDFs as well as images
    allowed_formats: ['jpg', 'jpeg', 'png', 'pdf'],
  },
});

const upload = multer({
  storage,
  limits: { fileSize: 5 * 1024 * 1024 }, // 5MB, matches the frontend hint
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'application/pdf'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or PDF files are allowed.'), ok);
  },
});

const certificateUpload = upload.fields([
  { name: 'ssc_certificate', maxCount: 1 },
  { name: 'hsc_certificate', maxCount: 1 },
  { name: 'honours_certificate', maxCount: 1 },
  { name: 'masters_certificate', maxCount: 1 },
  { name: 'ielts_certificate', maxCount: 1 },
]);

// Separate storage/upload config for event banner images (own Cloudinary folder).
const eventImageStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-events',
    resource_type: 'image',
    allowed_formats: ['jpg', 'jpeg', 'png', 'webp'],
  },
});

const eventImageUpload = multer({
  storage: eventImageStorage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'image/webp'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or WEBP images are allowed.'), ok);
  },
}).single('image');

// Separate storage/upload config for destination photos (own Cloudinary folder).
const destinationImageStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-destinations',
    resource_type: 'image',
    allowed_formats: ['jpg', 'jpeg', 'png', 'webp'],
  },
});

const destinationImageUpload = multer({
  storage: destinationImageStorage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'image/webp'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or WEBP images are allowed.'), ok);
  },
}).single('image');

// Separate storage/upload config for success-story photos (own Cloudinary folder).
const successStoryImageStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-success-stories',
    resource_type: 'image',
    allowed_formats: ['jpg', 'jpeg', 'png', 'webp'],
  },
});

const successStoryImageUpload = multer({
  storage: successStoryImageStorage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'image/webp'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or WEBP images are allowed.'), ok);
  },
}).single('image');

// Separate storage/upload config for jobseeker resumes (own Cloudinary folder).
const resumeStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-resumes',
    resource_type: 'auto', // PDFs and Word docs
    allowed_formats: ['pdf', 'doc', 'docx'],
  },
});

const resumeUpload = multer({
  storage: resumeStorage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = [
      'application/pdf',
      'application/msword',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    ].includes(file.mimetype);
    cb(ok ? null : new Error('Only PDF, DOC, or DOCX files are allowed.'), ok);
  },
}).single('resume');

// Separate storage/upload config for customer profile photos (own Cloudinary folder).
const avatarStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-avatars',
    resource_type: 'image',
    allowed_formats: ['jpg', 'jpeg', 'png', 'webp'],
  },
});

const avatarUpload = multer({
  storage: avatarStorage,
  limits: { fileSize: 3 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'image/webp'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or WEBP images are allowed.'), ok);
  },
}).single('avatar');

// Separate storage/upload config for the "Study in Italy" popup flyer (own Cloudinary folder).
const studyPromoImageStorage = new CloudinaryStorage({
  cloudinary,
  params: {
    folder: 'nextstep-study-promo',
    resource_type: 'image',
    allowed_formats: ['jpg', 'jpeg', 'png', 'webp'],
    // Generate a safe public_id ourselves — filenames with spaces or special
    // characters (e.g. "Popup Italy image.png") can otherwise make Cloudinary
    // throw a pattern-matching error when it tries to derive one automatically.
    public_id: (req, file) => `study-promo-${Date.now()}`,
  },
});

const studyPromoImageUpload = multer({
  storage: studyPromoImageStorage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = ['image/jpeg', 'image/png', 'image/webp'].includes(file.mimetype);
    cb(ok ? null : new Error('Only JPG, PNG, or WEBP images are allowed.'), ok);
  },
}).single('image');


(async () => {
  try {
    await pool.query(`
      CREATE TABLE IF NOT EXISTS contacts (
        id SERIAL PRIMARY KEY,
        name TEXT NOT NULL,
        email TEXT NOT NULL,
        phone TEXT,
        message TEXT,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS student_applications (
        id SERIAL PRIMARY KEY,
        full_name TEXT NOT NULL,
        email TEXT NOT NULL,
        phone TEXT,
        ssc_board TEXT,
        ssc_year INTEGER,
        ssc_gpa NUMERIC(3,2),
        ssc_certificate_url TEXT,
        hsc_board TEXT,
        hsc_year INTEGER,
        hsc_gpa NUMERIC(3,2),
        hsc_certificate_url TEXT,
        honours_subject TEXT,
        honours_institution TEXT,
        honours_result TEXT,
        honours_year INTEGER,
        honours_certificate_url TEXT,
        masters_subject TEXT,
        masters_institution TEXT,
        masters_result TEXT,
        masters_year INTEGER,
        masters_certificate_url TEXT,
        ielts_score TEXT,
        ielts_test_date DATE,
        ielts_certificate_url TEXT,
        status TEXT NOT NULL DEFAULT 'pending',
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    // Safe migration for databases that already had student_applications
    // before the IELTS fields were introduced.
    await pool.query(`
      ALTER TABLE student_applications
        ADD COLUMN IF NOT EXISTS ielts_score TEXT,
        ADD COLUMN IF NOT EXISTS ielts_test_date DATE,
        ADD COLUMN IF NOT EXISTS ielts_certificate_url TEXT;
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS events (
        id SERIAL PRIMARY KEY,
        title TEXT NOT NULL,
        subtitle TEXT,
        description TEXT,
        location TEXT,
        event_date DATE,
        event_time TEXT,
        image_url TEXT,
        badge_label TEXT,
        cta_label TEXT DEFAULT 'Learn more',
        cta_link TEXT,
        is_active BOOLEAN NOT NULL DEFAULT true,
        display_order INTEGER NOT NULL DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS destinations (
        id SERIAL PRIMARY KEY,
        country TEXT NOT NULL,
        flag_emoji TEXT,
        title TEXT NOT NULL,
        description TEXT,
        rating NUMERIC(2,1),
        image_url TEXT,
        cta_label TEXT DEFAULT 'View tour',
        cta_link TEXT,
        is_active BOOLEAN NOT NULL DEFAULT true,
        display_order INTEGER NOT NULL DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS success_stories (
        id SERIAL PRIMARY KEY,
        client_name TEXT NOT NULL,
        destination TEXT,
        visa_type TEXT,
        title TEXT NOT NULL,
        story TEXT,
        image_url TEXT,
        is_active BOOLEAN NOT NULL DEFAULT true,
        display_order INTEGER NOT NULL DEFAULT 0,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS site_settings (
        key TEXT PRIMARY KEY,
        value TEXT
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS invoices (
        id SERIAL PRIMARY KEY,
        invoice_number TEXT NOT NULL UNIQUE,
        invoice_date DATE NOT NULL DEFAULT CURRENT_DATE,
        due_date DATE,
        client_name TEXT NOT NULL,
        client_email TEXT,
        client_phone TEXT,
        client_address TEXT,
        items JSONB NOT NULL DEFAULT '[]',
        discount NUMERIC(12,2) NOT NULL DEFAULT 0,
        tax_percent NUMERIC(5,2) NOT NULL DEFAULT 0,
        currency TEXT NOT NULL DEFAULT 'BDT',
        notes TEXT,
        status TEXT NOT NULL DEFAULT 'unpaid',
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS expenses (
        id SERIAL PRIMARY KEY,
        title TEXT NOT NULL,
        category TEXT NOT NULL DEFAULT 'other',
        amount NUMERIC(12,2) NOT NULL CHECK (amount > 0),
        currency TEXT NOT NULL DEFAULT 'BDT',
        expense_date DATE NOT NULL DEFAULT CURRENT_DATE,
        paid_to TEXT,
        payment_method TEXT,
        notes TEXT,
        created_by TEXT,
        created_at TIMESTAMP DEFAULT NOW(),
        updated_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS jobseeker_applications (
        id SERIAL PRIMARY KEY,
        full_name TEXT NOT NULL,
        email TEXT NOT NULL,
        phone TEXT,
        country TEXT,
        field TEXT,
        experience_years INTEGER,
        message TEXT,
        resume_url TEXT,
        status TEXT NOT NULL DEFAULT 'pending',
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS employer_inquiries (
        id SERIAL PRIMARY KEY,
        company_name TEXT NOT NULL,
        contact_name TEXT NOT NULL,
        email TEXT NOT NULL,
        phone TEXT,
        industry TEXT,
        headcount INTEGER,
        message TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'pending',
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    await pool.query(`
      CREATE TABLE IF NOT EXISTS todos (
        id SERIAL PRIMARY KEY,
        title TEXT NOT NULL,
        description TEXT,
        assigned_to TEXT,
        priority TEXT NOT NULL DEFAULT 'medium',
        status TEXT NOT NULL DEFAULT 'pending',
        due_date DATE,
        created_by TEXT,
        created_at TIMESTAMP DEFAULT NOW(),
        updated_at TIMESTAMP DEFAULT NOW()
      );
    `);

    // -------------------------------------------------------------------
    // Customer accounts (jobseekers + employers who create a profile on
    // employee.html). Shared table, distinguished by `role`.
    // -------------------------------------------------------------------
    await pool.query(`
      CREATE TABLE IF NOT EXISTS users (
        id SERIAL PRIMARY KEY,
        role TEXT NOT NULL CHECK (role IN ('jobseeker','employer')),
        email TEXT NOT NULL UNIQUE,
        password_hash TEXT,
        google_id TEXT,
        full_name TEXT,
        phone TEXT,
        job_title TEXT,
        industries JSONB DEFAULT '[]',
        company_name TEXT,
        contact_name TEXT,
        headcount INTEGER,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    // Applications/inquiries submitted while logged in get linked back to
    // the account so a customer can see their own history on their profile.
    // Both stay nullable — applying WITHOUT an account still works fine.
    await pool.query(`
      ALTER TABLE jobseeker_applications
        ADD COLUMN IF NOT EXISTS user_id INTEGER REFERENCES users(id) ON DELETE SET NULL;
    `);
    await pool.query(`
      ALTER TABLE employer_inquiries
        ADD COLUMN IF NOT EXISTS user_id INTEGER REFERENCES users(id) ON DELETE SET NULL;
    `);

    // -------------------------------------------------------------------
    // Website job posts (public listings on the Staffing site). Visitors
    // apply WITHOUT logging in; applications land in jobseeker_applications
    // so they show up in the admin "Job Applications" panel.
    // -------------------------------------------------------------------
    await pool.query(`
      CREATE TABLE IF NOT EXISTS job_posts (
        id SERIAL PRIMARY KEY,
        title TEXT NOT NULL,
        location TEXT,
        job_type TEXT,
        salary TEXT,
        description TEXT,
        is_active BOOLEAN NOT NULL DEFAULT true,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);
    await pool.query(`
      ALTER TABLE jobseeker_applications
        ADD COLUMN IF NOT EXISTS job_post_id INTEGER REFERENCES job_posts(id) ON DELETE SET NULL;
    `);

    // -------------------------------------------------------------------
    // LinkedIn-style extras on the customer profile.
    // -------------------------------------------------------------------
    await pool.query(`
      ALTER TABLE users
        ADD COLUMN IF NOT EXISTS avatar_url TEXT,
        ADD COLUMN IF NOT EXISTS headline TEXT,
        ADD COLUMN IF NOT EXISTS bio TEXT,
        ADD COLUMN IF NOT EXISTS location TEXT,
        ADD COLUMN IF NOT EXISTS is_suspended BOOLEAN NOT NULL DEFAULT false;
    `);

    // Email verification. Accounts that existed before this feature are
    // marked verified once (they were created under the old rules); every
    // new password sign-up must confirm its email.
    await pool.query(`
      ALTER TABLE users
        ADD COLUMN IF NOT EXISTS email_verified BOOLEAN,
        ADD COLUMN IF NOT EXISTS email_verify_token_hash TEXT,
        ADD COLUMN IF NOT EXISTS email_verify_expires TIMESTAMP;
    `);
    await pool.query('UPDATE users SET email_verified = true WHERE email_verified IS NULL');
    await pool.query('ALTER TABLE users ALTER COLUMN email_verified SET DEFAULT false');

    // Direct messaging between a customer account and NSI staff/admin.
    await pool.query(`
      CREATE TABLE IF NOT EXISTS customer_messages (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        sender TEXT NOT NULL CHECK (sender IN ('customer','admin')),
        message TEXT NOT NULL,
        is_read BOOLEAN NOT NULL DEFAULT false,
        created_at TIMESTAMP DEFAULT NOW()
      );
    `);

    // -------------------------------------------------------------------
    // Perf: indexes for the columns every list/filter/lookup uses. Safe to
    // run on every start (IF NOT EXISTS); they make admin lists, profile
    // pages and the messaging inbox fast as the tables grow.
    // -------------------------------------------------------------------
    const indexes = [
      'CREATE INDEX IF NOT EXISTS idx_contacts_created_at ON contacts (created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_student_apps_created_at ON student_applications (created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_student_apps_status ON student_applications (status)',
      'CREATE INDEX IF NOT EXISTS idx_jobseeker_apps_created_at ON jobseeker_applications (created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_jobseeker_apps_user_id ON jobseeker_applications (user_id)',
      'CREATE INDEX IF NOT EXISTS idx_jobseeker_apps_job_post_id ON jobseeker_applications (job_post_id)',
      'CREATE INDEX IF NOT EXISTS idx_employer_inq_created_at ON employer_inquiries (created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_employer_inq_user_id ON employer_inquiries (user_id)',
      'CREATE INDEX IF NOT EXISTS idx_users_google_id ON users (google_id)',
      'CREATE INDEX IF NOT EXISTS idx_users_email_lower ON users (LOWER(email))',
      'CREATE INDEX IF NOT EXISTS idx_users_verify_token ON users (email_verify_token_hash)',
      'CREATE INDEX IF NOT EXISTS idx_users_role_created ON users (role, created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_cust_msgs_user_id_id ON customer_messages (user_id, id)',
      'CREATE INDEX IF NOT EXISTS idx_cust_msgs_unread ON customer_messages (user_id, sender, is_read)',
      'CREATE INDEX IF NOT EXISTS idx_job_posts_active_created ON job_posts (is_active, created_at DESC)',
      'CREATE INDEX IF NOT EXISTS idx_expenses_date ON expenses (expense_date DESC, id DESC)',
      'CREATE INDEX IF NOT EXISTS idx_invoices_date ON invoices (invoice_date DESC, id DESC)',
    ];
    for (const sql of indexes) {
      try { await pool.query(sql); } catch (e) { console.warn('Index skipped:', e.message); }
    }

    console.log('Connected to PostgreSQL — contacts, student_applications, jobseeker_applications, employer_inquiries, users, customer_messages, events, destinations, site_settings, invoices & todos tables ready.');
  } catch (err) {
    console.error('Database connection/setup error:', err.message);
  }
})();

// ---------------------------------------------------------------------------
// Email transporter (used for contact form + optional application notices)
// ---------------------------------------------------------------------------
const transporter = nodemailer.createTransport({
  service: 'gmail',
  auth: {
    user: process.env.EMAIL_USER,
    pass: process.env.EMAIL_PASS
  }
});

// ---------------------------------------------------------------------------
// SECURITY HELPERS
// ---------------------------------------------------------------------------
const JWT_ALG = 'HS256';
const ADMIN_AUDIENCE = 'nsi-admin';
const CUSTOMER_AUDIENCE = 'nsi-customer';
const CUSTOMER_TOKEN_TTL = '30d';
const CUSTOMER_TOKEN_MAX_AGE_MS = 30 * 24 * 60 * 60 * 1000; // also caps old 365-day tokens
const MIN_PASSWORD_LENGTH = 8;
const PUBLIC_BASE_URL = (process.env.PUBLIC_BASE_URL || 'https://www.nextstep-immigration.com').replace(/\/+$/, '');

if (process.env.JWT_SECRET && process.env.JWT_SECRET.length < 32) {
  console.warn('[security] JWT_SECRET is shorter than 32 characters. Use a long random value, e.g.: node -e "console.log(require(\'crypto\').randomBytes(48).toString(\'hex\'))"');
}

// Email verification is enforced whenever the server can actually send email.
// Set REQUIRE_EMAIL_VERIFICATION=false to turn it off.
function emailVerificationRequired() {
  if (String(process.env.REQUIRE_EMAIL_VERIFICATION).toLowerCase() === 'false') return false;
  return Boolean(process.env.EMAIL_USER && process.env.EMAIL_PASS);
}

const EMAIL_RE = /^[^\s@<>()[\]\\,;:"]+@[^\s@<>()[\]\\,;:"]+\.[^\s@<>()[\]\\,;:"]{2,}$/;
function normalizeEmail(v) {
  return typeof v === 'string' ? v.trim().toLowerCase() : '';
}
function isValidEmail(v) {
  return typeof v === 'string' && v.length <= 254 && EMAIL_RE.test(v);
}
// Returns an error message if any field is longer than allowed, else null.
function tooLong(fields) {
  for (const [label, value, max] of fields) {
    if (value !== undefined && value !== null && String(value).length > max) {
      return `${label} is too long (max ${max} characters).`;
    }
  }
  return null;
}

function bearerToken(req) {
  const authHeader = req.headers.authorization || '';
  return authHeader.startsWith('Bearer ') ? authHeader.slice(7).trim() : null;
}

function signCustomerToken(user) {
  return jwt.sign(
    { id: user.id, role: user.role, email: user.email },
    process.env.JWT_SECRET,
    { algorithm: JWT_ALG, expiresIn: CUSTOMER_TOKEN_TTL, audience: CUSTOMER_AUDIENCE }
  );
}

// Verifies a customer token. Accepts tokens issued before this update (no
// audience) but never an admin token, and never anything older than 30 days.
function verifyCustomerToken(token) {
  const payload = jwt.verify(token, process.env.JWT_SECRET, { algorithms: [JWT_ALG] });
  if (payload.aud && payload.aud !== CUSTOMER_AUDIENCE) throw new Error('wrong audience');
  if (payload.role !== 'jobseeker' && payload.role !== 'employer') throw new Error('not a customer token');
  if (!Number.isInteger(payload.id)) throw new Error('bad subject');
  if (!payload.iat || payload.iat * 1000 < Date.now() - CUSTOMER_TOKEN_MAX_AGE_MS) throw new Error('token too old');
  return payload;
}

// Simple in-memory rate limiter (per process). `key` decides what is counted
// (IP by default). Old entries are cleaned up automatically.
function rateLimit({ windowMs, max, key, message }) {
  const hits = new Map();
  const MAX_KEYS = 50000;
  setInterval(() => {
    const cutoff = Date.now() - windowMs;
    for (const [k, arr] of hits) {
      const recent = arr.filter((t) => t > cutoff);
      if (recent.length) hits.set(k, recent); else hits.delete(k);
    }
  }, Math.min(windowMs, 5 * 60 * 1000)).unref();

  return (req, res, next) => {
    const k = (key ? key(req) : req.ip) || req.ip || 'unknown';
    const now = Date.now();
    const recent = (hits.get(k) || []).filter((t) => now - t < windowMs);
    if (recent.length >= max) {
      res.set('Retry-After', String(Math.ceil((recent[0] + windowMs - now) / 1000)));
      return res.status(429).json({ error: message || 'Too many requests. Please wait a few minutes and try again.' });
    }
    recent.push(now);
    hits.set(k, recent);
    if (hits.size > MAX_KEYS) hits.delete(hits.keys().next().value);
    next();
  };
}

const limitCaptcha       = rateLimit({ windowMs: 15 * 60 * 1000, max: 60 });
const limitAdminLogin    = rateLimit({ windowMs: 15 * 60 * 1000, max: 10, message: 'Too many login attempts. Please wait 15 minutes and try again.' });
const limitLoginByIp     = rateLimit({ windowMs: 15 * 60 * 1000, max: 20, message: 'Too many login attempts. Please wait 15 minutes and try again.' });
const limitLoginByEmail  = rateLimit({ windowMs: 15 * 60 * 1000, max: 8, key: (req) => 'e:' + normalizeEmail(req.body && req.body.email), message: 'Too many login attempts for this account. Please wait 15 minutes and try again.' });
const limitSignup        = rateLimit({ windowMs: 60 * 60 * 1000, max: 10, message: 'Too many sign-up attempts. Please try again later.' });
const limitGoogle        = rateLimit({ windowMs: 15 * 60 * 1000, max: 30 });
const limitResendVerify  = rateLimit({ windowMs: 60 * 60 * 1000, max: 5, message: 'Too many requests. Please check your inbox (and spam folder) or try again later.' });
const limitContact       = rateLimit({ windowMs: 10 * 60 * 1000, max: 6, message: 'Too many messages from this connection. Please try again later.' });
const limitApplications  = rateLimit({ windowMs: 60 * 60 * 1000, max: 8, message: 'Too many submissions from this connection. Please try again later.' });
const limitMessages      = rateLimit({ windowMs: 10 * 60 * 1000, max: 30, key: (req) => 'u:' + (req.user && req.user.id), message: 'You are sending messages too quickly. Please wait a moment.' });
const limitAvatar        = rateLimit({ windowMs: 60 * 60 * 1000, max: 10, key: (req) => 'u:' + (req.user && req.user.id), message: 'Too many photo uploads. Please try again later.' });

// --- Email verification -----------------------------------------------------
function hashToken(t) {
  return crypto.createHash('sha256').update(t).digest('hex');
}

async function sendVerificationEmail(user) {
  const token = crypto.randomBytes(32).toString('hex');
  await pool.query(
    `UPDATE users SET email_verify_token_hash = $1, email_verify_expires = NOW() + INTERVAL '24 hours' WHERE id = $2`,
    [hashToken(token), user.id]
  );
  const link = `${PUBLIC_BASE_URL}/api/auth/verify-email?token=${token}`;
  const name = user.full_name || user.contact_name || user.company_name || '';
  await transporter.sendMail({
    from: `"NextStep Immigration" <${process.env.EMAIL_USER}>`,
    to: user.email,
    subject: 'Confirm your email — NextStep Immigration',
    text: `Hi ${name},\n\nPlease confirm your email address to activate your NextStep Immigration account:\n\n${link}\n\nThis link is valid for 24 hours.\n\nIf you did not create this account, simply ignore this email — nothing will be activated.\n\nNextStep Immigration`,
  });
}

// ---------------------------------------------------------------------------
// Admin auth
//
// Set these in .env:
//   JWT_SECRET=<long random string, at least 32 characters>
//   ADMIN_USERNAME=youradmin
//   ADMIN_PASSWORD_HASH=<bcrypt hash — generate with the snippet below>
//
// To generate a hash, run this once locally:
//   node -e "console.log(require('bcryptjs').hashSync('your-password', 12))"
// and paste the output into ADMIN_PASSWORD_HASH.
// ---------------------------------------------------------------------------
function requireAdmin(req, res, next) {
  const token = bearerToken(req);
  if (!token) {
    return res.status(401).json({ error: 'Missing or invalid authorization header.' });
  }
  try {
    // Only tokens issued by /admin/login are accepted here — a customer
    // (jobseeker/employer) token is rejected even though it shares the secret.
    const payload = jwt.verify(token, process.env.JWT_SECRET, { algorithms: [JWT_ALG], audience: ADMIN_AUDIENCE });
    if (payload.role !== 'admin' || payload.username !== process.env.ADMIN_USERNAME) {
      throw new Error('not an admin token');
    }
    req.admin = payload;
    next();
  } catch (err) {
    return res.status(401).json({ error: 'Invalid or expired session. Please log in again.' });
  }
}

// ---- CAPTCHA (admin login) -------------------------------------------------
// A fresh image + code is generated every time /admin/captcha is called.
// The answer only ever lives on the server (the SVG is drawn as vector paths,
// so the text is NOT readable from the markup). Each captcha is single-use:
// it is deleted the moment a login attempt is made with it (pass OR fail), and
// it expires after 3 minutes.
const CAPTCHA_TTL_MS = 3 * 60 * 1000;
const CAPTCHA_MAX_STORED = 5000;
const captchaStore = new Map(); // id -> { answer, exp }

function pruneCaptchas() {
  const now = Date.now();
  for (const [id, c] of captchaStore) if (c.exp <= now) captchaStore.delete(id);
  // hard cap so a flood of /captcha calls can't exhaust memory
  while (captchaStore.size > CAPTCHA_MAX_STORED) {
    captchaStore.delete(captchaStore.keys().next().value);
  }
}
setInterval(pruneCaptchas, 60 * 1000).unref();

function verifyAndConsumeCaptcha(id, answer) {
  const entry = typeof id === 'string' ? captchaStore.get(id) : null;
  if (entry) captchaStore.delete(id); // single use, always
  if (!entry || entry.exp <= Date.now() || typeof answer !== 'string') return false;
  const a = Buffer.from(answer.trim().toLowerCase());
  const b = Buffer.from(entry.answer);
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// Letters-only "word" captcha: alternating consonant/vowel so it reads like a
// word (e.g. "makolu"), but is random every time. Ambiguous letters (i, l, o,
// q, j, x) are left out so people don't mistype it.
const CAP_CONSONANTS = 'bcdfghkmnprstvwz';
const CAP_VOWELS = 'aeu';
const CAP_PATTERNS = ['CVCVC', 'CVCVCV', 'CVCCVC', 'VCVCVC'];
function randomCaptchaWord() {
  const pattern = CAP_PATTERNS[crypto.randomInt(CAP_PATTERNS.length)];
  let word = '';
  for (const ch of pattern) {
    const set = ch === 'C' ? CAP_CONSONANTS : CAP_VOWELS;
    word += set[crypto.randomInt(set.length)];
  }
  return word;
}

// Dark, readable letters (brand-toned) with light wavy lines behind them
const CAP_INK = ['#12213B', '#1B4E9B', '#8A1F1A', '#3B2A5C', '#1F5F4A'];
const CAP_LINES = ['#9AA6BE', '#C9A96A', '#B9A3A0'];
const capPick = (arr) => arr[crypto.randomInt(arr.length)];

// Built-in fallback drawing (no dependencies): each letter is its own rotated,
// skewed, coloured <text> node, in shuffled order, with noise lines and dots.
function fallbackCaptchaSvg(word) {
  const W = 240, H = 70, r = (a, b) => a + crypto.randomInt(0, 1000) / 1000 * (b - a);
  const step = (W - 40) / word.length;
  const parts = [];
  [...word].forEach((ch, i) => {
    const x = 24 + i * step + r(-3, 3), y = 46 + r(-6, 6);
    parts.push(`<text x="${x.toFixed(1)}" y="${y.toFixed(1)}" font-size="${r(40, 50).toFixed(0)}" `
      + `font-family="Georgia, 'Times New Roman', serif" font-weight="700" fill="${capPick(CAP_INK)}" `
      + `transform="rotate(${r(-22, 22).toFixed(1)} ${x.toFixed(1)} ${y.toFixed(1)}) skewX(${r(-14, 14).toFixed(1)})">${ch}</text>`);
  });
  for (let i = 0; i < 4; i++) {
    parts.push(`<path d="M${r(0, 30).toFixed(0)} ${r(8, 62).toFixed(0)} Q${r(60, 180).toFixed(0)} ${r(-10, 80).toFixed(0)} ${r(200, 240).toFixed(0)} ${r(8, 62).toFixed(0)}" `
      + `stroke="${capPick(CAP_LINES)}" stroke-width="${r(1.2, 2.2).toFixed(1)}" fill="none"/>`);
  }
  for (let i = 0; i < 40; i++) {
    parts.push(`<circle cx="${r(0, W).toFixed(0)}" cy="${r(0, H).toFixed(0)}" r="${r(0.6, 1.4).toFixed(1)}" fill="${capPick(CAP_LINES)}"/>`);
  }
  parts.sort(() => crypto.randomInt(0, 2) - 0.5);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">`
    + `<rect width="100%" height="100%" fill="#F6F4EE"/>${parts.join('')}</svg>`;
}

router.get('/admin/captcha', limitCaptcha, (req, res) => {
  try {
    const word = randomCaptchaWord();
    let svg;
    if (svgCaptcha) {
      svg = svgCaptcha(word, { noise: 2, color: true, background: '#F6F4EE', width: 240, height: 70, fontSize: 64 })
        .replace(/<path fill="#[0-9a-fA-F]{3,8}"/g, () => `<path fill="${capPick(CAP_INK)}"`)
        .replace(/stroke="#[0-9a-fA-F]{3,8}"/g, () => `stroke="${capPick(CAP_LINES)}"`);
    } else {
      svg = fallbackCaptchaSvg(word);
    }
    const id = crypto.randomBytes(16).toString('hex');
    captchaStore.set(id, { answer: word, exp: Date.now() + CAPTCHA_TTL_MS });
    if (captchaStore.size > CAPTCHA_MAX_STORED) pruneCaptchas();
    res.set('Cache-Control', 'no-store');
    res.json({ id, svg });
  } catch (err) {
    console.error('Captcha error:', err.message);
    res.status(500).json({ error: 'Could not create captcha.' });
  }
});

// Used so a wrong username takes as long as a wrong password (no username probing).
const DUMMY_BCRYPT_HASH = bcrypt.hashSync('nsi-dummy-password-' + crypto.randomBytes(8).toString('hex'), 10);
function safeEqualStrings(a, b) {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
}

router.post('/admin/login', limitAdminLogin, async (req, res) => {
  const { username, password, captchaId, captcha } = req.body || {};

  if (!username || !password || typeof username !== 'string' || typeof password !== 'string') {
    return res.status(400).json({ error: 'Username and password are required.' });
  }
  // Check the captcha first (cheap) so bots can't burn CPU on bcrypt.
  if (!verifyAndConsumeCaptcha(captchaId, captcha)) {
    return res.status(400).json({ error: 'Incorrect or expired captcha. Please try again.', captchaFailed: true });
  }
  if (!process.env.JWT_SECRET || !process.env.ADMIN_USERNAME || !process.env.ADMIN_PASSWORD_HASH) {
    console.error('Admin auth is not configured — missing JWT_SECRET / ADMIN_USERNAME / ADMIN_PASSWORD_HASH.');
    return res.status(500).json({ error: 'Admin login is not configured on the server.' });
  }
  if (password.length > 200) {
    return res.status(401).json({ error: 'Invalid username or password.' });
  }

  try {
    const validUsername = safeEqualStrings(username, process.env.ADMIN_USERNAME);
    const validPassword = await bcrypt.compare(password, validUsername ? process.env.ADMIN_PASSWORD_HASH : DUMMY_BCRYPT_HASH);

    if (!validUsername || !validPassword) {
      console.warn(`[security] Failed admin login from ${req.ip}`);
      return res.status(401).json({ error: 'Invalid username or password.' });
    }

    const token = jwt.sign(
      { username: process.env.ADMIN_USERNAME, role: 'admin' },
      process.env.JWT_SECRET,
      { algorithm: JWT_ALG, expiresIn: '12h', audience: ADMIN_AUDIENCE }
    );
    res.json({ token, expiresIn: '12h' });
  } catch (err) {
    console.error('Admin login error:', err.message);
    res.status(500).json({ error: 'Login failed. Please try again.' });
  }
});

// Lets the admin panel verify a stored token is still valid on page load.
router.get('/admin/me', requireAdmin, (req, res) => {
  res.json({ username: req.admin.username });
});

// ---------------------------------------------------------------------------
// Jobseeker / Employer: Google login
//
// Set in .env:
//   GOOGLE_CLIENT_ID=<OAuth 2.0 Web Client ID from Google Cloud Console>
// ---------------------------------------------------------------------------
const googleClient = new OAuth2Client(process.env.GOOGLE_CLIENT_ID);

router.post('/auth/google', limitGoogle, async (req, res) => {
  const { credential, role } = req.body || {};

  if (!credential || typeof credential !== 'string') {
    return res.status(400).json({ error: 'Missing Google credential.' });
  }
  if (!process.env.GOOGLE_CLIENT_ID || !process.env.JWT_SECRET) {
    console.error('Google login is not configured — missing GOOGLE_CLIENT_ID / JWT_SECRET.');
    return res.status(500).json({ error: 'Google login is not configured on the server.' });
  }
  const safeRole = role === 'employer' ? 'employer' : 'jobseeker';

  try {
    const ticket = await googleClient.verifyIdToken({
      idToken: credential,
      audience: process.env.GOOGLE_CLIENT_ID,
    });
    const payload = ticket.getPayload();
    const { sub: googleId, name, email_verified } = payload;
    const email = normalizeEmail(payload.email);

    if (!email_verified || !email) {
      return res.status(401).json({ error: 'Google account email is not verified.' });
    }

    // Look up by google_id first, then fall back to matching email
    // (lets someone who already signed up with a password link their account).
    let { rows } = await pool.query(
      'SELECT * FROM users WHERE google_id = $1 OR LOWER(email) = $2 ORDER BY (google_id = $1) DESC NULLS LAST LIMIT 1',
      [googleId, email]
    );
    let user = rows[0];

    if (user && user.is_suspended) {
      return res.status(403).json({ error: 'This account has been suspended. Please contact NextStep Immigration for help.' });
    }

    if (!user) {
      const insertResult = await pool.query(
        `INSERT INTO users (role, email, google_id, full_name, company_name, contact_name, email_verified, created_at)
         VALUES ($1, $2, $3, $4, $5, $6, true, NOW())
         RETURNING *`,
        [
          safeRole,
          email,
          googleId,
          safeRole === 'jobseeker' ? name : null,
          safeRole === 'employer' ? name : null,
          safeRole === 'employer' ? name : null,
        ]
      );
      user = insertResult.rows[0];
    } else if (!user.google_id) {
      // Existing password account signing in with Google for the first time — link it.
      // If that account never proved it owns the email, someone else may have
      // registered it: remove the unproven password so only the real owner
      // (who just proved it via Google) can get in.
      const updateResult = await pool.query(
        `UPDATE users SET google_id = $1,
                password_hash = CASE WHEN email_verified THEN password_hash ELSE NULL END,
                email_verified = true,
                email_verify_token_hash = NULL, email_verify_expires = NULL
         WHERE id = $2 RETURNING *`,
        [googleId, user.id]
      );
      user = updateResult.rows[0];
    } else if (user.google_id !== googleId) {
      return res.status(401).json({ error: 'Google sign-in failed. Please try again.' });
    } else if (!user.email_verified) {
      const updateResult = await pool.query('UPDATE users SET email_verified = true WHERE id = $1 RETURNING *', [user.id]);
      user = updateResult.rows[0];
    }

    const token = signCustomerToken(user);
    res.json({ success: true, token, user: publicUser(user) });
  } catch (err) {
    console.error('Google login error:', err.message);
    res.status(401).json({ error: 'Google sign-in failed. Please try again.' });
  }
});

// ---------------------------------------------------------------------------
// Jobseeker / Employer: email+password accounts, profile & applications
// ---------------------------------------------------------------------------

// Strips secrets before a user row goes out over the wire.
function publicUser(user) {
  if (!user) return null;
  const { password_hash, email_verify_token_hash, email_verify_expires, ...safe } = user;
  return safe;
}

// Requires a valid customer (jobseeker/employer) token AND an account that
// still exists and is not suspended (checked on every request, so suspending
// or deleting an account logs that person out immediately).
async function requireUser(req, res, next) {
  const token = bearerToken(req);
  if (!token) return res.status(401).json({ error: 'Please log in to continue.' });
  let payload;
  try {
    payload = verifyCustomerToken(token);
  } catch (err) {
    return res.status(401).json({ error: 'Invalid or expired session. Please log in again.' });
  }
  try {
    const { rows } = await pool.query('SELECT id, role, is_suspended, email_verified FROM users WHERE id = $1', [payload.id]);
    const u = rows[0];
    if (!u) return res.status(401).json({ error: 'Account no longer exists.' });
    if (u.is_suspended) return res.status(403).json({ error: 'This account has been suspended. Please contact NextStep Immigration for help.' });
    if (emailVerificationRequired() && !u.email_verified) {
      return res.status(403).json({ error: 'Please confirm your email address first — check your inbox.', verificationRequired: true });
    }
    req.user = { id: u.id, role: u.role, email: payload.email };
    next();
  } catch (err) {
    console.error('Auth check error:', err.message);
    return res.status(500).json({ error: 'Could not verify your session. Please try again.' });
  }
}

// Attaches req.user if a valid token is present, but never blocks the
// request — this is what lets someone apply/inquire WITHOUT an account,
// while still linking the record to their profile if they happen to be
// logged in (and their account is active).
async function optionalUser(req, res, next) {
  const token = bearerToken(req);
  if (!token) return next();
  try {
    const payload = verifyCustomerToken(token);
    const { rows } = await pool.query('SELECT id, role, is_suspended FROM users WHERE id = $1', [payload.id]);
    if (rows[0] && !rows[0].is_suspended) req.user = { id: rows[0].id, role: rows[0].role, email: payload.email };
  } catch (err) { /* ignore, stay anonymous */ }
  next();
}

function validatePassword(password) {
  if (typeof password !== 'string' || password.length < MIN_PASSWORD_LENGTH) {
    return `Password must be at least ${MIN_PASSWORD_LENGTH} characters.`;
  }
  if (password.length > 128) return 'Password is too long (max 128 characters).';
  return null;
}

// Creates the account (or replaces an abandoned, never-verified one) and
// either logs the person in or sends the confirmation email.
async function finishSignup(res, email, insertSql, insertParams) {
  const { rows: existing } = await pool.query(
    'SELECT id, email_verified, email_verify_expires, google_id FROM users WHERE LOWER(email) = $1',
    [email]
  );
  if (existing.length) {
    const ex = existing[0];
    const abandoned = !ex.email_verified && !ex.google_id &&
      (!ex.email_verify_expires || new Date(ex.email_verify_expires).getTime() < Date.now());
    if (!abandoned) {
      return res.status(409).json({ error: 'An account with this email already exists. Please log in instead.' });
    }
    // Someone registered this address before but never confirmed it — free it up.
    await pool.query('DELETE FROM users WHERE id = $1 AND email_verified = false', [ex.id]);
  }

  const mustVerify = emailVerificationRequired();
  const { rows } = await pool.query(insertSql, [...insertParams, !mustVerify]);
  const user = rows[0];

  if (mustVerify) {
    try {
      await sendVerificationEmail(user);
    } catch (e) {
      console.error('Verification email failed:', e.message);
      await pool.query('DELETE FROM users WHERE id = $1', [user.id]);
      return res.status(502).json({ error: 'We could not send the confirmation email. Please check the address and try again.' });
    }
    return res.status(201).json({
      success: true,
      verificationRequired: true,
      message: `Almost done! We sent a confirmation link to ${user.email}. Click it to activate your account, then log in.`,
    });
  }

  const token = signCustomerToken(user);
  return res.status(201).json({ success: true, token, user: publicUser(user) });
}

router.post('/auth/jobseeker/signup', limitSignup, async (req, res) => {
  const { first_name, last_name, phone, job_title, password, industries } = req.body || {};
  const email = normalizeEmail(req.body && req.body.email);

  if (!first_name || !last_name || !email || !password) {
    return res.status(400).json({ error: 'First name, last name, email, and password are required.' });
  }
  if (!isValidEmail(email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
  const pwErr = validatePassword(password);
  if (pwErr) return res.status(400).json({ error: pwErr });
  const lenErr = tooLong([['First name', first_name, 100], ['Last name', last_name, 100], ['Phone', phone, 40], ['Job title', job_title, 150]]);
  if (lenErr) return res.status(400).json({ error: lenErr });
  if (!process.env.JWT_SECRET) {
    return res.status(500).json({ error: 'Account system is not configured on the server.' });
  }

  try {
    const passwordHash = await bcrypt.hash(password, 12);
    const fullName = `${String(first_name).trim()} ${String(last_name).trim()}`.trim();
    const safeIndustries = Array.isArray(industries) ? industries.filter((i) => typeof i === 'string').slice(0, 30).map((i) => i.slice(0, 80)) : [];

    await finishSignup(res, email,
      `INSERT INTO users (role, email, password_hash, full_name, phone, job_title, industries, email_verified, created_at)
       VALUES ('jobseeker', $1, $2, $3, $4, $5, $6, $7, NOW())
       RETURNING *`,
      [email, passwordHash, fullName, phone || null, job_title || null, JSON.stringify(safeIndustries)]
    );
  } catch (err) {
    console.error('Jobseeker signup error:', err.message);
    if (err.code === '23505') return res.status(409).json({ error: 'An account with this email already exists. Please log in instead.' });
    res.status(500).json({ error: 'Could not create your account. Please try again.' });
  }
});

router.post('/auth/employer/signup', limitSignup, async (req, res) => {
  const { company_name, contact_name, phone, headcount, password, industries } = req.body || {};
  const email = normalizeEmail(req.body && req.body.email);

  if (!company_name || !contact_name || !email || !password) {
    return res.status(400).json({ error: 'Company name, contact name, email, and password are required.' });
  }
  if (!isValidEmail(email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
  const pwErr = validatePassword(password);
  if (pwErr) return res.status(400).json({ error: pwErr });
  const lenErr = tooLong([['Company name', company_name, 200], ['Contact name', contact_name, 150], ['Phone', phone, 40]]);
  if (lenErr) return res.status(400).json({ error: lenErr });
  if (!process.env.JWT_SECRET) {
    return res.status(500).json({ error: 'Account system is not configured on the server.' });
  }

  const toIntOrNull = (v) => {
    if (v === undefined || v === null || v === '') return null;
    const n = parseInt(v, 10);
    return Number.isFinite(n) && n >= 0 && n <= 1000000 ? n : null;
  };

  try {
    const passwordHash = await bcrypt.hash(password, 12);
    const safeIndustries = Array.isArray(industries) ? industries.filter((i) => typeof i === 'string').slice(0, 30).map((i) => i.slice(0, 80)) : [];

    await finishSignup(res, email,
      `INSERT INTO users (role, email, password_hash, company_name, contact_name, phone, headcount, industries, email_verified, created_at)
       VALUES ('employer', $1, $2, $3, $4, $5, $6, $7, $8, NOW())
       RETURNING *`,
      [email, passwordHash, company_name, contact_name, phone || null, toIntOrNull(headcount), JSON.stringify(safeIndustries)]
    );
  } catch (err) {
    console.error('Employer signup error:', err.message);
    if (err.code === '23505') return res.status(409).json({ error: 'An account with this email already exists. Please log in instead.' });
    res.status(500).json({ error: 'Could not create your account. Please try again.' });
  }
});

// Link from the confirmation email.
router.get('/auth/verify-email', async (req, res) => {
  const token = typeof req.query.token === 'string' ? req.query.token : '';
  res.set('Cache-Control', 'no-store');
  if (!/^[a-f0-9]{64}$/.test(token)) return res.redirect(302, '/employee?verified=invalid');
  try {
    const { rows } = await pool.query(
      `UPDATE users SET email_verified = true, email_verify_token_hash = NULL, email_verify_expires = NULL
       WHERE email_verify_token_hash = $1 AND email_verify_expires > NOW()
       RETURNING id`,
      [hashToken(token)]
    );
    res.redirect(302, rows.length ? '/employee?verified=1' : '/employee?verified=invalid');
  } catch (err) {
    console.error('Verify email error:', err.message);
    res.redirect(302, '/employee?verified=invalid');
  }
});

// Sends a fresh confirmation link. Always answers the same way so it can't be
// used to find out which emails have accounts.
router.post('/auth/resend-verification', limitResendVerify, async (req, res) => {
  const email = normalizeEmail(req.body && req.body.email);
  const generic = { success: true, message: 'If that account is waiting for confirmation, a new link is on its way. Check your inbox and spam folder.' };
  if (!isValidEmail(email) || !emailVerificationRequired()) return res.json(generic);
  try {
    const { rows } = await pool.query('SELECT * FROM users WHERE LOWER(email) = $1 AND email_verified = false', [email]);
    if (rows[0]) await sendVerificationEmail(rows[0]);
  } catch (err) {
    console.error('Resend verification error:', err.message);
  }
  res.json(generic);
});

router.post('/auth/login', limitLoginByIp, limitLoginByEmail, async (req, res) => {
  const { password } = req.body || {};
  const email = normalizeEmail(req.body && req.body.email);
  if (!email || !password || typeof password !== 'string') {
    return res.status(400).json({ error: 'Email and password are required.' });
  }
  if (!process.env.JWT_SECRET) {
    return res.status(500).json({ error: 'Account system is not configured on the server.' });
  }
  if (password.length > 128) return res.status(401).json({ error: 'Invalid email or password.' });

  try {
    const { rows } = await pool.query('SELECT * FROM users WHERE LOWER(email) = $1 LIMIT 1', [email]);
    const user = rows[0];

    // Always run bcrypt so response time doesn't reveal whether the email exists.
    const valid = await bcrypt.compare(password, (user && user.password_hash) || DUMMY_BCRYPT_HASH);
    if (!user || !user.password_hash || !valid) {
      return res.status(401).json({ error: 'Invalid email or password.' });
    }
    if (user.is_suspended) {
      return res.status(403).json({ error: 'This account has been suspended. Please contact NextStep Immigration for help.' });
    }
    if (emailVerificationRequired() && !user.email_verified) {
      return res.status(403).json({
        error: 'Please confirm your email address first — we sent you a link when you signed up.',
        verificationRequired: true,
      });
    }

    const token = signCustomerToken(user);
    res.json({ success: true, token, user: publicUser(user) });
  } catch (err) {
    console.error('Login error:', err.message);
    res.status(500).json({ error: 'Login failed. Please try again.' });
  }
});

// Lets employee.html verify a stored token & re-hydrate the logged-in UI.
router.get('/auth/me', requireUser, async (req, res) => {
  try {
    const { rows } = await pool.query('SELECT * FROM users WHERE id = $1', [req.user.id]);
    if (!rows[0]) return res.status(401).json({ error: 'Account no longer exists.' });
    const { rows: unreadRows } = await pool.query(
      "SELECT COUNT(*)::int AS count FROM customer_messages WHERE user_id = $1 AND sender = 'admin' AND is_read = false",
      [req.user.id]
    );
    res.json({ user: publicUser(rows[0]), unreadMessages: unreadRows[0].count });
  } catch (err) {
    console.error('Auth /me error:', err.message);
    res.status(500).json({ error: 'Could not load your session.' });
  }
});

// A customer's own profile page: account details + everything they've submitted.
router.get('/auth/profile', requireUser, async (req, res) => {
  try {
    const { rows: userRows } = await pool.query('SELECT * FROM users WHERE id = $1', [req.user.id]);
    const user = userRows[0];
    if (!user) return res.status(404).json({ error: 'Account not found.' });

    let applications = [];
    let inquiries = [];
    if (user.role === 'jobseeker') {
      const { rows } = await pool.query(
        'SELECT * FROM jobseeker_applications WHERE user_id = $1 ORDER BY created_at DESC',
        [user.id]
      );
      applications = rows;
    } else {
      const { rows } = await pool.query(
        'SELECT * FROM employer_inquiries WHERE user_id = $1 ORDER BY created_at DESC',
        [user.id]
      );
      inquiries = rows;
    }

    res.json({ user: publicUser(user), applications, inquiries });
  } catch (err) {
    console.error('Profile load error:', err.message);
    res.status(500).json({ error: 'Could not load your profile.' });
  }
});

router.put('/auth/profile', requireUser, async (req, res) => {
  const lenErr = tooLong([
    ['Full name', req.body && req.body.full_name, 200], ['Phone', req.body && req.body.phone, 40],
    ['Job title', req.body && req.body.job_title, 150], ['Headline', req.body && req.body.headline, 220],
    ['Bio', req.body && req.body.bio, 3000], ['Location', req.body && req.body.location, 150],
    ['Company name', req.body && req.body.company_name, 200], ['Contact name', req.body && req.body.contact_name, 150],
  ]);
  if (lenErr) return res.status(400).json({ error: lenErr });
  try {
    const { rows: userRows } = await pool.query('SELECT * FROM users WHERE id = $1', [req.user.id]);
    const user = userRows[0];
    if (!user) return res.status(404).json({ error: 'Account not found.' });

    const b = req.body;
    let result;
    if (user.role === 'jobseeker') {
      result = await pool.query(
        `UPDATE users SET
           full_name = COALESCE($1, full_name),
           phone = COALESCE($2, phone),
           job_title = COALESCE($3, job_title),
           headline = COALESCE($4, headline),
           bio = COALESCE($5, bio),
           location = COALESCE($6, location)
         WHERE id = $7 RETURNING *`,
        [b.full_name ?? null, b.phone ?? null, b.job_title ?? null, b.headline ?? null, b.bio ?? null, b.location ?? null, user.id]
      );
    } else {
      result = await pool.query(
        `UPDATE users SET
           company_name = COALESCE($1, company_name),
           contact_name = COALESCE($2, contact_name),
           phone = COALESCE($3, phone),
           headline = COALESCE($4, headline),
           bio = COALESCE($5, bio),
           location = COALESCE($6, location)
         WHERE id = $7 RETURNING *`,
        [b.company_name ?? null, b.contact_name ?? null, b.phone ?? null, b.headline ?? null, b.bio ?? null, b.location ?? null, user.id]
      );
    }

    res.json({ success: true, user: publicUser(result.rows[0]) });
  } catch (err) {
    console.error('Profile update error:', err.message);
    res.status(500).json({ error: 'Could not update your profile.' });
  }
});

// Profile photo upload — separate endpoint so the rest of the profile form
// can stay a plain JSON PUT.
router.post('/auth/profile/avatar', requireUser, limitAvatar, (req, res) => {
  avatarUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Your photo is larger than 3MB.'
        : uploadErr.message || 'Photo upload failed.';
      return res.status(400).json({ error: message });
    }
    if (!req.file) return res.status(400).json({ error: 'No photo was uploaded.' });

    try {
      const { rows } = await pool.query(
        'UPDATE users SET avatar_url = $1 WHERE id = $2 RETURNING *',
        [req.file.path, req.user.id]
      );
      res.json({ success: true, user: publicUser(rows[0]) });
    } catch (err) {
      console.error('Avatar update error:', err.message);
      res.status(500).json({ error: 'Could not save your photo.' });
    }
  });
});

// ---------------------------------------------------------------------------
// Customer <-> NSI messaging
// ---------------------------------------------------------------------------

// The logged-in customer's own conversation thread.
router.get('/messages', requireUser, async (req, res) => {
  try {
    const { rows } = await pool.query(
      'SELECT * FROM customer_messages WHERE user_id = $1 ORDER BY created_at ASC',
      [req.user.id]
    );
    // Opening the thread marks staff replies as read.
    await pool.query(
      "UPDATE customer_messages SET is_read = true WHERE user_id = $1 AND sender = 'admin' AND is_read = false",
      [req.user.id]
    );
    res.json(rows);
  } catch (err) {
    console.error('Load messages error:', err.message);
    res.status(500).json({ error: 'Could not load your messages.' });
  }
});

router.post('/messages', requireUser, limitMessages, async (req, res) => {
  const { message } = req.body || {};
  if (!message || typeof message !== 'string' || !message.trim()) {
    return res.status(400).json({ error: 'Message cannot be empty.' });
  }
  if (message.length > 5000) return res.status(400).json({ error: 'Message is too long (max 5000 characters).' });
  try {
    const { rows } = await pool.query(
      `INSERT INTO customer_messages (user_id, sender, message) VALUES ($1, 'customer', $2) RETURNING *`,
      [req.user.id, message.trim()]
    );
    res.status(201).json(rows[0]);
  } catch (err) {
    console.error('Send message error:', err.message);
    res.status(500).json({ error: 'Could not send your message.' });
  }
});

// ---------------------------------------------------------------------------
// Public: contact form
// ---------------------------------------------------------------------------
router.post('/contact', limitContact, async (req, res) => {
  const { name, phone, message } = req.body || {};
  const email = typeof (req.body && req.body.email) === 'string' ? req.body.email.trim() : '';

  if (!name || !email || !message) {
    return res.status(400).json({ error: 'Name, email, and message are required.' });
  }
  if (!isValidEmail(email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
  const lenErr = tooLong([['Name', name, 200], ['Phone', phone, 40], ['Message', message, 5000]]);
  if (lenErr) return res.status(400).json({ error: lenErr });

  try {
    const result = await pool.query(
      `INSERT INTO contacts (name, email, phone, message) VALUES ($1, $2, $3, $4) RETURNING id`,
      [name, email, phone || null, message]
    );

    transporter.sendMail({
      from: process.env.EMAIL_USER,
      to: process.env.EMAIL_USER,
      subject: `New Contact Form Submission from ${name}`,
      text: `Name: ${name}\nEmail: ${email}\nPhone: ${phone || 'N/A'}\n\nMessage:\n${message}`
    }).catch(err => console.error('Contact notification email failed:', err.message));

    res.status(200).json({ success: true, id: result.rows[0].id });
  } catch (err) {
    console.error('Contact form error:', err.message);
    res.status(500).json({ error: 'Something went wrong. Please try again later.' });
  }
});

// ---------------------------------------------------------------------------
// Public: upcoming events (only active ones, admin-controlled)
// ---------------------------------------------------------------------------
router.get('/events', async (req, res) => {
  try {
    const rows = await cachedPublic('events', async () => (await pool.query(
      `SELECT id, title, subtitle, description, location, event_date, event_time,
              image_url, badge_label, cta_label, cta_link
       FROM events
       WHERE is_active = true
       ORDER BY display_order ASC, event_date ASC NULLS LAST, created_at ASC`
    )).rows);
    res.json(rows);
  } catch (err) {
    console.error('Fetch public events error:', err.message);
    res.status(500).json({ error: 'Could not load events.' });
  }
});

// ---------------------------------------------------------------------------
// Public: popular destinations
// ---------------------------------------------------------------------------
router.get('/destinations', async (req, res) => {
  try {
    const rows = await cachedPublic('destinations', async () => (await pool.query(
      `SELECT id, country, flag_emoji, title, description, rating,
              image_url, cta_label, cta_link
       FROM destinations
       WHERE is_active = true
       ORDER BY display_order ASC, created_at ASC`
    )).rows);
    res.json(rows);
  } catch (err) {
    console.error('Fetch public destinations error:', err.message);
    res.status(500).json({ error: 'Could not load destinations.' });
  }
});

// ---------------------------------------------------------------------------
// Public: success stories
// ---------------------------------------------------------------------------
router.get('/success-stories', async (req, res) => {
  try {
    const rows = await cachedPublic('success-stories', async () => (await pool.query(
      `SELECT id, client_name, destination, visa_type, title, story, image_url
       FROM success_stories
       WHERE is_active = true
       ORDER BY display_order ASC, created_at DESC`
    )).rows);
    res.json(rows);
  } catch (err) {
    console.error('Fetch public success stories error:', err.message);
    res.status(500).json({ error: 'Could not load success stories.' });
  }
});

// ---------------------------------------------------------------------------
// Public: site settings (currently just WhatsApp chat config)
// ---------------------------------------------------------------------------
router.get('/settings', async (req, res) => {
  try {
    const rows = await cachedPublic('settings', async () => (await pool.query('SELECT key, value FROM site_settings')).rows);
    const settings = rows.reduce((acc, r) => ({ ...acc, [r.key]: r.value }), {});
    res.json({
      whatsapp_enabled: settings.whatsapp_enabled === 'true',
      whatsapp_number: settings.whatsapp_number || '',
      whatsapp_message: settings.whatsapp_message || 'Hi! I would like to know more about your services.',
      study_promo_popup_enabled: settings.study_promo_popup_enabled === 'true',
      study_promo_popup_image: settings.study_promo_popup_image || 'images/study-italy-popup.jpg',
    });
  } catch (err) {
    console.error('Fetch public settings error:', err.message);
    res.status(500).json({ error: 'Could not load settings.' });
  }
});

// ---------------------------------------------------------------------------
// Public: student application (with certificate uploads to Cloudinary)
// ---------------------------------------------------------------------------
router.post('/student-application', limitApplications, (req, res) => {
  certificateUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'One of your files is larger than 5MB.'
        : uploadErr.message || 'File upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body || {};
    if (!b.full_name || !b.email) {
      return res.status(400).json({ error: 'Full name and email are required.' });
    }
    b.email = String(b.email).trim();
    if (!isValidEmail(b.email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
    const lenErr = tooLong([
      ['Full name', b.full_name, 200], ['Phone', b.phone, 40],
      ['SSC board', b.ssc_board, 120], ['HSC board', b.hsc_board, 120],
      ['Honours subject', b.honours_subject, 200], ['Honours institution', b.honours_institution, 200], ['Honours result', b.honours_result, 60],
      ["Master's subject", b.masters_subject, 200], ["Master's institution", b.masters_institution, 200], ["Master's result", b.masters_result, 60],
      ['IELTS score', b.ielts_score, 20], ['IELTS test date', b.ielts_test_date, 20],
    ]);
    if (lenErr) return res.status(400).json({ error: lenErr });

    const files = req.files || {};
    const urlOf = (field) => (files[field] && files[field][0] ? files[field][0].path : null);
    const toIntOrNull = (v) => (v === undefined || v === null || v === '' ? null : parseInt(v, 10));
    const toNumOrNull = (v) => (v === undefined || v === null || v === '' ? null : parseFloat(v));

    try {
      const result = await pool.query(
        `INSERT INTO student_applications
          (full_name, email, phone,
           ssc_board, ssc_year, ssc_gpa, ssc_certificate_url,
           hsc_board, hsc_year, hsc_gpa, hsc_certificate_url,
           honours_subject, honours_institution, honours_result, honours_year, honours_certificate_url,
           masters_subject, masters_institution, masters_result, masters_year, masters_certificate_url,
           ielts_score, ielts_test_date, ielts_certificate_url)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19,$20,$21,$22,$23,$24)
         RETURNING id`,
        [
          b.full_name, b.email, b.phone || null,
          b.ssc_board || null, toIntOrNull(b.ssc_year), toNumOrNull(b.ssc_gpa), urlOf('ssc_certificate'),
          b.hsc_board || null, toIntOrNull(b.hsc_year), toNumOrNull(b.hsc_gpa), urlOf('hsc_certificate'),
          b.honours_subject || null, b.honours_institution || null, b.honours_result || null, toIntOrNull(b.honours_year), urlOf('honours_certificate'),
          b.masters_subject || null, b.masters_institution || null, b.masters_result || null, toIntOrNull(b.masters_year), urlOf('masters_certificate'),
          b.ielts_score || null, b.ielts_test_date || null, urlOf('ielts_certificate'),
        ]
      );

      transporter.sendMail({
        from: process.env.EMAIL_USER,
        to: process.env.EMAIL_USER,
        subject: `New Student Application — ${b.full_name}`,
        text: `New application #${result.rows[0].id}\nName: ${b.full_name}\nEmail: ${b.email}\nPhone: ${b.phone || 'N/A'}`
      }).catch(err => console.error('Application notification email failed:', err.message));

      res.status(200).json({ success: true, id: result.rows[0].id });
    } catch (err) {
      console.error('Student application error:', err.message);
      res.status(500).json({ error: 'Something went wrong. Please try again later.' });
    }
  });
});

// ---------------------------------------------------------------------------
// Public: jobseeker application (with resume upload to Cloudinary)
// ---------------------------------------------------------------------------
router.post('/jobseeker-application', limitApplications, optionalUser, (req, res) => {
  resumeUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Resume upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Your resume file is larger than 5MB.'
        : uploadErr.message || 'File upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body || {};
    if (!b.full_name || !b.email) {
      return res.status(400).json({ error: 'Full name and email are required.' });
    }
    b.email = String(b.email).trim();
    if (!isValidEmail(b.email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
    const lenErr = tooLong([['Full name', b.full_name, 200], ['Phone', b.phone, 40], ['Country', b.country, 100], ['Field', b.field, 150], ['Message', b.message, 5000]]);
    if (lenErr) return res.status(400).json({ error: lenErr });

    const toIntOrNull = (v) => { if (v === undefined || v === null || v === '') return null; const n = parseInt(v, 10); return Number.isFinite(n) && n >= 0 && n <= 80 ? n : null; };
    const resumeUrl = req.file ? req.file.path : null;

    try {
      const result = await pool.query(
        `INSERT INTO jobseeker_applications
          (full_name, email, phone, country, field, experience_years, message, resume_url, user_id)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9)
         RETURNING id`,
        [
          b.full_name, b.email, b.phone || null, b.country || null,
          b.field || null, toIntOrNull(b.experience_years), b.message || null, resumeUrl,
          (req.user && req.user.role === 'jobseeker') ? req.user.id : null,
        ]
      );

      transporter.sendMail({
        from: process.env.EMAIL_USER,
        to: process.env.EMAIL_USER,
        subject: `New Jobseeker Application — ${b.full_name}`,
        text: `New jobseeker application #${result.rows[0].id}\nName: ${b.full_name}\nEmail: ${b.email}\nPhone: ${b.phone || 'N/A'}\nField: ${b.field || 'N/A'}\nExperience: ${b.experience_years || 'N/A'} years\nResume: ${resumeUrl || 'Not attached'}`
      }).catch(err => console.error('Jobseeker notification email failed:', err.message));

      res.status(200).json({ success: true, id: result.rows[0].id });
    } catch (err) {
      console.error('Jobseeker application error:', err.message);
      res.status(500).json({ error: 'Something went wrong. Please try again later.' });
    }
  });
});

// ---------------------------------------------------------------------------
// Public: employer inquiry (staffing request, no file upload)
// ---------------------------------------------------------------------------
router.post('/employer-inquiry', limitApplications, optionalUser, async (req, res) => {
  const { company_name, contact_name, phone, industry, headcount, message } = req.body || {};
  const email = typeof (req.body && req.body.email) === 'string' ? req.body.email.trim() : '';

  if (!company_name || !contact_name || !email || !message) {
    return res.status(400).json({ error: 'Company name, contact name, email, and message are required.' });
  }
  if (!isValidEmail(email)) return res.status(400).json({ error: 'Please enter a valid email address.' });
  const lenErr = tooLong([['Company name', company_name, 200], ['Contact name', contact_name, 150], ['Phone', phone, 40], ['Industry', industry, 150], ['Message', message, 5000]]);
  if (lenErr) return res.status(400).json({ error: lenErr });

  const toIntOrNull = (v) => { if (v === undefined || v === null || v === '') return null; const n = parseInt(v, 10); return Number.isFinite(n) && n >= 0 && n <= 1000000 ? n : null; };

  try {
    const result = await pool.query(
      `INSERT INTO employer_inquiries
        (company_name, contact_name, email, phone, industry, headcount, message, user_id)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8)
       RETURNING id`,
      [company_name, contact_name, email, phone || null, industry || null, toIntOrNull(headcount), message,
       (req.user && req.user.role === 'employer') ? req.user.id : null]
    );

    transporter.sendMail({
      from: process.env.EMAIL_USER,
      to: process.env.EMAIL_USER,
      subject: `New Employer Inquiry — ${company_name}`,
      text: `New employer inquiry #${result.rows[0].id}\nCompany: ${company_name}\nContact: ${contact_name}\nEmail: ${email}\nPhone: ${phone || 'N/A'}\nIndustry: ${industry || 'N/A'}\nHeadcount needed: ${headcount || 'N/A'}\n\nMessage:\n${message}`
    }).catch(err => console.error('Employer inquiry notification email failed:', err.message));

    res.status(200).json({ success: true, id: result.rows[0].id });
  } catch (err) {
    console.error('Employer inquiry error:', err.message);
    res.status(500).json({ error: 'Something went wrong. Please try again later.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): jobseeker applications
// ---------------------------------------------------------------------------
router.get('/admin/jobseeker-applications', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM jobseeker_applications ORDER BY created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch jobseeker applications error:', err.message);
    res.status(500).json({ error: 'Could not load jobseeker applications.' });
  }
});

// Same values the admin panel's dropdown offers.
const VALID_JOB_STATUSES = ['pending', 'reviewed', 'contacted', 'closed'];

router.patch('/admin/jobseeker-applications/:id/status', requireAdmin, async (req, res) => {
  const { status } = req.body || {};
  if (!VALID_JOB_STATUSES.includes(status)) {
    return res.status(400).json({ error: `Status must be one of: ${VALID_JOB_STATUSES.join(', ')}` });
  }
  try {
    const result = await pool.query(
      'UPDATE jobseeker_applications SET status = $1 WHERE id = $2 RETURNING *',
      [status, req.params.id]
    );
    if (!result.rows.length) return res.status(404).json({ error: 'Application not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update jobseeker application status error:', err.message);
    res.status(500).json({ error: 'Could not update status.' });
  }
});

router.delete('/admin/jobseeker-applications/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM jobseeker_applications WHERE id = $1 RETURNING id', [req.params.id]);
    if (!result.rows.length) return res.status(404).json({ error: 'Application not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete jobseeker application error:', err.message);
    res.status(500).json({ error: 'Could not delete application.' });
  }
});

// ---------------------------------------------------------------------------
// Website job posts
// Public: list active posts + apply (NO login required)
// Admin (protected): create / edit / hide / delete posts
// ---------------------------------------------------------------------------

// Tiny in-memory throttle for the public apply endpoint only (per IP).
const jobApplyHits = new Map();
function jobApplyThrottle(req, res, next) {
  const ip = req.ip || (req.connection && req.connection.remoteAddress) || 'unknown';
  const now = Date.now();
  const windowMs = 10 * 60 * 1000; // 10 minutes
  const max = 8;                   // 8 applications per IP per window
  const hits = (jobApplyHits.get(ip) || []).filter((t) => now - t < windowMs);
  if (hits.length >= max) {
    return res.status(429).json({ error: 'Too many applications from this connection. Please try again later.' });
  }
  hits.push(now);
  jobApplyHits.set(ip, hits);
  next();
}
// Perf: forget old IPs so this map can't grow forever.
setInterval(() => {
  const cutoff = Date.now() - 10 * 60 * 1000;
  for (const [ip, hits] of jobApplyHits) {
    const recent = hits.filter((t) => t > cutoff);
    if (recent.length) jobApplyHits.set(ip, recent); else jobApplyHits.delete(ip);
  }
}, 5 * 60 * 1000).unref();

router.get('/job-posts', async (req, res) => {
  try {
    const rows = await cachedPublic('job-posts', async () => (await pool.query(
      `SELECT id, title, location, job_type, salary, description, created_at
         FROM job_posts WHERE is_active = true ORDER BY created_at DESC`
    )).rows);
    res.json(rows);
  } catch (err) {
    console.error('Fetch job posts error:', err.message);
    res.status(500).json({ error: 'Could not load job posts.' });
  }
});

router.post('/job-posts/:id/apply', jobApplyThrottle, async (req, res) => {
  const { name, phone, email, description } = req.body || {};
  const cleanName = (name || '').toString().trim();
  const cleanPhone = (phone || '').toString().trim();
  const cleanEmail = (email || '').toString().trim();
  const cleanDesc = (description || '').toString().trim();

  if (!cleanName || !cleanPhone || !cleanEmail) {
    return res.status(400).json({ error: 'Name, phone number and email are required.' });
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
    return res.status(400).json({ error: 'Please enter a valid email address.' });
  }
  if (cleanName.length > 200 || cleanEmail.length > 200 || cleanPhone.length > 60 || cleanDesc.length > 5000) {
    return res.status(400).json({ error: 'One of the fields is too long.' });
  }

  const postId = parseInt(req.params.id, 10);
  if (!Number.isInteger(postId)) return res.status(404).json({ error: 'Job post not found.' });

  try {
    const post = await pool.query('SELECT id, title FROM job_posts WHERE id = $1 AND is_active = true', [postId]);
    if (!post.rows.length) return res.status(404).json({ error: 'This job post is no longer available.' });
    const jobTitle = post.rows[0].title;

    const result = await pool.query(
      `INSERT INTO jobseeker_applications
        (full_name, email, phone, field, message, job_post_id)
       VALUES ($1,$2,$3,$4,$5,$6)
       RETURNING id`,
      [cleanName, cleanEmail, cleanPhone, `Job Post: ${jobTitle}`, cleanDesc || null, postId]
    );

    transporter.sendMail({
      from: process.env.EMAIL_USER,
      to: process.env.EMAIL_USER,
      subject: `New Job Post Application — ${jobTitle} — ${cleanName}`,
      text: `New application #${result.rows[0].id} for job post "${jobTitle}"\nName: ${cleanName}\nEmail: ${cleanEmail}\nPhone: ${cleanPhone}\n\nMessage:\n${cleanDesc || 'N/A'}`
    }).catch(err => console.error('Job post application notification email failed:', err.message));

    res.status(200).json({ success: true, id: result.rows[0].id });
  } catch (err) {
    console.error('Job post apply error:', err.message);
    res.status(500).json({ error: 'Something went wrong. Please try again later.' });
  }
});

router.get('/admin/job-posts', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      `SELECT p.*, (SELECT COUNT(*) FROM jobseeker_applications a WHERE a.job_post_id = p.id)::int AS application_count
         FROM job_posts p ORDER BY p.created_at DESC`
    );
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch admin job posts error:', err.message);
    res.status(500).json({ error: 'Could not load job posts.' });
  }
});

router.post('/admin/job-posts', requireAdmin, async (req, res) => {
  const { title, location, job_type, salary, description } = req.body || {};
  if (!title || !title.toString().trim()) return res.status(400).json({ error: 'Job title is required.' });
  try {
    const result = await pool.query(
      `INSERT INTO job_posts (title, location, job_type, salary, description)
       VALUES ($1,$2,$3,$4,$5) RETURNING *`,
      [title.toString().trim(), location || null, job_type || null, salary || null, description || null]
    );
    res.status(201).json(result.rows[0]);
  } catch (err) {
    console.error('Create job post error:', err.message);
    res.status(500).json({ error: 'Could not create job post.' });
  }
});

router.put('/admin/job-posts/:id', requireAdmin, async (req, res) => {
  const { title, location, job_type, salary, description } = req.body || {};
  if (!title || !title.toString().trim()) return res.status(400).json({ error: 'Job title is required.' });
  try {
    const result = await pool.query(
      `UPDATE job_posts SET title = $1, location = $2, job_type = $3, salary = $4, description = $5
       WHERE id = $6 RETURNING *`,
      [title.toString().trim(), location || null, job_type || null, salary || null, description || null, req.params.id]
    );
    if (!result.rows.length) return res.status(404).json({ error: 'Job post not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update job post error:', err.message);
    res.status(500).json({ error: 'Could not update job post.' });
  }
});

router.patch('/admin/job-posts/:id/toggle', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      'UPDATE job_posts SET is_active = NOT is_active WHERE id = $1 RETURNING *',
      [req.params.id]
    );
    if (!result.rows.length) return res.status(404).json({ error: 'Job post not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Toggle job post error:', err.message);
    res.status(500).json({ error: 'Could not update job post.' });
  }
});

router.delete('/admin/job-posts/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM job_posts WHERE id = $1 RETURNING id', [req.params.id]);
    if (!result.rows.length) return res.status(404).json({ error: 'Job post not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete job post error:', err.message);
    res.status(500).json({ error: 'Could not delete job post.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): employer inquiries
// ---------------------------------------------------------------------------
router.get('/admin/employer-inquiries', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM employer_inquiries ORDER BY created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch employer inquiries error:', err.message);
    res.status(500).json({ error: 'Could not load employer inquiries.' });
  }
});

router.patch('/admin/employer-inquiries/:id/status', requireAdmin, async (req, res) => {
  const { status } = req.body || {};
  if (!VALID_JOB_STATUSES.includes(status)) {
    return res.status(400).json({ error: `Status must be one of: ${VALID_JOB_STATUSES.join(', ')}` });
  }
  try {
    const result = await pool.query(
      'UPDATE employer_inquiries SET status = $1 WHERE id = $2 RETURNING *',
      [status, req.params.id]
    );
    if (!result.rows.length) return res.status(404).json({ error: 'Inquiry not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update employer inquiry status error:', err.message);
    res.status(500).json({ error: 'Could not update status.' });
  }
});

router.delete('/admin/employer-inquiries/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM employer_inquiries WHERE id = $1 RETURNING id', [req.params.id]);
    if (!result.rows.length) return res.status(404).json({ error: 'Inquiry not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete employer inquiry error:', err.message);
    res.status(500).json({ error: 'Could not delete inquiry.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): contacts
// ---------------------------------------------------------------------------
router.get('/admin/contacts', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM contacts ORDER BY created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch contacts error:', err.message);
    res.status(500).json({ error: 'Could not fetch contacts.' });
  }
});

router.delete('/admin/contacts/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM contacts WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Contact not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete contact error:', err.message);
    res.status(500).json({ error: 'Could not delete contact.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): student applications
// ---------------------------------------------------------------------------
const VALID_STATUSES = ['pending', 'under_review', 'approved', 'rejected'];

router.get('/admin/applications', requireAdmin, async (req, res) => {
  try {
    const { status } = req.query;
    const params = [];
    let query = 'SELECT * FROM student_applications';
    if (status && VALID_STATUSES.includes(status)) {
      params.push(status);
      query += ' WHERE status = $1';
    }
    query += ' ORDER BY created_at DESC';

    const result = await pool.query(query, params);
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch applications error:', err.message);
    res.status(500).json({ error: 'Could not fetch applications.' });
  }
});

router.get('/admin/applications/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM student_applications WHERE id = $1', [req.params.id]);
    if (result.rows.length === 0) return res.status(404).json({ error: 'Application not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Fetch application error:', err.message);
    res.status(500).json({ error: 'Could not fetch application.' });
  }
});

router.patch('/admin/applications/:id/status', requireAdmin, async (req, res) => {
  const { status } = req.body;
  if (!VALID_STATUSES.includes(status)) {
    return res.status(400).json({ error: `Status must be one of: ${VALID_STATUSES.join(', ')}` });
  }
  try {
    const result = await pool.query(
      'UPDATE student_applications SET status = $1 WHERE id = $2 RETURNING *',
      [status, req.params.id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Application not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update application status error:', err.message);
    res.status(500).json({ error: 'Could not update application status.' });
  }
});

router.delete('/admin/applications/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM student_applications WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Application not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete application error:', err.message);
    res.status(500).json({ error: 'Could not delete application.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): dashboard summary stats
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Admin (protected): customer accounts (jobseeker + employer profiles)
// ---------------------------------------------------------------------------
router.get('/admin/users', requireAdmin, async (req, res) => {
  try {
    const { role } = req.query;
    const params = [];
    let where = '';
    if (role === 'jobseeker' || role === 'employer') {
      params.push(role);
      where = 'WHERE role = $1';
    }
    const { rows } = await pool.query(
      `SELECT id, role, email, full_name, phone, job_title, industries,
              company_name, contact_name, headcount, google_id IS NOT NULL AS has_google,
              email_verified, is_suspended, created_at
       FROM users ${where} ORDER BY created_at DESC`,
      params
    );
    res.json(rows);
  } catch (err) {
    console.error('Admin users list error:', err.message);
    res.status(500).json({ error: 'Could not load customer accounts.' });
  }
});

router.get('/admin/users/:id', requireAdmin, async (req, res) => {
  try {
    const { rows: userRows } = await pool.query(
      'SELECT id, role, email, full_name, phone, job_title, industries, company_name, contact_name, headcount, email_verified, is_suspended, created_at FROM users WHERE id = $1',
      [req.params.id]
    );
    const user = userRows[0];
    if (!user) return res.status(404).json({ error: 'Account not found.' });

    let applications = [];
    let inquiries = [];
    if (user.role === 'jobseeker') {
      const { rows } = await pool.query('SELECT * FROM jobseeker_applications WHERE user_id = $1 ORDER BY created_at DESC', [user.id]);
      applications = rows;
    } else {
      const { rows } = await pool.query('SELECT * FROM employer_inquiries WHERE user_id = $1 ORDER BY created_at DESC', [user.id]);
      inquiries = rows;
    }
    res.json({ user, applications, inquiries });
  } catch (err) {
    console.error('Admin user detail error:', err.message);
    res.status(500).json({ error: 'Could not load this account.' });
  }
});

router.delete('/admin/users/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM users WHERE id = $1', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Account not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Admin user delete error:', err.message);
    res.status(500).json({ error: 'Could not delete this account.' });
  }
});

// Full admin control over a customer's profile — any field, including
// suspending the account (blocks login without deleting their history).
router.put('/admin/users/:id', requireAdmin, async (req, res) => {
  const b = req.body;
  try {
    const { rows } = await pool.query(
      `UPDATE users SET
         full_name = COALESCE($1, full_name),
         phone = COALESCE($2, phone),
         job_title = COALESCE($3, job_title),
         headline = COALESCE($4, headline),
         bio = COALESCE($5, bio),
         location = COALESCE($6, location),
         company_name = COALESCE($7, company_name),
         contact_name = COALESCE($8, contact_name),
         headcount = COALESCE($9, headcount),
         is_suspended = COALESCE($10, is_suspended)
       WHERE id = $11 RETURNING *`,
      [
        b.full_name ?? null, b.phone ?? null, b.job_title ?? null, b.headline ?? null,
        b.bio ?? null, b.location ?? null, b.company_name ?? null, b.contact_name ?? null,
        b.headcount ?? null, typeof b.is_suspended === 'boolean' ? b.is_suspended : null,
        req.params.id,
      ]
    );
    if (!rows[0]) return res.status(404).json({ error: 'Account not found.' });
    res.json({ success: true, user: publicUser(rows[0]) });
  } catch (err) {
    console.error('Admin user update error:', err.message);
    res.status(500).json({ error: 'Could not update this account.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): customer messaging
// ---------------------------------------------------------------------------

// One row per customer who has an active conversation, with their latest
// message and an unread count — the admin "inbox" list.
router.get('/admin/messages', requireAdmin, async (req, res) => {
  try {
    const { rows } = await pool.query(`
      SELECT u.id AS user_id, u.role, u.email,
             COALESCE(u.company_name, u.full_name) AS name,
             m.message AS last_message, m.sender AS last_sender, m.created_at AS last_at,
             (SELECT COUNT(*)::int FROM customer_messages WHERE user_id = u.id AND sender = 'customer' AND is_read = false) AS unread_count
      FROM customer_messages m
      JOIN users u ON u.id = m.user_id
      WHERE m.id IN (SELECT MAX(id) FROM customer_messages GROUP BY user_id)
      ORDER BY m.created_at DESC
    `);
    res.json(rows);
  } catch (err) {
    console.error('Admin messages inbox error:', err.message);
    res.status(500).json({ error: 'Could not load messages.' });
  }
});

router.get('/admin/messages/:userId', requireAdmin, async (req, res) => {
  try {
    const { rows } = await pool.query(
      'SELECT * FROM customer_messages WHERE user_id = $1 ORDER BY created_at ASC',
      [req.params.userId]
    );
    await pool.query(
      "UPDATE customer_messages SET is_read = true WHERE user_id = $1 AND sender = 'customer' AND is_read = false",
      [req.params.userId]
    );
    res.json(rows);
  } catch (err) {
    console.error('Admin messages thread error:', err.message);
    res.status(500).json({ error: 'Could not load this conversation.' });
  }
});

router.post('/admin/messages/:userId', requireAdmin, async (req, res) => {
  const { message } = req.body;
  if (!message || !message.trim()) {
    return res.status(400).json({ error: 'Message cannot be empty.' });
  }
  try {
    const { rows } = await pool.query(
      `INSERT INTO customer_messages (user_id, sender, message, is_read) VALUES ($1, 'admin', $2, true) RETURNING *`,
      [req.params.userId, message.trim()]
    );
    res.status(201).json(rows[0]);
  } catch (err) {
    console.error('Admin send message error:', err.message);
    res.status(500).json({ error: 'Could not send your reply.' });
  }
});

router.get('/admin/stats', requireAdmin, async (req, res) => {
  try {
    const [apps, byStatus, contacts, users] = await Promise.all([
      pool.query('SELECT COUNT(*)::int AS total FROM student_applications'),
      pool.query('SELECT status, COUNT(*)::int AS count FROM student_applications GROUP BY status'),
      pool.query('SELECT COUNT(*)::int AS total FROM contacts'),
      pool.query("SELECT role, COUNT(*)::int AS count FROM users GROUP BY role"),
    ]);
    const usersByRole = users.rows.reduce((acc, r) => ({ ...acc, [r.role]: r.count }), {});
    res.json({
      totalApplications: apps.rows[0].total,
      totalContacts: contacts.rows[0].total,
      totalUsers: (usersByRole.jobseeker || 0) + (usersByRole.employer || 0),
      totalJobseekers: usersByRole.jobseeker || 0,
      totalEmployers: usersByRole.employer || 0,
      byStatus: byStatus.rows.reduce((acc, r) => ({ ...acc, [r.status]: r.count }), {}),
    });
  } catch (err) {
    console.error('Fetch stats error:', err.message);
    res.status(500).json({ error: 'Could not fetch stats.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): Excel export of all student applications
// ---------------------------------------------------------------------------
router.get('/admin/export-applications', requireAdmin, async (req, res) => {
  try {
    const { rows } = await pool.query(
      `SELECT id, full_name, email, phone,
              ssc_board, ssc_year, ssc_gpa, ssc_certificate_url,
              hsc_board, hsc_year, hsc_gpa, hsc_certificate_url,
              honours_subject, honours_institution, honours_result, honours_year, honours_certificate_url,
              masters_subject, masters_institution, masters_result, masters_year, masters_certificate_url,
              ielts_score, ielts_test_date, ielts_certificate_url,
              status, created_at
       FROM student_applications
       ORDER BY created_at DESC`
    );

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Nextstep Immigration';
    wb.created = new Date();

    const sheet = wb.addWorksheet('Applications', { views: [{ state: 'frozen', ySplit: 1 }] });

    sheet.columns = [
      { header: 'ID', key: 'id', width: 6 },
      { header: 'Full Name', key: 'full_name', width: 24 },
      { header: 'Email', key: 'email', width: 26 },
      { header: 'Phone', key: 'phone', width: 16 },
      { header: 'SSC Board', key: 'ssc_board', width: 14 },
      { header: 'SSC Year', key: 'ssc_year', width: 10 },
      { header: 'SSC GPA', key: 'ssc_gpa', width: 10 },
      { header: 'SSC Certificate', key: 'ssc_certificate_url', width: 30 },
      { header: 'HSC Board', key: 'hsc_board', width: 14 },
      { header: 'HSC Year', key: 'hsc_year', width: 10 },
      { header: 'HSC GPA', key: 'hsc_gpa', width: 10 },
      { header: 'HSC Certificate', key: 'hsc_certificate_url', width: 30 },
      { header: 'Honours Subject', key: 'honours_subject', width: 20 },
      { header: 'Honours Institution', key: 'honours_institution', width: 24 },
      { header: 'Honours Result', key: 'honours_result', width: 16 },
      { header: 'Honours Year', key: 'honours_year', width: 12 },
      { header: 'Honours Certificate', key: 'honours_certificate_url', width: 30 },
      { header: "Master's Subject", key: 'masters_subject', width: 20 },
      { header: "Master's Institution", key: 'masters_institution', width: 24 },
      { header: "Master's Result", key: 'masters_result', width: 16 },
      { header: "Master's Year", key: 'masters_year', width: 12 },
      { header: "Master's Certificate", key: 'masters_certificate_url', width: 30 },
      { header: 'IELTS Score', key: 'ielts_score', width: 12 },
      { header: 'IELTS Test Date', key: 'ielts_test_date', width: 16 },
      { header: 'IELTS Certificate', key: 'ielts_certificate_url', width: 30 },
      { header: 'Status', key: 'status', width: 12 },
      { header: 'Submitted At', key: 'created_at', width: 20 },
    ];

    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF12213B' } };
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFF6F4EE' } };

    rows.forEach((r) => {
      sheet.addRow({
        ...r,
        ielts_test_date: r.ielts_test_date ? new Date(r.ielts_test_date).toLocaleDateString() : '',
        created_at: r.created_at ? new Date(r.created_at).toLocaleString() : '',
      });
    });

    sheet.autoFilter = { from: 'A1', to: `${sheet.getColumn(sheet.columns.length).letter}1` };

    const filename = `student-applications-${new Date().toISOString().slice(0, 10)}.xlsx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);

    await wb.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error('Export failed:', err);
    res.status(500).json({ error: 'Failed to generate Excel export.' });
  }
});


// Only allow normal links in admin-entered buttons (blocks "javascript:" etc.).
function safeLink(v) {
  if (typeof v !== 'string') return null;
  const t = v.trim();
  if (!t) return null;
  if (/^(https?:\/\/|mailto:|tel:|\/|#)/i.test(t) && !/^\/\//.test(t)) return t.slice(0, 2000);
  if (/^\/\//.test(t)) return ('https:' + t).slice(0, 2000);
  if (/^[a-z][a-z0-9+.-]*:/i.test(t)) return null; // any other scheme (javascript:, data:, ...)
  return 'https://' + t.slice(0, 2000);              // "example.com/page" -> https link
}

// ---------------------------------------------------------------------------
// Admin (protected): upcoming events management
// ---------------------------------------------------------------------------
router.get('/admin/events', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM events ORDER BY display_order ASC, event_date ASC NULLS LAST, created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch admin events error:', err.message);
    res.status(500).json({ error: 'Could not fetch events.' });
  }
});

router.post('/admin/events', requireAdmin, (req, res) => {
  eventImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Event image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.title) {
      return res.status(400).json({ error: 'Title is required.' });
    }

    try {
      const imageUrl = req.file ? req.file.path : (b.image_url || null);
      const result = await pool.query(
        `INSERT INTO events
          (title, subtitle, description, location, event_date, event_time, image_url,
           badge_label, cta_label, cta_link, is_active, display_order)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12)
         RETURNING *`,
        [
          b.title,
          b.subtitle || null,
          b.description || null,
          b.location || null,
          b.event_date || null,
          b.event_time || null,
          imageUrl,
          b.badge_label || null,
          b.cta_label || 'Learn more',
          safeLink(b.cta_link),
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
        ]
      );
      res.status(201).json(result.rows[0]);
    } catch (err) {
      console.error('Create event error:', err.message);
      res.status(500).json({ error: 'Could not create event.' });
    }
  });
});

router.put('/admin/events/:id', requireAdmin, (req, res) => {
  eventImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Event image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.title) {
      return res.status(400).json({ error: 'Title is required.' });
    }

    try {
      const existing = await pool.query('SELECT image_url FROM events WHERE id = $1', [req.params.id]);
      if (existing.rows.length === 0) return res.status(404).json({ error: 'Event not found.' });

      const imageUrl = req.file ? req.file.path : (b.image_url || existing.rows[0].image_url);

      const result = await pool.query(
        `UPDATE events SET
          title=$1, subtitle=$2, description=$3, location=$4, event_date=$5, event_time=$6,
          image_url=$7, badge_label=$8, cta_label=$9, cta_link=$10, is_active=$11, display_order=$12
         WHERE id=$13
         RETURNING *`,
        [
          b.title,
          b.subtitle || null,
          b.description || null,
          b.location || null,
          b.event_date || null,
          b.event_time || null,
          imageUrl,
          b.badge_label || null,
          b.cta_label || 'Learn more',
          safeLink(b.cta_link),
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
          req.params.id,
        ]
      );
      res.json(result.rows[0]);
    } catch (err) {
      console.error('Update event error:', err.message);
      res.status(500).json({ error: 'Could not update event.' });
    }
  });
});

router.patch('/admin/events/:id/toggle', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      'UPDATE events SET is_active = NOT is_active WHERE id = $1 RETURNING *',
      [req.params.id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Event not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Toggle event error:', err.message);
    res.status(500).json({ error: 'Could not update event.' });
  }
});

router.delete('/admin/events/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM events WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Event not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete event error:', err.message);
    res.status(500).json({ error: 'Could not delete event.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): popular destinations
// ---------------------------------------------------------------------------
router.get('/admin/destinations', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM destinations ORDER BY display_order ASC, created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch admin destinations error:', err.message);
    res.status(500).json({ error: 'Could not fetch destinations.' });
  }
});

router.post('/admin/destinations', requireAdmin, (req, res) => {
  destinationImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Destination image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.country || !b.title) {
      return res.status(400).json({ error: 'Country and title are required.' });
    }

    try {
      const imageUrl = req.file ? req.file.path : (b.image_url || null);
      const result = await pool.query(
        `INSERT INTO destinations
          (country, flag_emoji, title, description, rating, image_url,
           cta_label, cta_link, is_active, display_order)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10)
         RETURNING *`,
        [
          b.country,
          b.flag_emoji || null,
          b.title,
          b.description || null,
          b.rating === '' || b.rating === undefined ? null : Number(b.rating),
          imageUrl,
          b.cta_label || 'View tour',
          safeLink(b.cta_link),
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
        ]
      );
      res.status(201).json(result.rows[0]);
    } catch (err) {
      console.error('Create destination error:', err.message);
      res.status(500).json({ error: 'Could not create destination.' });
    }
  });
});

router.put('/admin/destinations/:id', requireAdmin, (req, res) => {
  destinationImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Destination image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.country || !b.title) {
      return res.status(400).json({ error: 'Country and title are required.' });
    }

    try {
      const existing = await pool.query('SELECT image_url FROM destinations WHERE id = $1', [req.params.id]);
      if (existing.rows.length === 0) return res.status(404).json({ error: 'Destination not found.' });

      const imageUrl = req.file ? req.file.path : (b.image_url || existing.rows[0].image_url);

      const result = await pool.query(
        `UPDATE destinations SET
          country=$1, flag_emoji=$2, title=$3, description=$4, rating=$5,
          image_url=$6, cta_label=$7, cta_link=$8, is_active=$9, display_order=$10
         WHERE id=$11
         RETURNING *`,
        [
          b.country,
          b.flag_emoji || null,
          b.title,
          b.description || null,
          b.rating === '' || b.rating === undefined ? null : Number(b.rating),
          imageUrl,
          b.cta_label || 'View tour',
          safeLink(b.cta_link),
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
          req.params.id,
        ]
      );
      res.json(result.rows[0]);
    } catch (err) {
      console.error('Update destination error:', err.message);
      res.status(500).json({ error: 'Could not update destination.' });
    }
  });
});

router.patch('/admin/destinations/:id/toggle', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      'UPDATE destinations SET is_active = NOT is_active WHERE id = $1 RETURNING *',
      [req.params.id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Destination not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Toggle destination error:', err.message);
    res.status(500).json({ error: 'Could not update destination.' });
  }
});

router.delete('/admin/destinations/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM destinations WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Destination not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete destination error:', err.message);
    res.status(500).json({ error: 'Could not delete destination.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): success stories
// ---------------------------------------------------------------------------
router.get('/admin/success-stories', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM success_stories ORDER BY display_order ASC, created_at DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch admin success stories error:', err.message);
    res.status(500).json({ error: 'Could not fetch success stories.' });
  }
});

router.post('/admin/success-stories', requireAdmin, (req, res) => {
  successStoryImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Success story image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.client_name || !b.title) {
      return res.status(400).json({ error: 'Client name and headline are required.' });
    }

    try {
      const imageUrl = req.file ? req.file.path : (b.image_url || null);
      const result = await pool.query(
        `INSERT INTO success_stories
          (client_name, destination, visa_type, title, story, image_url, is_active, display_order)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8)
         RETURNING *`,
        [
          b.client_name,
          b.destination || null,
          b.visa_type || null,
          b.title,
          b.story || null,
          imageUrl,
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
        ]
      );
      res.status(201).json(result.rows[0]);
    } catch (err) {
      console.error('Create success story error:', err.message);
      res.status(500).json({ error: 'Could not create success story.' });
    }
  });
});

router.put('/admin/success-stories/:id', requireAdmin, (req, res) => {
  successStoryImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Success story image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }

    const b = req.body;
    if (!b.client_name || !b.title) {
      return res.status(400).json({ error: 'Client name and headline are required.' });
    }

    try {
      const existing = await pool.query('SELECT image_url FROM success_stories WHERE id = $1', [req.params.id]);
      if (existing.rows.length === 0) return res.status(404).json({ error: 'Success story not found.' });

      const imageUrl = req.file ? req.file.path : (b.image_url || existing.rows[0].image_url);

      const result = await pool.query(
        `UPDATE success_stories SET
          client_name=$1, destination=$2, visa_type=$3, title=$4, story=$5,
          image_url=$6, is_active=$7, display_order=$8
         WHERE id=$9
         RETURNING *`,
        [
          b.client_name,
          b.destination || null,
          b.visa_type || null,
          b.title,
          b.story || null,
          imageUrl,
          b.is_active === undefined ? true : b.is_active === 'true' || b.is_active === true,
          Number.isFinite(Number(b.display_order)) ? Number(b.display_order) : 0,
          req.params.id,
        ]
      );
      res.json(result.rows[0]);
    } catch (err) {
      console.error('Update success story error:', err.message);
      res.status(500).json({ error: 'Could not update success story.' });
    }
  });
});

router.patch('/admin/success-stories/:id/toggle', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      'UPDATE success_stories SET is_active = NOT is_active WHERE id = $1 RETURNING *',
      [req.params.id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Success story not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Toggle success story error:', err.message);
    res.status(500).json({ error: 'Could not update success story.' });
  }
});

router.delete('/admin/success-stories/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM success_stories WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Success story not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete success story error:', err.message);
    res.status(500).json({ error: 'Could not delete success story.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): site settings (WhatsApp chat config)
// ---------------------------------------------------------------------------
router.get('/admin/settings', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT key, value FROM site_settings');
    const settings = result.rows.reduce((acc, r) => ({ ...acc, [r.key]: r.value }), {});
    res.json({
      whatsapp_enabled: settings.whatsapp_enabled === 'true',
      whatsapp_number: settings.whatsapp_number || '',
      whatsapp_message: settings.whatsapp_message || 'Hi! I would like to know more about your services.',
      study_promo_popup_enabled: settings.study_promo_popup_enabled === 'true',
      study_promo_popup_image: settings.study_promo_popup_image || 'images/study-italy-popup.jpg',
    });
  } catch (err) {
    console.error('Fetch admin settings error:', err.message);
    res.status(500).json({ error: 'Could not fetch settings.' });
  }
});

router.put('/admin/settings', requireAdmin, async (req, res) => {
  const { whatsapp_enabled, whatsapp_number, whatsapp_message, study_promo_popup_enabled, study_promo_popup_image } = req.body;
  try {
    const entries = [
      ['whatsapp_enabled', String(!!whatsapp_enabled)],
      ['whatsapp_number', whatsapp_number || ''],
      ['whatsapp_message', whatsapp_message || ''],
      ['study_promo_popup_enabled', String(!!study_promo_popup_enabled)],
    ];
    // Only touch the image if one was actually supplied — lets the toggle be
    // saved on its own without clobbering the currently-set flyer image.
    if (study_promo_popup_image) {
      entries.push(['study_promo_popup_image', study_promo_popup_image]);
    }
    for (const [key, value] of entries) {
      await pool.query(
        `INSERT INTO site_settings (key, value) VALUES ($1, $2)
         ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value`,
        [key, value]
      );
    }
    res.json({ success: true });
  } catch (err) {
    console.error('Update settings error:', err.message);
    res.status(500).json({ error: 'Could not update settings.' });
  }
});

// Upload/replace the "Study in Italy" popup flyer image — separate endpoint
// so the rest of the settings form can stay a plain JSON PUT.
router.post('/admin/settings/study-promo-image', requireAdmin, (req, res) => {
  studyPromoImageUpload(req, res, async (uploadErr) => {
    if (uploadErr) {
      console.error('Study promo image upload error:', uploadErr.message);
      const message = uploadErr.code === 'LIMIT_FILE_SIZE'
        ? 'Image is larger than 5MB.'
        : uploadErr.message || 'Image upload failed.';
      return res.status(400).json({ error: message });
    }
    if (!req.file) return res.status(400).json({ error: 'No image was uploaded.' });

    try {
      await pool.query(
        `INSERT INTO site_settings (key, value) VALUES ('study_promo_popup_image', $1)
         ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value`,
        [req.file.path]
      );
      res.json({ success: true, image_url: req.file.path });
    } catch (err) {
      console.error('Save study promo image error:', err.message);
      res.status(500).json({ error: 'Could not save the popup image.' });
    }
  });
});

// ---------------------------------------------------------------------------
// Admin (protected): invoices
// ---------------------------------------------------------------------------
const VALID_INVOICE_STATUSES = ['unpaid', 'partial', 'paid', 'cancelled', 'overdue', 'draft'];

function computeInvoiceTotal(items, discount, taxPercent) {
  const subtotal = (items || []).reduce(
    (sum, it) => sum + (Number(it.qty) || 0) * (Number(it.unit_price) || 0),
    0
  );
  const afterDiscount = Math.max(subtotal - (Number(discount) || 0), 0);
  const total = afterDiscount + (afterDiscount * (Number(taxPercent) || 0)) / 100;
  return Math.round(total * 100) / 100;
}

router.get('/admin/invoices', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('SELECT * FROM invoices ORDER BY invoice_date DESC, id DESC');
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch admin invoices error:', err.message);
    res.status(500).json({ error: 'Could not fetch invoices.' });
  }
});

// Suggests the next sequential invoice number, e.g. INV-0001 -> INV-0002.
router.get('/admin/invoices/next-number', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      `SELECT invoice_number FROM invoices ORDER BY id DESC LIMIT 1`
    );
    let nextNum = 1;
    if (result.rows.length) {
      const match = result.rows[0].invoice_number.match(/(\d+)$/);
      if (match) nextNum = parseInt(match[1], 10) + 1;
    }
    res.json({ invoice_number: `INV-${String(nextNum).padStart(4, '0')}` });
  } catch (err) {
    console.error('Next invoice number error:', err.message);
    res.status(500).json({ error: 'Could not generate invoice number.' });
  }
});

router.post('/admin/invoices', requireAdmin, async (req, res) => {
  const b = req.body;
  if (!b.invoice_number || !b.client_name || !Array.isArray(b.items) || b.items.length === 0) {
    return res.status(400).json({ error: 'Invoice number, client name, and at least one item are required.' });
  }
  const status = VALID_INVOICE_STATUSES.includes(b.status) ? b.status : 'unpaid';

  try {
    const result = await pool.query(
      `INSERT INTO invoices
        (invoice_number, invoice_date, due_date, client_name, client_email, client_phone,
         client_address, items, discount, tax_percent, currency, notes, status)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13)
       RETURNING *`,
      [
        b.invoice_number,
        b.invoice_date || new Date().toISOString().slice(0, 10),
        b.due_date || null,
        b.client_name,
        b.client_email || null,
        b.client_phone || null,
        b.client_address || null,
        JSON.stringify(b.items),
        Number(b.discount) || 0,
        Number(b.tax_percent) || 0,
        b.currency || 'BDT',
        b.notes || null,
        status,
      ]
    );
    res.status(201).json(result.rows[0]);
  } catch (err) {
    console.error('Create invoice error:', err.message);
    if (err.code === '23505') {
      return res.status(409).json({ error: 'An invoice with that number already exists.' });
    }
    res.status(500).json({ error: 'Could not create invoice.' });
  }
});

router.put('/admin/invoices/:id', requireAdmin, async (req, res) => {
  const b = req.body;
  if (!b.invoice_number || !b.client_name || !Array.isArray(b.items) || b.items.length === 0) {
    return res.status(400).json({ error: 'Invoice number, client name, and at least one item are required.' });
  }
  const status = VALID_INVOICE_STATUSES.includes(b.status) ? b.status : 'unpaid';

  try {
    const result = await pool.query(
      `UPDATE invoices SET
        invoice_number=$1, invoice_date=$2, due_date=$3, client_name=$4, client_email=$5,
        client_phone=$6, client_address=$7, items=$8, discount=$9, tax_percent=$10,
        currency=$11, notes=$12, status=$13
       WHERE id=$14
       RETURNING *`,
      [
        b.invoice_number,
        b.invoice_date || new Date().toISOString().slice(0, 10),
        b.due_date || null,
        b.client_name,
        b.client_email || null,
        b.client_phone || null,
        b.client_address || null,
        JSON.stringify(b.items),
        Number(b.discount) || 0,
        Number(b.tax_percent) || 0,
        b.currency || 'BDT',
        b.notes || null,
        status,
        req.params.id,
      ]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Invoice not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update invoice error:', err.message);
    if (err.code === '23505') {
      return res.status(409).json({ error: 'An invoice with that number already exists.' });
    }
    res.status(500).json({ error: 'Could not update invoice.' });
  }
});

router.delete('/admin/invoices/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM invoices WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Invoice not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete invoice error:', err.message);
    res.status(500).json({ error: 'Could not delete invoice.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): staff to-do list
// ---------------------------------------------------------------------------
const VALID_TODO_PRIORITIES = ['low', 'medium', 'high'];
const VALID_TODO_STATUSES = ['pending', 'in_progress', 'done'];

router.get('/admin/todos', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(
      `SELECT * FROM todos ORDER BY
        CASE status WHEN 'pending' THEN 0 WHEN 'in_progress' THEN 1 ELSE 2 END,
        CASE priority WHEN 'high' THEN 0 WHEN 'medium' THEN 1 ELSE 2 END,
        due_date NULLS LAST, id DESC`
    );
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch todos error:', err.message);
    res.status(500).json({ error: 'Could not fetch to-do list.' });
  }
});

router.post('/admin/todos', requireAdmin, async (req, res) => {
  const b = req.body;
  if (!b.title || !b.title.trim()) {
    return res.status(400).json({ error: 'A task title is required.' });
  }
  const priority = VALID_TODO_PRIORITIES.includes(b.priority) ? b.priority : 'medium';
  const status = VALID_TODO_STATUSES.includes(b.status) ? b.status : 'pending';

  try {
    const result = await pool.query(
      `INSERT INTO todos (title, description, assigned_to, priority, status, due_date, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7)
       RETURNING *`,
      [
        b.title.trim(),
        b.description || null,
        b.assigned_to || null,
        priority,
        status,
        b.due_date || null,
        req.admin?.username || null,
      ]
    );
    res.status(201).json(result.rows[0]);
  } catch (err) {
    console.error('Create todo error:', err.message);
    res.status(500).json({ error: 'Could not create the task.' });
  }
});

router.put('/admin/todos/:id', requireAdmin, async (req, res) => {
  const b = req.body;
  if (!b.title || !b.title.trim()) {
    return res.status(400).json({ error: 'A task title is required.' });
  }
  const priority = VALID_TODO_PRIORITIES.includes(b.priority) ? b.priority : 'medium';
  const status = VALID_TODO_STATUSES.includes(b.status) ? b.status : 'pending';

  try {
    const result = await pool.query(
      `UPDATE todos SET
        title=$1, description=$2, assigned_to=$3, priority=$4, status=$5, due_date=$6, updated_at=NOW()
       WHERE id=$7
       RETURNING *`,
      [
        b.title.trim(),
        b.description || null,
        b.assigned_to || null,
        priority,
        status,
        b.due_date || null,
        req.params.id,
      ]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Task not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update todo error:', err.message);
    res.status(500).json({ error: 'Could not update the task.' });
  }
});

router.patch('/admin/todos/:id/status', requireAdmin, async (req, res) => {
  const status = VALID_TODO_STATUSES.includes(req.body.status) ? req.body.status : null;
  if (!status) return res.status(400).json({ error: 'Invalid status.' });

  try {
    const result = await pool.query(
      `UPDATE todos SET status=$1, updated_at=NOW() WHERE id=$2 RETURNING *`,
      [status, req.params.id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Task not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update todo status error:', err.message);
    res.status(500).json({ error: 'Could not update the task status.' });
  }
});

router.delete('/admin/todos/:id', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query('DELETE FROM todos WHERE id = $1 RETURNING id', [req.params.id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Task not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete todo error:', err.message);
    res.status(500).json({ error: 'Could not delete the task.' });
  }
});

// ---------------------------------------------------------------------------
// Admin (protected): expenses
// ---------------------------------------------------------------------------
const EXPENSE_CATEGORIES = ['rent', 'salaries', 'utilities', 'marketing', 'office', 'travel', 'software', 'fees', 'commission', 'other'];
const EXPENSE_CURRENCIES = ['BDT', 'USD', 'EUR', 'GBP'];
const EXPENSE_METHODS = ['cash', 'bank_transfer', 'bkash', 'nagad', 'card', 'other'];
// expense_date is returned as plain text (YYYY-MM-DD) so timezones can never shift it by a day.
const EXPENSE_COLS = `id, title, category, amount, currency, expense_date::text AS expense_date,
  paid_to, payment_method, notes, created_by, created_at, updated_at`;

function parseExpense(b) {
  b = b || {};
  const title = String(b.title || '').trim();
  if (!title) return { error: 'A description is required.' };
  if (title.length > 200) return { error: 'Description is too long (max 200 characters).' };

  const amount = Math.round(Number(b.amount) * 100) / 100;
  if (!Number.isFinite(amount) || amount <= 0 || amount > 9999999999.99) {
    return { error: 'Enter a valid amount greater than zero.' };
  }

  const date = String(b.expense_date || '');
  const d = /^\d{4}-\d{2}-\d{2}$/.test(date) ? new Date(date + 'T00:00:00Z') : null;
  if (!d || isNaN(d) || d.toISOString().slice(0, 10) !== date) return { error: 'A valid date is required.' };

  if (!EXPENSE_CATEGORIES.includes(b.category)) return { error: 'Please choose a valid category.' };
  const currency = b.currency || 'BDT';
  if (!EXPENSE_CURRENCIES.includes(currency)) return { error: 'Invalid currency.' };
  const method = b.payment_method || null;
  if (method && !EXPENSE_METHODS.includes(method)) return { error: 'Invalid payment method.' };

  const paidTo = String(b.paid_to || '').trim();
  const notes = String(b.notes || '').trim();
  if (paidTo.length > 200) return { error: '"Paid to" is too long (max 200 characters).' };
  if (notes.length > 1000) return { error: 'Notes are too long (max 1000 characters).' };

  return { values: [title, b.category, amount, currency, date, paidTo || null, method, notes || null] };
}

router.get('/admin/expenses', requireAdmin, async (req, res) => {
  try {
    const result = await pool.query(`SELECT ${EXPENSE_COLS} FROM expenses ORDER BY expense_date DESC, id DESC`);
    res.json(result.rows);
  } catch (err) {
    console.error('Fetch expenses error:', err.message);
    res.status(500).json({ error: 'Could not fetch expenses.' });
  }
});

router.post('/admin/expenses', requireAdmin, async (req, res) => {
  const parsed = parseExpense(req.body);
  if (parsed.error) return res.status(400).json({ error: parsed.error });
  try {
    const result = await pool.query(
      `INSERT INTO expenses (title, category, amount, currency, expense_date, paid_to, payment_method, notes, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9)
       RETURNING ${EXPENSE_COLS}`,
      [...parsed.values, req.admin?.username || null]
    );
    res.status(201).json(result.rows[0]);
  } catch (err) {
    console.error('Create expense error:', err.message);
    res.status(500).json({ error: 'Could not save the expense.' });
  }
});

router.put('/admin/expenses/:id', requireAdmin, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id < 1) return res.status(404).json({ error: 'Expense not found.' });
  const parsed = parseExpense(req.body);
  if (parsed.error) return res.status(400).json({ error: parsed.error });
  try {
    const result = await pool.query(
      `UPDATE expenses SET
        title=$1, category=$2, amount=$3, currency=$4, expense_date=$5, paid_to=$6,
        payment_method=$7, notes=$8, updated_at=NOW()
       WHERE id=$9
       RETURNING ${EXPENSE_COLS}`,
      [...parsed.values, id]
    );
    if (result.rows.length === 0) return res.status(404).json({ error: 'Expense not found.' });
    res.json(result.rows[0]);
  } catch (err) {
    console.error('Update expense error:', err.message);
    res.status(500).json({ error: 'Could not update the expense.' });
  }
});

router.delete('/admin/expenses/:id', requireAdmin, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id < 1) return res.status(404).json({ error: 'Expense not found.' });
  try {
    const result = await pool.query('DELETE FROM expenses WHERE id = $1 RETURNING id', [id]);
    if (result.rowCount === 0) return res.status(404).json({ error: 'Expense not found.' });
    res.json({ success: true });
  } catch (err) {
    console.error('Delete expense error:', err.message);
    res.status(500).json({ error: 'Could not delete the expense.' });
  }
});

module.exports = router;
module.exports.pool = pool;