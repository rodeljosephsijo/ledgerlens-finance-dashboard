import crypto from 'node:crypto';
import jwt from 'jsonwebtoken';
import { config } from '../config.js';
import { User } from '../models/User.js';
import { Workbook } from '../models/Workbook.js';
import { hashPassword } from '../utils/security.js';

const LOCAL_EMAIL = 'local@ledgerlens.local';
let ensureLocalUserPromise = null;

async function ensureLocalUser() {
  if (ensureLocalUserPromise) return ensureLocalUserPromise;
  ensureLocalUserPromise = (async () => {
    let user = await User.findOne({ email: LOCAL_EMAIL });
    if (!user) {
      const randomSecret = crypto.randomBytes(24).toString('hex');
      const passwordHash = await hashPassword(randomSecret);
      user = await User.create({
        email: LOCAL_EMAIL,
        name: 'Local Tester',
        passwordHash,
      });
    }
    const wbCount = await Workbook.countDocuments({ userId: user._id });
    if (wbCount === 0) {
      await Workbook.create({
        userId: user._id,
        name: 'My Finance Workbook',
        defaultCurrency: null,
      });
    }
    return user;
  })().finally(() => {
    ensureLocalUserPromise = null;
  });
  return ensureLocalUserPromise;
}

export function signAuthToken(userId) {
  return jwt.sign({ sub: String(userId) }, config.jwtSecret, { expiresIn: config.jwtExpiresIn });
}

export function setAuthCookie(res, token) {
  res.cookie(config.cookieName, token, {
    httpOnly: true,
    sameSite: 'lax',
    secure: config.isProd,
    maxAge: 7 * 24 * 60 * 60 * 1000,
    path: '/',
  });
}

export function clearAuthCookie(res) {
  res.clearCookie(config.cookieName, {
    httpOnly: true,
    sameSite: 'lax',
    secure: config.isProd,
    path: '/',
  });
}

export async function requireAuth(req, res, next) {
  try {
    let token = req.cookies?.[config.cookieName] || null;
    if (!token && req.headers.authorization?.startsWith('Bearer ')) {
      token = req.headers.authorization.slice(7).trim();
    }
    if (!token) {
      if (config.disableAuth) {
        req.user = await ensureLocalUser();
        return next();
      }
      return res.status(401).json({ error: 'Authentication required.' });
    }
    const payload = jwt.verify(token, config.jwtSecret);
    const user = await User.findById(payload.sub);
    if (!user) {
      if (config.disableAuth) {
        req.user = await ensureLocalUser();
        return next();
      }
      return res.status(401).json({ error: 'Session is invalid or user no longer exists.' });
    }
    req.user = user;
    return next();
  } catch {
    if (config.disableAuth) {
      req.user = await ensureLocalUser();
      return next();
    }
    return res.status(401).json({ error: 'Invalid or expired session.' });
  }
}
