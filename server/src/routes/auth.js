import { Router } from 'express';
import { z } from 'zod';
import { User } from '../models/User.js';
import { Workbook } from '../models/Workbook.js';
import { hashPassword, verifyPassword } from '../utils/security.js';
import { config } from '../config.js';
import { clearAuthCookie, requireAuth, setAuthCookie, signAuthToken } from '../middleware/auth.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';

const router = Router();

const registerSchema = z.object({
  email: z.string().email().max(200),
  name: z.string().min(1).max(100),
  password: z.string().min(8).max(200),
});

const loginSchema = z.object({
  email: z.string().email().max(200),
  password: z.string().min(1).max(200),
});

const prefSchema = z.object({
  themePreference: z.enum(['system', 'light', 'dark']),
});

router.post(
  '/register',
  asyncHandler(async (req, res) => {
    const parsed = registerSchema.parse(req.body);
    const email = parsed.email.toLowerCase().trim();
    const existing = await User.findOne({ email });
    if (existing) {
      throw httpError(409, 'An account with this email already exists.');
    }

    const passwordHash = await hashPassword(parsed.password);
    const user = await User.create({
      email,
      name: parsed.name.trim(),
      passwordHash,
    });

    // Create default empty finance workspace.
    const defaultWorkbook = await Workbook.create({
      userId: user._id,
      name: 'My Finance Workbook',
      defaultCurrency: null,
    });

    const token = signAuthToken(user._id);
    setAuthCookie(res, token);

    return res.status(201).json({
      user: user.toJSON(),
      defaultWorkbookId: String(defaultWorkbook._id),
      token,
    });
  })
);

router.post(
  '/login',
  asyncHandler(async (req, res) => {
    const parsed = loginSchema.parse(req.body);
    const email = parsed.email.toLowerCase().trim();
    const user = await User.findOne({ email }).select('+passwordHash');
    if (!user) {
      throw httpError(401, 'Invalid email or password.');
    }

    const valid = await verifyPassword(parsed.password, user.passwordHash);
    if (!valid) {
      throw httpError(401, 'Invalid email or password.');
    }

    const token = signAuthToken(user._id);
    setAuthCookie(res, token);

    return res.json({
      user: user.toJSON(),
      token,
    });
  })
);

router.post('/logout', (_req, res) => {
  clearAuthCookie(res);
  return res.json({ ok: true });
});

router.get(
  '/me',
  requireAuth,
  asyncHandler(async (req, res) => {
    return res.json({ user: req.user.toJSON(), authDisabled: config.disableAuth });
  })
);

router.patch(
  '/preferences',
  requireAuth,
  asyncHandler(async (req, res) => {
    const parsed = prefSchema.parse(req.body);
    req.user.themePreference = parsed.themePreference;
    await req.user.save();
    return res.json({ user: req.user.toJSON() });
  })
);

export default router;
