import crypto from 'crypto';

// Fixed users as specified for this app: admin/admin and guest/guest.
const USERS = {
  admin: { password: 'admin54321', role: 'admin' },
  guest: { password: 'guest', role: 'guest' }
};

const SESSION_TTL_MS = 8 * 60 * 60 * 1000;
const sessions = new Map(); // token -> { username, role, expires }

const safeEqual = (a, b) => {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
};

export const login = (username, password) => {
  const user = Object.hasOwn(USERS, username) ? USERS[username] : null;
  // Always run the comparison so timing doesn't reveal valid usernames
  const ok = safeEqual(password ?? '', user ? user.password : '') && !!user;
  if (!ok) return null;
  const token = crypto.randomBytes(32).toString('base64url');
  sessions.set(token, { username, role: user.role, expires: Date.now() + SESSION_TTL_MS });
  return { token, username, role: user.role };
};

export const logout = (token) => sessions.delete(token);

const getSession = (req) => {
  const header = req.headers.authorization || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : null;
  const session = token ? sessions.get(token) : null;
  if (!session) return null;
  if (session.expires < Date.now()) {
    sessions.delete(token);
    return null;
  }
  return { token, ...session };
};

// Requires a valid session on every request it is applied to
export const requireAuth = (req, res, next) => {
  const session = getSession(req);
  if (!session) return res.status(401).json({ error: 'Authentication required.' });
  req.user = session;
  next();
};

// Requires an authenticated admin (use after requireAuth)
export const requireAdmin = (req, res, next) => {
  if (req.user?.role !== 'admin') return res.status(403).json({ error: 'Admin access required.' });
  next();
};
