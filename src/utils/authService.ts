export type UserRole = 'admin' | 'viewer';

export interface AuthSession {
  username: string;
  displayName: string;
  role: UserRole;
  loginAt: string;
  lastActivityAt: number;
}

const SESSION_STORAGE_KEY = 'painel_fes_auth_session_v1';

// Tempo limite de sessão oculto: 30 minutos (aplicado igualmente para admin e consulta)
export const SESSION_TIMEOUT_MS = 30 * 60 * 1000;

interface CredentialEntry {
  usernames: string[];
  canonicalUsername: string;
  password: string;
  displayName: string;
  role: UserRole;
}

const VALID_CREDENTIALS: CredentialEntry[] = [
  {
    usernames: ['kevyn'],
    canonicalUsername: 'Kevyn',
    password: 'Casa134*',
    displayName: 'Kevyn',
    role: 'admin',
  },
  {
    usernames: ['usuario', 'consulta'],
    canonicalUsername: 'Usuário',
    password: 'fes2026@',
    displayName: 'Consulta',
    role: 'viewer',
  },
];

function normalizeUsernameInput(input: string): string {
  return String(input || '')
    .trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
}

export function isSessionExpired(session: AuthSession | null): boolean {
  if (!session) return true;
  const lastActivity =
    typeof session.lastActivityAt === 'number' && Number.isFinite(session.lastActivityAt)
      ? session.lastActivityAt
      : Date.parse(session.loginAt || '');
  if (!Number.isFinite(lastActivity)) return true;
  return Date.now() - lastActivity >= SESSION_TIMEOUT_MS;
}

export function getCurrentSession(): AuthSession | null {
  try {
    const raw = localStorage.getItem(SESSION_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as AuthSession;
    if (
      parsed &&
      typeof parsed.username === 'string' &&
      (parsed.role === 'admin' || parsed.role === 'viewer')
    ) {
      if (typeof parsed.lastActivityAt !== 'number' || !Number.isFinite(parsed.lastActivityAt)) {
        const loginMs = Date.parse(parsed.loginAt || '');
        parsed.lastActivityAt = Number.isFinite(loginMs) ? loginMs : Date.now();
      }
      if (isSessionExpired(parsed)) {
        localStorage.removeItem(SESSION_STORAGE_KEY);
        return null;
      }
      return parsed;
    }
    return null;
  } catch {
    return null;
  }
}

export function touchSessionActivity(): boolean {
  try {
    const raw = localStorage.getItem(SESSION_STORAGE_KEY);
    if (!raw) return false;
    const parsed = JSON.parse(raw) as AuthSession;
    if (!parsed || (parsed.role !== 'admin' && parsed.role !== 'viewer')) {
      return false;
    }
    if (isSessionExpired(parsed)) {
      localStorage.removeItem(SESSION_STORAGE_KEY);
      return false;
    }
    parsed.lastActivityAt = Date.now();
    localStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(parsed));
    return true;
  } catch {
    return false;
  }
}

export function login(
  usernameInput: string,
  passwordInput: string
): { success: boolean; session?: AuthSession; error?: string } {
  const normalizedUser = normalizeUsernameInput(usernameInput);
  const password = passwordInput.trim();

  if (!normalizedUser || !password) {
    return { success: false, error: 'Informe o usuário e a senha para acessar.' };
  }

  const match = VALID_CREDENTIALS.find(
    (c) => c.usernames.includes(normalizedUser) && c.password === password
  );

  if (!match) {
    return { success: false, error: 'Usuário ou senha inválidos. Verifique suas credenciais.' };
  }

  const now = Date.now();
  const session: AuthSession = {
    username: match.canonicalUsername,
    displayName: match.displayName,
    role: match.role,
    loginAt: new Date(now).toISOString(),
    lastActivityAt: now,
  };

  try {
    localStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(session));
  } catch {
    // fallback if storage is blocked
  }

  return { success: true, session };
}

export function logout(): void {
  try {
    localStorage.removeItem(SESSION_STORAGE_KEY);
  } catch {
    // ignore
  }
}

export function isAdmin(session?: AuthSession | null): boolean {
  const effective = session === undefined ? getCurrentSession() : session;
  return effective?.role === 'admin';
}

export const authService = {
  SESSION_TIMEOUT_MS,
  getCurrentSession,
  isSessionExpired,
  touchSessionActivity,
  login,
  logout,
  isAdmin,
};
