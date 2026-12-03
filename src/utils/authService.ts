import {
  signInWithEmailAndPassword,
  signOut,
  onAuthStateChanged,
  User,
} from 'firebase/auth';
import { doc, getDoc } from 'firebase/firestore';
import { auth, db } from '../firebase';

export type UserRole = 'admin' | 'viewer';

export interface AuthSession {
  uid: string;
  username: string;
  displayName: string;
  role: UserRole;
  loginAt: string;
  lastActivityAt: number;
}

export interface LoginResult {
  success: boolean;
  session?: AuthSession;
  error?: string;
}

type AuthSessionListener = (session: AuthSession | null, isReady: boolean) => void;

const INTERNAL_AUTH_DOMAIN = 'painel-fes.app';
const LEGACY_SESSION_STORAGE_KEY = 'painel_fes_auth_session_v1';
export const LAST_ACTIVITY_STORAGE_KEY = 'painel_fes_last_activity_v1';

// Tempo limite de inatividade oculto: 30 minutos (aplicado igualmente para admin e consulta)
export const SESSION_TIMEOUT_MS = 30 * 60 * 1000;

// Mapeamento de aliases digitados no campo "Usuário" para o identificador interno de autenticação
const USERNAME_ALIAS_MAP: Record<string, string> = {
  usuario: 'consulta',
  consulta: 'consulta',
};

let currentSession: AuthSession | null = null;
let authInitialized = false;
let isLoginInProgress = false;
let authListenerStarted = false;
const sessionListeners = new Set<AuthSessionListener>();

function clearLegacyLocalSession(): void {
  try {
    localStorage.removeItem(LEGACY_SESSION_STORAGE_KEY);
  } catch {
    // ignore storage errors
  }
}

function readStoredLastActivity(): number | null {
  try {
    const raw = localStorage.getItem(LAST_ACTIVITY_STORAGE_KEY);
    if (!raw) return null;
    const parsed = Number(raw);
    return Number.isFinite(parsed) && parsed > 0 ? parsed : null;
  } catch {
    return null;
  }
}

function writeStoredLastActivity(timestamp: number): void {
  try {
    localStorage.setItem(LAST_ACTIVITY_STORAGE_KEY, String(timestamp));
  } catch {
    // ignore storage errors
  }
}

function clearStoredLastActivity(): void {
  try {
    localStorage.removeItem(LAST_ACTIVITY_STORAGE_KEY);
  } catch {
    // ignore storage errors
  }
}

function notifyListeners(): void {
  const snapshot = currentSession ? { ...currentSession } : null;
  sessionListeners.forEach((listener) => {
    try {
      listener(snapshot, authInitialized);
    } catch {
      // ignore listener errors
    }
  });
}

export function normalizeUsernameInput(input: string): string {
  return String(input || '')
    .trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
}

export function resolveUsernameToEmail(usernameInput: string): string {
  const normalized = normalizeUsernameInput(usernameInput);
  if (!normalized) return '';
  if (normalized.includes('@')) {
    return normalized;
  }
  const canonicalLocal = USERNAME_ALIAS_MAP[normalized] || normalized;
  const sanitizedLocal = canonicalLocal.replace(/[^a-z0-9._-]/g, '');
  if (!sanitizedLocal) return '';
  return `${sanitizedLocal}@${INTERNAL_AUTH_DOMAIN}`;
}

function deriveLabelsFromUser(
  user: User,
  role: UserRole,
  firestoreDisplayName?: string,
  typedUsername?: string
): { username: string; displayName: string } {
  const emailLocal = (user.email || '').split('@')[0]?.toLowerCase() || '';
  const fallbackName =
    emailLocal === 'consulta' || emailLocal === 'usuario'
      ? 'Consulta'
      : emailLocal
      ? emailLocal.charAt(0).toUpperCase() + emailLocal.slice(1)
      : role === 'admin'
      ? 'Administrador'
      : 'Consulta';

  const displayName =
    firestoreDisplayName?.trim() ||
    user.displayName?.trim() ||
    fallbackName;

  const username =
    typedUsername?.trim() ||
    (emailLocal === 'consulta' ? 'Usuário' : fallbackName);

  return { username, displayName };
}

interface ServerUserProfile {
  role: UserRole;
  displayName?: string;
}

async function fetchUserProfileFromServer(uid: string): Promise<ServerUserProfile | null> {
  const profileRef = doc(db, 'usuarios', uid);
  const snapshot = await getDoc(profileRef);
  if (!snapshot.exists()) {
    return null;
  }
  const data = snapshot.data();
  const role = data?.role;
  if (role !== 'admin' && role !== 'viewer') {
    return null;
  }
  const displayName =
    typeof data?.displayName === 'string' && data.displayName.trim()
      ? data.displayName.trim()
      : undefined;
  return { role, displayName };
}

function mapFirebaseAuthError(error: unknown): string {
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code || '')
      : '';

  switch (code) {
    case 'auth/invalid-credential':
    case 'auth/wrong-password':
    case 'auth/user-not-found':
    case 'auth/invalid-email':
      return 'Usuário ou senha inválidos. Verifique suas credenciais.';
    case 'auth/user-disabled':
      return 'Esta conta de acesso foi desativada pelo administrador.';
    case 'auth/too-many-requests':
      return 'Muitas tentativas seguidas. Aguarde alguns minutos antes de tentar novamente.';
    case 'auth/network-request-failed':
      return 'Falha de conexão com o servidor de autenticação. Verifique sua internet.';
    case 'auth/operation-not-allowed':
      return 'O método de login por e-mail e senha não está habilitado no Firebase.';
    case 'permission-denied':
      return 'Sem permissão para ler o perfil do usuário no servidor. Verifique as regras do Firestore.';
    case 'unavailable':
      return 'Servidor de perfis indisponível no momento. Tente novamente em instantes.';
    default:
      return 'Não foi possível validar seu acesso. Verifique suas credenciais e tente novamente.';
  }
}

function buildVerifiedSession(
  user: User,
  profile: ServerUserProfile,
  activityTimestamp: number,
  typedUsername?: string
): AuthSession {
  const { username, displayName } = deriveLabelsFromUser(
    user,
    profile.role,
    profile.displayName,
    typedUsername
  );
  const loginAt =
    user.metadata?.lastSignInTime
      ? new Date(user.metadata.lastSignInTime).toISOString()
      : new Date(activityTimestamp).toISOString();

  return {
    uid: user.uid,
    username,
    displayName,
    role: profile.role,
    loginAt,
    lastActivityAt: activityTimestamp,
  };
}

function ensureAuthListener(): void {
  if (authListenerStarted) return;
  authListenerStarted = true;
  clearLegacyLocalSession();

  onAuthStateChanged(auth, async (firebaseUser) => {
    if (isLoginInProgress) {
      return;
    }

    if (!firebaseUser) {
      currentSession = null;
      clearStoredLastActivity();
      authInitialized = true;
      notifyListeners();
      return;
    }

    // Verifica timeout de inatividade de 30 minutos ao restaurar sessão existente
    const storedLastActivity = readStoredLastActivity();
    const now = Date.now();
    if (storedLastActivity !== null && now - storedLastActivity >= SESSION_TIMEOUT_MS) {
      currentSession = null;
      clearStoredLastActivity();
      authInitialized = true;
      try {
        await signOut(auth);
      } catch {
        // ignore signOut errors
      }
      notifyListeners();
      return;
    }

    try {
      const profile = await fetchUserProfileFromServer(firebaseUser.uid);
      if (!profile) {
        currentSession = null;
        clearStoredLastActivity();
        authInitialized = true;
        try {
          await signOut(auth);
        } catch {
          // ignore
        }
        notifyListeners();
        return;
      }

      const effectiveActivity = storedLastActivity ?? now;
      if (storedLastActivity === null) {
        writeStoredLastActivity(effectiveActivity);
      }

      currentSession = buildVerifiedSession(firebaseUser, profile, effectiveActivity);
      authInitialized = true;
      notifyListeners();
    } catch {
      currentSession = null;
      clearStoredLastActivity();
      authInitialized = true;
      try {
        await signOut(auth);
      } catch {
        // ignore
      }
      notifyListeners();
    }
  });
}

// Inicia o listener de estado de autenticação do Firebase e limpa sessões antigas do localStorage
ensureAuthListener();

export function isAuthReady(): boolean {
  return authInitialized;
}

export function subscribeAuthSession(listener: AuthSessionListener): () => void {
  ensureAuthListener();
  sessionListeners.add(listener);
  listener(currentSession ? { ...currentSession } : null, authInitialized);
  return () => {
    sessionListeners.delete(listener);
  };
}

export function isSessionExpired(session: AuthSession | null): boolean {
  if (!session) return true;
  const storedActivity = readStoredLastActivity();
  const sessionActivity =
    typeof session.lastActivityAt === 'number' && Number.isFinite(session.lastActivityAt)
      ? session.lastActivityAt
      : Date.parse(session.loginAt || '');

  const latestActivity =
    storedActivity !== null && Number.isFinite(sessionActivity)
      ? Math.max(storedActivity, sessionActivity)
      : storedActivity !== null
      ? storedActivity
      : sessionActivity;

  if (!Number.isFinite(latestActivity)) return true;
  return Date.now() - latestActivity >= SESSION_TIMEOUT_MS;
}

export function getCurrentSession(): AuthSession | null {
  if (!currentSession || !auth.currentUser) {
    return null;
  }
  if (isSessionExpired(currentSession)) {
    void logout();
    return null;
  }
  return { ...currentSession };
}

export function touchSessionActivity(): boolean {
  if (!currentSession || !auth.currentUser) {
    return false;
  }
  if (isSessionExpired(currentSession)) {
    void logout();
    return false;
  }
  const now = Date.now();
  currentSession = {
    ...currentSession,
    lastActivityAt: now,
  };
  writeStoredLastActivity(now);
  return true;
}

export async function login(
  usernameInput: string,
  passwordInput: string
): Promise<LoginResult> {
  const trimmedUsername = String(usernameInput || '').trim();
  const password = String(passwordInput || '');

  if (!trimmedUsername || !password) {
    return { success: false, error: 'Informe o usuário e a senha para acessar.' };
  }

  const resolvedEmail = resolveUsernameToEmail(trimmedUsername);
  if (!resolvedEmail) {
    return { success: false, error: 'Nome de usuário inválido.' };
  }

  isLoginInProgress = true;
  try {
    const credential = await signInWithEmailAndPassword(auth, resolvedEmail, password);
    const firebaseUser = credential.user;

    let profile: ServerUserProfile | null = null;
    try {
      profile = await fetchUserProfileFromServer(firebaseUser.uid);
    } catch (profileErr) {
      await signOut(auth).catch(() => {});
      currentSession = null;
      clearStoredLastActivity();
      return {
        success: false,
        error: mapFirebaseAuthError(profileErr),
      };
    }

    if (!profile) {
      await signOut(auth).catch(() => {});
      currentSession = null;
      clearStoredLastActivity();
      return {
        success: false,
        error:
          'Seu perfil de acesso ainda não foi cadastrado no servidor. Contate o administrador.',
      };
    }

    const now = Date.now();
    clearLegacyLocalSession();
    writeStoredLastActivity(now);

    const session = buildVerifiedSession(firebaseUser, profile, now, trimmedUsername);
    currentSession = session;
    authInitialized = true;

    return { success: true, session: { ...session } };
  } catch (err) {
    currentSession = null;
    clearStoredLastActivity();
    return {
      success: false,
      error: mapFirebaseAuthError(err),
    };
  } finally {
    isLoginInProgress = false;
  }
}

export async function logout(): Promise<void> {
  currentSession = null;
  clearLegacyLocalSession();
  clearStoredLastActivity();
  authInitialized = true;
  notifyListeners();
  try {
    if (auth.currentUser) {
      await signOut(auth);
    }
  } catch {
    // ignore signOut errors
  }
}

export function isAdmin(session?: AuthSession | null): boolean {
  const effective = session === undefined ? getCurrentSession() : session;
  return effective?.role === 'admin';
}

export const authService = {
  SESSION_TIMEOUT_MS,
  LAST_ACTIVITY_STORAGE_KEY,
  isAuthReady,
  subscribeAuthSession,
  getCurrentSession,
  isSessionExpired,
  touchSessionActivity,
  resolveUsernameToEmail,
  login,
  logout,
  isAdmin,
};
