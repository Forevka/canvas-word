// Dashboard auth — a single admin (username + password) and a stateless signed
// bearer token. No session table: the token is its own proof (HMAC-signed payload),
// so any server instance with the same secret accepts it.
//
//   POST /admin/login { username, password }  ->  { token, expiresAt }
//   Authorization: Bearer <token>             ->  the admin routes
import { createHmac, timingSafeEqual } from "node:crypto";

export interface AdminCredentials {
  username: string;
  password: string;
  /** Signs the login tokens. */
  tokenSecret: string;
  tokenTtlMs?: number;
}

/** ADMIN_USERNAME, ADMIN_PASSWORD, ADMIN_TOKEN_SECRET and ADMIN_TOKEN_TTL_MS. The
 *  password and the secret have insecure defaults for development; production refuses
 *  to start without them. */
export function adminFromEnv(env: NodeJS.ProcessEnv): AdminCredentials {
  const secret = (name: string, devFallback: string): string => {
    if (env[name]) return env[name];
    if (env.NODE_ENV === "production") throw new Error(`${name} must be set in production`);
    if (env.NODE_ENV !== "test") console.warn(`[cw-server] ${name} is unset — using an INSECURE dev default. Set ${name} in production.`);
    return devFallback;
  };
  return {
    username: env.ADMIN_USERNAME ?? "admin", // not a secret
    password: secret("ADMIN_PASSWORD", "admin"),
    tokenSecret: secret("ADMIN_TOKEN_SECRET", "dev-insecure-token-secret-change-me"),
    ...(env.ADMIN_TOKEN_TTL_MS ? { tokenTtlMs: Number(env.ADMIN_TOKEN_TTL_MS) } : {}),
  };
}

export interface AdminToken {
  username: string;
  exp: number;
}

/** Constant-time string compare that never throws on length mismatch. */
function safeEqual(a: string, b: string): boolean {
  const ab = Buffer.from(a);
  const bb = Buffer.from(b);
  return ab.length === bb.length && timingSafeEqual(ab, bb);
}

export class AdminAuth {
  constructor(private readonly admin: AdminCredentials) {}

  private sign(payload: string): string {
    return createHmac("sha256", this.admin.tokenSecret).update(payload).digest("base64url");
  }

  checkCredentials(username: string, password: string): boolean {
    // Compare both so timing doesn't reveal which field was wrong.
    const okUser = safeEqual(username, this.admin.username);
    const okPass = safeEqual(password, this.admin.password);
    return okUser && okPass;
  }

  issueToken(username: string): { token: string; expiresAt: number } {
    const exp = Date.now() + (this.admin.tokenTtlMs ?? 12 * 60 * 60 * 1000);
    const payload = Buffer.from(JSON.stringify({ username, exp } satisfies AdminToken)).toString("base64url");
    return { token: `${payload}.${this.sign(payload)}`, expiresAt: exp };
  }

  verifyToken(token: string): AdminToken | null {
    const dot = token.indexOf(".");
    if (dot <= 0) return null;
    const payload = token.slice(0, dot);
    if (!safeEqual(token.slice(dot + 1), this.sign(payload))) return null;
    try {
      const t = JSON.parse(Buffer.from(payload, "base64url").toString("utf8")) as AdminToken;
      return typeof t.exp === "number" && t.exp >= Date.now() ? t : null;
    } catch {
      return null;
    }
  }
}
