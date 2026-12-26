// Document tokens: standard JWTs (HS256) that the host app's backend signs with a
// secret it shares with this server. Any JWT library can produce one.
//
//   { "sub": "user-7", "name": "Ada Lovelace", "doc": "<docId>", "role": "write",
//     "exp": 1767000000 }              optional: given_name, family_name, ns, history, comments
import { createHmac, timingSafeEqual } from "node:crypto";
import type { UserInfo } from "@cw/shared";
import { DEFAULT_NAMESPACE } from "../store/ChangeStore";
import { isRole, type Authorize, type Principal } from "./access";

export interface SigningKey {
  /** Matches the token header's `kid`. Tokens without one are tried on every key. */
  kid: string;
  secret: string;
  /** Pin this key to one namespace; a token naming another is refused. Without it
   *  the token's own `ns` claim counts, so only share such a key with one party. */
  namespace?: string;
}

/** A leaked token must stop working on its own, so far-off expiries are refused. */
const MAX_LIFETIME_MS = 24 * 60 * 60 * 1000;
const MIN_SECRET_LENGTH = 32;
/** The kid of AUTH_SECRET: whoever signs with it was never told a name to use. */
const ANY_KID = "";

const decode = (part: string): Record<string, unknown> | null => {
  try {
    const v: unknown = JSON.parse(Buffer.from(part, "base64url").toString("utf8"));
    return v && typeof v === "object" ? (v as Record<string, unknown>) : null;
  } catch {
    return null;
  }
};
const str = (v: unknown): string => (typeof v === "string" ? v : "");
const mac = (secret: string, data: string): Buffer => createHmac("sha256", secret).update(data).digest();

/** Sign a token. For tests and Node hosts; other hosts use their JWT library. */
export function signDocToken(key: Pick<SigningKey, "kid" | "secret">, claims: Record<string, unknown>): string {
  const enc = (v: unknown): string => Buffer.from(JSON.stringify(v)).toString("base64url");
  const data = `${enc({ alg: "HS256", typ: "JWT", kid: key.kid })}.${enc(claims)}`;
  return `${data}.${mac(key.secret, data).toString("base64url")}`;
}

export function verifyDocToken(keys: SigningKey[], token: string, now = Date.now()): Principal | null {
  const [h, p, sig, extra] = token.split(".");
  if (!h || !p || !sig || extra !== undefined) return null;
  const header = decode(h);
  // The algorithm is ours to choose: never honour "none" or an asymmetric one.
  if (header?.alg !== "HS256") return null;
  const given = Buffer.from(sig, "base64url");
  const key = keys.find((k) => {
    if (k.kid !== ANY_KID && header.kid !== undefined && header.kid !== k.kid) return false;
    const want = mac(k.secret, `${h}.${p}`);
    return given.length === want.length && timingSafeEqual(given, want);
  });
  if (!key) return null;

  const c = decode(p);
  if (!c || typeof c.exp !== "number" || !isRole(c.role) || !str(c.doc) || !str(c.sub)) return null;
  const expiresAt = c.exp * 1000;
  if (expiresAt <= now || expiresAt > now + MAX_LIFETIME_MS) return null;
  if (typeof c.nbf === "number" && c.nbf * 1000 > now) return null;
  const claimed = c.ns === undefined ? undefined : str(c.ns);
  if (claimed === "" || (key.namespace !== undefined && claimed !== undefined && claimed !== key.namespace)) return null;

  // A claim we can't make sense of must not leave open what it was meant to close.
  for (const v of [c.history, c.comments]) if (v !== undefined && typeof v !== "boolean") return null;
  if (c.comments === false && c.role !== "read") return null;

  const user: UserInfo = {
    id: str(c.sub),
    firstName: str(c.given_name) || str(c.name),
    lastName: str(c.given_name) ? str(c.family_name) : "",
  };
  return { namespace: key.namespace ?? claimed ?? DEFAULT_NAMESPACE, role: c.role, docId: str(c.doc), user, expiresAt,
    ...(c.history === false ? { history: false } : {}), ...(c.comments === false ? { comments: false } : {}) };
}

export const tokenAuthorizer =
  (keys: SigningKey[]): Authorize =>
  ({ token }) =>
    token ? verifyDocToken(keys, token) : null;

/** Read keys from AUTH_KEYS (a JSON array of SigningKey) or AUTH_SECRET (one key). */
export function readSigningKeys(env: NodeJS.ProcessEnv): SigningKey[] {
  let keys: SigningKey[];
  if (env.AUTH_KEYS) {
    try {
      keys = JSON.parse(env.AUTH_KEYS) as SigningKey[];
    } catch {
      throw new Error("AUTH_KEYS is not valid JSON");
    }
    if (!Array.isArray(keys) || keys.length === 0) throw new Error("AUTH_KEYS must be a non-empty JSON array");
  } else if (env.AUTH_SECRET) {
    keys = [{ kid: ANY_KID, secret: env.AUTH_SECRET }];
  } else {
    throw new Error("AUTH_MODE=token needs AUTH_SECRET or AUTH_KEYS");
  }
  for (const k of keys) {
    if (!k || typeof k.kid !== "string" || typeof k.secret !== "string" || k.secret.length < MIN_SECRET_LENGTH) {
      throw new Error(`every signing key needs a kid and a secret of at least ${MIN_SECRET_LENGTH} characters`);
    }
  }
  if (new Set(keys.map((k) => k.kid)).size !== keys.length) throw new Error("AUTH_KEYS contains a duplicate kid");
  return keys;
}

/** The authorizer AUTH_MODE asks for; null means open. Production has no default:
 *  whether anyone with a document id may edit it has to be a decision. */
export function authorizerFromEnv(env: NodeJS.ProcessEnv): Authorize | null {
  const mode = env.AUTH_MODE || (env.NODE_ENV === "production" ? "" : "open");
  if (mode === "open") return null;
  if (mode === "token") return tokenAuthorizer(readSigningKeys(env));
  throw new Error(
    mode
      ? `AUTH_MODE must be "token" or "open", not "${mode}"`
      : 'AUTH_MODE must be set in production: "token" (documents need a signed token) or "open" (anyone with a document id can edit it)',
  );
}
