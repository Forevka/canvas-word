import { describe, expect, it } from "vitest";
import { AdminAuth, adminFromEnv } from "./auth";

const auth = new AdminAuth({ username: "admin", password: "admin", tokenSecret: "secret" });

describe("admin auth", () => {
  it("has no insecure defaults in production", () => {
    expect(() => adminFromEnv({ NODE_ENV: "production" })).toThrow("ADMIN_PASSWORD must be set");
    expect(() => adminFromEnv({ NODE_ENV: "production", ADMIN_PASSWORD: "x" })).toThrow("ADMIN_TOKEN_SECRET must be set");
    expect(adminFromEnv({ NODE_ENV: "test" })).toMatchObject({ username: "admin", password: "admin" });
  });

  it("does not accept a token signed with another secret", () => {
    const other = new AdminAuth({ username: "admin", password: "admin", tokenSecret: "other" });
    expect(auth.verifyToken(other.issueToken("admin").token)).toBeNull();
  });

  it("accepts the seeded credentials and rejects others", () => {
    expect(auth.checkCredentials("admin", "admin")).toBe(true);
    expect(auth.checkCredentials("admin", "wrong")).toBe(false);
    expect(auth.checkCredentials("nope", "admin")).toBe(false);
    expect(auth.checkCredentials("", "")).toBe(false);
  });

  it("issues a token that verifies back to the username", () => {
    const { token, expiresAt } = auth.issueToken("admin");
    expect(expiresAt).toBeGreaterThan(Date.now());
    const payload = auth.verifyToken(token);
    expect(payload?.username).toBe("admin");
  });

  it("rejects a tampered token", () => {
    const { token } = auth.issueToken("admin");
    // Flip the second-to-last character to one guaranteed to differ from it,
    // so the tamper is never a no-op (the old logic keyed the replacement off
    // the last char while overwriting the second-to-last — see issue #40).
    const i = token.length - 2;
    const replacement = token[i] === "a" ? "b" : "a";
    const tampered = token.slice(0, i) + replacement + token.slice(i + 1);
    expect(auth.verifyToken(tampered)).toBeNull();
    expect(auth.verifyToken("garbage")).toBeNull();
    expect(auth.verifyToken("")).toBeNull();
  });
});
