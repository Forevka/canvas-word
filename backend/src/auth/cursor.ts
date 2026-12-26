// How somebody who may not see a document's history still catches up after a lost
// connection: with the document comes a signed note of its version, and the changes since
// that version are theirs. Without one, `/changes` would give out everything ever removed.
import { createHmac, timingSafeEqual } from "node:crypto";

export class Cursors {
  private readonly key: Buffer;

  /** @param secret the one that signs download links, which all instances share. Only a
   *  key derived from it is used. */
  constructor(secret: string) {
    this.key = createHmac("sha256", secret).update("cw:cursor").digest();
  }

  private mac(namespace: string, docId: string, created: string, version: number): Buffer {
    return createHmac("sha256", this.key).update(JSON.stringify([namespace, docId.toLowerCase(), created, version])).digest();
  }

  /** @param created from the store's `getBrief`: after a document is deleted for good, another
   *  one can get its id. From a store that doesn't tell there are no cursors. */
  sign(namespace: string, docId: string, created: string | undefined, version: number): string | undefined {
    return created ? `${version}.${this.mac(namespace, docId, created, version).toString("base64url")}` : undefined;
  }

  /** The version it was given out for, or null if it isn't one of ours for this document. */
  verify(namespace: string, docId: string, created: string | undefined, cursor: string | undefined): number | null {
    const [, version, sig] = /^(\d{1,15})\.([\w-]+)$/.exec(cursor ?? "") ?? [];
    if (!created || !version || !sig) return null;
    const want = this.mac(namespace, docId, created, Number(version));
    const given = Buffer.from(sig, "base64url");
    return given.length === want.length && timingSafeEqual(given, want) ? Number(version) : null;
  }
}
