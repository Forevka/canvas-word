// Where image bytes live. The `media` table always records that an image exists (and
// its type and size); the bytes are in that table too unless a MediaStorage is given.
import { AwsClient } from "aws4fetch";

export interface MediaStorage {
  put(key: string, bytes: Uint8Array, mime: string): Promise<void>;
  get(key: string): Promise<Uint8Array | null>;
  delete(key: string): Promise<void>;
}

/** One "/", and nothing else that means something in a path (a namespace may be ".."). */
export const mediaKey = (namespace: string, hash: string): string =>
  `${encodeURIComponent(namespace).replaceAll(".", "%2E")}/${hash}`;

export interface S3Options {
  /** e.g. https://s3.eu-central-1.amazonaws.com or http://minio:9000 */
  endpoint: string;
  bucket: string;
  accessKeyId: string;
  secretAccessKey: string;
  /** Default "auto", which suits most services other than AWS. */
  region?: string;
  /** Prepended to every key. */
  prefix?: string;
}

/** Any S3-compatible service: AWS, MinIO, Cloudflare R2, Backblaze B2, … */
export class S3MediaStorage implements MediaStorage {
  private readonly aws: AwsClient;
  private readonly base: string;

  constructor(opts: S3Options) {
    const { accessKeyId, secretAccessKey, region = "auto" } = opts;
    this.aws = new AwsClient({ accessKeyId, secretAccessKey, region, service: "s3", retries: 4 });
    this.base = `${opts.endpoint.replace(/\/+$/, "")}/${opts.bucket}/${opts.prefix ?? ""}`;
  }

  private async call(method: string, key: string, body?: Uint8Array, mime?: string): Promise<Response> {
    // The "%" of an encoded namespace is part of the key, so it is encoded once more.
    const url = this.base + key.split("/").map(encodeURIComponent).join("/");
    const res = await this.aws.fetch(url, {
      method,
      signal: AbortSignal.timeout(60_000),
      ...(body ? { body: body as BodyInit, headers: { "content-type": mime! } } : {}),
    });
    if (!res.ok && res.status !== 404) {
      throw new Error(`media storage: ${method} answered ${res.status} ${(await res.text()).slice(0, 300)}`);
    }
    return res;
  }

  async put(key: string, bytes: Uint8Array, mime: string): Promise<void> {
    const res = await this.call("PUT", key, bytes, mime);
    if (!res.ok) throw new Error("media storage: the bucket does not exist");
  }
  async get(key: string): Promise<Uint8Array | null> {
    const res = await this.call("GET", key);
    if (res.ok) return new Uint8Array(await res.arrayBuffer());
    await res.body?.cancel();
    return null;
  }
  async delete(key: string): Promise<void> {
    await (await this.call("DELETE", key)).body?.cancel();
  }
}
