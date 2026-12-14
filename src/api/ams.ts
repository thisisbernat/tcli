import { mayCarryCredentials } from "../auth/scopes";
import type { TeamsSession } from "../auth/session";

const AMS_BASE = "https://de-prod.asyncgw.teams.microsoft.com/";
const AMS_CLIENT_VERSION = "1415/1.0.0.2018090100";
const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;
const MAX_DOWNLOAD_BYTES = 25 * 1024 * 1024;

export interface AmsUploadedImage {
  objectId: string;
  url: string;
  mimeType: string;
}

export interface DownloadedImage {
  bytes: Uint8Array;
  contentType: string;
}

export interface ValidatedImage {
  filename: string;
  mimeType: string;
  ext: string;
  bytes: number;
}

export function validateImageUpload(bytes: Uint8Array, filename?: string): ValidatedImage {
  if (bytes.byteLength === 0 || bytes.byteLength > MAX_UPLOAD_BYTES) {
    throw new Error(
      `Image size must be between 1 byte and ${MAX_UPLOAD_BYTES / (1024 * 1024)} MB` +
        (filename ? ` (${filename})` : ""),
    );
  }
  const detected = sniffImageType(bytes);
  if (!detected) {
    throw new Error(
      "Image must be a valid PNG, JPEG, GIF, or WebP file" +
        (filename ? ` (${filename})` : ""),
    );
  }
  return {
    filename: filename || `image.${detected.ext}`,
    mimeType: detected.mimeType,
    ext: detected.ext,
    bytes: bytes.byteLength,
  };
}

export function sniffImageType(bytes: Uint8Array): { mimeType: string; ext: string } | null {
  if (bytes.length < 12) return null;
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return { mimeType: "image/png", ext: "png" };
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return { mimeType: "image/jpeg", ext: "jpg" };
  }
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) {
    return { mimeType: "image/gif", ext: "gif" };
  }
  if (
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return { mimeType: "image/webp", ext: "webp" };
  }
  return null;
}

export function isTrustedAmsUrl(rawUrl: string): boolean {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    return false;
  }
  if (parsed.protocol !== "https:") return false;
  const host = parsed.hostname.toLowerCase();
  return (
    host.endsWith(".asyncgw.teams.microsoft.com") ||
    host.endsWith(".asm.skype.com") ||
    mayCarryCredentials(rawUrl)
  );
}

export class AmsClient {
  constructor(private readonly session: TeamsSession) {}

  async uploadImage(
    conversationId: string,
    bytes: Uint8Array,
    filename?: string,
  ): Promise<AmsUploadedImage> {
    const validated = validateImageUpload(bytes, filename);

    const authz = await this.session.getAuthz();
    const authHeaders = {
      Authorization: `skype_token ${authz.skypeToken}`,
      "x-ms-client-version": AMS_CLIENT_VERSION,
    };

    const createRes = await fetch(`${AMS_BASE}v1/objects/`, {
      method: "POST",
      headers: {
        ...authHeaders,
        "Content-Type": "application/json",
        Accept: "application/json",
      },
      body: JSON.stringify({
        type: "pish/image",
        permissions: { [conversationId]: ["read"] },
        sharingMode: "Inline",
        filename: validated.filename,
      }),
      redirect: "manual",
      signal: AbortSignal.timeout(30_000),
    });

    if (!createRes.ok) {
      const errText = (await createRes.text()).slice(0, 300);
      throw new Error(`AMS object creation failed (HTTP ${createRes.status}): ${errText}`);
    }

    const created = (await createRes.json()) as { id?: string };
    const objectId = created.id;
    if (!objectId || !/^[A-Za-z0-9-]+$/.test(objectId)) {
      throw new Error("AMS upload did not return a valid object id");
    }

    const putRes = await fetch(
      `${AMS_BASE}v1/objects/${encodeURIComponent(objectId)}/content/imgpsh`,
      {
        method: "PUT",
        headers: {
          ...authHeaders,
          "Content-Type": "application/octet-stream",
          "Content-Range": `bytes 0-${bytes.byteLength - 1}/${bytes.byteLength}`,
        },
        body: Buffer.from(bytes),
        redirect: "manual",
        signal: AbortSignal.timeout(60_000),
      },
    );

    if (!putRes.ok) {
      const errText = (await putRes.text()).slice(0, 300);
      throw new Error(`AMS image upload failed (HTTP ${putRes.status}): ${errText}`);
    }

    return {
      objectId,
      url: `${AMS_BASE}v1/objects/${objectId}/views/imgpsh_fullsize`,
      mimeType: validated.mimeType,
    };
  }

  async downloadImage(url: string): Promise<DownloadedImage> {
    if (!isTrustedAmsUrl(url)) {
      // Public external GIF/sticker (e.g. giphy/tenor) — fetch without credentials
      const res = await fetch(url, { signal: AbortSignal.timeout(30_000) });
      if (!res.ok) {
        throw new Error(`Image download failed (HTTP ${res.status})`);
      }
      const bytes = new Uint8Array(await res.arrayBuffer());
      if (bytes.byteLength > MAX_DOWNLOAD_BYTES) {
        throw new Error(`Image exceeds ${MAX_DOWNLOAD_BYTES} byte limit`);
      }
      return {
        bytes,
        contentType: res.headers.get("content-type") || sniffImageType(bytes)?.mimeType || "application/octet-stream",
      };
    }

    const authz = await this.session.getAuthz();
    const res = await fetch(url, {
      headers: {
        Authorization: `skype_token ${authz.skypeToken}`,
        "x-ms-client-version": AMS_CLIENT_VERSION,
      },
      redirect: "manual",
      signal: AbortSignal.timeout(30_000),
    });

    if (!res.ok) {
      const errText = (await res.text()).slice(0, 300);
      throw new Error(`AMS image download failed (HTTP ${res.status}): ${errText}`);
    }

    const bytes = new Uint8Array(await res.arrayBuffer());
    if (bytes.byteLength > MAX_DOWNLOAD_BYTES) {
      throw new Error(`Image exceeds ${MAX_DOWNLOAD_BYTES} byte limit`);
    }
    const contentType =
      res.headers.get("content-type") ||
      sniffImageType(bytes)?.mimeType ||
      "application/octet-stream";

    return { bytes, contentType };
  }
}
