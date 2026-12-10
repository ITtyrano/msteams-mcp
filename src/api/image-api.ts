/**
 * Teams Media / Image API (AMS - Attachment Management Service).
 *
 * Downloads inline images from Teams messages using the existing skypetoken_asm
 * session credential (no Graph API or additional login required).
 */

import { ErrorCode, createError, classifyHttpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import { requireMessageAuth } from '../utils/auth-guards.js';

/** Maximum image size allowed to download (10 MB). */
export const MAX_IMAGE_BYTES = 10 * 1024 * 1024;

/** Default request timeout for image downloads (30s). */
const IMAGE_TIMEOUT_MS = 30_000;

/** Trusted Microsoft Teams / Skype AMS hosts that may receive skypetoken auth. */
const TRUSTED_TEAMS_MEDIA_SUFFIXES = [
  'asm.skype.com',
  'asyncgw.teams.microsoft.com',
  'asyncgw.teams.microsoft.us',
  'ng.msg.teams.microsoft.com',
  'teams.microsoft.com',
  'teams.cloud.microsoft',
  'teams.microsoft.us',
];

/** Result of fetching an inline image. */
export interface FetchedImage {
  url: string;
  mimeType: string;
  sizeBytes: number;
  base64: string;
}

/**
 * Returns true if the hostname belongs to a trusted Microsoft Teams media host
 * that should receive the user's `skypetoken_asm` credentials.
 */
export function isTrustedTeamsMediaHost(hostname: string): boolean {
  const host = hostname.toLowerCase().replace(/\.$/, '');
  return TRUSTED_TEAMS_MEDIA_SUFFIXES.some(
    suffix => host === suffix || host.endsWith(`.${suffix}`)
  );
}

/**
 * Returns true if the hostname points to localhost or a private/link-local IP
 * range (basic SSRF guard).
 */
export function isPrivateOrLocalHost(hostname: string): boolean {
  const host = hostname.toLowerCase().replace(/^\[|\]$/g, '');
  if (
    host === 'localhost' ||
    host === '0.0.0.0' ||
    host === '::1' ||
    host.endsWith('.local') ||
    host.endsWith('.internal')
  ) {
    return true;
  }

  // IPv4 private / loopback / link-local ranges
  const ipv4 = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(host);
  if (ipv4) {
    const a = Number(ipv4[1]);
    const b = Number(ipv4[2]);
    if (a === 10 || a === 127 || a === 0) return true;
    if (a === 169 && b === 254) return true;
    if (a === 192 && b === 168) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
  }

  // IPv6 link-local / unique-local
  if (host.startsWith('fe80:') || host.startsWith('fc') || host.startsWith('fd')) {
    return true;
  }

  return false;
}

/** Sniffs common raster image MIME types from magic bytes. */
function sniffImageMimeType(buf: Buffer): string | null {
  if (buf.length >= 8 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
    return 'image/png';
  }
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
    return 'image/jpeg';
  }
  if (buf.length >= 6 && buf.subarray(0, 4).toString('ascii') === 'GIF8') {
    return 'image/gif';
  }
  if (
    buf.length >= 12 &&
    buf.subarray(0, 4).toString('ascii') === 'RIFF' &&
    buf.subarray(8, 12).toString('ascii') === 'WEBP'
  ) {
    return 'image/webp';
  }
  return null;
}

/**
 * Fetches an inline image from a Teams message.
 *
 * - For trusted Teams/Skype AMS hosts (`*.asm.skype.com`, `*.asyncgw.teams.microsoft.com`, etc.),
 *   authenticates using the existing `skypetoken_asm` credential.
 * - For public HTTPS hosts (e.g., Giphy/Tenor GIFs), fetches without any Teams auth headers
 *   so credentials are never sent to third-party servers.
 */
export async function fetchTeamsImage(imageUrl: string): Promise<Result<FetchedImage>> {
  let parsed: URL;
  try {
    parsed = new URL(imageUrl);
  } catch {
    return err(createError(ErrorCode.INVALID_INPUT, `Invalid image URL: ${imageUrl}`));
  }

  if (parsed.protocol !== 'https:') {
    return err(createError(ErrorCode.INVALID_INPUT, 'Only HTTPS image URLs are supported.'));
  }

  if (isPrivateOrLocalHost(parsed.hostname)) {
    return err(createError(ErrorCode.INVALID_INPUT, 'Private or local network image URLs are not allowed.'));
  }

  const isTeamsHost = isTrustedTeamsMediaHost(parsed.hostname);
  const headers: Record<string, string> = {
    Accept: 'image/*,*/*;q=0.8',
  };

  if (isTeamsHost) {
    const authResult = requireMessageAuth();
    if (!authResult.ok) {
      return authResult;
    }
    const { skypeToken } = authResult.value;
    headers['Authorization'] = `skype_token ${skypeToken}`;
    headers['Cookie'] = `skypetoken_asm=${skypeToken}`;
  }

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), IMAGE_TIMEOUT_MS);

  try {
    const response = await fetch(parsed.toString(), {
      method: 'GET',
      headers,
      signal: controller.signal,
    });

    clearTimeout(timeoutId);

    if (!response.ok) {
      const errorText = await response.text().catch(() => '');
      if (isTeamsHost && (response.status === 401 || response.status === 403)) {
        return err(createError(
          ErrorCode.AUTH_EXPIRED,
          `HTTP ${response.status}: Teams media authentication failed or expired.`,
          { retryable: true }
        ));
      }
      return err(createError(
        classifyHttpError(response.status, errorText),
        `HTTP ${response.status}: Failed to fetch image (${errorText || response.statusText})`
      ));
    }

    const contentLengthHeader = response.headers.get('content-length');
    if (contentLengthHeader) {
      const declaredLength = Number.parseInt(contentLengthHeader, 10);
      if (Number.isFinite(declaredLength) && declaredLength > MAX_IMAGE_BYTES) {
        return err(createError(
          ErrorCode.INVALID_INPUT,
          `Image exceeds maximum allowed size of ${MAX_IMAGE_BYTES} bytes (${declaredLength} bytes).`
        ));
      }
    }

    const arrayBuffer = await response.arrayBuffer();
    if (arrayBuffer.byteLength === 0) {
      return err(createError(ErrorCode.API_ERROR, 'Image response was empty.'));
    }
    if (arrayBuffer.byteLength > MAX_IMAGE_BYTES) {
      return err(createError(
        ErrorCode.INVALID_INPUT,
        `Image exceeds maximum allowed size of ${MAX_IMAGE_BYTES} bytes (${arrayBuffer.byteLength} bytes).`
      ));
    }

    const buffer = Buffer.from(arrayBuffer);
    const rawContentType = (response.headers.get('content-type') || '').split(';')[0].trim().toLowerCase();
    let mimeType = rawContentType.startsWith('image/') ? rawContentType : '';

    if (!mimeType) {
      mimeType = sniffImageMimeType(buffer) ?? '';
    }

    if (!mimeType) {
      return err(createError(
        ErrorCode.API_ERROR,
        `URL did not return an image (Content-Type: ${rawContentType || 'unknown'}).`
      ));
    }

    return ok({
      url: imageUrl,
      mimeType,
      sizeBytes: buffer.byteLength,
      base64: buffer.toString('base64'),
    });
  } catch (error) {
    clearTimeout(timeoutId);
    if (error instanceof Error && error.name === 'AbortError') {
      return err(createError(
        ErrorCode.NETWORK_ERROR,
        `Image download timed out after ${IMAGE_TIMEOUT_MS}ms`,
        { retryable: true }
      ));
    }
    return err(createError(
      ErrorCode.NETWORK_ERROR,
      `Network error fetching image: ${error instanceof Error ? error.message : String(error)}`,
      { retryable: true }
    ));
  }
}
