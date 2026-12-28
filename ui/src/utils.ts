import type { BoxComment } from './types';

export const SUPPORTED_OFFICE_EXTS = new Set([
  'pptx',
  'ppt',
  'pptm',
  'ppsx',
  'pps',
  'odp',
  'docx',
  'doc',
  'docm',
  'rtf',
  'odt',
]);

export const ICONS = {
  home: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M15 18l-6-6 6-6"/></svg>`,
  folder: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>`,
  upload: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>`,
  sidebar: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="9" y1="3" x2="9" y2="21"/></svg>`,
  search: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>`,
  refresh: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/></svg>`,
  prev: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 18 9 12 15 6"/></svg>`,
  next: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"/></svg>`,
  zoomIn: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="11" y1="8" x2="11" y2="14"/><line x1="8" y1="11" x2="14" y2="11"/></svg>`,
  zoomOut: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="8" y1="11" x2="14" y2="11"/></svg>`,
  fitPage: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M8 3H5a2 2 0 0 0-2 2v3"/><path d="M16 3h3a2 2 0 0 1 2 2v3"/><path d="M8 21H5a2 2 0 0 1-2-2v-3"/><path d="M16 21h3a2 2 0 0 0 2-2v-3"/><rect x="7" y="7" width="10" height="10" rx="1.5"/></svg>`,
  fitHeight: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="3" width="14" height="18" rx="2"/><path d="M12 7l-2.5 2.5h5L12 7z" fill="currentColor" stroke="none"/><path d="M12 17l-2.5-2.5h5L12 17z" fill="currentColor" stroke="none"/></svg>`,
  fitWidth: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M7 12l2.5-2.5v5L7 12z" fill="currentColor" stroke="none"/><path d="M17 12l-2.5-2.5v5L17 12z" fill="currentColor" stroke="none"/></svg>`,
  scrollMode: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="2" width="14" height="8" rx="1.5"/><rect x="5" y="14" width="14" height="8" rx="1.5"/></svg>`,
  singleMode: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="4" width="16" height="16" rx="2"/></svg>`,
  notes: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/></svg>`,
  pen: `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.85" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 1 1 3 3L7 19l-4 1 1-4Z"/></svg>`,
  close: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`,
  copy: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>`,
  up: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg>`,
  down: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>`,
  trash: `<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/></svg>`,
};

export function esc(str: string | undefined | null): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function cssEscape(str: string): string {
  if (typeof CSS !== 'undefined' && typeof CSS.escape === 'function') {
    return CSS.escape(str);
  }
  return str.replace(/[^a-zA-Z0-9_-]/g, '\\$&');
}

export function isSupportedOfficeFile(fileName: string): boolean {
  const ext = (fileName || '').toLowerCase().split('.').pop() || '';
  return SUPPORTED_OFFICE_EXTS.has(ext);
}

const SAFE_DATA_IMAGE_PREFIX_RE = /^data:image\/(?:png|webp|jpeg);base64,/;
const STRICT_DATA_IMAGE_RE =
  /^data:image\/(?:png|webp|jpeg);base64,[A-Za-z0-9+/=\s]+$/;

export function isSafeImageDataUri(
  uri: unknown,
  maxLen = 20_000_000,
): uri is string {
  if (typeof uri !== 'string' || uri.length === 0 || uri.length > maxLen) {
    return false;
  }
  if (!SAFE_DATA_IMAGE_PREFIX_RE.test(uri)) return false;
  // Strict full-body check for small comment thumbnails; fast character check for multi-MB page renders
  if (maxLen <= 512_000) {
    return STRICT_DATA_IMAGE_RE.test(uri);
  }
  return !/["'<>]/.test(uri);
}

export function sanitizeComment(raw: unknown): BoxComment | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  const page = Math.floor(Number(obj.page));
  if (!Number.isFinite(page) || page < 1) return null;
  const rawBox = obj.box;
  if (!Array.isArray(rawBox) || rawBox.length !== 4) return null;
  const nums = rawBox.map((v) => Number(v));
  if (!nums.every((v) => Number.isFinite(v))) return null;
  const n0 = nums[0] ?? 0;
  const n1 = nums[1] ?? 0;
  const n2 = nums[2] ?? 0;
  const n3 = nums[3] ?? 0;
  const x0 = Math.max(0, Math.min(1, Math.min(n0, n2)));
  const x1 = Math.max(0, Math.min(1, Math.max(n0, n2)));
  const y0 = Math.max(0, Math.min(1, Math.min(n1, n3)));
  const y1 = Math.max(0, Math.min(1, Math.max(n1, n3)));
  if (x1 <= x0 || y1 <= y0) return null;

  const id = String(obj.id || '').replace(/[^0-9a-zA-Z_-]/g, '').slice(0, 64);
  if (!id) return null;

  return {
    id,
    page,
    box: [x0, y0, x1, y1],
    comment: typeof obj.comment === 'string' ? obj.comment.slice(0, 4000) : '',
    text: typeof obj.text === 'string' ? obj.text.slice(0, 8000) : '',
    crop_path: typeof obj.crop_path === 'string' ? obj.crop_path.slice(0, 1024) : '',
    preview_data_uri: isSafeImageDataUri(obj.preview_data_uri, 260_000)
      ? obj.preview_data_uri
      : '',
    created_at: typeof obj.created_at === 'string' ? obj.created_at.slice(0, 64) : '',
  };
}

export function formatBytes(n: number | undefined): string {
  if (n === undefined || n === null || n < 0) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / (1024 * 1024)).toFixed(1)} MB`;
}

export function typeBadgeHtml(fileType: string): string {
  if (fileType === 'word') return `<span class="type-badge word">W</span>`;
  return `<span class="type-badge ppt">P</span>`;
}

export function engineDisplayName(engineUsed: string): string {
  if (engineUsed === 'microsoft-office') return 'MS Office';
  if (engineUsed === 'wps-office') return 'WPS Office';
  if (engineUsed === 'libreoffice') return 'LibreOffice';
  return engineUsed || 'Office';
}

/**
 * Crisp DPI selector (tiers: 180 / 240 / 300 / 360) with gentle 1.2x oversampling
 * so embedded engineering charts, thin grid lines, and 6-8pt captions render sharp.
 */
export function chooseDpi(displayWidthPx: number, pagePtsWidth: number): number {
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const neededPx = displayWidthPx * dpr * 1.2;
  const rawDpi = (neededPx / Math.max(pagePtsWidth, 100)) * 72;
  if (rawDpi <= 185) return 180;
  if (rawDpi <= 245) return 240;
  if (rawDpi <= 305) return 300;
  return 360;
}

export function estimateInitialDpi(fileName: string): number {
  const ext = fileName.toLowerCase().split('.').pop() || '';
  const isPpt = ['pptx', 'ppt', 'pptm', 'ppsx', 'pps', 'odp'].includes(ext);
  const approxPtsW = isPpt ? 960 : 595;
  const approxPtsH = isPpt ? 540 : 842;
  const drawerW = window.innerWidth >= 760 ? 224 : 0;
  const availW = Math.max(260, window.innerWidth - drawerW - 44);
  const availH = Math.max(200, window.innerHeight - 96);
  const fitW = isPpt ? Math.min(availW, availH * (approxPtsW / approxPtsH)) : availW;
  return chooseDpi(fitW, approxPtsW);
}

// ---------- Standard SHA-256 Matching Server hashlib.sha256(raw) ----------
const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

function base64ToUint8Array(b64: string): Uint8Array<ArrayBuffer> {
  const clean = b64.replace(/\s+/g, '');
  const bin = atob(clean);
  const len = bin.length;
  const buf = new ArrayBuffer(len);
  const out = new Uint8Array(buf);
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

async function sha256PureJsAsync(bytes: Uint8Array): Promise<string> {
  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const len = bytes.length;
  const paddedLen = Math.ceil((len + 9) / 64) * 64;
  const padded = new Uint8Array(paddedLen);
  padded.set(bytes);
  padded[len] = 0x80;
  const view = new DataView(padded.buffer);
  const hiBits = Math.floor(len / 0x20000000);
  const loBits = (len << 3) >>> 0;
  view.setUint32(paddedLen - 8, hiBits, false);
  view.setUint32(paddedLen - 4, loBits, false);

  const w = new Uint32Array(64);
  const YIELD_STEP = 512 * 1024;
  let nextYield = YIELD_STEP;

  for (let offset = 0; offset < paddedLen; offset += 64) {
    if (offset >= nextYield) {
      nextYield += YIELD_STEP;
      await new Promise<void>((r) => setTimeout(r, 0));
    }
    for (let i = 0; i < 16; i++) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const w15 = w[i - 15]!;
      const w2 = w[i - 2]!;
      const s0 =
        ((w15 >>> 7) | (w15 << 25)) ^
        ((w15 >>> 18) | (w15 << 14)) ^
        (w15 >>> 3);
      const s1 =
        ((w2 >>> 17) | (w2 << 15)) ^
        ((w2 >>> 19) | (w2 << 13)) ^
        (w2 >>> 10);
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) >>> 0;
    }

    let a = h0,
      b = h1,
      c = h2,
      d = h3,
      e = h4,
      f = h5,
      g = h6,
      h = h7;

    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + S1 + ch + SHA256_K[i]! + w[i]!) >>> 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  return [h0, h1, h2, h3, h4, h5, h6, h7]
    .map((n) => n.toString(16).padStart(8, '0'))
    .join('');
}

/**
 * Compute standard raw-byte SHA-256 matching Python's `hashlib.sha256(raw).hexdigest()`.
 * Uses hardware-accelerated WebCrypto when available (~4ms for 10MB) and yields to the
 * event loop in pure-JS fallback when running in an opaque iframe origin.
 */
export async function sha256Base64(b64: string): Promise<string> {
  const bytes = base64ToUint8Array(b64);
  if (typeof globalThis.crypto?.subtle?.digest === 'function') {
    try {
      const digest = await globalThis.crypto.subtle.digest('SHA-256', bytes);
      const arr = new Uint8Array(digest);
      let hex = '';
      for (let i = 0; i < arr.length; i++) {
        hex += arr[i]!.toString(16).padStart(2, '0');
      }
      return hex;
    } catch {
      // Fallback below if subtle digest is disallowed
    }
  }
  return sha256PureJsAsync(bytes);
}
