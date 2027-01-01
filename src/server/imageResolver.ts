import { lookup as dnsLookup } from 'dns/promises';
import { isIP } from 'net';

import { Agent } from 'undici';


export interface LoadedImage {
  data: Buffer;
  mime: string;
}

export interface ImageResolverLimits {
  maxBytes: number;
  /** Wall-clock limit for one image, every redirect hop included. */
  timeoutMs: number;
  maxRedirects: number;
  allowedHosts: string[] | null;
  /** Unique remote images one request may fetch. data: URIs are free and never counted. */
  maxRemoteImages: number;
  /** Wall-clock budget shared by all of one request's remote fetches. */
  requestBudgetMs: number;
}

const DEFAULT_LIMITS: ImageResolverLimits = {
  maxBytes: 10 * 1024 * 1024,
  timeoutMs: 8000,
  maxRedirects: 3,
  allowedHosts: null,
  maxRemoteImages: 50,
  requestBudgetMs: 30_000,
};

const ALLOWED_MIME = new Set(['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/bmp', 'image/webp']);

/**
 * Image state for one conversion request. Remote fetches draw on a shared count and
 * a shared deadline, so a document listing many unreachable URLs costs at most
 * requestBudgetMs — not image count × timeoutMs.
 */
export interface ImageRequest {
  readonly cache: Map<string, Promise<LoadedImage | null>>;
  readonly limits: ImageResolverLimits;
  readonly deadline: AbortSignal;
  remoteFetches: number;
  /** Unique remote URLs left unloaded because the count or time budget ran out. */
  skipped: number;
}

export class ImageResolver {
  constructor(private readonly warn: (message: string) => void = () => {}) {}

  // SSRF guard against DNS rebinding: the address validated here is the exact
  // one undici connects to, so a hostname cannot resolve public for the check
  // and private/metadata for the connection. `assertFetchable` still pre-screens
  // scheme/host/allowlist before a socket is opened.
  private readonly ssrfLookup = (
    hostname: string,
    options: { all?: boolean } | undefined,
    callback: (err: NodeJS.ErrnoException | null, address: unknown, family?: number) => void,
  ): void => {
    dnsLookup(hostname, { all: true, verbatim: true })
      .then((addresses) => {
        if (!addresses.length) {
          callback(new Error(`could not resolve ${hostname}`) as NodeJS.ErrnoException, '', 0);
          return;
        }
        for (const entry of addresses) {
          if (this.isBlockedAddress(entry.address)) {
            callback(
              new Error(`blocked address ${entry.address} for host ${hostname}`) as NodeJS.ErrnoException,
              '',
              0,
            );
            return;
          }
        }
        if (options?.all) callback(null, addresses);
        else callback(null, addresses[0].address, addresses[0].family);
      })
      .catch((err) => callback(err as NodeJS.ErrnoException, '', 0));
  };

  private readonly dispatcher = new Agent({
    connect: { lookup: this.ssrfLookup as never },
  });

  createRequest(limits: Partial<ImageResolverLimits> = {}): ImageRequest {
    const merged: ImageResolverLimits = { ...DEFAULT_LIMITS, ...limits };
    return {
      cache: new Map(),
      limits: merged,
      deadline: AbortSignal.timeout(merged.requestBudgetMs),
      remoteFetches: 0,
      skipped: 0,
    };
  }

  parseDataUrl(src: string): LoadedImage | null {
    const m = /^data:([^;,]+)?[^,]*,(.*)$/s.exec(src);
    if (!m) return null;
    const mime = (m[1] || 'image/png').toLowerCase();
    const body = m[2];
    try {
      const data = /;base64/i.test(src) ? Buffer.from(body, 'base64') : Buffer.from(decodeURIComponent(body), 'binary');
      return data.length ? { data, mime } : null;
    } catch {
      return null;
    }
  }

  private isBlockedAddress(ip: string): boolean {
    const v = isIP(ip);
    if (v === 4) {
      const p = ip.split('.').map(Number);
      if (p.length !== 4 || p.some((n) => Number.isNaN(n))) return true;
      const a = p[0];
      const b = p[1];
      if (a === 0 || a === 10 || a === 127) return true;
      if (a === 169 && b === 254) return true;
      if (a === 172 && b >= 16 && b <= 31) return true;
      if (a === 192 && b === 168) return true;
      if (a === 100 && b >= 64 && b <= 127) return true;
      if (a >= 224) return true;
      return false;
    }
    if (v === 6) {
      const g = this.expandIpv6(ip.toLowerCase().replace(/^\[|\]$/g, ''));
      if (!g) return true;
      if (g.every((n) => n === 0)) return true; // ::
      if (g.slice(0, 7).every((n) => n === 0) && g[7] === 1) return true; // ::1
      if ((g[0] & 0xffc0) === 0xfe80) return true; // fe80::/10 link-local
      if ((g[0] & 0xfe00) === 0xfc00) return true; // fc00::/7 unique-local
      if ((g[0] & 0xff00) === 0xff00) return true; // ff00::/8 multicast

      // Every form that embeds an IPv4 address goes through the IPv4 rules, so hexadecimal
      // spellings such as ::ffff:7f00:1 cannot slip past them the way a dotted-quad-only
      // check would allow.
      const embedded = this.embeddedIpv4(g);
      if (embedded) return this.isBlockedAddress(embedded);
      return false;
    }
    return true;
  }

  /** Expands an IPv6 literal (including a trailing dotted-quad) into its 8 numeric hextets. */
  private expandIpv6(ip6: string): number[] | null {
    let text = ip6.split('%')[0];
    const dotted = /:(\d{1,3}(?:\.\d{1,3}){3})$/.exec(text);
    if (dotted) {
      const octets = dotted[1].split('.').map(Number);
      if (octets.some((n) => !Number.isInteger(n) || n < 0 || n > 255)) return null;
      const hi = ((octets[0] << 8) | octets[1]).toString(16);
      const lo = ((octets[2] << 8) | octets[3]).toString(16);
      text = `${text.slice(0, dotted.index)}:${hi}:${lo}`;
    }

    const halves = text.split('::');
    if (halves.length > 2) return null;
    const head = halves[0] ? halves[0].split(':') : [];
    const tail = halves.length === 2 && halves[1] ? halves[1].split(':') : [];
    const fill = 8 - head.length - tail.length;
    if (halves.length === 2 && fill < 0) return null;
    const parts = halves.length === 2 ? [...head, ...new Array<string>(fill).fill('0'), ...tail] : head;
    if (parts.length !== 8) return null;

    const groups = parts.map((part) => (/^[0-9a-f]{1,4}$/.test(part) ? parseInt(part, 16) : NaN));
    return groups.some((n) => Number.isNaN(n)) ? null : groups;
  }

  /** Dotted-quad for IPv4-mapped, -compatible, -translated and NAT64 addresses, else null. */
  private embeddedIpv4(g: number[]): string | null {
    const zeros = (upto: number) => g.slice(0, upto).every((n) => n === 0);
    const mappedOrCompatible = zeros(5) && (g[5] === 0xffff || g[5] === 0); // ::ffff:a.b.c.d, ::a.b.c.d
    const translated = zeros(4) && g[4] === 0xffff && g[5] === 0; // ::ffff:0:a.b.c.d
    const nat64 = g[0] === 0x64 && g[1] === 0xff9b && zeros(6) === false && g.slice(2, 6).every((n) => n === 0); // 64:ff9b::a.b.c.d
    if (!mappedOrCompatible && !translated && !nat64) return null;
    return `${g[6] >> 8}.${g[6] & 0xff}.${g[7] >> 8}.${g[7] & 0xff}`;
  }

  private async assertFetchable(url: URL, limits: ImageResolverLimits): Promise<void> {
    if (url.protocol !== 'http:' && url.protocol !== 'https:') {
      throw new Error(`blocked scheme: ${url.protocol}`);
    }
    const host = url.hostname.toLowerCase().replace(/^\[|\]$/g, '');
    if (host === 'localhost' || host.endsWith('.localhost') || host.endsWith('.internal')) {
      throw new Error(`blocked host: ${host}`);
    }
    if (limits.allowedHosts && !limits.allowedHosts.includes(host)) {
      throw new Error(`host not in allowlist: ${host}`);
    }

    const addresses = isIP(host) ? [{ address: host }] : await dnsLookup(host, { all: true, verbatim: true });
    if (!addresses.length) throw new Error(`could not resolve ${host}`);
    for (const entry of addresses) {
      if (this.isBlockedAddress(entry.address)) {
        throw new Error(`blocked address ${entry.address} for host ${host}`);
      }
    }
  }

  private async fetchRemote(src: string, request: ImageRequest): Promise<LoadedImage | null> {
    const { limits } = request;
    // One timer for the whole image, redirects included. A timer per hop let a chain
    // of slow redirects hold a single image for (maxRedirects + 1) × timeoutMs.
    const signal = AbortSignal.any([AbortSignal.timeout(limits.timeoutMs), request.deadline]);

    let current = src;
    for (let hop = 0; hop <= limits.maxRedirects; hop++) {
      const url = new URL(current);
      // DNS resolution cannot be cancelled, so stop waiting for it instead.
      await untilAborted(this.assertFetchable(url, limits), signal);

      const res = await fetch(url, {
        redirect: 'manual',
        signal,
        dispatcher: this.dispatcher,
      } as RequestInit & { dispatcher: unknown });

      if (res.status >= 300 && res.status < 400) {
        const location = res.headers.get('location');
        if (!location) throw new Error(`redirect with no location from ${url.host}`);
        current = new URL(location, url).toString();
        continue;
      }
      if (!res.ok) throw new Error(`HTTP ${res.status} for ${url.host}`);

      const mime = (res.headers.get('content-type') || '').split(';')[0].trim().toLowerCase();
      if (mime && !ALLOWED_MIME.has(mime)) throw new Error(`unsupported MIME ${mime}`);

      const declared = Number(res.headers.get('content-length') || '0');
      if (declared > limits.maxBytes) throw new Error(`image exceeds ${limits.maxBytes} bytes`);

      const body = res.body;
      if (!body) throw new Error('empty response body');
      const chunks: Buffer[] = [];
      let total = 0;
      for await (const chunk of body as unknown as AsyncIterable<Uint8Array>) {
        total += chunk.length;
        if (total > limits.maxBytes) throw new Error(`image exceeds ${limits.maxBytes} bytes`);
        chunks.push(Buffer.from(chunk));
      }
      return { data: Buffer.concat(chunks), mime: mime || 'image/png' };
    }
    throw new Error(`too many redirects for ${src}`);
  }

  async load(src: string, request: ImageRequest): Promise<LoadedImage | null> {
    const cached = request.cache.get(src);
    if (cached) return cached;

    // Runs synchronously up to its first await, so the budget check and the count
    // are race-free even if the engine ever resolves images concurrently.
    const task = (async (): Promise<LoadedImage | null> => {
      if (src.startsWith('data:')) return this.parseDataUrl(src);

      if (request.remoteFetches >= request.limits.maxRemoteImages || request.deadline.aborted) {
        request.skipped++;
        return null;
      }
      request.remoteFetches++;

      try {
        return await this.fetchRemote(src, request);
      } catch (err) {
        if (request.deadline.aborted) request.skipped++;
        this.warn(`could not load image: ${(err as Error).message}`);
        return null;
      }
    })();

    request.cache.set(src, task);
    return task;
  }
}

/** Settles like `promise`, but rejects as soon as `signal` aborts — for work that cannot be cancelled. */
function untilAborted<T>(promise: Promise<T>, signal: AbortSignal): Promise<T> {
  const aborted = (): Error => (signal.reason instanceof Error ? signal.reason : new Error('image load aborted'));
  if (signal.aborted) return Promise.reject(aborted());

  return new Promise<T>((resolve, reject) => {
    const onAbort = () => reject(aborted());
    signal.addEventListener('abort', onAbort, { once: true });
    promise.then(
      (value) => {
        signal.removeEventListener('abort', onAbort);
        resolve(value);
      },
      (err: unknown) => {
        signal.removeEventListener('abort', onAbort);
        reject(err instanceof Error ? err : new Error(String(err)));
      },
    );
  });
}
