import net from 'node:net';
import type {Request} from 'express';

export interface VpnCheckResult {
  isVpnOrProxy: boolean;
  reason: string;
  provider?: string;
}

interface CachedEntry {
  result: VpnCheckResult;
  expiresAt: number;
}

const CACHE_TTL_MS = 15 * 60 * 1000;
const MAX_CACHE_ENTRIES = 2000;
const ipCache = new Map<string, CachedEntry>();

const VPN_PROVIDER_KEYWORDS = [
  'nordvpn',
  'expressvpn',
  'protonvpn',
  'proton ag',
  'mullvad',
  'surfshark',
  'cyberghost',
  'private internet access',
  'windscribe',
  'hotspot shield',
  'tunnelbear',
  'ipvanish',
  'vyprvpn',
  'hidemyass',
  'purevpn',
  'tor exit',
  'm247',
  'datacamp',
  'tzulo',
  'choopa',
  'vultr',
  'digitalocean',
  'linode',
  'akamai connected cloud',
  'hetzner',
  'ovh sas',
  'ovhcloud',
  'contabo',
  'fly.io',
  'scaleway',
  'packet exchange',
];

export function isLocalOrPrivateIp(rawIp: string): boolean {
  const ip = rawIp.trim().replace(/^::ffff:/i, '');
  if (!ip || ip === 'unknown' || ip === '::1') return true;
  const family = net.isIP(ip);
  if (family === 4) {
    const parts = ip.split('.').map((n) => Number.parseInt(n, 10));
    if (parts.length !== 4 || parts.some((n) => Number.isNaN(n))) return true;
    const [a, b] = parts;
    if (a === 0 || a === 10 || a === 127) return true;
    if (a === 169 && b === 254) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 192 && b === 168) return true;
    if (a === 100 && b >= 64 && b <= 127) return true;
    return false;
  }
  if (family === 6) {
    const lower = ip.toLowerCase();
    return lower === '::' || lower === '::1' || lower.startsWith('fc') || lower.startsWith('fd') || lower.startsWith('fe80');
  }
  return true;
}

function checkSuspiciousHeaders(req: Request): VpnCheckResult | null {
  const cfCountry = String(req.headers['cf-ipcountry'] ?? '').trim().toUpperCase();
  if (cfCountry === 'T1') {
    return {
      isVpnOrProxy: true,
      reason: 'Tor নেটওয়ার্ক শনাক্ত হয়েছে।',
      provider: 'Tor',
    };
  }
  if (req.headers['proxy-connection']) {
    return {
      isVpnOrProxy: true,
      reason: 'প্রক্সি সংযোগ হেডার শনাক্ত হয়েছে।',
      provider: 'HTTP Proxy',
    };
  }
  return null;
}

function setCached(ip: string, result: VpnCheckResult): void {
  if (ipCache.size >= MAX_CACHE_ENTRIES) {
    const firstKey = ipCache.keys().next().value;
    if (firstKey) ipCache.delete(firstKey);
  }
  ipCache.set(ip, {result, expiresAt: Date.now() + CACHE_TTL_MS});
}

/**
 * Checks whether an incoming request appears to originate from a VPN, Proxy, or Tor exit node.
 * Private/local/preview IPs are always allowed. Fails open on lookup timeout so normal users are never locked out.
 */
export async function detectVpnOrProxy(req: Request, clientIp: string): Promise<VpnCheckResult> {
  const headerHit = checkSuspiciousHeaders(req);
  if (headerHit) return headerHit;

  const cleanIp = clientIp.trim().replace(/^::ffff:/i, '');
  if (isLocalOrPrivateIp(cleanIp)) {
    return {isVpnOrProxy: false, reason: ''};
  }

  const cached = ipCache.get(cleanIp);
  if (cached && cached.expiresAt > Date.now()) {
    return cached.result;
  }

  try {
    const res = await fetch(
      `http://ip-api.com/json/${encodeURIComponent(cleanIp)}?fields=status,proxy,hosting,isp,org,as`,
      {signal: AbortSignal.timeout(2500)},
    );
    if (!res.ok) {
      return {isVpnOrProxy: false, reason: ''};
    }
    const data = (await res.json()) as {
      status?: string;
      proxy?: boolean;
      hosting?: boolean;
      isp?: string;
      org?: string;
      as?: string;
    };
    if (data.status !== 'success') {
      return {isVpnOrProxy: false, reason: ''};
    }

    const meta = `${data.isp ?? ''} ${data.org ?? ''} ${data.as ?? ''}`.toLowerCase();
    const matchedKeyword = VPN_PROVIDER_KEYWORDS.find((kw) => meta.includes(kw));

    let result: VpnCheckResult = {isVpnOrProxy: false, reason: ''};
    if (data.proxy === true) {
      result = {
        isVpnOrProxy: true,
        reason: 'VPN বা প্রক্সি নেটওয়ার্ক শনাক্ত হয়েছে।',
        provider: data.org || data.isp || 'Proxy/VPN',
      };
    } else if (data.hosting === true && matchedKeyword) {
      result = {
        isVpnOrProxy: true,
        reason: 'VPN বা ডেটাসেন্টার আইপি শনাক্ত হয়েছে।',
        provider: data.org || data.isp || matchedKeyword,
      };
    } else if (matchedKeyword && /vpn|tor exit|proxy/.test(matchedKeyword)) {
      result = {
        isVpnOrProxy: true,
        reason: 'VPN নেটওয়ার্ক শনাক্ত হয়েছে।',
        provider: data.org || data.isp || matchedKeyword,
      };
    }

    setCached(cleanIp, result);
    return result;
  } catch {
    return {isVpnOrProxy: false, reason: ''};
  }
}
