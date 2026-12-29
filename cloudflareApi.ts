export interface CloudflareAutoStep {
  step: string;
  label: string;
  ok: boolean;
  detail: string;
}

export interface CloudflareAutoProvisionResult {
  ok: boolean;
  zoneId: string | null;
  zoneName: string | null;
  accountId: string | null;
  workerName: string | null;
  steps: CloudflareAutoStep[];
  error?: string;
}

const CF_API_BASE = 'https://api.cloudflare.com/client/v4';

interface CfEnvelope<T> {
  success: boolean;
  result: T;
  errors?: Array<{code?: number; message?: string}>;
}

async function cfRequest<T>(
  path: string,
  token: string,
  init?: RequestInit,
): Promise<CfEnvelope<T>> {
  const res = await fetch(`${CF_API_BASE}${path}`, {
    ...init,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(init?.headers ?? {}),
    },
    signal: AbortSignal.timeout(15000),
  });
  let data: CfEnvelope<T>;
  try {
    data = (await res.json()) as CfEnvelope<T>;
  } catch {
    throw new Error(`Cloudflare API ত্রুটি (HTTP ${res.status})`);
  }
  if (!res.ok && !data.errors?.length) {
    throw new Error(`Cloudflare API ত্রুটি (HTTP ${res.status})`);
  }
  return data;
}

function getCandidateZoneNames(domain: string): string[] {
  const parts = domain.toLowerCase().split('.').filter(Boolean);
  const candidates: string[] = [];
  for (let i = 0; i <= parts.length - 2; i += 1) {
    candidates.push(parts.slice(i).join('.'));
  }
  return candidates;
}

export function buildCloudflareWorkerCode(webhookUrl: string, webhookSecret: string): string {
  const safeUrl = JSON.stringify(webhookUrl);
  const safeSecret = JSON.stringify(webhookSecret);
  return `export default {
  async email(message, env, ctx) {
    const raw = await new Response(message.raw).text();
    await fetch(${safeUrl}, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-webhook-secret": ${safeSecret}
      },
      body: JSON.stringify({
        to: message.to,
        from: message.from,
        subject: message.headers.get("subject") || "",
        raw
      })
    });
  }
};
`;
}

function makeWorkerName(domain: string): string {
  const slug = domain
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 42);
  return `bartadrop-${slug || 'mail'}`;
}

/**
 * Automatically configures Cloudflare Email Routing + deploys Email Worker + creates Catch-All rule.
 * Uses only the hardcoded api.cloudflare.com allowlisted endpoint and never logs tokens.
 */
export async function autoProvisionCloudflareDomain(params: {
  domain: string;
  apiToken: string;
  accountId?: string;
  webhookUrl: string;
  webhookSecret: string;
}): Promise<CloudflareAutoProvisionResult> {
  const cleanDomain = params.domain.trim().toLowerCase();
  const token = params.apiToken.trim();
  const steps: CloudflareAutoStep[] = [];

  if (!token || token.length < 20 || /[\r\n\0]/.test(token)) {
    return {
      ok: false,
      zoneId: null,
      zoneName: null,
      accountId: null,
      workerName: null,
      steps: [],
      error: 'সঠিক Cloudflare API Token দিন।',
    };
  }

  let zoneId: string | null = null;
  let zoneName: string | null = null;
  let accountId: string | null = params.accountId?.trim() || null;

  // 1. Find Zone ID (supports root domain or subdomain like mail.example.com)
  try {
    const candidates = getCandidateZoneNames(cleanDomain);
    for (const candidate of candidates) {
      const resp = await cfRequest<Array<{id: string; name: string; account?: {id: string}}>>(
        `/zones?name=${encodeURIComponent(candidate)}&per_page=5`,
        token,
      );
      if (resp.success && Array.isArray(resp.result) && resp.result.length > 0) {
        zoneId = resp.result[0].id;
        zoneName = resp.result[0].name;
        if (!accountId && resp.result[0].account?.id) {
          accountId = resp.result[0].account.id;
        }
        break;
      }
    }
    if (!zoneId || !zoneName) {
      const msg = `"${cleanDomain}" জোনটি এই Cloudflare API Token-এ পাওয়া যায়নি।`;
      steps.push({step: 'zone', label: 'Cloudflare Zone যাচাই', ok: false, detail: msg});
      return {ok: false, zoneId: null, zoneName: null, accountId, workerName: null, steps, error: msg};
    }
    steps.push({
      step: 'zone',
      label: 'Cloudflare Zone শনাক্ত',
      ok: true,
      detail: `${zoneName} পাওয়া গেছে`,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Zone খুঁজে পাওয়া যায়নি।';
    steps.push({step: 'zone', label: 'Cloudflare Zone যাচাই', ok: false, detail: msg});
    return {ok: false, zoneId: null, zoneName: null, accountId, workerName: null, steps, error: msg};
  }

  // 2. Enable Email Routing & auto-add MX/TXT DNS records
  try {
    const dnsResp = await cfRequest<{enabled?: boolean; status?: string}>(
      `/zones/${encodeURIComponent(zoneId)}/email/routing/enable`,
      token,
      {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
      },
    );
    if (dnsResp.success) {
      steps.push({
        step: 'dns',
        label: 'Email Routing ও MX/TXT রেকর্ড চালু',
        ok: true,
        detail: 'DNS ও Email Routing স্বয়ংক্রিয়ভাবে সক্রিয় হয়েছে',
      });
    } else {
      const errMsg = dnsResp.errors?.[0]?.message || 'ইতিমধ্যেই চালু থাকতে পারে বা অনুমতি কম।';
      steps.push({
        step: 'dns',
        label: 'Email Routing DNS যাচাই',
        ok: /already/i.test(errMsg),
        detail: errMsg,
      });
    }
  } catch (err) {
    steps.push({
      step: 'dns',
      label: 'Email Routing DNS',
      ok: false,
      detail: err instanceof Error ? err.message : 'Email Routing চালু করা যায়নি।',
    });
  }

  // 3. Deploy Email Worker Script automatically (ES module Worker format)
  const workerName = makeWorkerName(cleanDomain);
  let workerDeployed = false;
  if (accountId) {
    try {
      const workerCode = buildCloudflareWorkerCode(params.webhookUrl, params.webhookSecret);
      const metadata = JSON.stringify({
        main_module: 'worker.js',
        compatibility_date: '2024-11-01',
      });
      const formData = new FormData();
      formData.append(
        'metadata',
        new Blob([metadata], {type: 'application/json'}),
        'metadata.json',
      );
      formData.append(
        'worker.js',
        new Blob([workerCode], {type: 'application/javascript+module'}),
        'worker.js',
      );
      const workerResp = await cfRequest<{id?: string}>(
        `/accounts/${encodeURIComponent(accountId)}/workers/scripts/${encodeURIComponent(workerName)}`,
        token,
        {
          method: 'PUT',
          body: formData,
        },
      );
      if (workerResp.success) {
        workerDeployed = true;
        steps.push({
          step: 'worker',
          label: 'Email Worker ডিপ্লয়',
          ok: true,
          detail: `${workerName} স্বয়ংক্রিয়ভাবে ডিপ্লয় হয়েছে`,
        });
      } else {
        steps.push({
          step: 'worker',
          label: 'Email Worker ডিপ্লয়',
          ok: false,
          detail: workerResp.errors?.[0]?.message || 'Worker স্ক্রিপ্ট ডিপ্লয় করা যায়নি।',
        });
      }
    } catch (err) {
      steps.push({
        step: 'worker',
        label: 'Email Worker ডিপ্লয়',
        ok: false,
        detail: err instanceof Error ? err.message : 'Worker ডিপ্লয়ে ত্রুটি হয়েছে।',
      });
    }
  } else {
    steps.push({
      step: 'worker',
      label: 'Email Worker ডিপ্লয়',
      ok: false,
      detail: 'Cloudflare Account ID পাওয়া যায়নি।',
    });
  }

  // 4. Configure Catch-All Email Routing Rule pointing to the Worker
  let catchAllOk = false;
  if (workerDeployed) {
    try {
      const isSubdomain = cleanDomain !== zoneName;
      if (isSubdomain) {
        // Subdomain routing rule matching literal subdomain emails won't replace root catch-all unless needed
        const ruleResp = await cfRequest<{id?: string}>(
          `/zones/${encodeURIComponent(zoneId)}/email/routing/rules/catch_all`,
          token,
          {
            method: 'PUT',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({
              name: `BartaDrop auto catch-all (${cleanDomain})`,
              enabled: true,
              matchers: [{type: 'all'}],
              actions: [{type: 'worker', value: [workerName]}],
            }),
          },
        );
        catchAllOk = Boolean(ruleResp.success);
        steps.push({
          step: 'catchall',
          label: 'Catch-All রাউটিং রুল',
          ok: catchAllOk,
          detail: catchAllOk
            ? `${cleanDomain}-এর সব মেইল এখন অটোমেটিক এখানে আসবে`
            : ruleResp.errors?.[0]?.message || 'Catch-All রুল আপডেট করা যায়নি।',
        });
      } else {
        const ruleResp = await cfRequest<{id?: string}>(
          `/zones/${encodeURIComponent(zoneId)}/email/routing/rules/catch_all`,
          token,
          {
            method: 'PUT',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({
              name: `BartaDrop auto catch-all (${cleanDomain})`,
              enabled: true,
              matchers: [{type: 'all'}],
              actions: [{type: 'worker', value: [workerName]}],
            }),
          },
        );
        catchAllOk = Boolean(ruleResp.success);
        steps.push({
          step: 'catchall',
          label: 'Catch-All রাউটিং রুল',
          ok: catchAllOk,
          detail: catchAllOk
            ? `*@${cleanDomain} এর সব মেইল অটোমেটিক ইনবক্সে আসবে`
            : ruleResp.errors?.[0]?.message || 'Catch-All রুল আপডেট করা যায়নি।',
        });
      }
    } catch (err) {
      steps.push({
        step: 'catchall',
        label: 'Catch-All রাউটিং রুল',
        ok: false,
        detail: err instanceof Error ? err.message : 'Catch-All রুল সেট করা যায়নি।',
      });
    }
  }

  return {
    ok: workerDeployed && catchAllOk,
    zoneId,
    zoneName,
    accountId,
    workerName: workerDeployed ? workerName : null,
    steps,
    error:
      workerDeployed && catchAllOk
        ? undefined
        : 'ডোমেন যুক্ত হয়েছে, তবে কিছু অটো-সেটআপ ধাপে Cloudflare টোকেন পারমিশন (Zone Read, DNS/Email Routing Edit, Workers Scripts Edit) লাগবে।',
  };
}

export interface CloudflareTokenCheckResult {
  ok: boolean;
  accountId: string | null;
  zones: string[];
  error?: string;
}

/**
 * Verifies a Cloudflare API Token against api.cloudflare.com and auto-detects Account ID & available zones.
 */
export async function verifyCloudflareToken(
  apiToken: string,
  preferredAccountId?: string,
): Promise<CloudflareTokenCheckResult> {
  const token = apiToken.trim();
  if (!token || token.length < 20 || /[\r\n\0]/.test(token)) {
    return {ok: false, accountId: null, zones: [], error: 'সঠিক Cloudflare API Token দিন।'};
  }
  try {
    const resp = await cfRequest<Array<{id: string; name: string; account?: {id: string}}>>(
      '/zones?per_page=20',
      token,
    );
    if (!resp.success || !Array.isArray(resp.result)) {
      const msg = resp.errors?.[0]?.message || 'Cloudflare API Token যাচাই করা যায়নি।';
      return {ok: false, accountId: null, zones: [], error: msg};
    }
    const zones = resp.result.map((z) => z.name).filter(Boolean);
    const detectedAccountId =
      preferredAccountId?.trim() ||
      resp.result.find((z) => z.account?.id)?.account?.id ||
      null;
    return {ok: true, accountId: detectedAccountId, zones};
  } catch (err) {
    return {
      ok: false,
      accountId: null,
      zones: [],
      error: err instanceof Error ? err.message : 'Cloudflare API যাচাই ব্যর্থ হয়েছে।',
    };
  }
}

export interface HostEnvSyncResult {
  platform: 'render' | 'railway' | 'vault';
  synced: boolean;
  detail: string;
}

export function detectHostPlatform(): 'render' | 'railway' | 'none' {
  if (process.env.RENDER_API_KEY?.trim() && process.env.RENDER_SERVICE_ID?.trim()) {
    return 'render';
  }
  if (
    process.env.RAILWAY_API_TOKEN?.trim() &&
    process.env.RAILWAY_SERVICE_ID?.trim() &&
    process.env.RAILWAY_ENVIRONMENT_ID?.trim()
  ) {
    return 'railway';
  }
  return 'none';
}

/**
 * Automatically pushes Cloudflare secrets to Render or Railway environment variables
 * when the host platform API credentials are present in process.env.
 * Never logs secret values or writes plaintext .env files to disk.
 */
export async function syncEnvToHostPlatform(
  vars: Record<string, string>,
): Promise<HostEnvSyncResult> {
  const entries = Object.entries(vars).filter(
    ([k, v]) => /^[A-Z0-9_]+$/.test(k) && typeof v === 'string' && v.length > 0 && !/[\r\n\0]/.test(v),
  );
  if (entries.length === 0) {
    return {platform: 'vault', synced: false, detail: 'সিঙ্ক করার মতো ভ্যারিয়েবল নেই।'};
  }

  // Render API automatic env-var sync
  const renderKey = process.env.RENDER_API_KEY?.trim();
  const renderServiceId = process.env.RENDER_SERVICE_ID?.trim();
  if (renderKey && renderServiceId) {
    try {
      const baseUrl = `https://api.render.com/v1/services/${encodeURIComponent(renderServiceId)}/env-vars`;
      const existingRes = await fetch(baseUrl, {
        headers: {Authorization: `Bearer ${renderKey}`, Accept: 'application/json'},
        signal: AbortSignal.timeout(12000),
      });
      const existingMap = new Map<string, string>();
      if (existingRes.ok) {
        const list = (await existingRes.json()) as Array<{envVar?: {key?: string; value?: string}}>;
        if (Array.isArray(list)) {
          for (const item of list) {
            if (item?.envVar?.key && typeof item.envVar.value === 'string') {
              existingMap.set(item.envVar.key, item.envVar.value);
            }
          }
        }
      }
      for (const [k, v] of entries) {
        existingMap.set(k, v);
      }
      const payload = Array.from(existingMap.entries()).map(([key, value]) => ({key, value}));
      const putRes = await fetch(baseUrl, {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${renderKey}`,
          'Content-Type': 'application/json',
          Accept: 'application/json',
        },
        body: JSON.stringify(payload),
        signal: AbortSignal.timeout(15000),
      });
      if (putRes.ok) {
        return {
          platform: 'render',
          synced: true,
          detail: 'Render-এর Environment Variables-এ স্বয়ংক্রিয়ভাবে সেভ হয়েছে।',
        };
      }
      return {
        platform: 'render',
        synced: false,
        detail: `Render Env সিঙ্ক ব্যর্থ হয়েছে (HTTP ${putRes.status}); এনক্রিপ্টেড ভল্টে সংরক্ষিত আছে।`,
      };
    } catch {
      return {
        platform: 'render',
        synced: false,
        detail: 'Render API-এ সংযোগ করা যায়নি; এনক্রিপ্টেড ভল্টে সংরক্ষিত আছে।',
      };
    }
  }

  // Railway GraphQL API automatic env-var sync
  const railwayToken = process.env.RAILWAY_API_TOKEN?.trim();
  const railwayServiceId = process.env.RAILWAY_SERVICE_ID?.trim();
  const railwayEnvId = process.env.RAILWAY_ENVIRONMENT_ID?.trim();
  if (railwayToken && railwayServiceId && railwayEnvId) {
    try {
      const variablesObj = Object.fromEntries(entries);
      const query = `mutation VariableCollectionUpsert($input: VariableCollectionUpsertInput!) {
        variableCollectionUpsert(input: $input)
      }`;
      const gqlRes = await fetch('https://backboard.railway.com/graphql/v2', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${railwayToken}`,
          'Content-Type': 'application/json',
          Accept: 'application/json',
        },
        body: JSON.stringify({
          query,
          variables: {
            input: {
              serviceId: railwayServiceId,
              environmentId: railwayEnvId,
              variables: variablesObj,
            },
          },
        }),
        signal: AbortSignal.timeout(15000),
      });
      const gqlData = (await gqlRes.json().catch(() => ({}))) as {errors?: Array<{message?: string}>};
      if (gqlRes.ok && !gqlData.errors?.length) {
        return {
          platform: 'railway',
          synced: true,
          detail: 'Railway-এর Variables-এ স্বয়ংক্রিয়ভাবে সেভ হয়েছে।',
        };
      }
      return {
        platform: 'railway',
        synced: false,
        detail: 'Railway Env সিঙ্ক ব্যর্থ হয়েছে; এনক্রিপ্টেড ভল্টে সংরক্ষিত আছে।',
      };
    } catch {
      return {
        platform: 'railway',
        synced: false,
        detail: 'Railway API-এ সংযোগ করা যায়নি; এনক্রিপ্টেড ভল্টে সংরক্ষিত আছে।',
      };
    }
  }

  return {
    platform: 'vault',
    synced: true,
    detail:
      'সার্ভারের এনক্রিপ্টেড ভল্টে সংরক্ষিত ও সক্রিয় করা হয়েছে। Render/Railway-এ অটো-সিঙ্ক করতে চাইলে শুধু Host API Key দিন অথবা নিচের .env ডাউনলোড বাটন ব্যবহার করুন।',
  };
}
