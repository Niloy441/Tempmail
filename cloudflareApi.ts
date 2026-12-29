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
