const API_BASE = 'https://api.canva.com/rest/v1';
const SERVICE_SCOPES = [
  'service:brandtemplate:meta:read',
  'service:brandtemplate:content:read',
  'service:design:meta:read',
  'service:design:content:write',
  'service:design:content:read'
].join(' ');

class CanvaApiError extends Error {
  constructor(message, status = 502, code = 'canva_api_error') {
    super(message);
    this.name = 'CanvaApiError';
    this.status = status;
    this.code = code;
  }
}

function validCanvaId(value) {
  return typeof value === 'string' && /^[A-Za-z0-9_-]{1,128}$/.test(value);
}

function safeCanvaUrl(value) {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && (url.hostname === 'canva.com' || url.hostname.endsWith('.canva.com')) ? url.href : '';
  } catch {
    return '';
  }
}

class CanvaClient {
  constructor({ clientId = process.env.CANVA_CLIENT_ID, clientSecret = process.env.CANVA_CLIENT_SECRET, fetchImpl = globalThis.fetch } = {}) {
    this.clientId = clientId;
    this.clientSecret = clientSecret;
    this.fetch = fetchImpl;
    this.tokenValue = '';
    this.tokenExpiresAt = 0;
  }

  isConfigured() {
    return Boolean(this.clientId && this.clientSecret && typeof this.fetch === 'function');
  }

  async accessToken(force = false) {
    if (!this.isConfigured()) throw new CanvaApiError('يلزم إعداد بيانات Canva Service App على الخادم أولًا.', 503, 'canva_not_configured');
    if (!force && this.tokenValue && Date.now() < this.tokenExpiresAt - 60000) return this.tokenValue;

    const basic = Buffer.from(`${this.clientId}:${this.clientSecret}`).toString('base64');
    const response = await this.fetch(`${API_BASE}/oauth/token`, {
      method: 'POST',
      headers: {
        Authorization: `Basic ${basic}`,
        'Content-Type': 'application/x-www-form-urlencoded'
      },
      body: new URLSearchParams({ grant_type: 'client_credentials', scope: SERVICE_SCOPES }),
      signal: AbortSignal.timeout(15000)
    });
    const payload = await response.json().catch(() => ({}));
    if (!response.ok || !payload.access_token) {
      this.tokenValue = '';
      this.tokenExpiresAt = 0;
      throw new CanvaApiError(payload.message || payload.error_description || 'تعذّر توثيق Canva Service App. راجع بيانات التطبيق والصلاحيات.', 502, payload.error || 'canva_auth_failed');
    }
    this.tokenValue = payload.access_token;
    this.tokenExpiresAt = Date.now() + Math.max(60, Number(payload.expires_in) || 3600) * 1000;
    return this.tokenValue;
  }

  async request(path, { method = 'GET', body } = {}, retry = true) {
    if (!path.startsWith('/') || path.includes('..')) throw new CanvaApiError('مسار Canva غير صالح.', 400, 'invalid_path');
    const token = await this.accessToken();
    const response = await this.fetch(`${API_BASE}${path}`, {
      method,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(body === undefined ? {} : { 'Content-Type': 'application/json' })
      },
      ...(body === undefined ? {} : { body: JSON.stringify(body) }),
      signal: AbortSignal.timeout(20000)
    });
    const payload = await response.json().catch(() => ({}));
    if (response.status === 401 && retry) {
      this.tokenValue = '';
      this.tokenExpiresAt = 0;
      await this.accessToken(true);
      return this.request(path, { method, body }, false);
    }
    if (!response.ok) {
      const status = response.status === 429 ? 429 : response.status >= 500 ? 502 : 400;
      throw new CanvaApiError(payload.message || 'رفضت Canva الطلب. تحقق من صلاحيات التطبيق وإتاحة القالب.', status, payload.code || 'canva_request_failed');
    }
    return payload;
  }

  async listBrandTemplates({ query = '', continuation = '' } = {}) {
    const params = new URLSearchParams({ limit: '100', sort_by: 'modified_descending' });
    if (query) params.set('query', query.slice(0, 120));
    if (continuation) params.set('continuation', continuation.slice(0, 2048));
    const result = await this.request(`/brand-templates?${params}`);
    return {
      items: (Array.isArray(result.items) ? result.items : []).map(item => ({
        id: item.id,
        title: item.title || 'قالب Canva',
        view_url: safeCanvaUrl(item.view_url),
        create_url: safeCanvaUrl(item.create_url),
        thumbnail: {
          width: Number(item.thumbnail?.width) || 0,
          height: Number(item.thumbnail?.height) || 0,
          url: safeCanvaUrl(item.thumbnail?.url)
        }
      })).filter(item => validCanvaId(item.id)),
      continuation: typeof result.continuation === 'string' ? result.continuation : ''
    };
  }

  async getTemplateDataset(templateId) {
    if (!validCanvaId(templateId)) throw new CanvaApiError('معرّف قالب Canva غير صالح.', 400, 'invalid_template_id');
    const result = await this.request(`/brand-templates/${encodeURIComponent(templateId)}/dataset`);
    return result.dataset && typeof result.dataset === 'object' ? result.dataset : {};
  }

  validateTextData(dataset, data) {
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new CanvaApiError('لم تُرسل قيم حقول القالب.', 400, 'invalid_data');
    const clean = {};
    let total = 0;
    for (const [name, value] of Object.entries(data)) {
      if (!Object.hasOwn(dataset, name) || dataset[name]?.type !== 'text') throw new CanvaApiError(`الحقل «${name}» غير موجود أو ليس حقلًا نصيًا في القالب.`, 400, 'invalid_template_field');
      if (!value || value.type !== 'text' || typeof value.text !== 'string') throw new CanvaApiError(`قيمة الحقل «${name}» غير صالحة.`, 400, 'invalid_text_field');
      const text = value.text.slice(0, 12000);
      total += Buffer.byteLength(text, 'utf8');
      clean[name] = { type: 'text', text };
    }
    if (!Object.keys(clean).length) throw new CanvaApiError('القالب لا يحتوي حقولًا نصية قابلة للتعبئة.', 400, 'no_text_fields');
    if (total > 200000) throw new CanvaApiError('إجمالي نص الحقول أكبر من الحد المسموح.', 400, 'text_too_large');
    return clean;
  }

  async createAutofill(templateId, title, data) {
    if (!validCanvaId(templateId)) throw new CanvaApiError('معرّف قالب Canva غير صالح.', 400, 'invalid_template_id');
    const dataset = await this.getTemplateDataset(templateId);
    const cleanData = this.validateTextData(dataset, data);
    const result = await this.request('/autofills', {
      method: 'POST',
      body: {
        type: 'create_from_brand_template',
        brand_template_id: templateId,
        title: String(title || 'عرض جديد').slice(0, 255),
        data: cleanData
      }
    });
    if (!result.job?.id) throw new CanvaApiError('لم تُرجع Canva مهمة إنشاء صالحة.', 502, 'invalid_autofill_job');
    return result.job.id;
  }

  async waitForAutofill(jobId) {
    if (!validCanvaId(jobId)) throw new CanvaApiError('معرّف مهمة Canva غير صالح.', 502, 'invalid_job_id');
    for (let attempt = 0; attempt < 40; attempt++) {
      if (attempt) await new Promise(resolve => setTimeout(resolve, 1500));
      const result = await this.request(`/autofills/${encodeURIComponent(jobId)}`);
      const job = result.job;
      if (job?.status === 'failed') throw new CanvaApiError(job.error?.message || 'تعذّر إنشاء التصميم من قالب Canva.', 502, job.error?.code || 'autofill_failed');
      if (job?.status === 'success' && job.result?.design?.id) {
        return {
          id: job.result.design.id,
          url: safeCanvaUrl(job.result.design.url),
          thumbnailUrl: safeCanvaUrl(job.result.design.thumbnail?.url)
        };
      }
    }
    throw new CanvaApiError('تأخر إنشاء التصميم في Canva. حاول مرة أخرى بعد قليل.', 504, 'autofill_timeout');
  }

  async exportPptx(designId) {
    if (!validCanvaId(designId)) throw new CanvaApiError('معرّف تصميم Canva غير صالح.', 502, 'invalid_design_id');
    const created = await this.request('/exports', {
      method: 'POST',
      body: { design_id: designId, format: { type: 'pptx' } }
    });
    const jobId = created.job?.id;
    if (!validCanvaId(jobId)) throw new CanvaApiError('لم تُرجع Canva مهمة تصدير صالحة.', 502, 'invalid_export_job');
    for (let attempt = 0; attempt < 40; attempt++) {
      if (attempt) await new Promise(resolve => setTimeout(resolve, 1500));
      const result = await this.request(`/exports/${encodeURIComponent(jobId)}`);
      const job = result.job;
      if (job?.status === 'failed') throw new CanvaApiError(job.error?.message || 'تعذّر تصدير التصميم إلى PowerPoint.', 502, job.error?.code || 'export_failed');
      if (job?.status === 'success' && Array.isArray(job.urls) && job.urls.length) {
        const url = safeCanvaUrl(job.urls[0]);
        if (!url) throw new CanvaApiError('رابط تنزيل Canva غير صالح.', 502, 'invalid_export_url');
        const file = await this.fetch(url, { signal: AbortSignal.timeout(45000) });
        if (!file.ok) throw new CanvaApiError('تعذّر تنزيل ملف PowerPoint من Canva.', 502, 'export_download_failed');
        const buffer = Buffer.from(await file.arrayBuffer());
        if (!buffer.length || buffer.length > 45 * 1024 * 1024) throw new CanvaApiError('حجم ملف PowerPoint المصدر من Canva غير صالح.', 502, 'invalid_export_size');
        return buffer;
      }
    }
    throw new CanvaApiError('تأخر تصدير PowerPoint من Canva. حاول مرة أخرى بعد قليل.', 504, 'export_timeout');
  }
}

module.exports = { CanvaClient, CanvaApiError, validCanvaId, SERVICE_SCOPES };
