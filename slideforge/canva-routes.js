const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { CanvaApiError, validCanvaId } = require('./canva-connect');

function sendError(res, error) {
  const status = Number(error.status) || 502;
  const message = error instanceof CanvaApiError || status < 500
    ? error.message
    : 'تعذّر إكمال طلب Canva حاليًا.';
  return res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' })
    && res.end(JSON.stringify({ ok: false, error: message, code: error.code || 'canva_request_failed' }));
}

async function handleCanvaRoute(req, res, pathname, dependencies) {
  const { canva, readBody, send, OUT, safeName, validateDeck } = dependencies;
  const url = new URL(req.url, 'http://localhost');
  const fetchSite = req.headers['sec-fetch-site'];
  if (fetchSite && !['same-origin', 'none'].includes(fetchSite)) {
    return send(res, 403, { ok: false, error: 'يُسمح بطلبات Canva من داخل التطبيق فقط.' });
  }

  if (req.method === 'GET' && pathname === '/api/canva/status') {
    return send(res, 200, { ok: true, configured: canva.isConfigured(), mode: 'service_app' });
  }

  if (req.method === 'GET' && pathname === '/api/canva/templates') {
    try {
      const query = String(url.searchParams.get('query') || '').trim();
      const continuation = String(url.searchParams.get('continuation') || '');
      if (query.length > 120 || continuation.length > 2048) throw new CanvaApiError('عبارة البحث أو مؤشر الصفحة طويل جدًا.', 400, 'invalid_query');
      const result = await canva.listBrandTemplates({ query, continuation });
      return send(res, 200, { ok: true, ...result });
    } catch (error) { return sendError(res, error); }
  }

  const datasetMatch = pathname.match(/^\/api\/canva\/templates\/([^/]+)\/dataset$/);
  if (req.method === 'GET' && datasetMatch) {
    try {
      const templateId = datasetMatch[1];
      if (!validCanvaId(templateId)) throw new CanvaApiError('معرّف قالب Canva غير صالح.', 400, 'invalid_template_id');
      const dataset = await canva.getTemplateDataset(templateId);
      return send(res, 200, { ok: true, templateId, dataset });
    } catch (error) { return sendError(res, error); }
  }

  if (req.method === 'POST' && pathname === '/api/canva/export') {
    let directory;
    try {
      const body = JSON.parse(await readBody(req));
      const slides = validateDeck(body.deck);
      const templateId = String(body.templateId || '');
      if (!validCanvaId(templateId)) throw new CanvaApiError('اختر قالب Canva صالحًا أولًا.', 400, 'invalid_template_id');
      const title = safeName(body.title || slides[0].title);
      const jobId = await canva.createAutofill(templateId, title, body.data);
      const design = await canva.waitForAutofill(jobId);
      const file = await canva.exportPptx(design.id);
      if (file.subarray(0, 2).toString('ascii') !== 'PK') throw new CanvaApiError('الملف الذي أعادته Canva ليس PowerPoint صالحًا.', 502, 'invalid_pptx');

      const id = `canva-${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
      directory = path.join(OUT, id);
      fs.mkdirSync(directory, { recursive: true });
      const filename = `${title}.pptx`;
      fs.writeFileSync(path.join(directory, filename), file);
      setTimeout(() => fs.rmSync(directory, { recursive: true, force: true }), 60 * 60 * 1000).unref();
      return send(res, 200, {
        ok: true,
        pptx: { url: `/downloads/${id}/${encodeURIComponent(filename)}` },
        designUrl: design.url,
        thumbnailUrl: design.thumbnailUrl,
        templateId
      });
    } catch (error) {
      if (directory) try { fs.rmSync(directory, { recursive: true, force: true }); } catch {}
      if (!(error instanceof CanvaApiError) && !error.status) error.status = 400;
      return sendError(res, error);
    }
  }

  return false;
}

module.exports = { handleCanvaRoute };
