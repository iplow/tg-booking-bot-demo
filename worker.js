/**
 * Лёгкий бесплатный прокси для Telegram Webhook -> Google Apps Script ($0, Cloudflare Workers).
 *
 * Зачем он нужен:
 * Google Apps Script на POST-запросы отвечает редиректом HTTP 302 Found,
 * а Telegram Bot API строго ожидает прямой ответ HTTP 200 OK.
 * Этот Worker мгновенно отдаёт Telegram статус 200 OK и в фоне пересылает обновление в Apps Script.
 */

const DEFAULT_GAS_URL = 'PASTE_YOUR_GAS_EXEC_URL_HERE';

export default {
  async fetch(request, env, ctx) {
    const gasUrl = (env && env.GAS_URL) ? env.GAS_URL : DEFAULT_GAS_URL;

    if (request.method === 'GET') {
      return new Response('Telegram -> Google Apps Script proxy is running.', {
        status: 200,
        headers: { 'content-type': 'text/plain; charset=utf-8' },
      });
    }

    if (request.method !== 'POST') {
      return new Response('Method Not Allowed', { status: 405 });
    }

    if (env && env.TG_SECRET) {
      const secretHeader = request.headers.get('X-Telegram-Bot-Api-Secret-Token');
      if (secretHeader !== env.TG_SECRET) {
        return new Response('Unauthorized', { status: 401 });
      }
    }

    if (!gasUrl || gasUrl.startsWith('PASTE_')) {
      return new Response('Proxy not configured: set GAS_URL.', { status: 500 });
    }

    const bodyText = await request.text();
    const contentType = request.headers.get('content-type') || 'application/json';

    ctx.waitUntil(
      fetch(gasUrl, {
        method: 'POST',
        headers: { 'content-type': contentType },
        body: bodyText,
        redirect: 'follow',
      }).catch((err) => {
        console.error('GAS forward error:', err);
      })
    );

    return new Response('OK', {
      status: 200,
      headers: { 'content-type': 'text/plain; charset=utf-8' },
    });
  },
};
