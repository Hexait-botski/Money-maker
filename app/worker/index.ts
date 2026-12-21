// Cloudflare Worker: /api/history i /api/quote (kursy z Yahoo), reszta to pliki aplikacji z folderu dist.
import { handleHistory } from '../functions/api/history';
import { handleQuote } from '../functions/api/quote';

interface Env {
  ASSETS: Fetcher;
}

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const { pathname } = new URL(request.url);
    if (request.method === 'GET' && pathname === '/api/history') return handleHistory(request, ctx);
    if (request.method === 'GET' && pathname === '/api/quote') return handleQuote(request, ctx);
    if (pathname.startsWith('/api/')) return new Response('Not found', { status: 404 });
    return env.ASSETS.fetch(request);
  },
} satisfies ExportedHandler<Env>;
