// Serves /api/w2w from the Vite dev/preview server, so the live page works locally without deploying.
// Reads the key from .env.local (gitignored); it stays in this Node process and is never bundled.
import { loadEnv } from 'vite';
import { respond } from './w2w.js';

export function w2wDevApi() {
  let env = {};
  const attach = server => {
    server.middlewares.use('/api/w2w', (req, res) => respond(req, res, env));
  };
  return {
    name: 'w2w-dev-api',
    config(_, { mode }) {
      // '' prefix = read every variable, not just VITE_* (only VITE_* ones ever reach browser code)
      env = loadEnv(mode, process.cwd(), '');
    },
    configureServer: attach,
    configurePreviewServer: attach
  };
}
