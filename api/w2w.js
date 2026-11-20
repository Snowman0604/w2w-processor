// Vercel serverless function: GET /api/w2w?resource=employees
// All logic lives in server/w2w.js; the key comes from Vercel's environment variables.
import { respond } from '../server/w2w.js';

export default function handler(req, res) {
  return respond(req, res, process.env);
}
