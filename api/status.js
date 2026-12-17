import { getStatus } from '../server.js';

export default function handler(req, res) {
  if (req.method !== 'GET') {
    return res.status(405).json({ error: { code: 'METHOD_NOT_ALLOWED', message: 'Use GET for status.' } });
  }
  return res.status(200).json(getStatus());
}
