import { processChat } from '../server.js';

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(405).json({ error: { code: 'METHOD_NOT_ALLOWED', message: 'Use POST for chat requests.' } });
  }
  try {
    const result = await processChat(req.body || {});
    return res.status(result.status).json(result.body);
  } catch (error) {
    console.error('[TVP API] Chat handler failed:', error);
    return res.status(500).json({ error: { code: 'INTERNAL', message: 'The assistant could not process this request.' } });
  }
}
