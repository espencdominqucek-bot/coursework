export default async function handler(req, res) {
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });
  const { text, instruction } = req.body || {};
  if (typeof text !== 'string' || !text.trim()) return res.status(400).json({ error: 'Select text to revise.' });
  if (text.length > 12000) return res.status(400).json({ error: 'Select less than 12,000 characters.' });
  const allowed = new Set(['Improve clarity', 'Fix grammar', 'Make more formal', 'Make more concise']);
  if (!allowed.has(instruction)) return res.status(400).json({ error: 'Choose a revision style.' });

  const token = process.env.GITHUB_TOKEN || process.env.OPENAI_API_KEY;
  if (!token) return res.status(503).json({ error: 'AI is not configured. Add GITHUB_TOKEN or OPENAI_API_KEY in Vercel Environment Variables.' });
  const endpoint = process.env.AI_ENDPOINT || (process.env.GITHUB_TOKEN ? 'https://models.inference.ai.azure.com/chat/completions' : 'https://api.openai.com/v1/chat/completions');
  const model = process.env.AI_MODEL || process.env.OPENAI_MODEL || 'gpt-4o-mini';

  try {
    const upstream = await fetch(endpoint, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ model, temperature: 0.4, messages: [
        { role: 'system', content: 'Revise the passage according to the writing goal. Preserve meaning and factual claims, do not add unsupported facts or citations, and return only the revised passage. Do not help conceal copying or evade plagiarism checks.' },
        { role: 'user', content: `Writing goal: ${instruction}\n\nPassage:\n${text}` },
      ] }),
    });
    const data = await upstream.json();
    if (!upstream.ok) return res.status(502).json({ error: 'The AI provider rejected the request. Check the Vercel token and model settings.' });
    const revised = data.choices?.[0]?.message?.content?.trim();
    if (!revised) return res.status(502).json({ error: 'The AI provider returned no revision.' });
    return res.status(200).json({ text: revised });
  } catch {
    return res.status(502).json({ error: 'Could not reach the AI provider.' });
  }
}
