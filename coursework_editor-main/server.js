import express from 'express';

const app = express();
const port = Number(process.env.PORT || 3001);
app.use(express.json({ limit: '32kb' }));

const SYSTEM_PROMPT = 'Revise the user-provided passage according to the requested writing goal. Preserve its meaning and factual claims, do not add unsupported facts or citations, and return only the revised passage. Help with clear, original expression; do not help conceal copying or evade plagiarism detection.';

app.post('/api/rewrite', async (req, res) => {
  const { text, instruction } = req.body || {};
  if (typeof text !== 'string' || !text.trim() || text.length > 12000) {
    return res.status(400).json({ error: 'Select a passage up to 12,000 characters.' });
  }
  const allowedInstructions = new Set(['Improve clarity', 'Fix grammar', 'Make more formal', 'Make more concise']);
  if (!allowedInstructions.has(instruction)) {
    return res.status(400).json({ error: 'Choose a supported revision style.' });
  }

  let endpoint;
  let token;
  let model;
  if (process.env.GITHUB_TOKEN) {
    endpoint = process.env.AI_ENDPOINT || 'https://models.inference.ai.azure.com/chat/completions';
    token = process.env.GITHUB_TOKEN;
    model = process.env.AI_MODEL || 'gpt-4o-mini';
  } else if (process.env.OPENAI_API_KEY) {
    endpoint = process.env.AI_ENDPOINT || 'https://api.openai.com/v1/chat/completions';
    token = process.env.OPENAI_API_KEY;
    model = process.env.AI_MODEL || process.env.OPENAI_MODEL || 'gpt-4o-mini';
  } else {
    return res.status(503).json({ error: 'AI revisions are not configured. Set GITHUB_TOKEN (GitHub Models) or OPENAI_API_KEY on the server.' });
  }

  try {
    const upstream = await fetch(endpoint, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model,
        temperature: 0.4,
        messages: [
          { role: 'system', content: SYSTEM_PROMPT },
          { role: 'user', content: `Writing goal: ${instruction}\n\nPassage:\n${text}` },
        ],
      }),
    });
    const data = await upstream.json();
    if (!upstream.ok) {
      console.error('AI provider returned status', upstream.status);
      return res.status(502).json({ error: 'The AI provider could not complete the revision. Check the server token and model configuration.' });
    }
    const revised = data.choices?.[0]?.message?.content?.trim();
    if (!revised) return res.status(502).json({ error: 'The AI provider returned no revision.' });
    return res.json({ text: revised });
  } catch (error) {
    console.error('AI request failed:', error.message);
    return res.status(502).json({ error: 'Could not reach the AI provider. Please try again.' });
  }
});

app.listen(port, () => console.log(`Coursework Editor API listening on http://localhost:${port}`));
