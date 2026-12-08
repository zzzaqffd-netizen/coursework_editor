export default async function handler(req) {
  if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: corsHeaders() });
  if (req.method !== 'POST') return json({ error: 'Method not allowed' }, 405);

  let body;
  try { body = await req.json(); } catch { return json({ error: 'Invalid JSON body' }, 400); }
  const { text, instruction } = body || {};
  if (typeof text !== 'string' || !text.trim()) return json({ error: 'Select text to revise.' }, 400);
  if (text.length > 12000) return json({ error: 'Select less than 12,000 characters.' }, 400);

  const allowed = new Set(['Improve clarity', 'Fix grammar', 'Make more formal', 'Make more concise']);
  if (!allowed.has(instruction)) return json({ error: 'Choose a revision style.' }, 400);

  const token = process.env.GITHUB_TOKEN || process.env.OPENAI_API_KEY;
  if (!token) return json({ error: 'AI is not configured. Add GITHUB_TOKEN or OPENAI_API_KEY in Vercel Environment Variables.' }, 503);

  const endpoint = process.env.AI_ENDPOINT || (process.env.GITHUB_TOKEN
    ? 'https://models.inference.ai.azure.com/chat/completions'
    : 'https://api.openai.com/v1/chat/completions');
  const model = process.env.AI_MODEL || 'gpt-4o-mini';

  try {
    const upstream = await fetch(endpoint, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model,
        temperature: 0.4,
        messages: [
          { role: 'system', content: 'Revise the passage according to the writing goal. Preserve meaning and factual claims, do not add unsupported facts or citations, and return only the revised passage. Do not help conceal copying or evade plagiarism checks.' },
          { role: 'user', content: `Writing goal: ${instruction}\n\nPassage:\n${text}` },
        ],
      }),
    });
    const data = await upstream.json();
    if (!upstream.ok) return json({ error: 'The AI provider rejected the request. Check your Vercel token and model settings.' }, 502);
    const revised = data.choices?.[0]?.message?.content?.trim();
    if (!revised) return json({ error: 'The AI provider returned no revision.' }, 502);
    return json({ text: revised }, 200);
  } catch (error) {
    return json({ error: 'Could not reach the AI provider.' }, 502);
  }
}

function corsHeaders() {
  return { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': 'Content-Type', 'Access-Control-Allow-Methods': 'POST, OPTIONS' };
}

function json(value, status = 200) {
  return new Response(JSON.stringify(value), { status, headers: { 'Content-Type': 'application/json', ...corsHeaders() } });
}
