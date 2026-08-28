// Vercel serverless function: POST /api/query
// Keeps the Google AI Studio (Gemini) API key on the server. The browser never sees it.
export default async function handler(req, res) {
  if (req.method !== "POST") {
    res.status(405).json({ error: "Method not allowed" });
    return;
  }

  const apiKey = process.env.GOOGLE_API_KEY;
  if (!apiKey) {
    res.status(500).json({ error: "Server is missing GOOGLE_API_KEY. Set it in your hosting provider's environment variables." });
    return;
  }

  const { system, question } = req.body || {};
  if (!system || !question) {
    res.status(400).json({ error: "Missing system or question in request body" });
    return;
  }

  const model = process.env.GOOGLE_MODEL || "gemini-3.6-flash";

  try {
    const geminiRes = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-goog-api-key": apiKey,
        },
        body: JSON.stringify({
          system_instruction: { parts: [{ text: system }] },
          contents: [{ role: "user", parts: [{ text: question }] }],
          generationConfig: {
            maxOutputTokens: 1000,
            responseMimeType: "application/json",
          },
        }),
      }
    );

    const data = await geminiRes.json();
    if (!geminiRes.ok) {
      res.status(geminiRes.status).json({ error: data?.error?.message || "Google AI Studio API error" });
      return;
    }

    const text = data?.candidates?.[0]?.content?.parts?.map((p) => p.text || "").join("") || "";
    if (!text) {
      res.status(502).json({ error: "Empty response from Gemini (it may have been blocked by safety filters)." });
      return;
    }

    // Normalize to the same shape the frontend already parses: { content: [{ type: "text", text }] }
    res.status(200).json({ content: [{ type: "text", text }] });
  } catch (err) {
    res.status(500).json({ error: err.message || "Unexpected server error" });
  }
}

