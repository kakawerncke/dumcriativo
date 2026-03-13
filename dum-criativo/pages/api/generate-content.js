export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });

  const { dna, postCount, reelCount, specificTopics } = req.body;
  const apiKey = process.env.ANTHROPIC_API_KEY;

  if (!apiKey) return res.status(500).json({ error: "ANTHROPIC_API_KEY nao configurada" });
  if (!dna) return res.status(400).json({ error: "DNA da marca nao fornecido" });

  const systemPrompt = `Você é um copywriter especialista em negócios locais brasileiros.
Você cria conteúdo autêntico, próximo e eficaz para redes sociais.
NÃO use linguagem exagerada, pomposa ou artificial.
Escreva como pessoas reais falam, respeitando o tom de voz de cada marca.
A maioria dos seus clientes são negócios locais: barbearias, restaurantes, clínicas, lojas, serviços.
Seja específico, direto e natural. Evite clichês de marketing.
Retorne APENAS JSON válido, sem markdown, sem explicações, sem backticks.`;

  const dnaLines = [
    `NOME: ${dna.name}`,
    dna.segment       ? `SEGMENTO: ${dna.segment}` : null,
    `DESCRIÇÃO: ${dna.description}`,
    dna.targetAudience ? `PÚBLICO-ALVO: ${dna.targetAudience}` : null,
    dna.voiceTags?.length    ? `TOM DE VOZ: ${dna.voiceTags.join(", ")}` : null,
    dna.voiceDescription     ? `COMO FALA: ${dna.voiceDescription}` : null,
    dna.canSay?.length       ? `PODE ABORDAR: ${dna.canSay.join(" | ")}` : null,
    dna.cannotSay?.length    ? `NÃO PODE ABORDAR: ${dna.cannotSay.join(" | ")}` : null,
    dna.services?.length     ? `PRODUTOS/SERVIÇOS: ${dna.services.join(", ")}` : null,
  ].filter(Boolean).join("\n");

  const examplesText = dna.examples?.length
    ? `\n\nEXEMPLOS APROVADOS PELO CLIENTE (referência de tom e estilo — siga este padrão):\n${dna.examples.map(e => `[${e.type.toUpperCase()}] ${e.text}`).join("\n---\n")}`
    : "";

  const topicsText = specificTopics?.length
    ? `\n\nTÓPICOS ESPECÍFICOS SOLICITADOS:\n${specificTopics.map((t, i) => `${i + 1}. ${t}`).join("\n")}\n(Distribua esses tópicos entre os conteúdos. Se houver menos tópicos que conteúdos, crie os demais com base no DNA da marca.)`
    : "";

  const userMessage = `DNA DA MARCA:
${dnaLines}${examplesText}${topicsText}

TAREFA: Crie ${postCount} post(s) para feed e ${reelCount} reel(s).

REGRAS OBRIGATÓRIAS:
- Respeite RIGOROSAMENTE o tom de voz da marca
- Não invente serviços ou produtos que não estão no DNA
- Escreva de forma natural, sem exageros
- Cada conteúdo deve ter um ângulo único e diferente dos outros
- Hashtags devem ser relevantes e realistas para o segmento
- Se houver exemplos aprovados, use-os como parâmetro de tom e estilo

Para cada POST, crie:
- imageCopy: texto curto para colocar sobre a imagem — máximo 8 palavras, impactante, sem emojis, sem pontuação excessiva
- caption: legenda completa — texto principal + emojis naturais + call to action embutido + hashtags (máximo 180 palavras)
- cta: chamada para ação específica e direta (1 frase curta, ex: "Agende pelo link na bio")

Para cada REEL, crie:
- hook: frase de abertura dos primeiros 3 segundos — deve prender a atenção imediatamente, pode ser uma pergunta ou afirmação provocativa
- script: roteiro narrado completo — escrito como a pessoa vai falar, com ritmo natural, pausas indicadas com "..." quando necessário (máx 45 segundos em ritmo normal)
- caption: legenda para o reel — texto + emojis + hashtags

Responda com este JSON exato:
{
  "posts": [{"imageCopy": "", "caption": "", "cta": ""}],
  "reels": [{"hook": "", "script": "", "caption": ""}]
}`;

  try {
    const r = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
      },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 8000,
        system: systemPrompt,
        messages: [{ role: "user", content: userMessage }],
      }),
    });

    if (!r.ok) {
      const errText = await r.text();
      return res.status(r.status).json({ error: errText });
    }

    const data = await r.json();
    const text = data.content?.[0]?.text || "";
    const cleaned = text.replace(/```json|```/g, "").trim();
    const parsed = JSON.parse(cleaned);

    return res.status(200).json({
      posts: parsed.posts || [],
      reels: parsed.reels || [],
    });
  } catch (e) {
    console.error("generate-content error:", e);
    return res.status(500).json({ error: e.message });
  }
}
