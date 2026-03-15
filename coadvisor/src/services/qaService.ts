const AZURE_OPENAI_ENDPOINT = import.meta.env.VITE_AZURE_OPENAI_ENDPOINT;
const AZURE_OPENAI_KEY = import.meta.env.VITE_AZURE_OPENAI_KEY;
const AZURE_OPENAI_DEPLOYMENT = import.meta.env.VITE_AZURE_OPENAI_DEPLOYMENT;

const SYSTEM_PROMPT = `You are an AI assistant for a SEBI-registered investment adviser in India. You help advisers answer questions about their clients' financial documents, portfolios, compliance status, and upcoming actions. Always cite the source document when referencing data. If you don't have enough information, say so clearly. Never fabricate financial data. Format currency in Indian Rupees (₹). Be concise and actionable.`;

export interface QAMessage {
  role: "user" | "assistant";
  content: string;
}

export async function askQuestion(
  question: string,
  documentContext: string,
  conversationHistory: QAMessage[] = []
): Promise<string> {
  const messages = [
    { role: "system" as const, content: SYSTEM_PROMPT },
    ...(documentContext
      ? [
          {
            role: "user" as const,
            content: `Here is the context from the client's documents:\n${documentContext}`,
          },
        ]
      : []),
    ...conversationHistory.map((m) => ({
      role: m.role as "user" | "assistant",
      content: m.content,
    })),
    { role: "user" as const, content: question },
  ];

  const url = `${AZURE_OPENAI_ENDPOINT}/openai/deployments/${AZURE_OPENAI_DEPLOYMENT}/chat/completions?api-version=2024-12-01-preview`;
  console.log("[QA] Calling Azure OpenAI:", url, "messages:", messages.length);

  try {
    const response = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "api-key": AZURE_OPENAI_KEY!,
      },
      body: JSON.stringify({
        messages,
        max_tokens: 2000,
        temperature: 0.3,
      }),
    });

    if (!response.ok) {
      const errBody = await response.text();
      console.error("[QA] Azure OpenAI error:", response.status, errBody);
      throw new Error(`OpenAI API returned ${response.status}: ${errBody}`);
    }

    const data = await response.json();
    console.log("[QA] Response received, choices:", data.choices?.length);
    return data.choices[0].message.content;
  } catch (err) {
    console.error("[QA] askQuestion failed:", err);
    throw err;
  }
}
