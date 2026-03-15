import { useState, useRef } from "react";
import { askQuestion } from "../services/qaService";
import { listDocuments } from "../services/containerService";
import type { QAMessage } from "../services/qaService";

interface DocRef {
  name: string;
  clientName: string;
  documentType: string;
  content: string;
}

interface AskPageProps {
  accessToken: string;
  containers: any[];
}

export default function AskPage({ accessToken, containers }: AskPageProps) {
  const [messages, setMessages] = useState<QAMessage[]>([]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [selectedContainer, setSelectedContainer] = useState<string>("");
  const [lastCitations, setLastCitations] = useState<DocRef[]>([]);
  const bottomRef = useRef<HTMLDivElement>(null);

  function buildDocString(fields: any, containerDesc: string): string {
    let flagStr = "None";
    try {
      const parsed = fields.flags ? JSON.parse(fields.flags) : [];
      if (parsed.length) flagStr = parsed.join(", ");
    } catch {
      flagStr = fields.flags || "None";
    }

    return [
      "Client: " + (fields.clientName || containerDesc || "Unknown"),
      "Doc Type: " + (fields.documentType || "Document"),
      "Asset Class: " + (fields.assetClass || "Unknown"),
      "Institution: " + (fields.institution || "Unknown"),
      "Invested: ₹" + (fields.investedAmount || "0"),
      "Current Value: ₹" + (fields.currentValue || "0"),
      "Maturity: " + (fields.maturityDate || "N/A"),
      "Next Action: " + (fields.nextActionDescription || "None"),
      "Risk Level: " + (fields.riskLevel || "Unknown"),
      "Flags: " + flagStr,
    ].join(" | ");
  }

  async function buildAllDocuments(): Promise<DocRef[]> {
    const docs: DocRef[] = [];
    const targetContainers =
      selectedContainer
        ? containers.filter((c) => c.id === selectedContainer)
        : containers;

    for (const container of targetContainers) {
      try {
        const result = await listDocuments(accessToken, container.id);
        for (const file of result.items || []) {
          const fields = file.listItem?.fields || {};
          docs.push({
            name: file.name,
            clientName: fields.clientName || container.description || "Unknown",
            documentType: fields.documentType || "Document",
            content: buildDocString(
              fields,
              container.description || container.displayName || ""
            ),
          });
        }
      } catch {
        // skip containers that fail
      }
    }
    return docs;
  }

  function extractCitations(answer: string, docRefs: DocRef[]): DocRef[] {
    const pattern = /\[Document\s+(\d+)\]/gi;
    const cited: DocRef[] = [];
    let match;
    while ((match = pattern.exec(answer)) !== null) {
      const idx = parseInt(match[1], 10) - 1;
      if (idx >= 0 && idx < docRefs.length && !cited.includes(docRefs[idx])) {
        cited.push(docRefs[idx]);
      }
    }
    return cited;
  }

  async function handleSend() {
    if (!input.trim() || loading) return;
    const userMsg: QAMessage = { role: "user", content: input.trim() };
    const updated = [...messages, userMsg];
    setMessages(updated);
    setInput("");
    setLoading(true);
    setLastCitations([]);

    try {
      const docRefs = await buildAllDocuments();

      const docContext =
        docRefs.length > 0
          ? docRefs
              .map(
                (d, i) =>
                  `[Document ${i + 1}] ${d.name}\n${d.content}`
              )
              .join("\n\n---\n\n")
          : "No documents found.";

      const answer = await askQuestion(userMsg.content, docContext, messages);
      const citations = extractCitations(answer, docRefs);
      setLastCitations(citations);
      setMessages([...updated, { role: "assistant", content: answer }]);
    } catch (err) {
      console.error("[AskPage] handleSend error:", err);
      const errorMsg = err instanceof Error ? err.message : "Unknown error";
      setMessages([
        ...updated,
        {
          role: "assistant",
          content:
            `Sorry, I couldn't process your question. Error: ${errorMsg}`,
        },
      ]);
    } finally {
      setLoading(false);
      setTimeout(
        () => bottomRef.current?.scrollIntoView({ behavior: "smooth" }),
        100
      );
    }
  }

  return (
    <div className="p-6 max-w-3xl mx-auto flex flex-col h-screen">
      <div className="bg-white rounded-xl border border-slate-200 p-5 mb-4 shadow-sm">
        <div className="flex items-center justify-between">
          <div>
            <h2 className="text-2xl font-bold text-slate-800">Ask AI</h2>
            <p className="text-slate-500 text-sm mt-1">Natural language Q&A across all client documents</p>
          </div>
          <select
            value={selectedContainer}
            onChange={(e) => setSelectedContainer(e.target.value)}
            className="border border-slate-200 rounded-lg px-3 py-1.5 text-sm text-slate-700 bg-white"
          >
            <option value="" className="text-gray-800">All clients</option>
            {containers.map((c: any) => (
              <option key={c.id} value={c.id} className="text-gray-800">
                {c.displayName || c.description || c.id}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Chat messages */}
      <div className="flex-1 overflow-y-auto space-y-4 mb-4">
        {messages.length === 0 && (
          <div className="text-center mt-20">
            <div className="w-16 h-16 bg-slate-100 rounded-2xl flex items-center justify-center mx-auto mb-4">
              <span className="text-2xl">💬</span>
            </div>
            <p className="text-lg mb-2 text-slate-800 font-semibold">Ask anything about your clients</p>
            <p className="text-sm text-gray-400">
              e.g. "What is Rajesh's current equity allocation?" or "Which
              clients have FDs maturing this month?"
            </p>
          </div>
        )}
        {messages.map((msg, i) => (
          <div
            key={i}
            className={`flex ${msg.role === "user" ? "justify-end" : "justify-start"}`}
          >
            <div
              className={`max-w-[80%] px-4 py-3 rounded-2xl text-sm whitespace-pre-wrap shadow-sm ${
                msg.role === "user"
                  ? "bg-blue-600 text-white"
                  : "bg-white border border-gray-200 text-gray-800"
              }`}
            >
              {msg.content}
            </div>
          </div>
        ))}

        {/* Citation pills after last assistant message */}
        {lastCitations.length > 0 && messages.length > 0 && (
          <div className="flex flex-wrap gap-2 ml-1">
            {lastCitations.map((c, i) => (
              <button
                key={i}
                onClick={() =>
                  navigator.clipboard.writeText(c.name)
                }
                className="bg-blue-50 border border-blue-200 text-blue-700 px-2 py-1 rounded text-xs hover:bg-blue-100"
                title="Click to copy document name"
              >
                {c.clientName} — {c.documentType} — {c.name}
              </button>
            ))}
          </div>
        )}

        {loading && (
          <div className="flex justify-start">
            <div className="bg-white border px-4 py-2 rounded-lg text-sm text-gray-400">
              Thinking...
            </div>
          </div>
        )}
        <div ref={bottomRef} />
      </div>

      {/* Input */}
      <div className="flex gap-2">
        <input
          type="text"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && handleSend()}
          placeholder="Type your question..."
          className="flex-1 border border-gray-200 rounded-xl px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-300 shadow-sm"
        />
        <button
          onClick={handleSend}
          disabled={loading || !input.trim()}
          className="bg-blue-600 text-white px-6 py-3 rounded-lg text-sm font-semibold hover:bg-blue-700 disabled:opacity-50 transition"
        >
          Send
        </button>
      </div>
    </div>
  );
}
