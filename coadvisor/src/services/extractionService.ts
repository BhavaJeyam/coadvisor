import axios from "axios";

const AZURE_OPENAI_ENDPOINT = import.meta.env.VITE_AZURE_OPENAI_ENDPOINT;
const AZURE_OPENAI_KEY = import.meta.env.VITE_AZURE_OPENAI_KEY;
const AZURE_OPENAI_DEPLOYMENT = import.meta.env.VITE_AZURE_OPENAI_DEPLOYMENT;

const SYSTEM_PROMPT = `You are a financial document analyser for a SEBI-registered investment adviser. Extract structured metadata from the document. Return ONLY valid JSON with these fields: clientName (string), documentType (one of: Investment Statement, Tax Document, Insurance Policy, Property Record, KYC Document, Risk Profile, Advisory Agreement, FD Receipt, Demat Statement, NPS Statement, Other), assetClass (Equity/Debt/Gold/Property/Insurance/Cash/Mixed/Unknown), investedAmount (number or null), currentValue (number or null), maturityDate (YYYY-MM-DD or null), nextActionDate (YYYY-MM-DD or null), nextActionDescription (string or null), riskLevel (Conservative/Moderate/Aggressive/Unknown), institution (string or null), accountNumber (string or null — last 4 digits only for security), flags (array of strings — anything requiring advisor attention). Return null for any field you cannot find. Never guess or fabricate numbers.`;

export interface DocumentMetadata {
  clientName: string;
  documentType: string;
  assetClass: string;
  investedAmount: number | null;
  currentValue: number | null;
  maturityDate: string | null;
  nextActionDate: string | null;
  nextActionDescription: string | null;
  riskLevel: string;
  institution: string | null;
  accountNumber: string | null;
  flags: string[];
}

export async function extractDocumentMetadata(
  fileBase64: string,
  fileName: string,
  senderDomain: string
): Promise<DocumentMetadata> {
  const isPdf = fileName.toLowerCase().endsWith(".pdf");

  const userContent = isPdf
    ? [
        {
          type: "image_url" as const,
          image_url: { url: `data:application/pdf;base64,${fileBase64}` },
        },
        {
          type: "text" as const,
          text: `File: ${fileName}\nSender domain: ${senderDomain}\nExtract metadata as specified.`,
        },
      ]
    : [
        {
          type: "text" as const,
          text: `File: ${fileName}\nSender domain: ${senderDomain}\nDocument content (base64): ${fileBase64}\nExtract metadata as specified.`,
        },
      ];

  const response = await axios.post(
    `${AZURE_OPENAI_ENDPOINT}/openai/deployments/${AZURE_OPENAI_DEPLOYMENT}/chat/completions?api-version=2024-12-01-preview`,
    {
      messages: [
        { role: "system", content: SYSTEM_PROMPT },
        { role: "user", content: userContent },
      ],
      max_tokens: 2000,
      temperature: 0,
      response_format: { type: "json_object" },
    },
    {
      headers: {
        "Content-Type": "application/json",
        "api-key": AZURE_OPENAI_KEY,
      },
    }
  );

  const raw = response.data.choices[0].message.content;
  return JSON.parse(raw) as DocumentMetadata;
}
