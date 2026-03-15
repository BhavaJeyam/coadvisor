import axios from "axios";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

const KNOWN_SENDERS = [
  "cams",
  "kfintech",
  "zerodha",
  "groww",
  "hdfc",
  "sbi",
  "icici",
  "nsdl",
  "lic",
  "npstrust",
  "axisbank",
  "kotakbank",
];

const KNOWN_EXTENSIONS = [".pdf", ".xlsx", ".xls", ".docx"];

interface ScannedDocument {
  emailId: string;
  subject: string;
  sender: string;
  receivedAt: string;
  fileName: string;
  fileBase64: string;
  fileSize: number;
}

export async function scanMailboxForDocuments(
  accessToken: string
): Promise<ScannedDocument[]> {
  const headers = { Authorization: `Bearer ${accessToken}` };

  const messagesRes = await axios.get(`${GRAPH_BASE}/me/mailFolders/inbox/messages`, {
    headers,
    params: {
      $top: 20,
      $orderby: "receivedDateTime desc",
      $select: "id,subject,from,receivedDateTime,hasAttachments",
      $filter: "hasAttachments eq true",
    },
  });

  const messages: any[] = messagesRes.data.value;
  const results: ScannedDocument[] = [];

  const matchingSenders = messages.filter((msg) => {
    const email: string = msg.from?.emailAddress?.address?.toLowerCase() ?? "";
    const name: string = msg.from?.emailAddress?.name?.toLowerCase() ?? "";
    return KNOWN_SENDERS.some((s) => email.includes(s) || name.includes(s));
  });

  for (const msg of matchingSenders) {
    const attRes = await axios.get(
      `${GRAPH_BASE}/me/messages/${msg.id}/attachments`,
      { headers }
    );

    for (const att of attRes.data.value) {
      const fileName: string = att.name ?? "";
      const lower = fileName.toLowerCase();
      if (
        att["@odata.type"] === "#microsoft.graph.fileAttachment" &&
        KNOWN_EXTENSIONS.some((ext) => lower.endsWith(ext))
      ) {
        results.push({
          emailId: msg.id,
          subject: msg.subject,
          sender: msg.from?.emailAddress?.address ?? "",
          receivedAt: msg.receivedDateTime,
          fileName,
          fileBase64: att.contentBytes,
          fileSize: att.size,
        });
      }
    }
  }

  return results;
}

export function startMailboxPolling(
  accessToken: string,
  onDocumentsFound: (docs: ScannedDocument[]) => void
): ReturnType<typeof setInterval> {
  const poll = async () => {
    const docs = await scanMailboxForDocuments(accessToken);
    if (docs.length > 0) {
      onDocumentsFound(docs);
    }
  };

  poll();

  return setInterval(poll, 60000);
}
