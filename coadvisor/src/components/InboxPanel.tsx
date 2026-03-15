import { useState, useCallback } from "react";
import { useDropzone } from "react-dropzone";
import {
  scanMailboxForDocuments,
  startMailboxPolling,
} from "../services/mailboxService";
import { extractDocumentMetadata } from "../services/extractionService";
import { processDocument } from "../services/documentProcessor";

interface QueueItem {
  fileName: string;
  sender: string;
  receivedAt: string;
  status: "Extracting" | "Uploading" | "Saved" | "No Match" | "Error";
  clientName: string;
  errorMessage: string;
}

interface InboxPanelProps {
  accessToken: string;
  containers: Array<{ id: string; description: string }>;
  onDocumentFound: (doc: any) => void;
}

function timeAgo(dateStr: string): string {
  const diff = Date.now() - new Date(dateStr).getTime();
  const mins = Math.floor(diff / 60000);
  if (mins < 1) return "just now";
  if (mins < 60) return `${mins}m ago`;
  const hrs = Math.floor(mins / 60);
  if (hrs < 24) return `${hrs}h ago`;
  return `${Math.floor(hrs / 24)}d ago`;
}

function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result as string;
      resolve(result.split(",")[1]);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function truncate(str: string, len: number): string {
  return str.length > len ? str.slice(0, len) + "…" : str;
}

const statusBadge: Record<QueueItem["status"], string> = {
  Extracting: "bg-blue-100 text-blue-800",
  Uploading: "bg-purple-100 text-purple-800",
  Saved: "bg-green-100 text-green-800",
  "No Match": "bg-amber-100 text-amber-800",
  Error: "bg-red-100 text-red-800",
};

export default function InboxPanel({
  accessToken,
  containers,
  onDocumentFound,
}: InboxPanelProps) {
  const [polling, setPolling] = useState(false);
  const [intervalId, setIntervalId] = useState<ReturnType<
    typeof setInterval
  > | null>(null);
  const [processingQueue, setProcessingQueue] = useState<QueueItem[]>([]);
  const [lastScanned, setLastScanned] = useState<Date | null>(null);

  const handleIncomingDocument = useCallback(
    async (doc: any) => {
      // Step 1: Add to queue as Extracting
      const newItem: QueueItem = {
        fileName: doc.fileName,
        sender: doc.sender,
        receivedAt: doc.receivedAt,
        status: "Extracting",
        clientName: "",
        errorMessage: "",
      };

      setProcessingQueue((prev) => {
        return [...prev, newItem];
      });

      // Need a tick for itemIdx to be set
      await new Promise((r) => setTimeout(r, 0));

      try {
        // Step 2: Extract metadata
        const metadata = await extractDocumentMetadata(
          doc.fileBase64,
          doc.fileName,
          doc.sender
        );

        // Step 3: Check if metadata is null
        if (!metadata) {
          setProcessingQueue((prev) =>
            prev.map((item, i) =>
              i === prev.length - 1 &&
              item.fileName === doc.fileName &&
              item.status === "Extracting"
                ? {
                    ...item,
                    status: "Error" as const,
                    errorMessage: "GPT-4o could not read this document",
                  }
                : item
            )
          );
          return;
        }

        // Step 4: Update clientName, set Uploading
        setProcessingQueue((prev) =>
          prev.map((item, i) =>
            i === prev.length - 1 &&
            item.fileName === doc.fileName &&
            item.status === "Extracting"
              ? {
                  ...item,
                  clientName: metadata.clientName,
                  status: "Uploading" as const,
                }
              : item
          )
        );

        // Step 5: Find matching container
        const matchedContainer = containers.find(
          (c) =>
            (c.description || "")
              .toLowerCase()
              .includes(metadata.clientName.toLowerCase()) ||
            metadata.clientName
              .toLowerCase()
              .includes((c.description || "").toLowerCase())
        );

        // Step 6: No match
        if (!matchedContainer) {
          setProcessingQueue((prev) =>
            prev.map((item) =>
              item.fileName === doc.fileName && item.status === "Uploading"
                ? {
                    ...item,
                    status: "No Match" as const,
                    errorMessage:
                      "Client not found — create client first in Clients tab",
                  }
                : item
            )
          );
          return;
        }

        // Step 7: Process document
        const result = await processDocument(
          accessToken,
          matchedContainer.id,
          doc
        );

        setProcessingQueue((prev) =>
          prev.map((item) =>
            item.fileName === doc.fileName && item.status === "Uploading"
              ? {
                  ...item,
                  status: result.success
                    ? ("Saved" as const)
                    : ("Error" as const),
                  errorMessage: result.success
                    ? ""
                    : "Upload or metadata update failed",
                }
              : item
          )
        );

        // Step 8: Notify parent
        onDocumentFound(doc);
      } catch (err: any) {
        setProcessingQueue((prev) =>
          prev.map((item) =>
            item.fileName === doc.fileName &&
            (item.status === "Extracting" || item.status === "Uploading")
              ? {
                  ...item,
                  status: "Error" as const,
                  errorMessage: err?.message || "Unexpected error",
                }
              : item
          )
        );
      }
    },
    [accessToken, containers, onDocumentFound]
  );

  const handleConnect = useCallback(() => {
    const id = startMailboxPolling(accessToken, (docs) => {
      setLastScanned(new Date());
      for (const doc of docs) {
        handleIncomingDocument(doc);
      }
    });
    setIntervalId(id);
    setPolling(true);
  }, [accessToken, handleIncomingDocument]);

  const handleDisconnect = useCallback(() => {
    if (intervalId) {
      clearInterval(intervalId);
      setIntervalId(null);
    }
    setPolling(false);
  }, [intervalId]);

  const handleManualScan = useCallback(async () => {
    const docs = await scanMailboxForDocuments(accessToken);
    setLastScanned(new Date());
    for (const doc of docs) {
      handleIncomingDocument(doc);
    }
  }, [accessToken, handleIncomingDocument]);

  const onDrop = useCallback(
    async (acceptedFiles: File[]) => {
      for (const file of acceptedFiles) {
        const fileBase64 = await fileToBase64(file);
        const doc = {
          fileName: file.name,
          fileBase64,
          sender: "manual",
          receivedAt: new Date().toISOString(),
        };
        handleIncomingDocument(doc);
      }
    },
    [handleIncomingDocument]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      "application/pdf": [".pdf"],
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [
        ".xlsx",
      ],
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
        [".docx"],
    },
  });

  return (
    <div className="p-6 max-w-4xl mx-auto space-y-6">
      {/* Header */}
      <div className="bg-white rounded-xl border border-slate-200 p-6 shadow-sm">
        <h2 className="text-2xl font-bold text-slate-800">Inbox</h2>
        <p className="text-slate-500 text-sm mt-1">Scan Outlook or drag-drop documents for automatic processing</p>
      </div>

      {/* Connection status bar */}
      <div className="flex items-center justify-between bg-white border border-slate-200 rounded-lg px-4 py-3 shadow-sm">
        <div className="flex items-center gap-3">
          <span
            className={`inline-block w-3 h-3 rounded-full ${
              polling ? "bg-green-500 animate-pulse" : "bg-gray-400"
            }`}
          />
          <span className="text-sm font-medium">
            {polling
              ? "Connected — scanning every 60 seconds"
              : "Not connected"}
          </span>
        </div>
        {lastScanned && (
          <span className="text-xs text-gray-500">
            Last scanned: {lastScanned.toLocaleTimeString()}
          </span>
        )}
      </div>

      {/* Connect / Disconnect + Manual scan */}
      <div className="flex gap-3">
        {!polling ? (
          <button
            onClick={handleConnect}
            className="bg-blue-600 text-white px-4 py-2 rounded-lg text-sm hover:bg-blue-700 transition font-medium"
          >
            Connect Outlook
          </button>
        ) : (
          <button
            onClick={handleDisconnect}
            className="bg-red-600 text-white px-4 py-2 rounded-lg text-sm hover:bg-red-700 transition font-medium"
          >
            Disconnect
          </button>
        )}
        <button
          onClick={handleManualScan}
          className="bg-slate-700 text-white px-4 py-2 rounded-lg text-sm hover:bg-slate-800 transition font-medium"
        >
          Scan Now
        </button>
      </div>

      {/* Drag-drop zone */}
      <div
        {...getRootProps()}
        className={`border-2 border-dashed rounded-xl p-10 text-center cursor-pointer transition ${
          isDragActive
            ? "border-blue-400 bg-blue-50"
            : "border-slate-300 hover:border-blue-400 bg-slate-50"
        }`}
      >
        <input {...getInputProps()} />
        <p className="text-lg mb-1">
          {isDragActive
            ? "Drop files here…"
            : "Drag & drop financial documents here"}
        </p>
        <p className="text-xs text-gray-400">
          PDF, XLSX, DOCX supported — or click to browse
        </p>
      </div>

      {/* Processing queue live feed */}
      {processingQueue.length > 0 && (
        <div>
          <h3 className="text-lg font-semibold mb-2">Processing Queue</h3>
          <div className="space-y-2">
            {[...processingQueue].reverse().map((item, i) => (
              <div
                key={i}
                className="bg-white border rounded-lg px-4 py-3"
              >
                <div className="flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    <span className="text-sm font-medium">
                      {truncate(item.fileName, 30)}
                    </span>
                    <span className="text-xs text-gray-500">
                      {item.clientName || "Identifying..."}
                    </span>
                  </div>
                  <div className="flex items-center gap-3">
                    <span className="text-xs text-gray-400">
                      {timeAgo(item.receivedAt)}
                    </span>
                    <span
                      className={`px-2 py-0.5 rounded text-xs font-medium ${statusBadge[item.status]}`}
                    >
                      {item.status}
                    </span>
                  </div>
                </div>
                {item.errorMessage && (
                  <p className="text-xs text-red-500 mt-1">
                    {item.errorMessage}
                  </p>
                )}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
