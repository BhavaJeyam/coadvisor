import { useState, useEffect } from "react";
import type { Client } from "../context/ClientContext";
import {
  listDocuments,
  uploadDocument,
  updateDocumentMetadata,
  getDocumentPreviewUrl,
  getDocumentDownloadUrl,
  shareContainer,
  listContainerPermissions,
  getContainerDriveId,
  getDocumentThumbnails,
  getDocumentVersions,
  getContainerCustomProperties,
  setContainerCustomProperties,
  listRecycleBinItems,
  restoreRecycleBinItem,
  getDriveActivities,
} from "../services/containerService";
import { callGraph } from "../services/graphClient";

interface ClientVaultProps {
  client: Client;
  accessToken: string;
  onBack: () => void;
  onDelete?: (clientId: string) => void;
}

type VaultTab = "documents" | "timeline" | "advice" | "compliance" | "sharing" | "recycleBin" | "security";

interface DriveItem {
  id: string;
  name: string;
  listItem?: {
    fields?: Record<string, any>;
  };
  [key: string]: any;
}

function formatCurrency(val: any): string {
  const num = Number(val);
  if (isNaN(num)) return "—";
  return `₹${num.toLocaleString("en-IN")}`;
}

export default function ClientVault({
  client,
  accessToken,
  onBack,
  onDelete,
}: ClientVaultProps) {
  const [documents, setDocuments] = useState<DriveItem[]>([]);
  const [activeTab, setActiveTab] = useState<VaultTab>("documents");
  const [loading, setLoading] = useState(true);
  const [selectedDoc, setSelectedDoc] = useState<DriveItem | null>(null);
  const [adviceHistory, setAdviceHistory] = useState<any[]>([]);
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);
  const [previewLoading, setPreviewLoading] = useState(false);
  const [driveId, setDriveId] = useState<string | null>(null);
  const [shareEmail, setShareEmail] = useState("");
  const [shareRole, setShareRole] = useState<"reader" | "writer">("reader");
  const [permissions, setPermissions] = useState<any[]>([]);
  const [shareStatus, setShareStatus] = useState<string | null>(null);
  const [thumbnails, setThumbnails] = useState<Record<string, string>>({});
  const [versions, setVersions] = useState<any[]>([]);
  const [versionsLoading, setVersionsLoading] = useState(false);
  const [recycleBinItems, setRecycleBinItems] = useState<any[]>([]);
  const [recycleBinLoading, setRecycleBinLoading] = useState(false);
  const [customProps, setCustomProps] = useState<Record<string, any>>({});
  const [activities, setActivities] = useState<any[]>([]);
  const [activitiesLoading, setActivitiesLoading] = useState(false);
  const [restoringId, setRestoringId] = useState<string | null>(null);
  const [updating, setUpdating] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [uploadDocType, setUploadDocType] = useState("KYC Document");

  const docTypeOptions = [
    "KYC Document", "Address Proof", "Income Proof", "PAN Card",
    "Investment Statement", "Insurance Policy", "Tax Return",
    "Advisory Agreement", "Risk Profile", "Bank Statement", "Other",
  ];

  useEffect(() => {
    setLoading(true);
    listDocuments(accessToken, client.containerId)
      .then(async (result) => {
        setDocuments(result.items || []);
        setDriveId(result.driveId);
        // Load thumbnails for all documents
        if (result.driveId && result.items?.length) {
          const thumbMap: Record<string, string> = {};
          await Promise.allSettled(
            result.items.map(async (item: any) => {
              const thumbs = await getDocumentThumbnails(accessToken, result.driveId!, item.id);
              if (thumbs.medium) thumbMap[item.id] = thumbs.medium;
              else if (thumbs.small) thumbMap[item.id] = thumbs.small;
            })
          );
          setThumbnails(thumbMap);
        }
        // Load custom properties
        getContainerCustomProperties(accessToken, client.containerId)
          .then(setCustomProps)
          .catch(() => {});
      })
      .catch(() => setDocuments([]))
      .finally(() => setLoading(false));
  }, [accessToken, client.containerId]);

  useEffect(() => {
    if (activeTab === "advice") {
      const siteId = import.meta.env.VITE_SHAREPOINT_SITE_ID;
      if (siteId) {
        callGraph(
          accessToken,
          `sites/${siteId}/lists/AdviceLog/items?$filter=fields/ClientId eq '${client.id}'&$expand=fields`
        )
          .then((data) => setAdviceHistory(data.value || []))
          .catch(() => setAdviceHistory([]));
      }
    }
    if (activeTab === "sharing" || activeTab === "security") {
      listContainerPermissions(accessToken, client.containerId)
        .then((perms) => setPermissions(perms))
        .catch(() => setPermissions([]));
    }
    if (activeTab === "recycleBin" && driveId) {
      setRecycleBinLoading(true);
      listRecycleBinItems(accessToken, driveId)
        .then(setRecycleBinItems)
        .catch(() => setRecycleBinItems([]))
        .finally(() => setRecycleBinLoading(false));
    }
    if (activeTab === "security" && driveId) {
      setActivitiesLoading(true);
      getDriveActivities(accessToken, driveId)
        .then(setActivities)
        .catch(() => setActivities([]))
        .finally(() => setActivitiesLoading(false));
    }
  }, [activeTab, accessToken, client.id, client.containerId, driveId]);

  // Auto-load version history when a document is selected
  useEffect(() => {
    if (selectedDoc && driveId) {
      handleLoadVersions(selectedDoc);
    } else {
      setVersions([]);
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedDoc?.id, driveId]);

  const grouped = documents.reduce<Record<string, DriveItem[]>>((acc, doc) => {
    const docType = doc.listItem?.fields?.documentType || "Other";
    if (!acc[docType]) acc[docType] = [];
    acc[docType].push(doc);
    return acc;
  }, {});

  const timelineEvents = documents
    .flatMap((doc) => {
      const fields = doc.listItem?.fields || {};
      const events = [];
      if (fields.maturityDate)
        events.push({
          date: fields.maturityDate,
          description: `${doc.name} matures`,
          docName: doc.name,
        });
      if (fields.nextActionDate)
        events.push({
          date: fields.nextActionDate,
          description: fields.nextActionDescription || `Action for ${doc.name}`,
          docName: doc.name,
        });
      return events;
    })
    .sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime());

  function isWithin30Days(dateStr: string): boolean {
    const diff = new Date(dateStr).getTime() - Date.now();
    return diff >= 0 && diff <= 30 * 86400000;
  }

  const complianceItems = [
    {
      label: "KYC document present",
      done: documents.some(
        (d) => d.listItem?.fields?.documentType === "KYC Document"
      ),
    },
    {
      label: "Risk profile signed",
      done: documents.some(
        (d) => d.listItem?.fields?.documentType === "Risk Profile"
      ),
    },
    {
      label: "Advisory agreement present",
      done: documents.some(
        (d) => d.listItem?.fields?.documentType === "Advisory Agreement"
      ),
    },
    {
      label: "AI disclosure given",
      done: documents.some((d) =>
        d.name?.toLowerCase().includes("ai disclosure")
      ),
    },
    {
      label: "Review within 12 months",
      done: client.lastReviewDate
        ? Date.now() - new Date(client.lastReviewDate).getTime() <
          365 * 86400000
        : false,
    },
  ];
  const compScore = Math.round(
    (complianceItems.filter((i) => i.done).length / 5) * 100
  );

  async function handlePreview(doc: DriveItem) {
    if (!driveId) return;
    setPreviewLoading(true);
    setPreviewUrl(null);
    const url = await getDocumentPreviewUrl(accessToken, driveId, doc.id);
    if (url) {
      setPreviewUrl(url);
    } else {
      // Fallback to download URL
      const dlUrl = await getDocumentDownloadUrl(accessToken, driveId, doc.id);
      setPreviewUrl(dlUrl);
    }
    setPreviewLoading(false);
  }

  async function handleDownload(doc: DriveItem) {
    if (!driveId) return;
    const url = await getDocumentDownloadUrl(accessToken, driveId, doc.id);
    if (url) window.open(url, "_blank");
  }

  async function handleShare() {
    if (!shareEmail.trim()) return;
    setShareStatus("Sharing...");
    const result = await shareContainer(
      accessToken,
      client.containerId,
      shareEmail.trim(),
      shareRole
    );
    if (result.error) {
      setShareStatus(`Failed: ${JSON.stringify(result.error)}`);
    } else {
      setShareStatus(`Shared with ${shareEmail} as ${shareRole}`);
      setShareEmail("");
      const perms = await listContainerPermissions(accessToken, client.containerId);
      setPermissions(perms);
    }
    setTimeout(() => setShareStatus(null), 4000);
  }

  async function handleLoadVersions(doc: DriveItem) {
    if (!driveId) return;
    setVersionsLoading(true);
    const vers = await getDocumentVersions(accessToken, driveId, doc.id);
    setVersions(vers);
    setVersionsLoading(false);
  }

  async function handleUpdateDocument(doc: DriveItem, file: File) {
    if (!driveId) return;
    setUpdating(true);
    // PUT to the same filename creates a new version in SPE
    const result = await uploadDocument(accessToken, driveId, doc.name, file);
    if (result) {
      // Reload documents and versions
      const res = await listDocuments(accessToken, client.containerId);
      setDocuments(res.items || []);
      setSelectedDoc(res.items?.find((d: any) => d.id === doc.id) || null);
      await handleLoadVersions(doc);
    }
    setUpdating(false);
  }

  async function handleUploadNewDoc(file: File) {
    if (!driveId) return;
    setUploading(true);
    const fileName = `${uploadDocType}-${file.name}`;
    const result = await uploadDocument(accessToken, driveId, fileName, file);
    if (result?.id) {
      // Set documentType metadata on the uploaded file
      await updateDocumentMetadata(accessToken, driveId, result.id, {
        documentType: uploadDocType,
      });
      // Reload documents list
      const res = await listDocuments(accessToken, client.containerId);
      setDocuments(res.items || []);
      if (res.driveId && res.items?.length) {
        // Load thumbnail for the new doc
        const newItem = res.items.find((d: any) => d.id === result.id);
        if (newItem) {
          getDocumentThumbnails(accessToken, res.driveId, newItem.id)
            .then((t) => {
              if (t.medium || t.small) {
                setThumbnails((prev) => ({ ...prev, [newItem.id]: t.medium || t.small }));
              }
            })
            .catch(() => {});
        }
      }
    }
    setUploading(false);
  }

  async function handleRestore(itemId: string) {
    if (!driveId) return;
    setRestoringId(itemId);
    const ok = await restoreRecycleBinItem(accessToken, driveId, itemId);
    if (ok) {
      setRecycleBinItems((prev) => prev.filter((i) => i.id !== itemId));
      // Reload documents to show restored item
      const result = await listDocuments(accessToken, client.containerId);
      setDocuments(result.items || []);
    }
    setRestoringId(null);
  }

  const tabs: { key: VaultTab; label: string }[] = [
    { key: "documents", label: "Documents" },
    { key: "timeline", label: "Timeline" },
    { key: "advice", label: "Advice" },
    { key: "compliance", label: "Compliance" },
    { key: "sharing", label: "Sharing" },
    { key: "recycleBin", label: "Recycle Bin" },
    { key: "security", label: "Security" },
  ];

  if (loading)
    return (
      <div className="p-6 text-gray-500">Loading client vault...</div>
    );

  return (
    <div className="p-6 max-w-6xl mx-auto">
      <button
        onClick={onBack}
        className="text-slate-600 hover:underline text-sm mb-4 inline-block"
      >
        ← Back to Clients
      </button>

      <div className="flex items-center gap-4 mb-6">
        <h2 className="text-2xl font-bold text-slate-800">{client.name}</h2>
        <span className="text-sm text-gray-500">PAN: {client.pan}</span>
        <span className="text-sm text-gray-400">|</span>
        <span className="text-sm text-gray-500">{client.email}</span>
        {onDelete && (
          <button
            onClick={() => {
              if (confirm(`Delete client "${client.name}"? This removes the client from the SharePoint list.`)) {
                onDelete(client.id);
              }
            }}
            className="ml-auto text-sm text-red-600 hover:text-red-800 hover:underline"
          >
            Delete Client
          </button>
        )}
      </div>

      {/* Tabs */}
      <div className="flex gap-1 border-b mb-6">
        {tabs.map((t) => (
          <button
            key={t.key}
            onClick={() => setActiveTab(t.key)}
            className={`px-4 py-2 text-sm font-medium border-b-2 transition ${
              activeTab === t.key
                ? "border-slate-800 text-slate-800"
                : "border-transparent text-gray-500 hover:text-gray-700"
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* Documents Tab */}
      {activeTab === "documents" && (
        <div className="flex gap-6">
          <div className="flex-1 space-y-6">
            {/* Upload New Document */}
            <div className="bg-slate-50 border border-slate-200 rounded-lg p-4">
              <h3 className="text-sm font-semibold text-slate-700 mb-2">Upload Document</h3>
              <div className="flex items-center gap-3">
                <select
                  value={uploadDocType}
                  onChange={(e) => setUploadDocType(e.target.value)}
                  className="border rounded px-3 py-1.5 text-sm bg-white"
                >
                  {docTypeOptions.map((dt) => (
                    <option key={dt} value={dt}>{dt}</option>
                  ))}
                </select>
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <span className="bg-blue-600 text-white px-4 py-1.5 rounded text-sm hover:bg-blue-700 font-medium">
                    {uploading ? "Uploading..." : "Choose File"}
                  </span>
                  <input
                    type="file"
                    className="hidden"
                    accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"
                    disabled={uploading}
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) handleUploadNewDoc(f);
                      e.target.value = "";
                    }}
                  />
                </label>
                <span className="text-xs text-blue-600">PDF, Office docs, or images</span>
              </div>
            </div>

            {Object.entries(grouped).map(([docType, docs]) => (
              <div key={docType}>
                <h3 className="text-sm font-semibold text-gray-700 mb-2">
                  {docType}
                </h3>
                <div className="space-y-2">
                  {docs.map((doc) => {
                    const fields = doc.listItem?.fields || {};
                    const flags = fields.flags
                      ? JSON.parse(fields.flags)
                      : [];
                    return (
                      <div
                        key={doc.id}
                        onClick={() => setSelectedDoc(doc)}
                        className={`bg-white border rounded px-4 py-3 cursor-pointer hover:bg-gray-50 flex items-center justify-between ${
                          selectedDoc?.id === doc.id
                            ? "ring-2 ring-blue-300"
                            : ""
                        }`}
                      >
                        <div className="flex items-center gap-3">
                          {thumbnails[doc.id] && (
                            <img
                              src={thumbnails[doc.id]}
                              alt=""
                              className="w-8 h-8 rounded object-cover border"
                            />
                          )}
                          {!thumbnails[doc.id] && (
                            <div className="w-8 h-8 rounded bg-gray-100 flex items-center justify-center text-xs text-gray-400">
                              {doc.name.split(".").pop()?.toUpperCase() || "?"}
                            </div>
                          )}
                          <span className="text-sm font-medium">
                            {doc.name}
                          </span>
                          <span className="text-xs bg-gray-100 text-gray-600 px-2 py-0.5 rounded">
                            {docType}
                          </span>
                          {flags.length > 0 && (
                            <span className="w-2 h-2 bg-red-500 rounded-full" />
                          )}
                        </div>
                        <div className="flex items-center gap-3 text-xs text-gray-500">
                          {fields.institution && (
                            <span>{fields.institution}</span>
                          )}
                          {fields.currentValue && (
                            <span>{formatCurrency(fields.currentValue)}</span>
                          )}
                          {fields.maturityDate && (
                            <span>Matures: {fields.maturityDate}</span>
                          )}
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              handlePreview(doc);
                            }}
                            className="px-2 py-1 bg-blue-50 text-blue-600 rounded hover:bg-blue-100 font-medium"
                          >
                            Preview
                          </button>
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              handleDownload(doc);
                            }}
                            className="px-2 py-1 bg-gray-50 text-gray-600 rounded hover:bg-gray-100 font-medium"
                          >
                            ↓
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            ))}
            {documents.length === 0 && (
              <p className="text-gray-400 text-sm">
                No documents found in this vault.
              </p>
            )}
          </div>

          {/* Detail panel */}
          {selectedDoc && (
            <div className="w-80 bg-white border rounded-lg p-4">
              <h4 className="font-semibold mb-3">{selectedDoc.name}</h4>
              <div className="space-y-2 text-sm">
                {Object.entries(selectedDoc.listItem?.fields || {}).map(
                  ([key, value]) => (
                    <div
                      key={key}
                      className="flex justify-between"
                    >
                      <span className="text-gray-500">{key}</span>
                      <span className="text-right max-w-40 truncate">
                        {String(value)}
                      </span>
                    </div>
                  )
                )}
              </div>
              <div className="mt-4 flex gap-2">
                <button
                  onClick={() => handlePreview(selectedDoc)}
                  className="flex-1 bg-blue-600 text-white px-3 py-1.5 rounded text-sm hover:bg-blue-700"
                >
                  Preview
                </button>
                <button
                  onClick={() => handleDownload(selectedDoc)}
                  className="flex-1 bg-gray-100 text-gray-700 px-3 py-1.5 rounded text-sm hover:bg-gray-200"
                >
                  Download
                </button>
              </div>

              {/* Update Document (creates new version) */}
              <div className="mt-3 border-t pt-3">
                <h5 className="text-sm font-semibold text-gray-700 mb-2">Update Document</h5>
                <p className="text-xs text-gray-400 mb-2">Upload a new version of this file. This creates a version in SPE.</p>
                <label className="block">
                  <span className="text-xs bg-green-50 text-green-700 px-3 py-1.5 rounded cursor-pointer hover:bg-green-100 font-medium inline-block">
                    {updating ? "Uploading..." : "Choose New File"}
                  </span>
                  <input
                    type="file"
                    className="hidden"
                    disabled={updating}
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f && selectedDoc) handleUpdateDocument(selectedDoc, f);
                      e.target.value = "";
                    }}
                  />
                </label>
              </div>

              {/* Version History */}
              <div className="mt-4 border-t pt-3">
                <div className="flex items-center justify-between mb-2">
                  <h5 className="text-sm font-semibold text-gray-700">Version History</h5>
                  <button
                    onClick={() => handleLoadVersions(selectedDoc)}
                    className="text-xs text-blue-600 hover:underline"
                  >
                    {versionsLoading ? "Loading..." : "Load Versions"}
                  </button>
                </div>
                {versions.length > 0 && (
                  <div className="space-y-1 max-h-40 overflow-y-auto">
                    {versions.map((ver: any) => (
                      <div key={ver.id} className="text-xs bg-gray-50 rounded px-2 py-1.5 flex justify-between">
                        <span className="font-medium">v{ver.id}</span>
                        <span className="text-gray-500">
                          {ver.lastModifiedDateTime
                            ? new Date(ver.lastModifiedDateTime).toLocaleString()
                            : "—"}
                        </span>
                        <span className="text-gray-400 truncate max-w-20">
                          {ver.lastModifiedBy?.user?.displayName || "—"}
                        </span>
                      </div>
                    ))}
                  </div>
                )}
                {versions.length === 0 && !versionsLoading && (
                  <p className="text-xs text-gray-400">Click "Load Versions" to view history.</p>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Preview Modal */}
      {(previewUrl || previewLoading) && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center">
          <div className="bg-white rounded-lg w-[90vw] h-[85vh] flex flex-col">
            <div className="flex items-center justify-between px-4 py-3 border-b">
              <span className="font-semibold">Document Preview</span>
              <button
                onClick={() => {
                  setPreviewUrl(null);
                  setPreviewLoading(false);
                }}
                className="text-gray-500 hover:text-gray-800 text-xl"
              >
                ✕
              </button>
            </div>
            <div className="flex-1">
              {previewLoading ? (
                <div className="flex items-center justify-center h-full text-gray-500">
                  Loading preview...
                </div>
              ) : previewUrl ? (
                <iframe
                  src={previewUrl}
                  className="w-full h-full border-0"
                  title="Document Preview"
                  sandbox="allow-scripts allow-same-origin allow-forms"
                />
              ) : null}
            </div>
          </div>
        </div>
      )}

      {/* Timeline Tab */}
      {activeTab === "timeline" && (
        <div className="space-y-0">
          {timelineEvents.length > 0 ? (
            timelineEvents.map((evt, i) => (
              <div key={i} className="flex gap-4">
                <div className="flex flex-col items-center">
                  <div
                    className={`w-3 h-3 rounded-full mt-1 ${
                      isWithin30Days(evt.date)
                        ? "bg-amber-500"
                        : "bg-blue-500"
                    }`}
                  />
                  {i < timelineEvents.length - 1 && (
                    <div className="w-px flex-1 bg-gray-200" />
                  )}
                </div>
                <div className="pb-6">
                  <p className="text-xs text-gray-500">{evt.date}</p>
                  <p
                    className={`text-sm font-medium ${
                      isWithin30Days(evt.date)
                        ? "text-amber-700"
                        : "text-gray-700"
                    }`}
                  >
                    {evt.description}
                  </p>
                </div>
              </div>
            ))
          ) : (
            <p className="text-gray-400 text-sm">No timeline events.</p>
          )}
        </div>
      )}

      {/* Advice Tab */}
      {activeTab === "advice" && (
        <div>
          {adviceHistory.length > 0 ? (
            <table className="w-full text-sm">
              <thead className="bg-gray-100">
                <tr>
                  <th className="text-left px-4 py-2">Date</th>
                  <th className="text-left px-4 py-2">Recommendation</th>
                  <th className="text-left px-4 py-2">Products</th>
                  <th className="text-left px-4 py-2">Rationale</th>
                </tr>
              </thead>
              <tbody>
                {adviceHistory.map((item, i) => (
                  <tr key={i} className="border-t">
                    <td className="px-4 py-2 whitespace-nowrap">
                      {item.fields?.Date
                        ? new Date(item.fields.Date).toLocaleDateString()
                        : "—"}
                    </td>
                    <td className="px-4 py-2">
                      {item.fields?.Recommendation || "—"}
                    </td>
                    <td className="px-4 py-2">
                      {item.fields?.Products || "—"}
                    </td>
                    <td className="px-4 py-2">
                      {item.fields?.Rationale || "—"}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          ) : (
            <p className="text-gray-400 text-sm">
              No advice history found.
            </p>
          )}
        </div>
      )}

      {/* Compliance Tab */}
      {activeTab === "compliance" && (
        <div className="space-y-4">
          <div className="flex items-center gap-4">
            <span className="text-3xl font-bold">{compScore}%</span>
            <span className="text-sm text-gray-500">
              Overall Compliance Score
            </span>
          </div>
          <div className="space-y-2">
            {complianceItems.map((item, i) => (
              <div
                key={i}
                className="flex items-center gap-3 bg-white border rounded px-4 py-2"
              >
                <span
                  className={`text-lg ${
                    item.done ? "text-green-500" : "text-red-500"
                  }`}
                >
                  {item.done ? "✓" : "✗"}
                </span>
                <span className="text-sm">{item.label}</span>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Sharing Tab */}
      {activeTab === "sharing" && (
        <div className="space-y-6 max-w-2xl">
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-3">Share Client Vault</h3>
            <p className="text-sm text-gray-500 mb-4">
              Grant access to this client's SPE container. Uses SharePoint Embedded permissions API.
            </p>
            <div className="flex gap-3">
              <input
                type="email"
                placeholder="Email address"
                value={shareEmail}
                onChange={(e) => setShareEmail(e.target.value)}
                className="flex-1 border rounded px-3 py-2 text-sm"
              />
              <select
                value={shareRole}
                onChange={(e) => setShareRole(e.target.value as "reader" | "writer")}
                className="border rounded px-3 py-2 text-sm"
              >
                <option value="reader">Reader</option>
                <option value="writer">Writer</option>
              </select>
              <button
                onClick={handleShare}
                disabled={!shareEmail.trim()}
                className="bg-blue-600 text-white px-4 py-2 rounded text-sm hover:bg-blue-700 disabled:opacity-50"
              >
                Share
              </button>
            </div>
            {shareStatus && (
              <p className="text-sm mt-2 text-blue-600">{shareStatus}</p>
            )}
          </div>

          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-3">Current Permissions</h3>
            {permissions.length > 0 ? (
              <div className="space-y-2">
                {permissions.map((perm, i) => (
                  <div
                    key={i}
                    className="flex items-center justify-between text-sm border-b pb-2 last:border-0"
                  >
                    <div>
                      <span className="font-medium">
                        {perm.grantedToV2?.user?.displayName ||
                          perm.grantedToV2?.user?.userPrincipalName ||
                          "Unknown"}
                      </span>
                      {perm.grantedToV2?.user?.email && (
                        <span className="text-gray-500 ml-2">
                          ({perm.grantedToV2.user.email})
                        </span>
                      )}
                    </div>
                    <span className="text-xs bg-gray-100 px-2 py-0.5 rounded">
                      {perm.roles?.join(", ") || "—"}
                    </span>
                  </div>
                ))}
              </div>
            ) : (
              <p className="text-gray-400 text-sm">No additional permissions.</p>
            )}
          </div>
        </div>
      )}

      {/* Recycle Bin Tab */}
      {activeTab === "recycleBin" && (
        <div className="space-y-4 max-w-3xl">
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Drive Recycle Bin</h3>
            <p className="text-sm text-gray-500 mb-4">
              Deleted documents from this client's SPE container. Restore files directly via the Graph API.
            </p>
            {recycleBinLoading ? (
              <p className="text-gray-400 text-sm">Loading recycle bin...</p>
            ) : recycleBinItems.length > 0 ? (
              <table className="w-full text-sm">
                <thead className="bg-gray-50">
                  <tr>
                    <th className="text-left px-4 py-2">Name</th>
                    <th className="text-left px-4 py-2">Deleted</th>
                    <th className="text-left px-4 py-2">Size</th>
                    <th className="text-right px-4 py-2">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {recycleBinItems.map((item: any) => (
                    <tr key={item.id} className="border-t">
                      <td className="px-4 py-2">{item.name || "Unnamed"}</td>
                      <td className="px-4 py-2 text-gray-500">
                        {item.deletedDateTime
                          ? new Date(item.deletedDateTime).toLocaleString()
                          : "—"}
                      </td>
                      <td className="px-4 py-2 text-gray-500">
                        {item.size ? `${(item.size / 1024).toFixed(1)} KB` : "—"}
                      </td>
                      <td className="px-4 py-2 text-right">
                        <button
                          onClick={() => handleRestore(item.id)}
                          disabled={restoringId === item.id}
                          className="text-blue-600 hover:underline text-sm disabled:opacity-50"
                        >
                          {restoringId === item.id ? "Restoring..." : "Restore"}
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <p className="text-gray-400 text-sm">Recycle bin is empty.</p>
            )}
          </div>
        </div>
      )}

      {/* Security / Audit Tab */}
      {activeTab === "security" && (
        <div className="space-y-6 max-w-3xl">
          {/* Data Isolation & Encryption Summary */}
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Data Isolation & Encryption</h3>
            <p className="text-sm text-gray-500 mb-3">
              SharePoint Embedded provides tenant-level data isolation per container.
            </p>
            <div className="grid grid-cols-2 gap-3">
              <div className="bg-green-50 rounded p-3">
                <div className="flex items-center gap-2 mb-1">
                  <span className="text-green-600 text-lg">✓</span>
                  <span className="text-sm font-medium text-green-800">Container Isolation</span>
                </div>
                <p className="text-xs text-green-700">This client's data is in a dedicated SPE container, fully isolated from other clients.</p>
              </div>
              <div className="bg-green-50 rounded p-3">
                <div className="flex items-center gap-2 mb-1">
                  <span className="text-green-600 text-lg">✓</span>
                  <span className="text-sm font-medium text-green-800">Encryption at Rest</span>
                </div>
                <p className="text-xs text-green-700">All files encrypted via Microsoft 365 service encryption (BitLocker + per-file keys).</p>
              </div>
              <div className="bg-green-50 rounded p-3">
                <div className="flex items-center gap-2 mb-1">
                  <span className="text-green-600 text-lg">✓</span>
                  <span className="text-sm font-medium text-green-800">Encryption in Transit</span>
                </div>
                <p className="text-xs text-green-700">All Graph API calls use TLS 1.2+ encryption.</p>
              </div>
              <div className="bg-green-50 rounded p-3">
                <div className="flex items-center gap-2 mb-1">
                  <span className="text-green-600 text-lg">✓</span>
                  <span className="text-sm font-medium text-green-800">RBAC Permissions</span>
                </div>
                <p className="text-xs text-green-700">Container access controlled via SPE permissions API (reader/writer roles).</p>
              </div>
            </div>
          </div>

          {/* Compliance Checklist */}
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Compliance Audit</h3>
            <p className="text-sm text-gray-500 mb-3">
              Regulatory compliance status for this client vault.
            </p>
            <div className="space-y-2">
              {[
                { label: "KYC document uploaded", done: documents.some(d => d.listItem?.fields?.documentType === "KYC Document") },
                { label: "Risk profile assessed", done: !!client.riskProfile },
                { label: "Advisory agreement signed", done: documents.some(d => d.listItem?.fields?.documentType === "Advisory Agreement" || d.name?.toLowerCase().includes("agreement")) },
                { label: "Container permissions restricted", done: permissions.length <= 3 },
                { label: "Version history available", done: documents.length > 0 },
                { label: "Recycle bin enabled", done: true },
                { label: "Audit trail active", done: activities.length > 0 },
                { label: "Custom properties set", done: Object.entries(customProps).filter(([k]) => !k.startsWith("@")).length > 0 },
              ].map((item, i) => (
                <div key={i} className="flex items-center gap-3 bg-gray-50 rounded px-3 py-2">
                  <span className={`text-lg ${item.done ? "text-green-500" : "text-red-500"}`}>
                    {item.done ? "✓" : "✗"}
                  </span>
                  <span className="text-sm">{item.label}</span>
                </div>
              ))}
            </div>
          </div>

          {/* Container Custom Properties */}
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Container Custom Properties</h3>
            <p className="text-sm text-gray-500 mb-3">
              SPE container-level metadata set during onboarding via the custom properties API.
            </p>
            {Object.entries(customProps).filter(([key]) => !key.startsWith("@")).length > 0 ? (
              <div className="space-y-1">
                {Object.entries(customProps)
                  .filter(([key]) => !key.startsWith("@"))
                  .map(([key, val]) => (
                  <div key={key} className="flex justify-between text-sm bg-gray-50 rounded px-3 py-2">
                    <span className="font-medium text-gray-700">{key}</span>
                    <span className="text-gray-500">{typeof val === "object" ? (val as any)?.value ?? JSON.stringify(val) : String(val)}</span>
                  </div>
                ))}
              </div>
            ) : (
              <p className="text-gray-400 text-sm">No custom properties set. Onboard a new client to see properties here.</p>
            )}
          </div>

          {/* Permissions Summary */}
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Access Control</h3>
            <p className="text-sm text-gray-500 mb-3">
              Current container permissions (managed via SPE Permissions API).
            </p>
            {permissions.length > 0 ? (
              <div className="space-y-1">
                {permissions.map((perm, i) => (
                  <div key={i} className="flex items-center justify-between text-sm bg-gray-50 rounded px-3 py-2">
                    <div className="flex items-center gap-2">
                      <span className="w-7 h-7 rounded-full bg-blue-100 text-blue-700 flex items-center justify-center text-xs font-bold">
                        {(perm.grantedToV2?.user?.displayName || "?")[0]}
                      </span>
                      <span className="font-medium">
                        {perm.grantedToV2?.user?.displayName || perm.grantedToV2?.user?.userPrincipalName || "Unknown"}
                      </span>
                    </div>
                    <span className="text-xs bg-gray-200 px-2 py-0.5 rounded">
                      {perm.roles?.join(", ") || "—"}
                    </span>
                  </div>
                ))}
              </div>
            ) : (
              <p className="text-gray-400 text-sm">No external access granted.</p>
            )}
          </div>

          {/* Activity Log */}
          <div className="bg-white border rounded-lg p-4">
            <h3 className="font-semibold mb-1">Activity Log</h3>
            <p className="text-sm text-gray-500 mb-3">
              Recent drive-level activities from the SPE activities API.
            </p>
            {activitiesLoading ? (
              <p className="text-gray-400 text-sm">Loading activities...</p>
            ) : activities.length > 0 ? (
              <div className="space-y-1 max-h-96 overflow-y-auto">
                {activities.map((act: any, i: number) => {
                  const actionType = act.action ? Object.keys(act.action)[0] : "unknown";
                  return (
                    <div key={i} className="flex items-center gap-3 text-sm bg-gray-50 rounded px-3 py-2">
                      <span className="w-24 text-xs text-gray-400 shrink-0">
                        {act.times?.recordedDateTime
                          ? new Date(act.times.recordedDateTime).toLocaleString()
                          : "—"}
                      </span>
                      <span className="text-xs font-medium bg-blue-100 text-blue-700 px-2 py-0.5 rounded">
                        {actionType}
                      </span>
                      <span className="text-gray-600 truncate">
                        {act.actor?.user?.displayName || "System"}
                      </span>
                    </div>
                  );
                })}
              </div>
            ) : (
              <p className="text-gray-400 text-sm">No activity recorded.</p>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
