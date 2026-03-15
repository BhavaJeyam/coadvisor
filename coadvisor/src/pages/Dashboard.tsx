import { useState, useEffect } from "react";
import { useClients } from "../context/ClientContext";
import ClientCard from "../components/ClientCard";
import { listDocuments, listContainers, deleteContainer, purgeDeletedContainers, searchDocuments } from "../services/containerService";
import { loadClientsFromSharePoint } from "../services/clientListService";
import { seedDemoData } from "../scripts/seedDemoData";
import type { Client } from "../context/ClientContext";

interface DashboardProps {
  accessToken: string;
}

interface RecentDoc {
  fileName: string;
  clientName: string;
  documentType: string;
  processedAt: string;
}

function formatAUM(aum: number): string {
  if (aum >= 10000000) return `₹${(aum / 10000000).toFixed(2)}Cr`;
  if (aum >= 100000) return `₹${(aum / 100000).toFixed(2)}L`;
  return `₹${aum.toLocaleString("en-IN")}`;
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

export default function Dashboard({ accessToken }: DashboardProps) {
  const { clients, setClients, setSelectedClient } = useClients();
  const [searchQuery, setSearchQuery] = useState("");
  const [riskFilter, setRiskFilter] = useState<string>("All");
  const [loading, setLoading] = useState(true);
  const [recentDocs, setRecentDocs] = useState<RecentDoc[]>([]);
  const [seeding, setSeeding] = useState(false);
  const [showContainerMgmt, setShowContainerMgmt] = useState(false);
  const [containers, setContainers] = useState<any[]>([]);
  const [deletingId, setDeletingId] = useState<string | null>(null);
  const [purging, setPurging] = useState(false);
  const [globalSearch, setGlobalSearch] = useState("");
  const [searchResults, setSearchResults] = useState<any[]>([]);
  const [searching, setSearching] = useState(false);

  useEffect(() => {
    async function loadClients() {
      setLoading(true);
      try {
        // Load client metadata from SharePoint list
        const spClients = await loadClientsFromSharePoint(accessToken);

        if (spClients.length > 0) {
          // Enrich with container data (documents, AUM, action items)
          const enrichedClients: Client[] = [];
          for (const spClient of spClients) {
            let aum = spClient.aum;
            const actionItems: string[] = [];
            let lastReview = spClient.lastReviewDate;
            let complianceScore = spClient.complianceScore;

            if (spClient.containerId) {
              try {
                const result = await listDocuments(accessToken, spClient.containerId);
                const docTypes = new Set<string>();

                for (const doc of result.items || []) {
                  const fields = doc.listItem?.fields || {};
                  const cv = parseFloat(fields.currentValue || "0");
                  if (!isNaN(cv)) aum += cv;

                  if (fields.documentType) docTypes.add(fields.documentType);

                  if (fields.processedAt) {
                    if (!lastReview || fields.processedAt > lastReview)
                      lastReview = fields.processedAt;
                  }

                  if (fields.nextActionDate) {
                    const diff =
                      new Date(fields.nextActionDate).getTime() - Date.now();
                    if (diff >= 0 && diff <= 30 * 86400000) {
                      actionItems.push(
                        fields.nextActionDescription ||
                          `Action for ${doc.name} on ${fields.nextActionDate}`
                      );
                    }
                  }

                  try {
                    const flags = fields.flags
                      ? JSON.parse(fields.flags)
                      : [];
                    for (const flag of flags) {
                      actionItems.push(`[Flag] ${doc.name}: ${flag}`);
                    }
                  } catch {}
                }

                // Recalculate compliance from documents
                let docCompliance = 0;
                if (docTypes.has("KYC Document")) docCompliance += 20;
                if (docTypes.has("Risk Profile")) docCompliance += 20;
                if (docTypes.has("Advisory Agreement")) docCompliance += 20;
                if (
                  lastReview &&
                  Date.now() - new Date(lastReview).getTime() < 365 * 86400000
                )
                  docCompliance += 20;
                if ((result.items || []).length > 3) docCompliance += 20;
                if (docCompliance > complianceScore) complianceScore = docCompliance;
              } catch (docErr) {
                console.warn(`[Dashboard] Could not load docs for ${spClient.name}:`, docErr);
              }
            }

            enrichedClients.push({
              ...spClient,
              aum,
              lastReviewDate: lastReview,
              complianceScore,
              actionItems,
            });
          }
          setClients(enrichedClients);
        } else {
          setClients([]);
        }
      } catch (err) {
        console.error("[Dashboard] load error:", err);
      } finally {
        setLoading(false);
      }
    }

    loadClients();

    try {
      const stored = localStorage.getItem("recentDocs");
      if (stored) setRecentDocs(JSON.parse(stored));
    } catch {}
  }, [accessToken, setClients]);

  const filtered = clients.filter((c) => {
    const matchesSearch = c.name
      .toLowerCase()
      .includes(searchQuery.toLowerCase());
    const matchesRisk =
      riskFilter === "All" || c.riskProfile === riskFilter;
    return matchesSearch && matchesRisk;
  });

  const totalAUM = clients.reduce((sum, c) => sum + c.aum, 0);
  const totalActions = clients.reduce(
    (sum, c) => sum + c.actionItems.length,
    0
  );
  const avgCompliance =
    clients.length > 0
      ? Math.round(
          clients.reduce((sum, c) => sum + c.complianceScore, 0) /
            clients.length
        )
      : 0;

  const allActionItems = clients.flatMap((c) =>
    c.actionItems.map((a) => ({ clientName: c.name, description: a }))
  );

  if (loading)
    return <div className="p-6 text-gray-500">Loading dashboard...</div>;

  async function handleGlobalSearch() {
    if (!globalSearch.trim()) return;
    setSearching(true);
    try {
      const containerIds = clients
        .map((c) => c.containerId)
        .filter(Boolean);
      const results = await searchDocuments(accessToken, globalSearch.trim(), containerIds);
      setSearchResults(results);
    } catch (err) {
      console.error("[Dashboard] Search error:", err);
      setSearchResults([]);
    } finally {
      setSearching(false);
    }
  }

  return (
    <div className="p-6 max-w-7xl mx-auto space-y-6">
      {/* Header */}
      <div className="bg-white rounded-xl border border-slate-200 p-6 shadow-sm">
        <div className="flex items-center justify-between">
          <div>
            <h2 className="text-2xl font-bold text-slate-800">Dashboard</h2>
            <p className="text-slate-500 text-sm mt-1">Overview of your advisory practice</p>
          </div>
          <button
            onClick={async () => {
              setShowContainerMgmt(!showContainerMgmt);
              if (!showContainerMgmt) {
                const list = await listContainers(accessToken);
                setContainers(list);
              }
            }}
            className="text-xs bg-slate-100 text-slate-700 px-4 py-2 rounded-lg hover:bg-slate-200 transition border border-slate-200"
          >
            {showContainerMgmt ? "Hide" : "Manage"} Containers ({containers.length || "?"})
          </button>
        </div>
      </div>

      {showContainerMgmt && (
        <div className="bg-white rounded-lg border p-4">
          <h3 className="font-semibold mb-2 text-sm">Storage Containers (max 5 per tenant)</h3>
          <p className="text-xs text-gray-400 mb-3">Delete unused containers to free slots for new clients.</p>
          {containers.length === 0 ? (
            <p className="text-sm text-gray-400">No containers found.</p>
          ) : (
            <div className="space-y-2">
              {containers.map((c: any) => {
                const isAssigned = clients.some((cl) => cl.containerId === c.id);
                return (
                  <div key={c.id} className="flex items-center justify-between text-sm border-b pb-2">
                    <div>
                      <span className="font-medium">{c.displayName}</span>
                      <span className="text-gray-400 ml-2 text-xs">{c.description || ""}</span>
                      {isAssigned && <span className="ml-2 text-xs bg-green-100 text-green-700 px-1.5 py-0.5 rounded">In Use</span>}
                      {!isAssigned && <span className="ml-2 text-xs bg-red-100 text-red-700 px-1.5 py-0.5 rounded">Unused</span>}
                    </div>
                    {!isAssigned && (
                      <button
                        disabled={deletingId === c.id}
                        onClick={async () => {
                          setDeletingId(c.id);
                          const ok = await deleteContainer(accessToken, c.id);
                          if (ok) {
                            setContainers((prev) => prev.filter((x: any) => x.id !== c.id));
                          }
                          setDeletingId(null);
                        }}
                        className="text-xs bg-red-500 text-white px-2 py-1 rounded hover:bg-red-600 disabled:opacity-50"
                      >
                        {deletingId === c.id ? "Deleting..." : "Delete"}
                      </button>
                    )}
                  </div>
                );
              })}
            </div>
          )}
          <div className="mt-3 pt-3 border-t flex gap-2">
            <button
              disabled={purging}
              onClick={async () => {
                setPurging(true);
                const count = await purgeDeletedContainers(accessToken);
                alert(`Purged ${count} container(s) from recycle bin. You can now create new containers.`);
                const list = await listContainers(accessToken);
                setContainers(list);
                setPurging(false);
              }}
              className="text-xs bg-orange-500 text-white px-3 py-1.5 rounded hover:bg-orange-600 disabled:opacity-50"
            >
              {purging ? "Purging..." : "Purge Recycle Bin"}
            </button>
            <span className="text-xs text-gray-400 self-center">Permanently removes soft-deleted containers to free tenant slots</span>
          </div>
        </div>
      )}

      {/* Global Document Search */}
      <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm">
        <h3 className="font-semibold mb-2 text-sm text-slate-700">Search Documents Across All Vaults</h3>
        <div className="flex gap-3">
          <input
            type="text"
            placeholder="Search all client documents (e.g., FD, maturity, HDFC)..."
            value={globalSearch}
            onChange={(e) => setGlobalSearch(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && handleGlobalSearch()}
            className="flex-1 border rounded px-3 py-2 text-sm"
          />
          <button
            onClick={handleGlobalSearch}
            disabled={searching || !globalSearch.trim()}
            className="bg-blue-600 text-white px-4 py-2 rounded text-sm hover:bg-blue-700 disabled:opacity-50"
          >
            {searching ? "Searching..." : "Search"}
          </button>
        </div>
        {searchResults.length > 0 && (
          <div className="mt-3 space-y-2 max-h-60 overflow-y-auto">
            {searchResults.map((r: any, i: number) => (
              <div key={i} className="flex items-center justify-between text-sm border-b pb-2">
                <div className="flex items-center gap-3">
                  <span className="font-medium">{r.name}</span>
                  {r.fields?.documentType && (
                    <span className="text-xs bg-blue-50 text-blue-700 px-2 py-0.5 rounded">
                      {r.fields.documentType}
                    </span>
                  )}
                  {r.fields?.institution && (
                    <span className="text-xs text-gray-500">{r.fields.institution}</span>
                  )}
                </div>
                {r.webUrl && (
                  <a
                    href={r.webUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="text-blue-600 text-xs hover:underline"
                  >
                    Open
                  </a>
                )}
              </div>
            ))}
          </div>
        )}
        {searchResults.length === 0 && globalSearch && !searching && (
          <p className="text-gray-400 text-xs mt-2">No results found.</p>
        )}
      </div>

      {/* Stats row */}
      <div className="grid grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 border-l-4 border-l-blue-500 rounded-lg p-5 shadow-sm">
          <p className="text-sm text-slate-500">Total Clients</p>
          <p className="text-3xl font-bold mt-1 text-slate-800">{clients.length}</p>
        </div>
        <div className="bg-white border border-slate-200 border-l-4 border-l-emerald-500 rounded-lg p-5 shadow-sm">
          <p className="text-sm text-slate-500">Total AUM</p>
          <p className="text-3xl font-bold mt-1 text-slate-800">{formatAUM(totalAUM)}</p>
        </div>
        <div className="bg-white border border-slate-200 border-l-4 border-l-amber-500 rounded-lg p-5 shadow-sm">
          <p className="text-sm text-slate-500">Action Items</p>
          <p className="text-3xl font-bold mt-1 text-slate-800">{totalActions}</p>
        </div>
        <div className="bg-white border border-slate-200 border-l-4 border-l-violet-500 rounded-lg p-5 shadow-sm">
          <p className="text-sm text-slate-500">Avg Compliance</p>
          <p className="text-3xl font-bold mt-1 text-slate-800">{avgCompliance}%</p>
        </div>
      </div>

      {/* Action items panel */}
      {allActionItems.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm">
          <h3 className="font-semibold mb-3 text-slate-700">Action Items</h3>
          <div className="space-y-2 max-h-48 overflow-y-auto">
            {allActionItems.map((item, i) => (
              <div
                key={i}
                className="flex items-center gap-3 text-sm border-b pb-2"
              >
                <span className="w-2 h-2 bg-amber-500 rounded-full" />
                <span className="font-medium">{item.clientName}</span>
                <span className="text-gray-500">{item.description}</span>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Client grid header */}
      <div className="flex items-center gap-4">
        <input
          type="text"
          placeholder="Search clients..."
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          className="border rounded px-3 py-1.5 text-sm w-64"
        />
        <div className="flex gap-2">
          {["All", "Conservative", "Moderate", "Aggressive"].map((r) => (
            <button
              key={r}
              onClick={() => setRiskFilter(r)}
              className={`px-3 py-1 rounded text-sm ${
                riskFilter === r
                  ? "bg-blue-600 text-white"
                  : "bg-gray-100 text-gray-600 hover:bg-gray-200"
              }`}
            >
              {r}
            </button>
          ))}
        </div>
      </div>

      {/* Client cards */}
      <div className="grid grid-cols-3 gap-4">
        {filtered.map((client) => (
          <ClientCard
            key={client.id}
            client={client}
            onClick={() => setSelectedClient(client)}
          />
        ))}
        {filtered.length === 0 && clients.length === 0 && (
          <div className="col-span-3 text-center py-8">
            <p className="text-gray-400 text-sm mb-4">
              No clients yet — add your first client.
            </p>
            <button
              onClick={async () => {
                setSeeding(true);
                try {
                  const count = await seedDemoData(accessToken);
                  alert(`Seeded ${count} demo clients. Reloading...`);
                  window.location.reload();
                } catch (err) {
                  console.error("Seed failed:", err);
                  alert("Seed failed — check console.");
                } finally {
                  setSeeding(false);
                }
              }}
              disabled={seeding}
              className="bg-gray-200 text-gray-600 px-4 py-2 rounded text-sm hover:bg-gray-300 disabled:opacity-50"
            >
              {seeding ? "Seeding..." : "Seed Demo Data"}
            </button>
          </div>
        )}
        {filtered.length === 0 && clients.length > 0 && (
          <p className="text-gray-400 col-span-3 text-sm">
            No clients match your filters.
          </p>
        )}
      </div>

      {/* Recent inbox feed */}
      {recentDocs.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm">
          <h3 className="font-semibold mb-3 text-slate-700">Recent Documents</h3>
          <div className="space-y-2">
            {recentDocs.slice(0, 5).map((doc, i) => (
              <div key={i} className="flex items-center justify-between text-sm">
                <div className="flex items-center gap-3">
                  <span className="font-medium">{doc.fileName}</span>
                  <span className="text-xs bg-gray-100 px-2 py-0.5 rounded">
                    {doc.documentType}
                  </span>
                </div>
                <div className="flex items-center gap-3 text-gray-500">
                  <span>{doc.clientName}</span>
                  <span>{timeAgo(doc.processedAt)}</span>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
