import { useClients } from "../context/ClientContext";
import type { Client } from "../context/ClientContext";

interface CompliancePageProps {
  accessToken: string;
}

function getComplianceItems(client: Client) {
  return {
    kyc: client.complianceScore >= 20,
    riskProfile: client.complianceScore >= 40,
    agreement: client.complianceScore >= 60,
    aiDisclosure: client.complianceScore >= 80,
    lastReview:
      client.lastReviewDate != null &&
      Date.now() - new Date(client.lastReviewDate).getTime() < 365 * 86400000,
  };
}

export default function CompliancePage({ accessToken: _accessToken }: CompliancePageProps) {
  const { clients } = useClients();

  const avgScore =
    clients.length > 0
      ? Math.round(
          clients.reduce((s, c) => s + c.complianceScore, 0) / clients.length
        )
      : 0;

  const fullyCompliant = clients.filter((c) => c.complianceScore === 100).length;
  const needsAttention = clients.filter(
    (c) => c.complianceScore < 100
  ).length;
  const missingDocs = clients.reduce((count, c) => {
    const items = getComplianceItems(c);
    return (
      count +
      [items.kyc, items.riskProfile, items.agreement, items.aiDisclosure].filter(
        (v) => !v
      ).length
    );
  }, 0);
  const overdueReviews = clients.filter((c) => {
    if (!c.lastReviewDate) return true;
    return (
      Date.now() - new Date(c.lastReviewDate).getTime() >= 365 * 86400000
    );
  }).length;

  function exportCSV() {
    const header =
      "Client Name,KYC,Risk Profile,Agreement,AI Disclosure,Last Review,Compliance Score\n";
    const rows = clients
      .map((c) => {
        const items = getComplianceItems(c);
        return `"${c.name}",${items.kyc ? "Yes" : "No"},${items.riskProfile ? "Yes" : "No"},${items.agreement ? "Yes" : "No"},${items.aiDisclosure ? "Yes" : "No"},${c.lastReviewDate || "Never"},${c.complianceScore}`;
      })
      .join("\n");
    const blob = new Blob([header + rows], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `AdviceLog-export-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  }

  const circumference = 2 * Math.PI * 60;
  const offset = circumference - (avgScore / 100) * circumference;

  return (
    <div className="p-6 max-w-6xl mx-auto space-y-6">
      <div className="bg-white rounded-xl border border-slate-200 p-6 shadow-sm">
        <div className="flex items-center justify-between">
          <div>
            <h2 className="text-2xl font-bold text-slate-800">Compliance</h2>
            <p className="text-slate-500 text-sm mt-1">Regulatory compliance tracker for all clients</p>
          </div>
          <button
            onClick={exportCSV}
            className="bg-slate-100 text-slate-700 px-4 py-2 rounded-lg text-sm hover:bg-slate-200 transition font-medium border border-slate-200"
          >
            Export CSV
          </button>
        </div>
      </div>

      {/* Score ring + Stats */}
      <div className="flex gap-8 items-center">
        <div className="relative w-36 h-36">
          <svg className="w-36 h-36 -rotate-90" viewBox="0 0 140 140">
            <circle
              cx="70"
              cy="70"
              r="60"
              fill="none"
              stroke="#e5e7eb"
              strokeWidth="10"
            />
            <circle
              cx="70"
              cy="70"
              r="60"
              fill="none"
              stroke={avgScore > 80 ? "#22c55e" : avgScore > 60 ? "#f59e0b" : "#ef4444"}
              strokeWidth="10"
              strokeDasharray={circumference}
              strokeDashoffset={offset}
              strokeLinecap="round"
            />
          </svg>
          <div className="absolute inset-0 flex items-center justify-center">
            <span className="text-2xl font-bold">{avgScore}%</span>
          </div>
        </div>

        <div className="grid grid-cols-4 gap-4 flex-1">
          <div className="bg-white border border-slate-200 rounded-lg p-4">
            <p className="text-sm text-emerald-600">Fully Compliant</p>
            <p className="text-2xl font-bold text-slate-800">
              {fullyCompliant}
            </p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-4">
            <p className="text-sm text-amber-600">Needs Attention</p>
            <p className="text-2xl font-bold text-slate-800">
              {needsAttention}
            </p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-4">
            <p className="text-sm text-red-600">Missing Documents</p>
            <p className="text-2xl font-bold text-slate-800">{missingDocs}</p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-4">
            <p className="text-sm text-red-600">Overdue Reviews</p>
            <p className="text-2xl font-bold text-slate-800">
              {overdueReviews}
            </p>
          </div>
        </div>
      </div>

      {/* Client compliance table */}
      <div className="bg-white border rounded-xl overflow-hidden shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-slate-50">
            <tr>
              <th className="text-left px-4 py-2 font-medium">Client</th>
              <th className="text-center px-4 py-2 font-medium">KYC</th>
              <th className="text-center px-4 py-2 font-medium">
                Risk Profile
              </th>
              <th className="text-center px-4 py-2 font-medium">Agreement</th>
              <th className="text-center px-4 py-2 font-medium">
                AI Disclosure
              </th>
              <th className="text-center px-4 py-2 font-medium">
                Last Review
              </th>
              <th className="text-center px-4 py-2 font-medium">Score</th>
            </tr>
          </thead>
          <tbody>
            {clients.map((client) => {
              const items = getComplianceItems(client);
              return (
                <tr key={client.id} className="border-t">
                  <td className="px-4 py-2 font-medium">{client.name}</td>
                  <td className="px-4 py-2 text-center">
                    <span className={items.kyc ? "text-green-500" : "text-red-500"}>
                      {items.kyc ? "✓" : "✗"}
                    </span>
                  </td>
                  <td className="px-4 py-2 text-center">
                    <span
                      className={
                        items.riskProfile ? "text-green-500" : "text-red-500"
                      }
                    >
                      {items.riskProfile ? "✓" : "✗"}
                    </span>
                  </td>
                  <td className="px-4 py-2 text-center">
                    <span
                      className={
                        items.agreement ? "text-green-500" : "text-red-500"
                      }
                    >
                      {items.agreement ? "✓" : "✗"}
                    </span>
                  </td>
                  <td className="px-4 py-2 text-center">
                    <span
                      className={
                        items.aiDisclosure ? "text-green-500" : "text-red-500"
                      }
                    >
                      {items.aiDisclosure ? "✓" : "✗"}
                    </span>
                  </td>
                  <td className="px-4 py-2 text-center">
                    {client.lastReviewDate ? (
                      new Date(client.lastReviewDate).toLocaleDateString()
                    ) : (
                      <span className="text-red-500">Never</span>
                    )}
                  </td>
                  <td className="px-4 py-2 text-center">
                    <span
                      className={`px-2 py-0.5 rounded text-xs font-medium ${
                        client.complianceScore > 80
                          ? "bg-green-100 text-green-800"
                          : client.complianceScore > 60
                            ? "bg-amber-100 text-amber-800"
                            : "bg-red-100 text-red-800"
                      }`}
                    >
                      {client.complianceScore}%
                    </span>
                  </td>
                </tr>
              );
            })}
            {clients.length === 0 && (
              <tr>
                <td
                  colSpan={7}
                  className="px-4 py-6 text-center text-gray-400"
                >
                  No clients loaded yet. Visit Dashboard first.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
