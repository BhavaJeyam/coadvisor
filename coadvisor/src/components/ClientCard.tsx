import type { Client } from "../context/ClientContext";

interface ClientCardProps {
  client: Client;
  onClick: () => void;
}

function formatAUM(aum: number): string {
  if (aum >= 10000000) return `₹${(aum / 10000000).toFixed(2)}Cr`;
  if (aum >= 100000) return `₹${(aum / 100000).toFixed(2)}L`;
  return `₹${aum.toLocaleString("en-IN")}`;
}

function daysAgo(dateStr: string | null): string {
  if (!dateStr) return "Never";
  const diff = Date.now() - new Date(dateStr).getTime();
  const days = Math.floor(diff / 86400000);
  if (days === 0) return "Today";
  if (days === 1) return "1 day ago";
  return `${days} days ago`;
}

function getStatusColor(client: Client): "green" | "amber" | "red" {
  if (client.complianceScore > 80 && client.actionItems.length === 0)
    return "green";
  if (client.actionItems.length > 0 && client.complianceScore > 60)
    return "amber";
  return "red";
}

const statusColors = {
  green: { dot: "bg-emerald-500", border: "border-l-emerald-500", bg: "bg-white" },
  amber: { dot: "bg-amber-500", border: "border-l-amber-500", bg: "bg-white" },
  red: { dot: "bg-red-500", border: "border-l-red-500", bg: "bg-white" },
};

const riskBadge = {
  Conservative: "bg-green-100 text-green-800",
  Moderate: "bg-amber-100 text-amber-800",
  Aggressive: "bg-red-100 text-red-800",
};

export default function ClientCard({ client, onClick }: ClientCardProps) {
  const status = getStatusColor(client);
  const colors = statusColors[status];

  return (
    <div
      onClick={onClick}
      className={`${colors.bg} rounded-lg border border-slate-200 border-l-4 ${colors.border} p-5 cursor-pointer hover:shadow-md transition-all duration-200`}
    >
      {/* Top */}
      <div className="flex items-center justify-between mb-3">
        <h3 className="font-semibold text-gray-900">{client.name}</h3>
        <span
          className={`text-xs px-2 py-0.5 rounded font-medium ${riskBadge[client.riskProfile]}`}
        >
          {client.riskProfile}
        </span>
      </div>

      {/* Middle */}
      <div className="space-y-2 mb-3">
        <div className="flex justify-between text-sm">
          <span className="text-gray-500">AUM</span>
          <span className="font-medium">{formatAUM(client.aum)}</span>
        </div>
        <div className="flex justify-between text-sm">
          <span className="text-gray-500">Last Review</span>
          <span>{daysAgo(client.lastReviewDate)}</span>
        </div>
        <div>
          <div className="flex justify-between text-sm mb-1">
            <span className="text-gray-500">Compliance</span>
            <span>{client.complianceScore}%</span>
          </div>
          <div className="w-full bg-gray-200 rounded-full h-1.5">
            <div
              className={`h-1.5 rounded-full ${
                client.complianceScore > 80
                  ? "bg-green-500"
                  : client.complianceScore > 60
                    ? "bg-amber-500"
                    : "bg-red-500"
              }`}
              style={{ width: `${client.complianceScore}%` }}
            />
          </div>
        </div>
      </div>

      {/* Bottom */}
      <div className="flex items-center gap-2 text-sm">
        <span className={`w-2 h-2 rounded-full ${colors.dot}`} />
        <span className="text-gray-600">
          {client.actionItems.length > 0
            ? `${client.actionItems.length} items need attention`
            : "All good"}
        </span>
      </div>
    </div>
  );
}
