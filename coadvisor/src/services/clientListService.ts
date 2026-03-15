const SHAREPOINT_SITE_ID = import.meta.env.VITE_SHAREPOINT_SITE_ID;
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export async function saveClientToSharePoint(
  accessToken: string,
  client: {
    id: string;
    name: string;
    email: string;
    phone: string;
    pan: string;
    riskProfile: string;
    containerId: string;
    aum: number;
    lastReviewDate: string | null;
    complianceScore: number;
  }
): Promise<void> {
  const response = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/Clients/items`,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        fields: {
          Title: client.name,
          ClientId: client.id,
          ClientName: client.name,
          Email: client.email,
          Phone: client.phone,
          PAN: client.pan,
          RiskProfile: client.riskProfile,
          ContainerId: client.containerId,
          AUM: client.aum,
          LastReviewDate: client.lastReviewDate || "",
          ComplianceScore: client.complianceScore,
        },
      }),
    }
  );

  if (!response.ok) {
    const err = await response.json().catch(() => ({}));
    console.error("[ClientList] Save failed:", response.status, err);
    throw new Error(`Failed to save client: ${JSON.stringify(err)}`);
  }
}

export async function loadClientsFromSharePoint(
  accessToken: string
): Promise<
  Array<{
    id: string;
    name: string;
    email: string;
    phone: string;
    pan: string;
    riskProfile: "Conservative" | "Moderate" | "Aggressive";
    containerId: string;
    aum: number;
    lastReviewDate: string | null;
    complianceScore: number;
  }>
> {
  const response = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/Clients/items?$expand=fields&$top=999`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    }
  );

  if (!response.ok) return [];

  const data = await response.json();
  return (data.value || []).map((item: any) => {
    const f = item.fields;
    return {
      id: f.ClientId || item.id,
      listItemId: item.id,
      name: f.ClientName || "",
      email: f.Email || "",
      phone: f.Phone || "",
      pan: f.PAN || "",
      riskProfile: f.RiskProfile || "Moderate",
      containerId: f.ContainerId || "",
      aum: parseFloat(f.AUM) || 0,
      lastReviewDate: f.LastReviewDate || null,
      complianceScore: parseFloat(f.ComplianceScore) || 0,
    };
  });
}

export async function deleteClientFromSharePoint(
  accessToken: string,
  clientId: string
): Promise<boolean> {
  // First find the list item by ClientId field
  const response = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/Clients/items?$filter=fields/ClientId eq '${clientId}'&$expand=fields`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    }
  );
  if (!response.ok) return false;
  const data = await response.json();
  const items = data.value || [];
  if (items.length === 0) return false;

  const listItemId = items[0].id;
  const delRes = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/Clients/items/${listItemId}`,
    {
      method: "DELETE",
      headers: { Authorization: `Bearer ${accessToken}` },
    }
  );
  return delRes.ok || delRes.status === 204;
}
