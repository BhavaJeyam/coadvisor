const SHAREPOINT_SITE_ID = import.meta.env.VITE_SHAREPOINT_SITE_ID;
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export async function logAdvice(
  accessToken: string,
  clientId: string,
  clientName: string,
  recommendation: string,
  products: string,
  rationale: string
) {
  const response = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/AdviceLog/items`,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        fields: {
          ClientId: clientId,
          ClientName: clientName,
          Date: new Date().toISOString(),
          Recommendation: recommendation,
          Products: products,
          Rationale: rationale,
        },
      }),
    }
  );
  return response.json();
}

export async function getAdviceHistory(
  accessToken: string,
  clientId: string
) {
  const response = await fetch(
    `${GRAPH_BASE}/sites/${SHAREPOINT_SITE_ID}/lists/AdviceLog/items?$filter=fields/ClientId eq '${clientId}'&$expand=fields`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    }
  );
  const data = await response.json();
  return data.value;
}
