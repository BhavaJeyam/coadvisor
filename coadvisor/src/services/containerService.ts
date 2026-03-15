const CONTAINER_TYPE_ID = import.meta.env.VITE_SPE_CONTAINER_ID;
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GRAPH_BETA = "https://graph.microsoft.com/beta";

function authHeaders(accessToken: string): Record<string, string> {
  return {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json",
  };
}

/**
 * Resolve the Drive ID for a container. Retries since the drive may not be
 * provisioned immediately after activation.
 */
export async function getContainerDriveId(
  accessToken: string,
  containerId: string,
  maxRetries = 5
): Promise<string> {
  for (let attempt = 0; attempt < maxRetries; attempt++) {
    const res = await fetch(
      `${GRAPH_BASE}/storage/fileStorage/containers/${containerId}/drive`,
      { headers: { Authorization: `Bearer ${accessToken}` } }
    );
    if (res.ok) {
      const drive = await res.json();
      console.log("[Container] Drive resolved:", drive.id);
      return drive.id;
    }
    const err = await res.json().catch(() => ({}));
    console.warn(
      `[Container] Drive not ready (attempt ${attempt + 1}/${maxRetries}):`,
      res.status,
      JSON.stringify(err)
    );
    await new Promise((r) => setTimeout(r, 3000));
  }
  throw new Error("Drive not provisioned after retries");
}

export async function createClientContainer(
  accessToken: string,
  clientName: string,
  clientId: string
) {
  console.log("[Container] Creating container with containerTypeId:", CONTAINER_TYPE_ID);
  const url = `${GRAPH_BASE}/storage/fileStorage/containers`;
  const body = {
    displayName: `Client-${clientId}`,
    description: clientName,
    containerTypeId: CONTAINER_TYPE_ID,
  };
  console.log("[Container] POST", url, JSON.stringify(body));
  let response = await fetch(url, {
    method: "POST",
    headers: authHeaders(accessToken),
    body: JSON.stringify(body),
  });

  // If v1.0 returns 405, fall back to beta endpoint
  if (response.status === 405) {
    const betaUrl = `${GRAPH_BETA}/storage/fileStorage/containers`;
    console.warn("[Container] v1.0 returned 405, trying beta:", betaUrl);
    response = await fetch(betaUrl, {
      method: "POST",
      headers: authHeaders(accessToken),
      body: JSON.stringify(body),
    });
  }

  const responseText = await response.text();
  let data: any;
  try { data = JSON.parse(responseText); } catch { data = { _raw: responseText }; }
  console.log("[Container] Response status:", response.status, "Data:", data);

  if (!response.ok) {
    console.error("[Container] Create failed:", response.status, JSON.stringify(data));
    return data;
  }

  if (!data.id) return data;

  // Activate the container — newly created containers are inactive
  console.log("[Container] Activating container:", data.id);
  let activateRes = await fetch(
    `${GRAPH_BASE}/storage/fileStorage/containers/${data.id}/activate`,
    {
      method: "POST",
      headers: authHeaders(accessToken),
    }
  );
  // Fall back to beta for activation too
  if (activateRes.status === 405) {
    console.warn("[Container] Activate v1.0 returned 405, trying beta");
    activateRes = await fetch(
      `${GRAPH_BETA}/storage/fileStorage/containers/${data.id}/activate`,
      {
        method: "POST",
        headers: authHeaders(accessToken),
      }
    );
  }
  console.log("[Container] Activate status:", activateRes.status);
  if (!activateRes.ok && activateRes.status !== 204) {
    const activateErr = await activateRes.json().catch(() => ({}));
    console.error("[Container] Activate failed:", JSON.stringify(activateErr));
  }

  // Wait for drive provisioning, then resolve the driveId
  const driveId = await getContainerDriveId(accessToken, data.id);
  data.driveId = driveId;

  // Set up custom columns on the container's drive list
  await ensureCustomColumns(accessToken, driveId).catch((err) =>
    console.warn("[Container] Custom columns setup skipped:", err)
  );

  return data;
}

export async function listContainers(accessToken: string) {
  const response = await fetch(
    `${GRAPH_BASE}/storage/fileStorage/containers?$filter=containerTypeId eq ${CONTAINER_TYPE_ID}`,
    {
      headers: {
        ...authHeaders(accessToken),
        ConsistencyLevel: "eventual",
      },
    }
  );
  if (!response.ok) {
    console.error("[Container] listContainers failed:", response.status, await response.text());
    return [];
  }
  const data = await response.json();
  return data.value || [];
}

export async function uploadDocument(
  accessToken: string,
  driveId: string,
  fileName: string,
  file: Blob | File
) {
  // Upload via /drives/{driveId} — the standard Graph API upload path
  const url = `${GRAPH_BASE}/drives/${driveId}/root:/${encodeURIComponent(fileName)}:/content`;

  for (let attempt = 0; attempt < 3; attempt++) {
    console.log(`[Container] Upload attempt ${attempt + 1} for ${fileName} to drive ${driveId}`);
    const response = await fetch(url, {
      method: "PUT",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/octet-stream",
      },
      body: file,
    });

    if (response.ok) {
      const result = await response.json();
      console.log("[Container] Upload success:", fileName, result.id);
      return result;
    }

    const errBody = await response.json().catch(() => ({}));
    console.error(
      `[Container] Upload attempt ${attempt + 1} failed:`,
      response.status,
      JSON.stringify(errBody)
    );
    if (attempt < 2) await new Promise((r) => setTimeout(r, 2000));
  }
  console.error("[Container] Upload failed after retries for:", fileName);
  return null;
}

export async function updateDocumentMetadata(
  accessToken: string,
  driveId: string,
  fileId: string,
  metadata: Record<string, any>
) {
  const response = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/listItem/fields`,
    {
      method: "PATCH",
      headers: authHeaders(accessToken),
      body: JSON.stringify(metadata),
    }
  );
  return response.json();
}

export async function listDocuments(
  accessToken: string,
  containerId: string
): Promise<{ items: any[]; driveId: string | null }> {
  if (!containerId) return { items: [], driveId: null };

  // First resolve the drive ID for the container
  let driveId: string;
  try {
    driveId = await getContainerDriveId(accessToken, containerId, 1);
  } catch {
    console.error("[Container] Could not resolve drive for container:", containerId);
    return { items: [], driveId: null };
  }

  const response = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/root/children?$expand=listItem($expand=fields)`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (!response.ok) {
    const errBody = await response.json().catch(() => ({}));
    console.error("[Container] listDocuments failed:", response.status, JSON.stringify(errBody));
    return { items: [], driveId };
  }
  const data = await response.json();
  return { items: data.value || [], driveId };
}

export async function deleteContainer(
  accessToken: string,
  containerId: string
): Promise<boolean> {
  // Step 1: Soft-delete the container
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}`,
      {
        method: "DELETE",
        headers: { Authorization: `Bearer ${accessToken}` },
      }
    );
    if (res.ok || res.status === 204) {
      console.log("[Container] Soft-deleted:", containerId);
      break;
    }
    if (res.status === 404) {
      console.log("[Container] Already deleted:", containerId);
      break;
    }
    if (res.status !== 405) {
      const err = await res.json().catch(() => ({}));
      console.error("[Container] Soft-delete failed:", res.status, JSON.stringify(err));
    }
  }

  // Step 2: Permanently purge from recycle bin so it frees the tenant slot
  await new Promise((r) => setTimeout(r, 1000));
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const purgeRes = await fetch(
      `${base}/storage/fileStorage/deletedContainers/${containerId}`,
      {
        method: "DELETE",
        headers: { Authorization: `Bearer ${accessToken}` },
      }
    );
    if (purgeRes.ok || purgeRes.status === 204) {
      console.log("[Container] Permanently purged:", containerId);
      return true;
    }
    if (purgeRes.status === 404) {
      console.log("[Container] Not in recycle bin (already purged):", containerId);
      return true;
    }
    if (purgeRes.status !== 405) {
      const err = await purgeRes.json().catch(() => ({}));
      console.error("[Container] Purge failed:", purgeRes.status, JSON.stringify(err));
      return false;
    }
  }
  console.error("[Container] Purge not supported for:", containerId);
  return false;
}

/**
 * List soft-deleted containers still in the recycle bin and permanently purge them all.
 * Requires admin-level permissions — may fail with delegated user tokens.
 */
export async function purgeDeletedContainers(accessToken: string): Promise<number> {
  let purged = 0;
  for (const base of [GRAPH_BETA, GRAPH_BASE]) {
    // Try with containerTypeId filter first, then without
    for (const qs of [
      `?$filter=containerTypeId eq ${CONTAINER_TYPE_ID}`,
      "",
    ]) {
      const url = `${base}/storage/fileStorage/deletedContainers${qs}`;
      console.log("[Container] Listing deleted containers:", url);
      const res = await fetch(url, {
        headers: {
          Authorization: `Bearer ${accessToken}`,
          ConsistencyLevel: "eventual",
        },
      });
      if (res.ok) {
        const data = await res.json();
        const items = data.value || [];
        console.log(`[Container] Found ${items.length} deleted containers in recycle bin`);
        for (const item of items) {
          const purgeRes = await fetch(
            `${base}/storage/fileStorage/deletedContainers/${item.id}`,
            {
              method: "DELETE",
              headers: { Authorization: `Bearer ${accessToken}` },
            }
          );
          if (purgeRes.ok || purgeRes.status === 204) {
            console.log("[Container] Purged from recycle bin:", item.id);
            purged++;
          } else {
            const err = await purgeRes.json().catch(() => ({}));
            console.error("[Container] Purge failed:", item.id, purgeRes.status, JSON.stringify(err));
          }
        }
        return purged;
      }
      const errBody = await res.json().catch(() => ({}));
      console.warn("[Container] deletedContainers query failed:", res.status, url, JSON.stringify(errBody));
    }
  }
  console.warn("[Container] Could not list deleted containers (may require admin permissions)");
  return purged;
}

/**
 * Find an existing container that is not assigned to any client in the SharePoint list.
 */
export async function findUnassignedContainer(
  accessToken: string,
  assignedContainerIds: string[]
): Promise<any | null> {
  const containers = await listContainers(accessToken);
  const assigned = new Set(assignedContainerIds);
  const unassigned = containers.find((c: any) => !assigned.has(c.id));
  if (unassigned) {
    console.log("[Container] Found unassigned container:", unassigned.id, unassigned.displayName);
  }
  return unassigned || null;
}

/**
 * Reuse an existing container: rename it and resolve the drive.
 * Returns the container object with id and driveId, same shape as createClientContainer.
 */
export async function reuseContainer(
  accessToken: string,
  containerId: string,
  newDisplayName: string,
  newDescription: string
): Promise<any> {
  console.log("[Container] Reusing container:", containerId, "→", newDisplayName);

  // Rename via PATCH
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const patchRes = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}`,
      {
        method: "PATCH",
        headers: authHeaders(accessToken),
        body: JSON.stringify({
          displayName: newDisplayName,
          description: newDescription,
        }),
      }
    );
    if (patchRes.ok) {
      const updated = await patchRes.json();
      console.log("[Container] Renamed container:", updated.displayName);
      // Resolve drive
      const driveId = await getContainerDriveId(accessToken, containerId);
      updated.driveId = driveId;
      return updated;
    }
    if (patchRes.status !== 405) {
      const err = await patchRes.json().catch(() => ({}));
      console.error("[Container] Rename failed:", patchRes.status, JSON.stringify(err));
    }
  }

  // If rename fails, still try to resolve the drive and return with original name
  console.warn("[Container] Rename failed, using container as-is");
  const driveId = await getContainerDriveId(accessToken, containerId);
  return { id: containerId, driveId, displayName: newDisplayName, description: newDescription };
}

/**
 * Get a preview (embed) URL for a document in a drive.
 */
export async function getDocumentPreviewUrl(
  accessToken: string,
  driveId: string,
  itemId: string
): Promise<string | null> {
  const res = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}/preview`,
    {
      method: "POST",
      headers: authHeaders(accessToken),
      body: JSON.stringify({}),
    }
  );
  if (res.ok) {
    const data = await res.json();
    return data.getUrl || null;
  }
  console.error("[Container] Preview URL failed:", res.status);
  return null;
}

/**
 * Get the download URL for a document.
 */
export async function getDocumentDownloadUrl(
  accessToken: string,
  driveId: string,
  itemId: string
): Promise<string | null> {
  const res = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (res.ok) {
    const data = await res.json();
    return data["@microsoft.graph.downloadUrl"] || null;
  }
  return null;
}

/**
 * Add / update a permission on the SPE container (share with a user).
 */
export async function shareContainer(
  accessToken: string,
  containerId: string,
  email: string,
  role: "reader" | "writer" = "reader"
): Promise<any> {
  const body = {
    roles: [role],
    grantedToV2: { user: { userPrincipalName: email } },
  };
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}/permissions`,
      {
        method: "POST",
        headers: authHeaders(accessToken),
        body: JSON.stringify(body),
      }
    );
    if (res.ok) {
      const data = await res.json();
      console.log("[Container] Shared container with", email, "as", role);
      return data;
    }
    if (res.status !== 405) {
      const err = await res.json().catch(() => ({}));
      console.error("[Container] Share failed:", res.status, JSON.stringify(err));
      return { error: err };
    }
  }
  return { error: "Not supported" };
}

/**
 * List permissions on a container.
 */
export async function listContainerPermissions(
  accessToken: string,
  containerId: string
): Promise<any[]> {
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}/permissions`,
      { headers: { Authorization: `Bearer ${accessToken}` } }
    );
    if (res.ok) {
      const data = await res.json();
      return data.value || [];
    }
  }
  return [];
}

/**
 * Search documents across all provided drive IDs using the Graph search API.
 */
export async function searchDocuments(
  accessToken: string,
  query: string,
  containerIds: string[]
): Promise<any[]> {
  const lowerQuery = query.toLowerCase();
  const results: any[] = [];

  for (const containerId of containerIds) {
    try {
      const { items } = await listDocuments(accessToken, containerId);
      for (const item of items) {
        const fields = item.listItem?.fields || {};
        const searchable = [
          item.name,
          fields.documentType,
          fields.institution,
          fields.clientName,
          fields.assetClass,
          fields.riskLevel,
        ]
          .filter(Boolean)
          .join(" ")
          .toLowerCase();

        if (searchable.includes(lowerQuery)) {
          results.push({
            name: item.name,
            id: item.id,
            containerId,
            webUrl: item.webUrl,
            parentReference: item.parentReference,
            fields,
          });
        }
      }
    } catch {
      // skip containers that fail
    }
  }
  return results;
}

/**
 * Delete a client from the SharePoint Clients list by list item ID.
 */
export async function deleteClientFromList(
  accessToken: string,
  listItemId: string
): Promise<boolean> {
  const siteId = import.meta.env.VITE_SHAREPOINT_SITE_ID;
  const res = await fetch(
    `${GRAPH_BASE}/sites/${siteId}/lists/Clients/items/${listItemId}`,
    {
      method: "DELETE",
      headers: { Authorization: `Bearer ${accessToken}` },
    }
  );
  return res.ok || res.status === 204;
}

/**
 * Set custom columns on a container's drive for SPE metadata.
 */
export async function ensureCustomColumns(
  accessToken: string,
  driveId: string
): Promise<void> {
  const columns = [
    { name: "documentType", text: {} },
    { name: "institution", text: {} },
    { name: "investedAmount", number: {} },
    { name: "currentValue", number: {} },
    { name: "maturityDate", dateTime: {} },
    { name: "nextActionDate", dateTime: {} },
    { name: "riskLevel", text: {} },
    { name: "flags", text: {} },
  ];
  const listUrl = `${GRAPH_BASE}/drives/${driveId}/list/columns`;
  for (const col of columns) {
    await fetch(listUrl, {
      method: "POST",
      headers: authHeaders(accessToken),
      body: JSON.stringify(col),
    }).catch(() => {});
  }
}

// ─── SPE: Document Thumbnails ───────────────────────────────────────

/**
 * Get thumbnail URLs for a document in the drive.
 */
export async function getDocumentThumbnails(
  accessToken: string,
  driveId: string,
  itemId: string
): Promise<{ small?: string; medium?: string; large?: string }> {
  const res = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}/thumbnails`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (!res.ok) return {};
  const data = await res.json();
  const set = data.value?.[0] || {};
  return {
    small: set.small?.url,
    medium: set.medium?.url,
    large: set.large?.url,
  };
}

// ─── SPE: Document Version History ──────────────────────────────────

/**
 * Get version history for a document.
 */
export async function getDocumentVersions(
  accessToken: string,
  driveId: string,
  itemId: string
): Promise<any[]> {
  const res = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}/versions`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (!res.ok) {
    console.error("[Container] Version history failed:", res.status);
    return [];
  }
  const data = await res.json();
  return data.value || [];
}

// ─── SPE: Container Custom Properties ───────────────────────────────

/**
 * Set custom properties on a container (SPE-specific feature).
 */
export async function setContainerCustomProperties(
  accessToken: string,
  containerId: string,
  properties: Record<string, { value: string; isSearchable?: boolean }>
): Promise<boolean> {
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}/customProperties`,
      {
        method: "PATCH",
        headers: authHeaders(accessToken),
        body: JSON.stringify(properties),
      }
    );
    if (res.ok) {
      console.log("[Container] Custom properties set on:", containerId);
      return true;
    }
    if (res.status !== 405) {
      const err = await res.json().catch(() => ({}));
      console.error("[Container] Custom properties failed:", res.status, JSON.stringify(err));
    }
  }
  return false;
}

/**
 * Get custom properties from a container.
 */
export async function getContainerCustomProperties(
  accessToken: string,
  containerId: string
): Promise<Record<string, any>> {
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/storage/fileStorage/containers/${containerId}/customProperties`,
      { headers: { Authorization: `Bearer ${accessToken}` } }
    );
    if (res.ok) {
      const data = await res.json();
      return data;
    }
  }
  return {};
}

// ─── SPE: Drive-Level Recycle Bin ───────────────────────────────────

/**
 * List deleted documents in the drive recycle bin.
 */
export async function listRecycleBinItems(
  accessToken: string,
  driveId: string
): Promise<any[]> {
  // Try the recycleBin endpoint (SPE-specific)
  for (const path of [
    `${GRAPH_BASE}/drives/${driveId}/recycleBin/items`,
    `${GRAPH_BETA}/drives/${driveId}/recycleBin/items`,
  ]) {
    const res = await fetch(path, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (res.ok) {
      const data = await res.json();
      return data.value || [];
    }
  }
  return [];
}

/**
 * Restore a document from the recycle bin.
 */
export async function restoreRecycleBinItem(
  accessToken: string,
  driveId: string,
  itemId: string
): Promise<boolean> {
  for (const base of [GRAPH_BASE, GRAPH_BETA]) {
    const res = await fetch(
      `${base}/drives/${driveId}/recycleBin/items/${itemId}/restore`,
      {
        method: "POST",
        headers: authHeaders(accessToken),
      }
    );
    if (res.ok || res.status === 204) {
      console.log("[Container] Restored from recycle bin:", itemId);
      return true;
    }
  }
  return false;
}

// ─── SPE: Security Audit Log (container activity) ───────────────────

/**
 * Get recent activities on the drive (security audit trail).
 */
export async function getDriveActivities(
  accessToken: string,
  driveId: string
): Promise<any[]> {
  const res = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/activities?$top=30`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (res.ok) {
    const data = await res.json();
    return data.value || [];
  }
  // Fallback to beta
  const betaRes = await fetch(
    `${GRAPH_BETA}/drives/${driveId}/activities?$top=30`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (betaRes.ok) {
    const data = await betaRes.json();
    return data.value || [];
  }
  return [];
}
