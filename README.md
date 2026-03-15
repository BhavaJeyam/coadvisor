# AI Co-Advisor — SharePoint Embedded Hackathon

> **Document Intelligence for Financial Advisors** — A full-stack React app that uses **SharePoint Embedded (SPE)** containers as per-client secure document vaults, powered by **Azure OpenAI GPT-4o** for automated extraction, compliance checks, and natural-language Q&A.

---

## Why SharePoint Embedded?

Financial advisors manage thousands of sensitive documents — investment statements, KYC records, advisory agreements — across dozens of clients. Traditional SharePoint sites don't scale to this model; SPE containers do.

| SPE Feature Used | How We Use It |
|---|---|
| **Per-client containers** | Each client gets a dedicated SPE container (vault) for complete data isolation |
| **Container permissions** | Advisors can share a client's vault with the client (read/write roles) via Graph API |
| **Drive item metadata** | Custom `listItem.fields` store extracted document metadata (type, institution, value, risk, maturity) |
| **Preview API** | In-app document preview via `POST /drives/{driveId}/items/{id}/preview` |
| **Graph Search** | Cross-container document search using `POST /search/query` with `driveItem` entity type |
| **Container lifecycle** | Create, activate, reuse (PATCH rename), soft-delete, and purge containers |
| **Document thumbnails** | Visual file previews in document list via `GET /drives/{driveId}/items/{id}/thumbnails` |
| **Version history** | Track document revisions via `GET /drives/{driveId}/items/{id}/versions` |
| **Container custom properties** | Store client metadata (risk profile, PAN, onboarding date) at the container level |
| **Drive-level recycle bin** | Browse and restore deleted files via `/drives/{driveId}/recycleBin/items` |
| **Drive activities** | Audit trail of container operations via `GET /drives/{driveId}/activities` |

---

## Architecture

```
┌──────────────────────────────────────────────────┐
│                React 19 + Vite + Tailwind        │
│  ┌──────────┬──────────┬────────┬─────────────┐  │
│  │Dashboard │ Clients  │ Inbox  │  Ask (Q&A)  │  │
│  │ - Stats  │ - Vault  │ - Mail │  - GPT-4o   │  │
│  │ - Search │ - Share  │ - Drop │  - Citations │  │
│  │ - Manage │ - Delete │ - Scan │             │  │
│  └────┬─────┴────┬─────┴───┬────┴──────┬──────┘  │
│       │          │         │           │          │
│  ┌────▼──────────▼─────────▼───────────▼──────┐  │
│  │          Microsoft Graph API               │  │
│  │  MSAL Auth → Token → Graph v1.0 / beta     │  │
│  └────┬──────────┬─────────┬───────────┬──────┘  │
│       │          │         │           │          │
│  ┌────▼────┐ ┌───▼───┐ ┌──▼──┐ ┌──────▼──────┐  │
│  │  SPE    │ │  SP   │ │Mail │ │Azure OpenAI │  │
│  │Containers│ │Lists  │ │API  │ │  GPT-4o     │  │
│  │(Vaults) │ │(CRM)  │ │     │ │  Vision     │  │
│  └─────────┘ └───────┘ └─────┘ └─────────────┘  │
└──────────────────────────────────────────────────┘
```

---

## Key Features

### 1. Client Onboarding with SPE Container Provisioning
- 5-step wizard: Details → Risk profiling → Document upload → Advisory agreement → Create
- Auto-creates an SPE container per client with activation + drive provisioning
- Smart container **reuse** when tenant limit is reached (PATCHes unused containers)

### 2. Document Vault (per client)
- **Documents tab**: Grouped by type (KYC, Investment, Insurance, etc.) with metadata badges
- **In-app preview**: Embeds documents via Graph Preview API (PDF, Office, images)
- **Download**: Direct download via `@microsoft.graph.downloadUrl`
- **Detail panel**: Shows all extracted metadata fields

### 3. AI-Powered Document Extraction
- Uploads trigger **Azure OpenAI GPT-4o with vision** for automatic metadata extraction
- Extracts: document type, institution, asset class, invested amount, current value, maturity date, risk level, flags
- Metadata stored as SPE drive item `listItem.fields`

### 4. SPE Permissions & Sharing
- **Sharing tab**: Grant read or write access to the client's container via email
- Uses `POST /storage/fileStorage/containers/{id}/permissions`
- View current permissions list

### 5. Cross-Container Search
- Dashboard search bar queries all client vaults using Graph Search API
- Uses `POST /search/query` with `driveItem` entity type
- Results filtered to advisor's SPE drives only

### 6. AI Q&A with Citations
- Natural language questions across all or selected client documents
- GPT-4o answers with `[Document N]` citation references
- Citation pills link back to source documents

### 7. Inbox Auto-Scan
- Connects to Outlook via Graph Mail API
- Scans for financial documents from known senders
- Drag-and-drop upload to any client container

### 8. Compliance Dashboard
- Per-client compliance scoring (KYC, risk profile, advisory agreement, review recency)
- Aggregate compliance view across all clients with CSV export
- Action items for upcoming maturities and flagged documents

### 9. Container Lifecycle Management
- View all SPE containers with In Use / Unused status
- Delete unused containers (soft-delete + purge)
- Container reuse strategy for tenant limits

### 10. Document Thumbnails & Version History
- Document rows show visual thumbnails from the SPE Thumbnails API
- Detail panel loads full version history for any selected document
- Displays version ID, modification time, and author per revision

### 11. Drive-Level Recycle Bin
- Dedicated tab for browsing deleted documents from the SPE container
- One-click restore via `POST /drives/{driveId}/recycleBin/items/{id}/restore`
- Shows file name, deletion date, and size

### 12. Security & Audit
- **Container custom properties**: Client metadata (risk profile, PAN, onboarding date) stored at container level
- **Activity log**: Drive-level audit trail showing actions, actors, and timestamps
- Custom properties are set during client onboarding and visible in the Security tab

---

## Tech Stack

| Layer | Technology |
|---|---|
| Frontend | React 19, TypeScript, Vite, Tailwind CSS |
| Auth | MSAL.js (@azure/msal-browser, @azure/msal-react) |
| API | Microsoft Graph v1.0 + beta |
| Storage | SharePoint Embedded containers (document vaults) |
| CRM | SharePoint Lists (Clients, AdviceLog) |
| AI | Azure OpenAI GPT-4o (extraction + Q&A) |
| Mail | Microsoft Graph Mail API |

---

## Setup

### Prerequisites
- Node.js 18+
- Azure AD app registration with these API permissions:
  - `Container.Selected`, `FileStorageContainer.Selected`, `Files.ReadWrite.All`
  - `Sites.ReadWrite.All`, `Mail.Read`, `User.Read`
- SPE Container Type registered in SharePoint Admin
- Azure OpenAI resource with GPT-4o deployment

### Environment Variables

Create a `.env` file:

```env
VITE_CLIENT_ID=<Azure AD App Client ID>
VITE_TENANT_ID=<Azure AD Tenant ID>
VITE_SPE_CONTAINER_ID=<SPE Container Type ID>
VITE_SHAREPOINT_SITE_ID=<SharePoint Site ID>
VITE_OPENAI_ENDPOINT=<Azure OpenAI Endpoint>
VITE_OPENAI_KEY=<Azure OpenAI API Key>
VITE_OPENAI_DEPLOYMENT=<GPT-4o Deployment Name>
```

### Run

```bash
npm install
npm run dev
```

Open http://localhost:5173 and sign in with your Microsoft account.

---

## SPE API Endpoints Used

| Operation | Endpoint |
|---|---|
| Create container | `POST /storage/fileStorage/containers` |
| Activate container | `POST /storage/fileStorage/containers/{id}/activate` |
| Rename/reuse container | `PATCH /storage/fileStorage/containers/{id}` |
| Get drive | `GET /storage/fileStorage/containers/{id}/drive` |
| Upload document | `PUT /drives/{driveId}/root:/{fileName}:/content` |
| List documents | `GET /drives/{driveId}/root/children?$expand=listItem` |
| Update metadata | `PATCH /drives/{driveId}/items/{id}/listItem/fields` |
| Preview document | `POST /drives/{driveId}/items/{id}/preview` |
| Download document | `GET /drives/{driveId}/items/{id}` → `@microsoft.graph.downloadUrl` |
| Add permission | `POST /storage/fileStorage/containers/{id}/permissions` |
| List permissions | `GET /storage/fileStorage/containers/{id}/permissions` |
| Search documents | `POST /search/query` (driveItem entity) |
| Delete container | `DELETE /storage/fileStorage/containers/{id}` |
| Purge container | `DELETE /storage/fileStorage/deletedContainers/{id}` |
| Get thumbnails | `GET /drives/{driveId}/items/{id}/thumbnails` |
| Get versions | `GET /drives/{driveId}/items/{id}/versions` |
| Set custom properties | `PATCH /storage/fileStorage/containers/{id}/customProperties` |
| Get custom properties | `GET /storage/fileStorage/containers/{id}/customProperties` |
| List recycle bin | `GET /drives/{driveId}/recycleBin/items` |
| Restore deleted item | `POST /drives/{driveId}/recycleBin/items/{id}/restore` |
| Get drive activities | `GET /drives/{driveId}/activities` |

---

## License

Built for the SharePoint Embedded Hackathon.
