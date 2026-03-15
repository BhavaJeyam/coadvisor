PHASE 1 — Scaffold + Auth + Containers
Prompt 1.1 — authConfig.ts
Create src/config/authConfig.ts

Read from import.meta.env: VITE_CLIENT_ID, VITE_TENANT_ID

Export const msalConfig with:
- auth.clientId: VITE_CLIENT_ID
- auth.authority: https://login.microsoftonline.com/{VITE_TENANT_ID}
- auth.redirectUri: http://localhost:5173
- cache.cacheLocation: sessionStorage
- cache.storeAuthStateInCookie: false

Export const loginRequest with scopes array:
- https://graph.microsoft.com/Files.ReadWrite.All
- https://graph.microsoft.com/Sites.ReadWrite.All
- https://graph.microsoft.com/FileStorageContainer.Selected
- https://graph.microsoft.com/Mail.Read
- https://graph.microsoft.com/User.Read
- offline_access

Prompt 1.2 — graphClient.ts
Create src/services/graphClient.ts

Export async function getAccessToken(msalInstance: any, loginRequest: any): Promise<string>
- Try msalInstance.acquireTokenSilent(loginRequest)
- If fails (InteractionRequiredAuthError) fall back to msalInstance.acquireTokenPopup(loginRequest)
- Return the accessToken string from the result

Export async function callGraph(accessToken: string, endpoint: string, method: string = 'GET', body?: any)
- Fetch https://graph.microsoft.com/v1.0/{endpoint}
- Headers: Authorization Bearer {accessToken}, Content-Type application/json
- Include body as JSON.stringify(body) if provided
- Return response.json()

Prompt 1.3 — containerService.ts
Create src/services/containerService.ts

Read VITE_CONTAINER_TYPE_ID from import.meta.env

Export async function createClientContainer(accessToken: string, clientName: string, clientId: string)
- POST https://graph.microsoft.com/v1.0/storage/fileStorage/containers
- Headers: Authorization Bearer {accessToken}, Content-Type application/json
- Body: { displayName: "Client-{clientId}", description: clientName, containerTypeId: VITE_CONTAINER_TYPE_ID }
- Return the created container object (contains id field)

Export async function listContainers(accessToken: string)
- GET https://graph.microsoft.com/v1.0/storage/fileStorage/containers?$filter=containerTypeId eq '{VITE_CONTAINER_TYPE_ID}'
- Return data.value array

Export async function uploadDocument(accessToken: string, containerId: string, fileName: string, fileBase64: string)
- Convert base64 to binary: const binary = atob(fileBase64); const bytes = new Uint8Array(binary.length); for(let i=0;i<binary.length;i++) bytes[i]=binary.charCodeAt(i);
- PUT https://graph.microsoft.com/v1.0/storage/fileStorage/containers/{containerId}/drive/root:/{fileName}:/content
- Headers: Authorization Bearer {accessToken}, Content-Type application/octet-stream
- Body: bytes.buffer
- Return the uploaded file object (contains id field)

Export async function updateDocumentMetadata(accessToken: string, containerId: string, fileId: string, metadata: Record<string, any>)
- PATCH https://graph.microsoft.com/v1.0/storage/fileStorage/containers/{containerId}/drive/items/{fileId}/listItem/fields
- Headers: Authorization Bearer {accessToken}, Content-Type application/json
- Body: metadata object
- Return response json

Export async function listDocuments(accessToken: string, containerId: string)
- GET https://graph.microsoft.com/v1.0/storage/fileStorage/containers/{containerId}/drive/root/children
- Return data.value array

Prompt 1.4 — App.tsx
Create src/App.tsx

Import MsalProvider from @azure/msal-react
Import PublicClientApplication from @azure/msal-browser
Import msalConfig and loginRequest from ./config/authConfig
Import useMsal from @azure/msal-react

Create msalInstance as new PublicClientApplication(msalConfig)

Create inner component AppContent:
- Use useMsal hook to get instance and accounts
- If accounts.length === 0 show centered login screen:
  - Title "AI Co-Advisor"
  - Subtitle "Document Intelligence for Financial Advisors"  
  - Button "Sign in with Microsoft" that calls instance.loginPopup(loginRequest)
- If logged in show main layout:
  - Top navbar: logo "AI Co-Advisor" left side, nav links center (Dashboard, Clients, Inbox, Ask, Compliance), user display name right side, Sign out button
  - Main content area below navbar
  - Use simple string state activeTab to track current page
  - Render placeholder div for each tab showing tab name — we will replace these with real components later

Wrap AppContent in MsalProvider with msalInstance.
Export default App wrapping AppContent in MsalProvider.

Prompt 1.5 — ClientContext.tsx (shared state)
Create src/context/ClientContext.tsx

This context holds shared state across all pages.

Interface Client:
- id: string
- name: string  
- email: string
- phone: string
- pan: string
- riskProfile: Conservative | Moderate | Aggressive
- containerId: string
- aum: number
- lastReviewDate: string or null
- complianceScore: number (0-100)
- actionItems: string array

Interface ClientContextType:
- clients: Client array
- setClients: setter
- selectedClient: Client or null
- setSelectedClient: setter
- accessToken: string
- setAccessToken: setter

Export ClientProvider component wrapping children with this context.
Export useClients custom hook that returns useContext(ClientContext).

PHASE 2 — Mailbox Agent + GPT-4o Extraction
(Prompts 2.1, 2.2, 2.3 already given above — mailboxService.ts, InboxPanel.tsx, extractionService.ts)
Prompt 2.4 — documentProcessor.ts (connects extraction to storage)
Create src/services/documentProcessor.ts

Import extractDocumentMetadata from ./extractionService
Import uploadDocument and updateDocumentMetadata from ./containerService

Export async function processDocument(
  accessToken: string,
  containerId: string,
  doc: { fileName: string, fileBase64: string, sender: string, receivedAt: string }
): Promise<{ success: boolean, metadata: any, fileId: string }>

Steps:
1. Call uploadDocument(accessToken, containerId, doc.fileName, doc.fileBase64) — get fileId from result.id
2. Call extractDocumentMetadata(doc.fileBase64, doc.fileName, doc.sender) — get metadata
3. If metadata is not null, call updateDocumentMetadata(accessToken, containerId, fileId, {
     clientName: metadata.clientName,
     documentType: metadata.documentType,
     assetClass: metadata.assetClass,
     investedAmount: metadata.investedAmount?.toString() || '',
     currentValue: metadata.currentValue?.toString() || '',
     maturityDate: metadata.maturityDate || '',
     nextActionDate: metadata.nextActionDate || '',
     nextActionDescription: metadata.nextActionDescription || '',
     riskLevel: metadata.riskLevel,
     institution: metadata.institution || '',
     flags: JSON.stringify(metadata.flags || []),
     processedAt: new Date().toISOString(),
     senderEmail: doc.sender
   })
4. Return { success: true, metadata, fileId }
5. On any error return { success: false, metadata: null, fileId: '' }

PHASE 3 — Dashboard + Client Vault + Q&A
(Prompts 3.1 qaService.ts and 3.2 AskPage.tsx already given above)
Prompt 3.3 — ClientCard.tsx
Create src/components/ClientCard.tsx

Props: { client: Client, onClick: () => void }
Import Client interface from ../context/ClientContext

Display as a card with hover effect and onClick handler:

Top section: client name bold, risk profile badge (Conservative=green, Moderate=amber, Aggressive=red)

Middle section: 
- AUM formatted as ₹X.XXL or ₹X.XXCr
- Last review date — show "X days ago" or "Never"
- Compliance score as a small progress bar with percentage

Bottom section:
- Status indicator dot — green if complianceScore > 80 and actionItems.length === 0, amber if actionItems.length > 0 and complianceScore > 60, red otherwise
- Action item count: "X items need attention" if actionItems.length > 0, else "All good"

Card should have a subtle left border color matching the status (green/amber/red).

Prompt 3.4 — ClientVault.tsx
Create src/components/ClientVault.tsx

Props: { client: Client, accessToken: string, onBack: () => void }

On mount: fetch all documents for client.containerId using listDocuments from ../services/containerService

State: documents array, activeTab ('documents' | 'timeline' | 'advice' | 'compliance'), loading boolean

Documents tab:
- Group documents by documentType field from listItem fields
- Each document shows: file name, documentType badge, institution, currentValue formatted as ₹, maturityDate, a coloured flag indicator if flags field is non-empty
- Clicking document opens a right side panel showing all extracted metadata fields

Timeline tab:
- Sort all documents by maturityDate and nextActionDate
- Show as vertical timeline: date on left, event description on right
- Highlight events within next 30 days in amber

Advice tab:
- Fetch SharePoint List items from /v1.0/sites/{siteId}/lists/AdviceLog/items where ClientId equals client.id
- Show as table: Date, Recommendation, Products, Rationale

Compliance tab:
- Checklist showing: KYC document present (yes/no), Risk profile signed (yes/no), Advisory agreement present (yes/no), AI disclosure given (yes/no), Review within 12 months (yes/no)
- Derive each from documents array document types
- Overall score = (items complete / 5) * 100

Back button at top calls onBack prop.

Prompt 3.5 — Dashboard.tsx
Create src/pages/Dashboard.tsx

Props: { accessToken: string }

Import useClients from ../context/ClientContext
Import ClientCard from ../components/ClientCard
Import listContainers from ../services/containerService

On mount:
- Call listContainers(accessToken) to get all containers
- For each container fetch documents with listDocuments
- Build Client objects from container metadata and document fields
- Calculate aum as sum of all currentValue fields across documents
- Calculate complianceScore based on document types present
- Build actionItems from documents where nextActionDate is within 30 days or flags field is non-empty
- Set clients in context

UI layout:

Stats row (4 cards):
- Total Clients: clients.length
- Total AUM: sum of all client aum formatted as ₹Cr
- Action Items Today: sum of all actionItems lengths
- Avg Compliance: average complianceScore across all clients with % sign

Action items panel:
- List all actionItems across all clients
- Show: client name, action description, due date, urgency badge
- Sort by date ascending

Client grid:
- Search input to filter clients by name
- Risk profile filter buttons: All, Conservative, Moderate, Aggressive
- Render ClientCard for each filtered client
- onClick sets selectedClient in context and navigates to Clients tab

Recent inbox feed:
- Show last 5 documents processed (store in localStorage key 'recentDocs')
- Each shows: file name, client name, time ago, document type badge

PHASE 4 — Compliance + Advice Log + Polish
Prompt 4.1 — adviceLogService.ts
Create src/services/adviceLogService.ts

Read VITE_SHAREPOINT_SITE_ID from import.meta.env

Export async function logAdvice(
  accessToken: string,
  clientId: string,
  clientName: string,
  recommendation: string,
  products: string,
  rationale: string
)
- POST https://graph.microsoft.com/v1.0/sites/{VITE_SHAREPOINT_SITE_ID}/lists/AdviceLog/items
- Headers: Authorization Bearer {accessToken}, Content-Type application/json
- Body: { fields: { ClientId: clientId, ClientName: clientName, Date: new Date().toISOString(), Recommendation: recommendation, Products: products, Rationale: rationale } }
- Return created item

Export async function getAdviceHistory(accessToken: string, clientId: string)
- GET https://graph.microsoft.com/v1.0/sites/{VITE_SHAREPOINT_SITE_ID}/lists/AdviceLog/items?$filter=fields/ClientId eq '{clientId}'&$expand=fields
- Return data.value array

Prompt 4.2 — CompliancePage.tsx
Create src/pages/CompliancePage.tsx

Props: { accessToken: string }

Import useClients from ../context/ClientContext

UI sections:

Overall score ring: large circular progress showing average compliance score across all clients

Summary stats row: Fully compliant clients count, Clients needing attention count, Missing documents count, Overdue reviews count

Client compliance table with columns:
- Client name
- KYC (green tick or red X)
- Risk Profile (green tick or red X)
- Agreement (green tick or red X)
- AI Disclosure (green tick or red X)
- Last Review (date or Never in red)
- Advice Count (number)
- Overall score badge

Export button: generates and downloads CSV with all columns using browser Blob API — filename AdviceLog-export-{date}.csv

Missing items panel: list clients where any compliance item is false, with quick action links

Filter: show All / Non-compliant only toggle

Prompt 4.3 — ClientOnboarding.tsx
Create src/components/ClientOnboarding.tsx

Props: { accessToken: string, onComplete: (client: Client) => void }

Multi-step form — use step state (1 through 5):

Step 1 — Basic details:
Fields: Full name, PAN number, Email, Phone, Date of birth, City
Validation: PAN must match [A-Z]{5}[0-9]{4}[A-Z]{1}

Step 2 — Risk profiling:
5 questions each with 3 options (Conservative/Moderate/Aggressive weighting):
Q1: Investment horizon (less than 3 years / 3-7 years / more than 7 years)
Q2: Reaction to 20% portfolio drop (sell all / hold / buy more)
Q3: Primary goal (capital preservation / balanced growth / maximum growth)
Q4: Monthly income stability (variable / mostly stable / very stable)
Q5: Prior investment experience (none / some / experienced)
Calculate riskProfile from weighted average of answers

Step 3 — Document upload:
react-dropzone accepting pdf only
Labels: KYC Document, Address Proof, Income Proof, PAN Card
Each document uploads via uploadDocument to a temporary container

Step 4 — Agreement generation:
Show pre-filled advisory agreement text including: client name, PAN, risk profile, fee structure, AI usage disclosure statement
Download as text button
Checkbox: Client has signed the agreement

Step 5 — Container creation:
Call createClientContainer(accessToken, clientName, generatedClientId)
Show progress: Creating vault... Uploading documents... Setting up compliance...
On complete call onComplete with new Client object

Progress bar at top showing current step out of 5.
Show Back and Next buttons. Next disabled if current step validation fails.

Prompt 4.4 — Final wiring (connect all pages in App.tsx)
Update src/App.tsx to replace all placeholder tab divs with real components.

Import and render:
- activeTab === 'dashboard' → <Dashboard accessToken={accessToken} />
- activeTab === 'clients' → if selectedClient show <ClientVault client={selectedClient} accessToken={accessToken} onBack={() => setSelectedClient(null)} /> else show client grid with <ClientOnboarding> button
- activeTab === 'inbox' → <InboxPanel accessToken={accessToken} onDocumentFound={handleDocumentFound} />
- activeTab === 'ask' → <AskPage accessToken={accessToken} containers={containers} />
- activeTab === 'compliance' → <CompliancePage accessToken={accessToken} />

Add handleDocumentFound function:
- Find container matching document's extracted clientName (from metadata) in containers list
- If found call processDocument(accessToken, containerId, doc)
- Update recentDocs in localStorage
- Show toast notification: "Document processed — {fileName} → {clientName}"

Add useEffect on login to:
- Get access token using getAccessToken
- Store in state
- Call listContainers to populate containers state
- Set clients in ClientContext


GAP-FIXER PROMPTS (Paste in this exact order after original prompts)

Gap Fixer 1 — Wire InboxPanel to documentProcessor
Paste this after Prompt 2.2
Update src/components/InboxPanel.tsx to fully wire document 
processing end-to-end.

Add these imports:
- processDocument from ../services/documentProcessor
- listContainers from ../services/containerService

Add new prop to component: containers: Array<{id: string, description: string}>

Add state:
- processingQueue: array of objects { 
    fileName: string, 
    sender: string, 
    receivedAt: string, 
    status: 'Extracting' | 'Uploading' | 'Saved' | 'No Match' | 'Error',
    clientName: string,
    errorMessage: string
  }

Replace the existing onDocumentFound call with this full pipeline function 
called handleIncomingDocument(doc):

Step 1: Add doc to processingQueue with status 'Extracting'

Step 2: Import extractDocumentMetadata from ../services/extractionService.
Call extractDocumentMetadata(doc.fileBase64, doc.fileName, doc.sender).
Get metadata back.

Step 3: If metadata is null set status 'Error' with errorMessage 
'GPT-4o could not read this document'. Stop.

Step 4: Update that queue item clientName to metadata.clientName.
Set status 'Uploading'.

Step 5: Find matching container from containers prop where 
container.description.toLowerCase() includes 
metadata.clientName.toLowerCase() OR 
metadata.clientName.toLowerCase() includes 
container.description.toLowerCase()

Step 6: If no container found set status 'No Match' with errorMessage
'Client not found — create client first in Clients tab'. Stop.

Step 7: Call processDocument(accessToken, matchedContainer.id, doc).
On success set status 'Saved'.
On error set status 'Error'.

Step 8: Call the original onDocumentFound(doc) prop so parent 
App.tsx can update recent docs.

Show processingQueue in the UI as a live feed. Each item shows:
- fileName (truncated to 30 chars)
- clientName or 'Identifying...' while extracting
- status badge with colour: Extracting=blue, Uploading=purple, 
  Saved=green, No Match=amber, Error=red
- time ago from receivedAt
- errorMessage below if status is Error or No Match

Gap Fixer 2 — Fix Dashboard client building logic
Paste this after Prompt 3.5
Update src/pages/Dashboard.tsx — replace the onMount data loading 
logic with this complete implementation.

Import these at the top:
- listContainers, listDocuments from ../services/containerService
- useClients from ../context/ClientContext

The loadAllClients async function should:

Step 1: Call listContainers(accessToken) — get all containers.
If empty, setClients([]) and return.

Step 2: For each container, call listDocuments(accessToken, container.id).
Handle errors per container — if one fails continue to next.

Step 3: For each container build a Client object:

id: container.id
name: container.description
containerId: container.id
email: ''
phone: ''
pan: ''

aum: documents.reduce — for each doc parse 
parseFloat(doc.fields?.currentValue || '0') — sum all. 
Format as number.

riskProfile: find the most frequent value of doc.fields?.riskLevel 
across all docs. Default to 'Moderate' if not found.

lastReviewDate: find the most recent doc.fields?.processedAt 
across all docs. Return as ISO string or null.

complianceScore: check if any doc has documentType === 'KYC Document' 
(20 points), any doc has documentType === 'Risk Profile' (20 points), 
any doc has documentType === 'Advisory Agreement' (20 points), 
lastReviewDate is within last 12 months (20 points), 
documents.length > 3 (20 points). Total out of 100.

actionItems: filter documents where:
  - fields.nextActionDate exists AND 
    new Date(fields.nextActionDate) <= new Date(Date.now() + 30*24*60*60*1000)
  - OR fields.flags exists AND JSON.parse(fields.flags || '[]').length > 0
Map each to string: fields.nextActionDescription || 
  'Document requires attention: ' + doc.name

Step 4: setClients(allClients) in context.
setLoading(false).

Call loadAllClients in useEffect when accessToken is available.
Show loading spinner while loading is true.
Show "No clients yet — add your first client" if clients is empty 
after loading.

Gap Fixer 3 — Fix AskPage document content for GPT-4o
Paste this after Prompt 3.2
Update src/pages/AskPage.tsx — replace the document context 
building logic inside onSubmit with this complete implementation.

When building the documents array for askQuestion:

For each container in props.containers:
  Call GET https://graph.microsoft.com/v1.0/storage/fileStorage/
  containers/{container.id}/drive/root/children?$expand=listItem
  with Authorization Bearer {accessToken} header.
  
  For each file in the response value array:
    const fields = file.listItem?.fields || {}
    
    Build content string — join all of these with ' | ':
    - 'Client: ' + (fields.clientName || container.description || 'Unknown')
    - 'Doc Type: ' + (fields.documentType || 'Document')
    - 'Asset Class: ' + (fields.assetClass || 'Unknown')
    - 'Institution: ' + (fields.institution || 'Unknown')
    - 'Invested: ₹' + (fields.investedAmount || '0')
    - 'Current Value: ₹' + (fields.currentValue || '0')
    - 'Maturity: ' + (fields.maturityDate || 'N/A')
    - 'Next Action: ' + (fields.nextActionDescription || 'None')
    - 'Risk Level: ' + (fields.riskLevel || 'Unknown')
    - 'Flags: ' + (fields.flags ? 
        JSON.parse(fields.flags).join(', ') : 'None')
    
    Push to documents array:
    {
      name: file.name,
      clientName: fields.clientName || container.description,
      documentType: fields.documentType || 'Document',
      content: content
    }

After building all documents call askQuestion(question, documents).

Also extract citations from the answer:
Parse the answer text for [Document N] patterns.
For each citation number found, look up documents[N-1] and show
a citation pill below the answer showing: 
clientName + ' — ' + documentType + ' — ' + name
Clicking a pill copies the document name to clipboard.

Gap Fixer 4 — Fix App.tsx final wiring
Paste this after Prompt 4.4
Update src/App.tsx with complete end-to-end wiring.

Add these imports:
- listContainers from ./services/containerService
- getAccessToken from ./services/graphClient
- loginRequest from ./config/authConfig
- useMsal from @azure/msal-react
- useClients from ./context/ClientContext

Inside AppContent component add state:
- accessToken: string ('')
- containers: array ([])
- recentDocs: array ([])
- toast: string or null (null)

Add useEffect that runs when accounts.length > 0:
  async function init() {
    const token = await getAccessToken(instance, loginRequest)
    setAccessToken(token)
    const containerList = await listContainers(token)
    setContainers(containerList)
  }
  init()

Add handleDocumentFound function:
  async function handleDocumentFound(doc) {
    const newRecent = {
      fileName: doc.fileName,
      receivedAt: doc.receivedAt,
      sender: doc.sender
    }
    setRecentDocs(prev => [newRecent, ...prev].slice(0, 10))
    setToast('Document received: ' + doc.fileName)
    setTimeout(() => setToast(null), 4000)
  }

Add toast notification UI:
  If toast is not null show a fixed-position div at bottom-right:
  green background, white text, showing toast string.
  Auto-dismisses after 4 seconds.

Pass props correctly to each page:
- Dashboard: accessToken={accessToken}
- InboxPanel: accessToken={accessToken} containers={containers} 
    onDocumentFound={handleDocumentFound}
- AskPage: accessToken={accessToken} containers={containers}
- CompliancePage: accessToken={accessToken}
- ClientVault (when selectedClient): 
    client={selectedClient} accessToken={accessToken} 
    onBack={() => setSelectedClient(null)}
- ClientOnboarding: accessToken={accessToken} 
    onComplete={(newClient) => {
      setClients(prev => [...prev, newClient])
      setContainers(prev => [...prev, 
        {id: newClient.containerId, description: newClient.name}])
      setActiveTab('clients')
    }}

Wrap everything in ClientProvider from ./context/ClientContext.

Gap Fixer 5 — Demo data seed script (run once before demo)
Paste this as a new file, run it once to populate test data
Create src/scripts/seedDemoData.ts

This script creates 5 demo clients with realistic data for the demo.
It should be called once manually from a button in the app 
(add a hidden "Seed Demo Data" button in Dashboard only visible 
when clients.length === 0).

Import: createClientContainer, uploadDocument, updateDocumentMetadata
from ../services/containerService

Import: accessToken from props

const demoClients = [
  {
    name: "Rajesh Kumar",
    riskProfile: "Aggressive",
    documents: [
      {
        fileName: "Rajesh_Zerodha_Feb2026.pdf",
        metadata: {
          clientName: "Rajesh Kumar",
          documentType: "Demat Statement",
          assetClass: "Equity",
          investedAmount: "850000",
          currentValue: "1240000",
          maturityDate: null,
          nextActionDate: null,
          nextActionDescription: null,
          riskLevel: "Aggressive",
          institution: "Zerodha",
          flags: JSON.stringify(["Portfolio up 46% — review recommended"])
        }
      },
      {
        fileName: "Rajesh_RiskProfile_2025.pdf",
        metadata: {
          clientName: "Rajesh Kumar",
          documentType: "Risk Profile",
          assetClass: "Mixed",
          investedAmount: null,
          currentValue: null,
          maturityDate: null,
          nextActionDate: "2026-04-01",
          nextActionDescription: "Annual risk profile review due",
          riskLevel: "Aggressive",
          institution: null,
          flags: JSON.stringify([])
        }
      }
    ]
  },
  {
    name: "Priya Shah",
    riskProfile: "Conservative",
    documents: [
      {
        fileName: "Priya_HDFC_FD_Receipt.pdf",
        metadata: {
          clientName: "Priya Shah",
          documentType: "FD Receipt",
          assetClass: "Debt",
          investedAmount: "500000",
          currentValue: "538000",
          maturityDate: "2026-03-28",
          nextActionDate: "2026-03-21",
          nextActionDescription: "FD maturing in 7 days — discuss renewal",
          riskLevel: "Conservative",
          institution: "HDFC Bank",
          flags: JSON.stringify(["FD maturing soon — action required"])
        }
      },
      {
        fileName: "Priya_KYC_2024.pdf",
        metadata: {
          clientName: "Priya Shah",
          documentType: "KYC Document",
          assetClass: "Unknown",
          investedAmount: null,
          currentValue: null,
          maturityDate: null,
          nextActionDate: null,
          nextActionDescription: null,
          riskLevel: "Conservative",
          institution: null,
          flags: JSON.stringify([])
        }
      }
    ]
  },
  {
    name: "Anand Mehta",
    riskProfile: "Moderate",
    documents: [
      {
        fileName: "Anand_CAMS_Statement_Feb2026.pdf",
        metadata: {
          clientName: "Anand Mehta",
          documentType: "Investment Statement",
          assetClass: "Mixed",
          investedAmount: "1200000",
          currentValue: "1380000",
          maturityDate: null,
          nextActionDate: "2026-04-15",
          nextActionDescription: "SIP mandate renewal due",
          riskLevel: "Moderate",
          institution: "CAMS",
          flags: JSON.stringify(["SIP mandate expiring next month"])
        }
      }
    ]
  },
  {
    name: "Sunita Rao",
    riskProfile: "Conservative",
    documents: [
      {
        fileName: "Sunita_NPS_Statement.pdf",
        metadata: {
          clientName: "Sunita Rao",
          documentType: "NPS Statement",
          assetClass: "Mixed",
          investedAmount: "680000",
          currentValue: "742000",
          maturityDate: null,
          nextActionDate: null,
          nextActionDescription: null,
          riskLevel: "Conservative",
          institution: "NPS Trust",
          flags: JSON.stringify(["Portfolio is 65% equity — misaligned with Conservative profile"])
        }
      },
      {
        fileName: "Sunita_Advisory_Agreement.pdf",
        metadata: {
          clientName: "Sunita Rao",
          documentType: "Advisory Agreement",
          assetClass: "Unknown",
          investedAmount: null,
          currentValue: null,
          maturityDate: null,
          nextActionDate: "2026-09-01",
          nextActionDescription: "Agreement renewal due",
          riskLevel: "Conservative",
          institution: null,
          flags: JSON.stringify([])
        }
      }
    ]
  },
  {
    name: "Vikram Nair",
    riskProfile: "Aggressive",
    documents: [
      {
        fileName: "Vikram_Groww_Portfolio.pdf",
        metadata: {
          clientName: "Vikram Nair",
          documentType: "Investment Statement",
          assetClass: "Equity",
          investedAmount: "2000000",
          currentValue: "2890000",
          maturityDate: null,
          nextActionDate: null,
          nextActionDescription: null,
          riskLevel: "Aggressive",
          institution: "Groww",
          flags: JSON.stringify(["Review large equity position"])
        }
      }
    ]
  }
]

Export async function seedDemoData(accessToken: string):
For each demoClient:
  1. Call createClientContainer(accessToken, demoClient.name, 
     'demo-' + Date.now() + Math.random())
  2. Get containerId from result.id
  3. For each document in demoClient.documents:
     a. Create a minimal PDF-like blob (just text content as 
        Uint8Array encoded UTF-8) as placeholder
     b. Convert to base64
     c. Call uploadDocument(accessToken, containerId, 
        doc.fileName, base64content)
     d. Get fileId from result.id
     e. Call updateDocumentMetadata(accessToken, containerId, 
        fileId, doc.metadata)
  4. Log: 'Created client: ' + demoClient.name

Return count of clients created.