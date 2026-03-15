import { useState, useEffect, useCallback } from "react";
import {
  MsalProvider,
  AuthenticatedTemplate,
  UnauthenticatedTemplate,
  useMsal,
} from "@azure/msal-react";
import type { IPublicClientApplication } from "@azure/msal-browser";
import { loginRequest } from "./config/authConfig";
import { ClientProvider, useClients } from "./context/ClientContext";
import { getAccessToken } from "./services/graphClient";
import { listContainers } from "./services/containerService";
import { deleteClientFromSharePoint } from "./services/clientListService";

import Dashboard from "./pages/Dashboard";
import AskPage from "./pages/AskPage";
import CompliancePage from "./pages/CompliancePage";
import InboxPanel from "./components/InboxPanel";
import ClientVault from "./components/ClientVault";
import ClientOnboarding from "./components/ClientOnboarding";
import ClientCard from "./components/ClientCard";
import type { Client } from "./context/ClientContext";
import "./App.css";

const navItems = [
  { key: "dashboard", label: "Dashboard", icon: "📊" },
  { key: "clients", label: "Clients", icon: "👥" },
  { key: "inbox", label: "Inbox", icon: "📥" },
  { key: "ask", label: "Ask AI", icon: "🤖" },
  { key: "compliance", label: "Compliance", icon: "✅" },
];

function Sidebar({
  activeTab,
  setActiveTab,
}: {
  activeTab: string;
  setActiveTab: (tab: string) => void;
}) {
  return (
    <aside className="w-56 bg-slate-800 flex flex-col min-h-screen shrink-0">
      {/* Logo */}
      <div className="flex items-center gap-2.5 px-5 py-4 border-b border-slate-700">
        <svg width="26" height="26" viewBox="0 0 100 100" fill="none" xmlns="http://www.w3.org/2000/svg">
          <path d="M50 8 L88 28 V60 C88 82 50 95 50 95 C50 95 12 82 12 60 V28 Z" stroke="white" strokeWidth="3" fill="none"/>
          <text x="50" y="58" textAnchor="middle" fontFamily="Arial" fontSize="28" fontWeight="bold" fill="white">AI</text>
        </svg>
        <span className="text-base font-bold text-white tracking-tight">AI Co-Advisor</span>
      </div>

      {/* Nav links */}
      <nav className="flex-1 px-3 py-4 space-y-1">
        {navItems.map((item) => (
          <button
            key={item.key}
            onClick={() => setActiveTab(item.key)}
            className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium transition ${
              activeTab === item.key
                ? "bg-slate-700 text-white"
                : "text-slate-400 hover:text-white hover:bg-slate-700/50"
            }`}
          >
            <span className="text-base">{item.icon}</span>
            {item.label}
          </button>
        ))}
      </nav>

      {/* Bottom user section */}
      <div className="px-4 py-4 border-t border-slate-700">
        <AuthenticatedTemplate>
          <div className="flex flex-col gap-1">
            <UserInfo />
          </div>
        </AuthenticatedTemplate>
        <UnauthenticatedTemplate>
          <SignInButton />
        </UnauthenticatedTemplate>
      </div>
    </aside>
  );
}

function UserInfo() {
  const { instance, accounts } = useMsal();
  const activeAccount = accounts[0];
  return (
    <>
      <span className="text-xs text-slate-300 truncate">
        {activeAccount?.name ?? activeAccount?.username}
      </span>
      <button
        className="text-xs text-slate-500 hover:text-white transition text-left"
        onClick={() => instance.logoutRedirect()}
      >
        Sign out
      </button>
    </>
  );
}

function SignInButton() {
  const { instance } = useMsal();
  return (
    <button
      className="w-full bg-white text-slate-800 px-3 py-2 rounded-lg text-sm font-semibold hover:bg-slate-100 transition"
      onClick={() => instance.loginRedirect(loginRequest)}
    >
      Sign in
    </button>
  );
}

function AppContent() {
  const { instance, accounts } = useMsal();
  const {
    clients,
    setClients,
    selectedClient,
    setSelectedClient,
    accessToken,
    setAccessToken,
  } = useClients();

  const [activeTab, setActiveTab] = useState("dashboard");
  const [containers, setContainers] = useState<any[]>([]);
  const [showOnboarding, setShowOnboarding] = useState(false);
  const [tokenLoading, setTokenLoading] = useState(accounts.length > 0 && !accessToken);

  const { showToast, toast } = useClients();

  // Acquire token on login
  useEffect(() => {
    if (accounts.length === 0) {
      setAccessToken("");
      setTokenLoading(false);
      return;
    }
    setTokenLoading(true);
    getAccessToken(instance, { ...loginRequest, account: accounts[0] })
      .then((token) => {
        setAccessToken(token);
        return listContainers(token);
      })
      .then((c) => setContainers(c || []))
      .catch(() => setAccessToken(""))
      .finally(() => setTokenLoading(false));
  }, [instance, accounts, setAccessToken]);

  const handleDocumentFound = useCallback(
    (doc: any) => {
      // Processing now happens inside InboxPanel (GF1)
      // Here we just update recentDocs and show toast
      const recentDocs = JSON.parse(
        localStorage.getItem("recentDocs") || "[]"
      );
      recentDocs.unshift({
        fileName: doc.fileName,
        clientName: doc.sender || "Unknown",
        documentType: "Document",
        processedAt: new Date().toISOString(),
      });
      localStorage.setItem(
        "recentDocs",
        JSON.stringify(recentDocs.slice(0, 20))
      );
      showToast(`Document received: ${doc.fileName}`);
    },
    [showToast]
  );

  const handleOnboardingComplete = useCallback(
    (client: Client) => {
      setClients((prev) => [...prev, client]);
      setContainers((prev) => [
        ...prev,
        { id: client.containerId, description: client.name },
      ]);
      setShowOnboarding(false);
      setActiveTab("clients");
      showToast(`Client ${client.name} onboarded successfully`);
    },
    [setClients, showToast]
  );

  const handleDeleteClient = useCallback(
    async (clientId: string) => {
      try {
        const ok = await deleteClientFromSharePoint(accessToken, clientId);
        if (ok) {
          setClients((prev) => prev.filter((c) => c.id !== clientId));
          setSelectedClient(null);
          showToast("Client deleted successfully");
        } else {
          showToast("Failed to delete client", "error");
        }
      } catch {
        showToast("Error deleting client", "error");
      }
    },
    [accessToken, setClients, setSelectedClient, showToast]
  );

  const isSignedIn = accounts.length > 0;

  return (
    <div className="flex min-h-screen bg-white">
      {isSignedIn && !tokenLoading && (
        <Sidebar activeTab={activeTab} setActiveTab={setActiveTab} />
      )}

      <main className="flex-1 overflow-auto">
        {/* Toast notification */}
        {toast && (
          <div className={`fixed top-4 right-6 px-4 py-2 rounded shadow-lg text-sm z-50 text-white ${
            toast.type === "error" ? "bg-red-600" : toast.type === "info" ? "bg-blue-600" : "bg-green-600"
          }`}>
            {toast.message}
          </div>
        )}

        {!isSignedIn ? (
          <div className="flex flex-col items-center justify-center min-h-screen text-center bg-slate-50">
          <div className="bg-white rounded-2xl shadow-md border border-slate-200 px-12 py-10 max-w-lg">
            <div className="w-14 h-14 bg-slate-800 rounded-xl flex items-center justify-center mx-auto mb-6">
              <span className="text-xl text-white font-bold">AI</span>
            </div>
            <h1 className="text-3xl font-bold text-slate-800 mb-3">
              AI Co-Advisor
            </h1>
            <p className="text-slate-500 mb-8 text-base">
              Document Intelligence for Financial Advisors
            </p>
            <button
              className="bg-blue-600 text-white px-8 py-3 rounded-lg hover:bg-blue-700 transition font-semibold text-base"
              onClick={() => instance.loginRedirect(loginRequest)}
            >
              Sign in with Microsoft
            </button>
            <p className="text-xs text-slate-400 mt-6">Powered by SharePoint Embedded + Azure OpenAI</p>
          </div>
        </div>
      ) : tokenLoading ? (
        <div className="flex flex-col items-center justify-center min-h-screen text-center">
          <div className="w-8 h-8 border-3 border-slate-300 border-t-slate-700 rounded-full animate-spin mb-4"></div>
          <p className="text-slate-500 text-sm">Signing you in...</p>
        </div>
      ) : (
        <>
          {activeTab === "dashboard" && (
            <Dashboard accessToken={accessToken} />
          )}

          {activeTab === "clients" && (
            <>
              {showOnboarding ? (
                <ClientOnboarding
                  accessToken={accessToken}
                  onComplete={handleOnboardingComplete}
                />
              ) : selectedClient ? (
                <ClientVault
                  client={selectedClient}
                  accessToken={accessToken}
                  onBack={() => setSelectedClient(null)}
                  onDelete={handleDeleteClient}
                />
              ) : (
                <div className="p-6 max-w-7xl mx-auto">
                  <div className="flex items-center justify-between mb-6">
                    <h2 className="text-2xl font-bold">Clients</h2>
                    <button
                      onClick={() => setShowOnboarding(true)}
                      className="bg-blue-600 text-white px-4 py-2 rounded text-sm hover:bg-blue-700"
                    >
                      + New Client
                    </button>
                  </div>
                  <div className="grid grid-cols-3 gap-4">
                    {clients.map((client) => (
                      <ClientCard
                        key={client.id}
                        client={client}
                        onClick={() => setSelectedClient(client)}
                      />
                    ))}
                    {clients.length === 0 && (
                      <p className="text-gray-400 col-span-3 text-sm">
                        No clients yet. Click "+ New Client" to onboard one.
                      </p>
                    )}
                  </div>
                </div>
              )}
            </>
          )}

          {activeTab === "inbox" && (
            <InboxPanel
              accessToken={accessToken}
              containers={containers}
              onDocumentFound={handleDocumentFound}
            />
          )}

          {activeTab === "ask" && (
            <AskPage accessToken={accessToken} containers={containers} />
          )}

          {activeTab === "compliance" && (
            <CompliancePage accessToken={accessToken} />
          )}
        </>
      )}
      </main>
    </div>
  );
}

function App({ msalInstance }: { msalInstance: IPublicClientApplication }) {
  return (
    <MsalProvider instance={msalInstance}>
      <ClientProvider>
        <AppContent />
      </ClientProvider>
    </MsalProvider>
  );
}

export default App;
