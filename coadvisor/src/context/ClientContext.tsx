import { createContext, useContext, useState, useCallback } from "react";
import type { ReactNode } from "react";

export interface Client {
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
  actionItems: string[];
}

interface ClientContextType {
  clients: Client[];
  setClients: React.Dispatch<React.SetStateAction<Client[]>>;
  selectedClient: Client | null;
  setSelectedClient: React.Dispatch<React.SetStateAction<Client | null>>;
  accessToken: string;
  setAccessToken: React.Dispatch<React.SetStateAction<string>>;
  showToast: (msg: string, type?: "success" | "error" | "info") => void;
  toast: { message: string; type: "success" | "error" | "info" } | null;
}

const ClientContext = createContext<ClientContextType | undefined>(undefined);

export function ClientProvider({ children }: { children: ReactNode }) {
  const [clients, setClients] = useState<Client[]>([]);
  const [selectedClient, setSelectedClient] = useState<Client | null>(null);
  const [accessToken, setAccessToken] = useState<string>("");
  const [toast, setToast] = useState<{ message: string; type: "success" | "error" | "info" } | null>(null);

  const showToast = useCallback((msg: string, type: "success" | "error" | "info" = "success") => {
    setToast({ message: msg, type });
    setTimeout(() => setToast(null), 4000);
  }, []);

  return (
    <ClientContext.Provider
      value={{
        clients,
        setClients,
        selectedClient,
        setSelectedClient,
        accessToken,
        setAccessToken,
        showToast,
        toast,
      }}
    >
      {children}
    </ClientContext.Provider>
  );
}

export function useClients() {
  const context = useContext(ClientContext);
  if (!context) {
    throw new Error("useClients must be used within a ClientProvider");
  }
  return context;
}
