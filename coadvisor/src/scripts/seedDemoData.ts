import {
  createClientContainer,
  uploadDocument,
  updateDocumentMetadata,
} from "../services/containerService";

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
          maturityDate: "",
          nextActionDate: "",
          nextActionDescription: "",
          riskLevel: "Aggressive",
          institution: "Zerodha",
          flags: JSON.stringify(["Portfolio up 46% — review recommended"]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
      {
        fileName: "Rajesh_RiskProfile_2025.pdf",
        metadata: {
          clientName: "Rajesh Kumar",
          documentType: "Risk Profile",
          assetClass: "Mixed",
          investedAmount: "",
          currentValue: "",
          maturityDate: "",
          nextActionDate: "2026-04-01",
          nextActionDescription: "Annual risk profile review due",
          riskLevel: "Aggressive",
          institution: "",
          flags: JSON.stringify([]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
    ],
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
          flags: JSON.stringify(["FD maturing soon — action required"]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
      {
        fileName: "Priya_KYC_2024.pdf",
        metadata: {
          clientName: "Priya Shah",
          documentType: "KYC Document",
          assetClass: "Unknown",
          investedAmount: "",
          currentValue: "",
          maturityDate: "",
          nextActionDate: "",
          nextActionDescription: "",
          riskLevel: "Conservative",
          institution: "",
          flags: JSON.stringify([]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
    ],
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
          maturityDate: "",
          nextActionDate: "2026-04-15",
          nextActionDescription: "SIP mandate renewal due",
          riskLevel: "Moderate",
          institution: "CAMS",
          flags: JSON.stringify(["SIP mandate expiring next month"]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
    ],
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
          maturityDate: "",
          nextActionDate: "",
          nextActionDescription: "",
          riskLevel: "Conservative",
          institution: "NPS Trust",
          flags: JSON.stringify([
            "Portfolio is 65% equity — misaligned with Conservative profile",
          ]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
      {
        fileName: "Sunita_Advisory_Agreement.pdf",
        metadata: {
          clientName: "Sunita Rao",
          documentType: "Advisory Agreement",
          assetClass: "Unknown",
          investedAmount: "",
          currentValue: "",
          maturityDate: "",
          nextActionDate: "2026-09-01",
          nextActionDescription: "Agreement renewal due",
          riskLevel: "Conservative",
          institution: "",
          flags: JSON.stringify([]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
    ],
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
          maturityDate: "",
          nextActionDate: "",
          nextActionDescription: "",
          riskLevel: "Aggressive",
          institution: "Groww",
          flags: JSON.stringify(["Review large equity position"]),
          processedAt: new Date().toISOString(),
          senderEmail: "demo@seed",
        },
      },
    ],
  },
];

export async function seedDemoData(
  accessToken: string
): Promise<number> {
  let created = 0;

  for (const client of demoClients) {
    try {
      const container = await createClientContainer(
        accessToken,
        client.name,
        "demo-" + Date.now() + "-" + Math.random().toString(36).slice(2, 8)
      );
      const driveId = container.driveId;

      for (const doc of client.documents) {
        const placeholderContent = `Placeholder document: ${doc.fileName}\nClient: ${client.name}\nType: ${doc.metadata.documentType}`;
        const blob = new Blob([placeholderContent], { type: "application/octet-stream" });

        const uploaded = await uploadDocument(
          accessToken,
          driveId,
          doc.fileName,
          blob
        );

        await updateDocumentMetadata(
          accessToken,
          driveId,
          uploaded.id,
          doc.metadata
        );
      }

      console.log("Created client:", client.name);
      created++;
    } catch (err) {
      console.error("Failed to seed client:", client.name, err);
    }
  }

  return created;
}
