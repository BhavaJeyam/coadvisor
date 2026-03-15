import { extractDocumentMetadata } from "./extractionService";
import { uploadDocument, updateDocumentMetadata, getContainerDriveId } from "./containerService";

function base64ToBlob(base64: string): Blob {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return new Blob([bytes], { type: "application/octet-stream" });
}

export async function processDocument(
  accessToken: string,
  containerId: string,
  doc: {
    fileName: string;
    fileBase64: string;
    sender: string;
    receivedAt: string;
  }
): Promise<{ success: boolean; metadata: any; fileId: string }> {
  try {
    const driveId = await getContainerDriveId(accessToken, containerId, 1);
    const blob = base64ToBlob(doc.fileBase64);
    const uploadResult = await uploadDocument(
      accessToken,
      driveId,
      doc.fileName,
      blob
    );
    const fileId = uploadResult.id;

    const metadata = await extractDocumentMetadata(
      doc.fileBase64,
      doc.fileName,
      doc.sender
    );

    if (metadata) {
      await updateDocumentMetadata(accessToken, driveId, fileId, {
        clientName: metadata.clientName,
        documentType: metadata.documentType,
        assetClass: metadata.assetClass,
        investedAmount: metadata.investedAmount?.toString() || "",
        currentValue: metadata.currentValue?.toString() || "",
        maturityDate: metadata.maturityDate || "",
        nextActionDate: metadata.nextActionDate || "",
        nextActionDescription: metadata.nextActionDescription || "",
        riskLevel: metadata.riskLevel,
        institution: metadata.institution || "",
        flags: JSON.stringify(metadata.flags || []),
        processedAt: new Date().toISOString(),
        senderEmail: doc.sender,
      });
    }

    return { success: true, metadata, fileId };
  } catch (error) {
    console.error("[processDocument] Error:", error);
    return { success: false, metadata: null, fileId: "" };
  }
}
