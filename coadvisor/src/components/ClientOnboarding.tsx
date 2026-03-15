import { useState, useCallback } from "react";
import { useDropzone } from "react-dropzone";
import { createClientContainer, uploadDocument, listContainers, reuseContainer, setContainerCustomProperties } from "../services/containerService";
import { saveClientToSharePoint, loadClientsFromSharePoint } from "../services/clientListService";
import type { Client } from "../context/ClientContext";

interface ClientOnboardingProps {
  accessToken: string;
  onComplete: (client: Client) => void;
}

interface FormData {
  fullName: string;
  pan: string;
  email: string;
  phone: string;
  dob: string;
  city: string;
}

interface UploadedFile {
  label: string;
  file: File;
}

const PAN_REGEX = /^[A-Z]{5}[0-9]{4}[A-Z]{1}$/;

const riskQuestions = [
  {
    question: "What is your investment horizon?",
    options: [
      { label: "Less than 3 years", score: 1 },
      { label: "3–7 years", score: 2 },
      { label: "More than 7 years", score: 3 },
    ],
  },
  {
    question: "How would you react to a 20% portfolio drop?",
    options: [
      { label: "Sell all", score: 1 },
      { label: "Hold", score: 2 },
      { label: "Buy more", score: 3 },
    ],
  },
  {
    question: "What is your primary goal?",
    options: [
      { label: "Capital preservation", score: 1 },
      { label: "Balanced growth", score: 2 },
      { label: "Maximum growth", score: 3 },
    ],
  },
  {
    question: "How stable is your monthly income?",
    options: [
      { label: "Variable", score: 1 },
      { label: "Mostly stable", score: 2 },
      { label: "Very stable", score: 3 },
    ],
  },
  {
    question: "Prior investment experience?",
    options: [
      { label: "None", score: 1 },
      { label: "Some", score: 2 },
      { label: "Experienced", score: 3 },
    ],
  },
];

const docLabels = ["KYC Document", "Address Proof", "Income Proof", "PAN Card"];

export default function ClientOnboarding({
  accessToken,
  onComplete,
}: ClientOnboardingProps) {
  const [step, setStep] = useState(1);
  const [form, setForm] = useState<FormData>({
    fullName: "",
    pan: "",
    email: "",
    phone: "",
    dob: "",
    city: "",
  });
  const [riskAnswers, setRiskAnswers] = useState<number[]>(
    Array(riskQuestions.length).fill(0)
  );
  const [uploadedFiles, setUploadedFiles] = useState<UploadedFile[]>([]);
  const [currentDocLabel, setCurrentDocLabel] = useState(docLabels[0]);
  const [agreementSigned, setAgreementSigned] = useState(false);
  const [creating, setCreating] = useState(false);
  const [progress, setProgress] = useState("");

  const riskProfile = (() => {
    const avg =
      riskAnswers.reduce((s, v) => s + v, 0) / riskQuestions.length;
    if (avg <= 1.5) return "Conservative" as const;
    if (avg <= 2.5) return "Moderate" as const;
    return "Aggressive" as const;
  })();

  // Step 1 validation
  const step1Valid =
    form.fullName.trim() !== "" &&
    PAN_REGEX.test(form.pan) &&
    form.email.includes("@") &&
    form.phone.length >= 10;

  // Step 2 validation
  const step2Valid = riskAnswers.every((a) => a > 0);

  // Step 4 validation
  const step4Valid = agreementSigned;

  const canNext = () => {
    if (step === 1) return step1Valid;
    if (step === 2) return step2Valid;
    if (step === 3) return true;
    if (step === 4) return step4Valid;
    return false;
  };

  const onDrop = useCallback(
    (accepted: File[]) => {
      for (const file of accepted) {
        setUploadedFiles((prev) => [
          ...prev,
          { label: currentDocLabel, file },
        ]);
      }
    },
    [currentDocLabel]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: { "application/pdf": [".pdf"] },
  });

  const agreementText = `ADVISORY AGREEMENT

Client: ${form.fullName}
PAN: ${form.pan}
Risk Profile: ${riskProfile}

Fee Structure:
- Flat fee of ₹15,000 per annum for advisory services
- No commissions or trailing fees from product manufacturers

AI Usage Disclosure:
This advisory practice uses artificial intelligence tools to assist in document analysis, portfolio summarization, and compliance checking. All AI outputs are reviewed by a SEBI-registered investment adviser before being shared with the client. The AI does not make investment decisions autonomously.

By signing this agreement, the client acknowledges understanding of the fee structure, the advisory approach, and the use of AI-assisted tools in the advisory process.

Date: ${new Date().toLocaleDateString()}`;

  async function handleCreate() {
    setCreating(true);
    const clientId = `CL-${Date.now().toString(36).toUpperCase()}`;

    try {
      setProgress("Creating vault...");
      let container = await createClientContainer(
        accessToken,
        form.fullName,
        clientId
      );

      // If container limit reached, reuse an unassigned container
      if (container?.error?.code === "methodNotAllowed" && 
          container.error.message?.includes("No more than")) {
        console.warn("[Onboarding] Container limit reached, trying to reuse an existing one...");
        setProgress("Container limit reached. Reusing unused vault...");

        // Get all containers and all assigned containers from SharePoint
        const [allContainers, spClients] = await Promise.all([
          listContainers(accessToken),
          loadClientsFromSharePoint(accessToken),
        ]);
        const assignedIds = new Set(spClients.map((c: any) => c.containerId));
        const unassigned = allContainers.filter((c: any) => !assignedIds.has(c.id));

        if (unassigned.length > 0) {
          const reused = unassigned[0];
          console.log("[Onboarding] Reusing container:", reused.id, reused.displayName);
          setProgress(`Reusing vault ${reused.displayName}...`);
          container = await reuseContainer(
            accessToken,
            reused.id,
            `Client-${clientId}`,
            form.fullName
          );
        } else {
          setProgress("Error: All 5 container slots are assigned to clients. Delete a client first.");
          setCreating(false);
          return;
        }
      }

      if (!container || !container.id || !container.driveId) {
        console.error("[Onboarding] Container creation failed:", container);
        setProgress("Error: Could not create document vault. Check FileStorageContainer permissions.");
        setCreating(false);
        return;
      }

      setProgress("Uploading documents...");
      for (const uf of uploadedFiles) {
        await uploadDocument(
          accessToken,
          container.driveId,
          `${uf.label}-${uf.file.name}`,
          uf.file
        );
      }

      setProgress("Setting up compliance...");
      // Store client metadata as SPE container custom properties
      await setContainerCustomProperties(accessToken, container.id, {
        clientId: { value: clientId, isSearchable: true },
        riskProfile: { value: riskProfile, isSearchable: true },
        pan: { value: form.pan, isSearchable: true },
        onboardingDate: { value: new Date().toISOString(), isSearchable: false },
        advisorFee: { value: "15000", isSearchable: false },
      });

      const newClient: Client = {
        id: clientId,
        name: form.fullName,
        email: form.email,
        phone: form.phone,
        pan: form.pan,
        riskProfile,
        containerId: container.id,
        aum: 0,
        lastReviewDate: new Date().toISOString(),
        complianceScore: uploadedFiles.length > 0 ? 40 : 0,
        actionItems: [],
      };

      setProgress("Saving client to SharePoint...");
      await saveClientToSharePoint(accessToken, newClient);

      onComplete(newClient);
    } catch (err) {
      console.error("[Onboarding] Error:", err);
      setProgress("Error creating client. Please try again.");
    } finally {
      setCreating(false);
    }
  }

  return (
    <div className="p-6 max-w-2xl mx-auto">
      <h2 className="text-2xl font-bold mb-2">New Client Onboarding</h2>

      {/* Progress bar */}
      <div className="flex gap-1 mb-8">
        {[1, 2, 3, 4, 5].map((s) => (
          <div
            key={s}
            className={`h-2 flex-1 rounded ${
              s <= step ? "bg-blue-600" : "bg-gray-200"
            }`}
          />
        ))}
      </div>

      {/* Step 1 — Basic details */}
      {step === 1 && (
        <div className="space-y-4">
          <h3 className="text-lg font-semibold">Basic Details</h3>
          <div className="grid grid-cols-2 gap-4">
            <div>
              <label className="text-sm text-gray-600 block mb-1">Full Name</label>
              <input
                className="border rounded w-full px-3 py-2 text-sm"
                value={form.fullName}
                onChange={(e) => setForm({ ...form, fullName: e.target.value })}
              />
            </div>
            <div>
              <label className="text-sm text-gray-600 block mb-1">PAN Number</label>
              <input
                className={`border rounded w-full px-3 py-2 text-sm uppercase ${
                  form.pan && !PAN_REGEX.test(form.pan)
                    ? "border-red-400"
                    : ""
                }`}
                value={form.pan}
                onChange={(e) =>
                  setForm({ ...form, pan: e.target.value.toUpperCase() })
                }
                placeholder="ABCDE1234F"
              />
              {form.pan && !PAN_REGEX.test(form.pan) && (
                <p className="text-xs text-red-500 mt-1">Invalid PAN format</p>
              )}
            </div>
            <div>
              <label className="text-sm text-gray-600 block mb-1">Email</label>
              <input
                type="email"
                className="border rounded w-full px-3 py-2 text-sm"
                value={form.email}
                onChange={(e) => setForm({ ...form, email: e.target.value })}
              />
            </div>
            <div>
              <label className="text-sm text-gray-600 block mb-1">Phone</label>
              <input
                className="border rounded w-full px-3 py-2 text-sm"
                value={form.phone}
                onChange={(e) => setForm({ ...form, phone: e.target.value })}
              />
            </div>
            <div>
              <label className="text-sm text-gray-600 block mb-1">Date of Birth</label>
              <input
                type="date"
                className="border rounded w-full px-3 py-2 text-sm"
                value={form.dob}
                onChange={(e) => setForm({ ...form, dob: e.target.value })}
              />
            </div>
            <div>
              <label className="text-sm text-gray-600 block mb-1">City</label>
              <input
                className="border rounded w-full px-3 py-2 text-sm"
                value={form.city}
                onChange={(e) => setForm({ ...form, city: e.target.value })}
              />
            </div>
          </div>
        </div>
      )}

      {/* Step 2 — Risk profiling */}
      {step === 2 && (
        <div className="space-y-6">
          <h3 className="text-lg font-semibold">Risk Profiling</h3>
          {riskQuestions.map((q, qi) => (
            <div key={qi}>
              <p className="text-sm font-medium mb-2">
                {qi + 1}. {q.question}
              </p>
              <div className="flex gap-3">
                {q.options.map((opt, oi) => (
                  <button
                    key={oi}
                    onClick={() => {
                      const updated = [...riskAnswers];
                      updated[qi] = opt.score;
                      setRiskAnswers(updated);
                    }}
                    className={`flex-1 px-3 py-2 rounded text-sm border ${
                      riskAnswers[qi] === opt.score
                        ? "bg-blue-600 text-white border-blue-600"
                        : "bg-white text-gray-700 hover:bg-gray-50"
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>
          ))}
          {step2Valid && (
            <p className="text-sm">
              Calculated profile:{" "}
              <span className="font-semibold">{riskProfile}</span>
            </p>
          )}
        </div>
      )}

      {/* Step 3 — Document upload */}
      {step === 3 && (
        <div className="space-y-4">
          <h3 className="text-lg font-semibold">Document Upload</h3>
          <div>
            <label className="text-sm text-gray-600 block mb-1">
              Document Label
            </label>
            <select
              value={currentDocLabel}
              onChange={(e) => setCurrentDocLabel(e.target.value)}
              className="border rounded px-3 py-2 text-sm"
            >
              {docLabels.map((l) => (
                <option key={l} value={l}>
                  {l}
                </option>
              ))}
            </select>
          </div>
          <div
            {...getRootProps()}
            className={`border-2 border-dashed rounded-lg p-6 text-center cursor-pointer ${
              isDragActive ? "border-blue-500 bg-blue-50" : "border-gray-300"
            }`}
          >
            <input {...getInputProps()} />
            <p className="text-sm">
              {isDragActive
                ? "Drop PDF here"
                : "Drag & drop PDF, or click to browse"}
            </p>
          </div>
          {uploadedFiles.length > 0 && (
            <div className="space-y-1">
              {uploadedFiles.map((uf, i) => (
                <div
                  key={i}
                  className="flex items-center justify-between bg-gray-50 rounded px-3 py-2 text-sm"
                >
                  <span>
                    <span className="font-medium">{uf.label}:</span>{" "}
                    {uf.file.name}
                  </span>
                  <button
                    onClick={() =>
                      setUploadedFiles((prev) =>
                        prev.filter((_, j) => j !== i)
                      )
                    }
                    className="text-red-500 text-xs"
                  >
                    Remove
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {/* Step 4 — Agreement */}
      {step === 4 && (
        <div className="space-y-4">
          <h3 className="text-lg font-semibold">Advisory Agreement</h3>
          <pre className="bg-gray-50 border rounded p-4 text-xs whitespace-pre-wrap max-h-80 overflow-y-auto">
            {agreementText}
          </pre>
          <button
            onClick={() => {
              const blob = new Blob([agreementText], { type: "text/plain" });
              const url = URL.createObjectURL(blob);
              const a = document.createElement("a");
              a.href = url;
              a.download = `Advisory-Agreement-${form.fullName.replace(/ /g, "_")}.txt`;
              a.click();
              URL.revokeObjectURL(url);
            }}
            className="text-blue-600 text-sm hover:underline"
          >
            Download as text
          </button>
          <label className="flex items-center gap-2 text-sm">
            <input
              type="checkbox"
              checked={agreementSigned}
              onChange={(e) => setAgreementSigned(e.target.checked)}
            />
            Client has signed the agreement
          </label>
        </div>
      )}

      {/* Step 5 — Container creation */}
      {step === 5 && (
        <div className="space-y-4 text-center">
          <h3 className="text-lg font-semibold">Setting Up Client</h3>
          {!creating && !progress && (
            <button
              onClick={handleCreate}
              className="bg-blue-600 text-white px-6 py-2 rounded text-sm hover:bg-blue-700"
            >
              Create Client
            </button>
          )}
          {progress && (
            <p className="text-sm text-gray-600">{progress}</p>
          )}
        </div>
      )}

      {/* Back / Next buttons */}
      <div className="flex justify-between mt-8">
        <button
          onClick={() => setStep((s) => Math.max(1, s - 1))}
          disabled={step === 1}
          className="px-4 py-2 rounded text-sm border disabled:opacity-30"
        >
          Back
        </button>
        {step < 5 && (
          <button
            onClick={() => setStep((s) => s + 1)}
            disabled={!canNext()}
            className="bg-blue-600 text-white px-4 py-2 rounded text-sm hover:bg-blue-700 disabled:opacity-50"
          >
            Next
          </button>
        )}
      </div>
    </div>
  );
}
