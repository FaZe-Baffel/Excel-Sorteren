import { ChangeEvent, DragEvent, ReactNode, useEffect, useMemo, useRef, useState } from "react";
import {
  cacheProcessedFiles,
  clearCachedHistory,
  readCachedHistory,
  type CachedHistoryItem,
} from "./encryptedHistory";

const API_BASE = import.meta.env.VITE_API_BASE_URL || "";
const MAX_FILE_SIZE = 25 * 1024 * 1024;
const MAX_CUSTOM_INSTRUCTIONS = 6000;

const CUSTOM_ONLY_TEMPLATE =
  "Maak een nieuw tabblad 'Overzicht' met per plaats het aantal actieve bedrijven en hun hoofdgewas.";

type PromptMode = "recommended" | "custom_only";

type Provider = {
  name: string;
  model: string;
  url: string;
};

type ProcessResult = {
  download_url?: string;
  filename?: string;
  macro_download_url?: string;
  macro_filename?: string;
  macro_instructions?: unknown;
  preview?: unknown;
  code?: unknown;
  macro_code?: unknown;
  [key: string]: unknown;
};

type ServerConfig = {
  provider: string;
  baseUrl: string;
  model: string;
  hasKey: boolean;
  keyHint: string;
};

type HistoryItem = {
  id: string;
  sourceFilename: string;
  createdAt: string;
  provider: string;
  expiresAt: string;
  downloadUrl: string;
  macroDownloadUrl: string;
  filename: string;
  macroFilename: string;
  localXlsx?: Blob;
  localMacro?: Blob;
};

type IconProps = {
  className?: string;
};

function ArrowRight({ className = "size-5" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M5 12h14m-5-5 5 5-5 5"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function ChevronLeft({ className = "size-4" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="m15 18-6-6 6-6"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function ChevronDown({ className = "size-5" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="m6 9 6 6 6-6"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function Eye({ hidden, className = "size-5" }: IconProps & { hidden: boolean }) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      {hidden ? (
        <>
          <path
            d="M3 3l18 18M10.6 10.7a2 2 0 0 0 2.7 2.7M9.9 4.2A10.4 10.4 0 0 1 12 4c5.5 0 9 6 9 8a10.8 10.8 0 0 1-2.1 3.4M6.6 6.6C4.3 8 3 10.7 3 12c0 2 3.5 8 9 8 1.3 0 2.5-.3 3.5-.8"
            stroke="currentColor"
            strokeWidth="1.8"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </>
      ) : (
        <>
          <path
            d="M3 12c0-2 3.5-8 9-8s9 6 9 8-3.5 8-9 8-9-6-9-8Z"
            stroke="currentColor"
            strokeWidth="1.8"
          />
          <circle cx="12" cy="12" r="3" stroke="currentColor" strokeWidth="1.8" />
        </>
      )}
    </svg>
  );
}

function Check({ className = "size-5" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="m5 12.5 4.2 4L19 7"
        stroke="currentColor"
        strokeWidth="2.3"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function Download({ className = "size-5" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M12 3v12m0 0 4-4m-4 4-4-4M5 20h14"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function Copy({ className = "size-4" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <rect x="8" y="8" width="11" height="11" rx="2" stroke="currentColor" strokeWidth="1.8" />
      <path
        d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"
        stroke="currentColor"
        strokeWidth="1.8"
      />
    </svg>
  );
}

function FileIcon({ className = "size-8" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M7 2h7l5 5v14a1 1 0 0 1-1 1H7a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2Z"
        stroke="currentColor"
        strokeWidth="1.7"
        strokeLinejoin="round"
      />
      <path
        d="M14 2v5h5M8 12h8M8 16h8"
        stroke="currentColor"
        strokeWidth="1.7"
        strokeLinecap="round"
      />
    </svg>
  );
}

function Lock({ className = "size-4" }: IconProps) {
  return (
    <svg className={className} viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <rect x="5" y="10" width="14" height="11" rx="3" stroke="currentColor" strokeWidth="1.8" />
      <path
        d="M8.5 10V7.5a3.5 3.5 0 1 1 7 0V10"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
      />
    </svg>
  );
}

function AppIcon() {
  return (
    <div className="app-icon" aria-hidden="true">
      <div className="app-icon-sheet">
        <span />
        <span />
        <span />
        <span />
        <span />
        <span />
      </div>
      <div className="app-icon-badge">X</div>
    </div>
  );
}

function Button({
  children,
  onClick,
  disabled,
  type = "button",
  secondary = false,
  className = "",
}: {
  children: ReactNode;
  onClick?: () => void;
  disabled?: boolean;
  type?: "button" | "submit";
  secondary?: boolean;
  className?: string;
}) {
  return (
    <button
      type={type}
      disabled={disabled}
      onClick={onClick}
      className={`${secondary ? "button-secondary" : "button-primary"} ${className}`}
    >
      {children}
    </button>
  );
}

function StepHeading({
  eyebrow,
  title,
  description,
}: {
  eyebrow: string;
  title: string;
  description: string;
}) {
  return (
    <div className="mb-7 text-center">
      <p className="eyebrow">{eyebrow}</p>
      <h1 className="title">{title}</h1>
      <p className="subtitle mx-auto mt-3 max-w-[500px]">{description}</p>
    </div>
  );
}

function displayValue(value: unknown): string {
  if (typeof value === "string") return value;
  if (value === undefined || value === null) return "Geen gegevens beschikbaar.";
  return JSON.stringify(value, null, 2);
}

function Preview({ data }: { data: unknown }) {
  if (
    Array.isArray(data) &&
    data.length > 0 &&
    data.every((row) => row && typeof row === "object" && !Array.isArray(row))
  ) {
    const headers = Array.from(
      new Set(data.flatMap((row) => Object.keys(row as Record<string, unknown>))),
    );
    return (
      <div className="overflow-x-auto rounded-xl border border-black/8">
        <table className="w-full min-w-[480px] text-left text-sm">
          <thead className="bg-[#F5F5F7] text-[#6E6E73]">
            <tr>
              {headers.map((header) => (
                <th key={header} className="px-3 py-2.5 font-medium">
                  {header}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.slice(0, 8).map((row, rowIndex) => (
              <tr key={rowIndex} className="border-t border-black/6">
                {headers.map((header) => (
                  <td key={header} className="max-w-48 truncate px-3 py-2.5 text-[#3A3A3C]">
                    {String((row as Record<string, unknown>)[header] ?? "")}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  }
  return <pre className="code-block whitespace-pre-wrap">{displayValue(data)}</pre>;
}

function Accordion({ title, children }: { title: string; children: ReactNode }) {
  return (
    <details className="accordion group">
      <summary>
        <span>{title}</span>
        <ChevronDown className="size-5 transition-transform duration-200 group-open:rotate-180" />
      </summary>
      <div className="accordion-content">{children}</div>
    </details>
  );
}

function CodePanel({ label, value }: { label: string; value: unknown }) {
  const [copied, setCopied] = useState(false);
  const text = displayValue(value);
  const copy = async () => {
    await navigator.clipboard.writeText(text);
    setCopied(true);
    window.setTimeout(() => setCopied(false), 1600);
  };

  return (
    <div>
      <div className="mb-2 flex items-center justify-between">
        <span className="text-xs font-semibold uppercase tracking-[0.08em] text-[#6E6E73]">
          {label}
        </span>
        <button onClick={copy} className="copy-button">
          {copied ? <Check className="size-4" /> : <Copy />}
          {copied ? "Gekopieerd" : "Kopieer"}
        </button>
      </div>
      <pre className="code-block max-h-64 overflow-auto">{text}</pre>
    </div>
  );
}

function normalizeDownloadUrl(url?: string) {
  if (!url) return "#";
  return url.startsWith("/") ? `${API_BASE}${url}` : url;
}

export default function App() {
  const [step, setStep] = useState(1);
  const [providers, setProviders] = useState<Provider[]>([]);
  const [providersError, setProvidersError] = useState("");
  const [provider, setProvider] = useState("");
  const [apiKey, setApiKey] = useState("");
  const [baseUrl, setBaseUrl] = useState("");
  const [model, setModel] = useState("");
  const [token, setToken] = useState(() => localStorage.getItem("excel-sorteren.token") ?? "");
  const [userEmail, setUserEmail] = useState(
    () => localStorage.getItem("excel-sorteren.email") ?? "",
  );
  const [isGuest, setIsGuest] = useState(false);
  const [authMode, setAuthMode] = useState<"login" | "register" | null>(null);
  const [authEmail, setAuthEmail] = useState("");
  const [authPassword, setAuthPassword] = useState("");
  const [authError, setAuthError] = useState("");
  const [authLoading, setAuthLoading] = useState(false);
  const [accountLoading, setAccountLoading] = useState(false);
  const [accountError, setAccountError] = useState("");
  const [serverConfig, setServerConfig] = useState<ServerConfig | null>(null);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [localHistory, setLocalHistory] = useState<HistoryItem[]>([]);
  const [saveToAccount, setSaveToAccount] = useState(true);
  const [showKey, setShowKey] = useState(false);
  const [keyError, setKeyError] = useState("");
  const [testingKey, setTestingKey] = useState(false);
  const [file, setFile] = useState<File | null>(null);
  const [fileError, setFileError] = useState("");
  const [dragging, setDragging] = useState(false);
  const [contextRows, setContextRows] = useState(3);
  const [customInstructions, setCustomInstructions] = useState("");
  const [promptMode, setPromptMode] = useState<PromptMode>("recommended");
  const [instructionsError, setInstructionsError] = useState("");
  const [processing, setProcessing] = useState(false);
  const [processError, setProcessError] = useState("");
  const [statusIndex, setStatusIndex] = useState(0);
  const [result, setResult] = useState<ProcessResult | null>(null);
  const [downloading, setDownloading] = useState("");
  const fileInputRef = useRef<HTMLInputElement>(null);

  const statuses = [
    "Bestand inlezen…",
    "AI structureert gegevens…",
    "Werkboek en macro's opbouwen…",
  ];

  const signOut = async (askToClearLocal = true) => {
    const removeLocalFiles =
      askToClearLocal &&
      window.confirm(
        "Wil je bij het uitloggen ook de lokaal versleutelde bestandsgeschiedenis wissen?",
      );
    if (removeLocalFiles) {
      await clearCachedHistory();
      setLocalHistory([]);
    }
    localStorage.removeItem("excel-sorteren.token");
    localStorage.removeItem("excel-sorteren.email");
    setToken("");
    setUserEmail("");
    setServerConfig(null);
    setHistory([]);
    setApiKey("");
    setProvider("");
    setBaseUrl("");
    setModel("");
    setIsGuest(false);
    setAuthMode(null);
    setStep(1);
  };

  const authHeaders = (currentToken = token): Record<string, string> =>
    currentToken ? { Authorization: `Bearer ${currentToken}` } : {};

  const normalizeConfig = (data: Record<string, unknown>): ServerConfig => ({
    provider: String(data.provider ?? ""),
    baseUrl: String(data.base_url ?? data.baseUrl ?? ""),
    model: String(data.model ?? ""),
    hasKey: Boolean(data.has_key ?? data.hasKey),
    keyHint: String(data.key_hint ?? data.keyHint ?? ""),
  });

  const normalizeHistory = (data: unknown): HistoryItem[] => {
    const payload = data as Record<string, unknown>;
    const items = Array.isArray(data)
      ? data
      : Array.isArray(payload?.history)
        ? payload.history
        : Array.isArray(payload?.jobs)
          ? payload.jobs
          : Array.isArray(payload?.items)
            ? payload.items
            : [];
    return items.slice(0, 10).map((entry, index) => {
      const item = entry as Record<string, unknown>;
      return {
        id: String(item.id ?? item.history_id ?? index),
        sourceFilename: String(
          item.output_filename ?? item.source_filename ?? item.filename ?? "Excel-bestand",
        ),
        createdAt: String(item.created_at ?? item.processed_at ?? item.date ?? ""),
        provider: String(item.provider ?? ""),
        expiresAt: String(item.expires_at ?? item.expiry ?? ""),
        downloadUrl: normalizeDownloadUrl(
          String(item.download_url ?? item.xlsx_download_url ?? ""),
        ),
        macroDownloadUrl: normalizeDownloadUrl(
          String(item.macro_download_url ?? item.bas_download_url ?? ""),
        ),
        filename: String(item.output_filename ?? item.filename ?? "werkboek.xlsx"),
        macroFilename: String(item.macro_filename ?? "macro.bas"),
      };
    });
  };

  const fetchServerHistory = async (currentToken = token) => {
    if (!currentToken) return;
    try {
      const response = await fetch(`${API_BASE}/api/user/history`, {
        headers: { Authorization: `Bearer ${currentToken}` },
      });
      if (response.status === 401) {
        await signOut(false);
        throw new Error("Je sessie is verlopen. Log opnieuw in.");
      }
      if (!response.ok) throw new Error("Je geschiedenis kon niet worden geladen.");
      setHistory(normalizeHistory(await response.json()));
    } catch (error) {
      setAccountError(
        error instanceof Error ? error.message : "Je geschiedenis kon niet worden geladen.",
      );
    }
  };

  const loadAccountConfig = async (currentToken = token) => {
    if (!currentToken) return;
    setAccountLoading(true);
    setAccountError("");
    try {
      const configResponse = await fetch(`${API_BASE}/api/user/config`, {
        headers: { Authorization: `Bearer ${currentToken}` },
      });
      if (configResponse.status === 401) {
        await signOut(false);
        throw new Error("Je sessie is verlopen. Log opnieuw in.");
      }
      if (!configResponse.ok) throw new Error("Je configuratie kon niet worden geladen.");
      const configData = await configResponse.json();
      const config = normalizeConfig(configData);
      setServerConfig(config);
      if (config.provider) setProvider(config.provider);
      if (config.baseUrl) setBaseUrl(config.baseUrl);
      if (config.model) setModel(config.model);
      setApiKey("");
    } catch (error) {
      setAccountError(
        error instanceof Error ? error.message : "Je accountgegevens konden niet worden geladen.",
      );
    } finally {
      setAccountLoading(false);
    }
  };

  const refreshLocalHistory = async () => {
    try {
      const cached = await readCachedHistory();
      setLocalHistory(
        cached.map((item) => ({
          id: item.id,
          sourceFilename: item.outputFilename || item.sourceFilename,
          createdAt: item.createdAt,
          provider: item.provider,
          expiresAt: item.expiresAt,
          downloadUrl: "",
          macroDownloadUrl: "",
          filename: item.outputFilename,
          macroFilename: item.macroFilename,
          localXlsx: item.xlsxBlob,
          localMacro: item.macroBlob,
        })),
      );
    } catch {
      setLocalHistory([]);
    }
  };

  const combinedHistory = useMemo(() => {
    const seen = new Set<string>();
    return [...history, ...localHistory].filter((item) => {
      const fallbackKey = `${item.sourceFilename.toLowerCase()}|${item.createdAt}`;
      const key = item.id || fallbackKey;
      if (seen.has(key) || seen.has(fallbackKey)) return false;
      seen.add(key);
      seen.add(fallbackKey);
      return true;
    });
  }, [history, localHistory]);

  useEffect(() => {
    localStorage.removeItem("excel-sorteren.secure-config.v1");
    ["provider", "api_key", "base_url", "model"].forEach((key) =>
      localStorage.removeItem(`excel-sorteren.${key}`),
    );
    void refreshLocalHistory();
  }, []);

  useEffect(() => {
    const controller = new AbortController();
    fetch(`${API_BASE}/api/providers`, { signal: controller.signal })
      .then(async (response) => {
        if (!response.ok) throw new Error("Providers konden niet worden geladen.");
        return response.json();
      })
      .then((data) => {
        const raw = data.providers ?? data;
        const normalized: Provider[] = Array.isArray(raw)
          ? raw.map((item) => ({
              name: String(item.name ?? item.provider ?? item.id ?? ""),
              model: String(item.model ?? ""),
              url: String(item.url ?? item.base_url ?? ""),
            }))
          : Object.entries(raw).map(([name, settings]) => ({
              name,
              model: String((settings as Record<string, unknown>)?.model ?? ""),
              url: String(
                (settings as Record<string, unknown>)?.url ??
                  (settings as Record<string, unknown>)?.base_url ??
                  "",
              ),
            }));
        setProviders(normalized.filter((item) => item.name));
        setProvidersError("");
      })
      .catch((error) => {
        if (error.name !== "AbortError")
          setProvidersError("De providers zijn nu niet bereikbaar. Probeer het zo opnieuw.");
      });
    return () => controller.abort();
  }, []);

  useEffect(() => {
    if (token) {
      void loadAccountConfig(token);
      void fetchServerHistory(token);
    }
  }, [token]);

  useEffect(() => {
    if (step !== 1) return;
    void refreshLocalHistory();
    if (token) void fetchServerHistory(token);
  }, [step]);

  useEffect(() => {
    if (!processing) return;
    const timer = window.setInterval(
      () => setStatusIndex((current) => (current + 1) % statuses.length),
      2600,
    );
    return () => window.clearInterval(timer);
  }, [processing]);

  const submitAuth = async () => {
    if (!authEmail.trim() || !authPassword) {
      setAuthError("Vul je e-mailadres en wachtwoord in.");
      return;
    }
    setAuthLoading(true);
    setAuthError("");
    try {
      const response = await fetch(`${API_BASE}/api/auth/${authMode}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ email: authEmail.trim(), password: authPassword }),
      });
      const data = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(data.detail ?? data.error ?? data.message ?? "Aanmelden is niet gelukt.");
      }
      const receivedToken = String(data.token ?? data.access_token ?? "");
      if (!receivedToken) throw new Error("De server heeft geen geldig sessietoken teruggestuurd.");
      const receivedEmail = String(data.email ?? data.user?.email ?? authEmail.trim());
      localStorage.setItem("excel-sorteren.token", receivedToken);
      localStorage.setItem("excel-sorteren.email", receivedEmail);
      setUserEmail(receivedEmail);
      setToken(receivedToken);
      setIsGuest(false);
      setAuthMode(null);
      setAuthPassword("");
      void fetchServerHistory(receivedToken);
      void loadAccountConfig(receivedToken);
    } catch (error) {
      setAuthError(error instanceof Error ? error.message : "Aanmelden is niet gelukt.");
    } finally {
      setAuthLoading(false);
    }
  };

  const selectProvider = (selected: Provider) => {
    setProvider(selected.name);
    setBaseUrl(selected.url);
    setModel(selected.model);
  };

  const continueWithKey = async () => {
    const hasStoredKey = Boolean(token && serverConfig?.hasKey);
    if (!apiKey.trim() && !hasStoredKey) {
      setKeyError("Vul eerst je API-sleutel in.");
      return;
    }
    setTestingKey(true);
    setKeyError("");
    try {
      if (apiKey.trim()) {
        const response = await fetch(`${API_BASE}/api/test-key`, {
          method: "POST",
          headers: { "Content-Type": "application/json", ...authHeaders() },
          body: JSON.stringify({ provider, api_key: apiKey, base_url: baseUrl, model }),
        });
        const data = await response.json().catch(() => ({}));
        if (!response.ok || data.success === false) {
          throw new Error(
            data.detail ??
              data.error ??
              data.message ??
              "De sleutel kon niet worden gecontroleerd.",
          );
        }
      }

      if (token && saveToAccount) {
        const payload: Record<string, string> = {
          provider,
          base_url: baseUrl,
          model,
        };
        if (apiKey.trim()) payload.api_key = apiKey;
        const response = await fetch(`${API_BASE}/api/user/config`, {
          method: "PUT",
          headers: { "Content-Type": "application/json", ...authHeaders() },
          body: JSON.stringify(payload),
        });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) {
          throw new Error(
            data.detail ??
              data.error ??
              data.message ??
              "De instellingen konden niet worden bewaard.",
          );
        }
        const hint = String(
          (data.key_hint ?? data.keyHint) || apiKey.slice(-4) || serverConfig?.keyHint || "",
        );
        setServerConfig({
          provider,
          baseUrl,
          model,
          hasKey: true,
          keyHint: hint,
        });
        setApiKey("");
      }
      setShowKey(false);
      setStep(4);
    } catch (error) {
      setKeyError(
        error instanceof Error ? error.message : "De sleutel kon niet worden gecontroleerd.",
      );
    } finally {
      setTestingKey(false);
    }
  };

  const acceptFile = (selected?: File) => {
    setFileError("");
    if (!selected) return;
    if (!selected.name.toLowerCase().endsWith(".xlsx")) {
      setFile(null);
      setFileError("Kies een Excel-bestand met de extensie .xlsx.");
      return;
    }
    if (selected.size > MAX_FILE_SIZE) {
      setFile(null);
      setFileError("Dit bestand is groter dan 25 MB.");
      return;
    }
    setFile(selected);
  };

  const handleDrop = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragging(false);
    acceptFile(event.dataTransfer.files[0]);
  };

  const processFile = async () => {
    if (!file) {
      setFileError("Kies eerst een .xlsx-bestand.");
      return;
    }
    if (promptMode === "custom_only" && !customInstructions.trim()) {
      setInstructionsError(
        "Vul een eigen prompt in wanneer je kiest voor 'Volledig eigen prompt'.",
      );
      return;
    }
    setInstructionsError("");
    setStep(5);
    setProcessing(true);
    setProcessError("");
    setResult(null);
    setStatusIndex(0);
    const formData = new FormData();
    formData.append("file", file);
    formData.append("provider", provider);
    if (apiKey.trim()) formData.append("api_key", apiKey);
    formData.append("base_url", baseUrl);
    formData.append("model", model);
    formData.append("context_rows", String(contextRows));
    formData.append("prompt_mode", promptMode);
    if (customInstructions.trim()) {
      formData.append("custom_instructions", customInstructions.trim());
    }
    try {
      const response = await fetch(`${API_BASE}/api/process`, {
        method: "POST",
        headers: authHeaders(),
        body: formData,
      });
      const data = await response.json().catch(() => ({}));
      if (!response.ok)
        throw new Error(
          data.detail ?? data.error ?? data.message ?? "Het bestand kon niet worden verwerkt.",
        );
      setResult(data);
      await cacheSuccessfulResult(data);
      if (token) await fetchServerHistory(token);
    } catch (error) {
      setProcessError(
        error instanceof Error ? error.message : "Het bestand kon niet worden verwerkt.",
      );
    } finally {
      setProcessing(false);
    }
  };

  const fetchDownloadBlob = async (url: string): Promise<Blob | undefined> => {
    if (!url) return undefined;
    const response = await fetch(normalizeDownloadUrl(url), {
      headers: token ? { Authorization: `Bearer ${token}` } : {},
    });
    if (!response.ok) throw new Error("Downloaden is niet gelukt.");
    return response.blob();
  };

  const cacheSuccessfulResult = async (data: ProcessResult) => {
    const createdAt = String(data.created_at ?? new Date().toISOString());
    const outputFilename = String(
      data.output_filename ?? data.filename ?? file?.name ?? "werkboek.xlsx",
    );
    const macroFilename = String(data.macro_filename ?? "macro.bas");
    try {
      const [xlsxBlob, macroBlob] = await Promise.all([
        data.download_url ? fetchDownloadBlob(data.download_url).catch(() => undefined) : undefined,
        data.macro_download_url
          ? fetchDownloadBlob(data.macro_download_url).catch(() => undefined)
          : undefined,
      ]);
      const metadata: Omit<CachedHistoryItem, "xlsxBlob" | "macroBlob"> = {
        id: String(data.id ?? data.job_id ?? `${outputFilename}-${createdAt}`),
        outputFilename,
        sourceFilename: file?.name ?? outputFilename,
        macroFilename,
        provider,
        createdAt,
        expiresAt: String(
          data.expires_at ?? new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString(),
        ),
      };
      await cacheProcessedFiles(metadata, xlsxBlob, macroBlob);
      await refreshLocalHistory();
    } catch {
      // The completed server result remains available even if local caching is unavailable.
    }
  };

  const downloadBlob = (blob: Blob, filename: string) => {
    const blobUrl = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = blobUrl;
    anchor.download = filename;
    anchor.click();
    window.setTimeout(() => URL.revokeObjectURL(blobUrl), 1000);
  };

  const downloadFile = async (url: string, filename: string, localBlob?: Blob) => {
    if (localBlob) {
      downloadBlob(localBlob, filename);
      return;
    }
    if (!url) return;
    const absoluteUrl = normalizeDownloadUrl(url);
    setDownloading(url);
    try {
      const response = await fetch(absoluteUrl, { headers: authHeaders() });
      if (!response.ok) throw new Error("Downloaden is niet gelukt.");
      downloadBlob(await response.blob(), filename);
    } catch (error) {
      setAccountError(error instanceof Error ? error.message : "Downloaden is niet gelukt.");
    } finally {
      setDownloading("");
    }
  };

  const backToOverview = async () => {
    setFile(null);
    setResult(null);
    setProcessError("");
    if (fileInputRef.current) fileInputRef.current.value = "";
    await refreshLocalHistory();
    if (token) await fetchServerHistory(token);
    setStep(1);
  };

  const resetFile = () => {
    setFile(null);
    setResult(null);
    setProcessError("");
    setStep(4);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const goBack = () => {
    if (processing) return;
    if (step === 5) setStep(4);
    else setStep((current) => Math.max(1, current - 1));
  };

  const formatDate = (value: string) => {
    if (!value) return "Onbekend";
    const date = new Date(value);
    return Number.isNaN(date.getTime())
      ? value
      : new Intl.DateTimeFormat("nl-NL", { dateStyle: "medium", timeStyle: "short" }).format(date);
  };

  const renderHistory = (items: HistoryItem[], localOnly = false) => (
    <div className="history-section">
      <div className="history-heading">
        <div>
          <p className="eyebrow !mb-1">{localOnly ? "Op dit apparaat" : "Geschiedenis"}</p>
          <h2>{localOnly ? "Recente verwerkingen" : "Eerdere verwerkingen"}</h2>
        </div>
        <span>{items.length} bestanden</span>
      </div>
      {items.length ? (
        <div className="history-list">
          {items.map((item) => (
            <div className="history-row" key={`${item.id}-${item.createdAt}`}>
              <span className="history-file-icon">
                <FileIcon className="size-5" />
              </span>
              <div className="history-details">
                <strong title={item.sourceFilename}>{item.sourceFilename}</strong>
                <span>
                  {formatDate(item.createdAt)} · {item.provider || "AI-provider"}
                </span>
                {item.expiresAt && <small>Beschikbaar tot {formatDate(item.expiresAt)}</small>}
              </div>
              <div className="history-actions">
                {(item.downloadUrl || item.localXlsx) && (
                  <button
                    disabled={downloading === item.downloadUrl}
                    onClick={() => downloadFile(item.downloadUrl, item.filename, item.localXlsx)}
                  >
                    <Download /> .xlsx
                  </button>
                )}
                {(item.macroDownloadUrl || item.localMacro) && (
                  <button
                    disabled={downloading === item.macroDownloadUrl}
                    onClick={() =>
                      downloadFile(item.macroDownloadUrl, item.macroFilename, item.localMacro)
                    }
                  >
                    <Download /> .bas
                  </button>
                )}
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="history-empty">Je verwerkte bestanden verschijnen hier.</div>
      )}
    </div>
  );

  return (
    <main className="min-h-screen bg-[#F5F5F7] px-4 py-6 sm:px-6 sm:py-10">
      <section className="wizard-card">
        <header className="mb-7">
          {token && (
            <div className="profile-bar">
              <span className="profile-dot">{userEmail.slice(0, 1).toUpperCase()}</span>
              <span className="profile-email">{userEmail}</span>
              <button onClick={() => void signOut()}>Uitloggen</button>
            </div>
          )}
          <div className="mb-5 flex h-7 items-center justify-between">
            {step > 1 ? (
              <button onClick={goBack} disabled={processing} className="back-link">
                <ChevronLeft />
                Vorige
              </button>
            ) : (
              <span />
            )}
            <span className="text-xs font-medium tabular-nums text-[#86868B]">{step} van 5</span>
          </div>
          <div className="progress-track" aria-label={`Stap ${step} van 5`}>
            <span style={{ width: `${step * 20}%` }} />
          </div>
        </header>

        <div
          key={`${step}-${authMode ?? "main"}-${result ? "result" : processing ? "processing" : "form"}`}
          className="step-enter"
        >
          {step === 1 && authMode && !token && (
            <div className="auth-panel">
              <span className="auth-lock">
                <Lock className="size-6" />
              </span>
              <StepHeading
                eyebrow={authMode === "login" ? "Welkom terug" : "Nieuw account"}
                title={authMode === "login" ? "Log in bij Excel Sorteren" : "Maak je account aan"}
                description="Je configuratie en verwerkingsgeschiedenis blijven veilig aan je account gekoppeld."
              />
              <div className="space-y-4">
                <label className="field-label">
                  E-mailadres
                  <input
                    type="email"
                    value={authEmail}
                    onChange={(event) => setAuthEmail(event.target.value)}
                    autoComplete="email"
                    placeholder="naam@bedrijf.nl"
                  />
                </label>
                <label className="field-label">
                  Wachtwoord
                  <input
                    type="password"
                    value={authPassword}
                    onChange={(event) => setAuthPassword(event.target.value)}
                    autoComplete={authMode === "login" ? "current-password" : "new-password"}
                    placeholder="Minimaal 8 tekens"
                    onKeyDown={(event) => {
                      if (event.key === "Enter") void submitAuth();
                    }}
                  />
                </label>
              </div>
              {authError && <p className="error-message mt-3">{authError}</p>}
              <Button onClick={submitAuth} disabled={authLoading} className="mt-6 w-full">
                {authLoading ? (
                  <>
                    <span className="spinner size-4 border-white/40 border-t-white" /> Even geduld…
                  </>
                ) : authMode === "login" ? (
                  "Inloggen"
                ) : (
                  "Account aanmaken"
                )}
              </Button>
              <button onClick={() => setAuthMode(null)} className="welcome-text-button mt-5">
                Terug naar welkom
              </button>
            </div>
          )}

          {step === 1 && !authMode && (
            <div className="welcome-view">
              <div className="flex flex-col items-center text-center">
                <AppIcon />
                <h1 className="title mt-6 max-w-lg">Welkom bij Excel Sorteren</h1>
                <p className="subtitle mt-3 max-w-[500px]">
                  Zet rommelige Excel-lijsten automatisch om in een compleet CRM-werkboek met
                  macro&apos;s.
                </p>
              </div>

              {!token ? (
                <div className="mt-8 text-center">
                  <div className="grid gap-3 sm:grid-cols-2">
                    <Button onClick={() => setAuthMode("login")}>
                      Inloggen <ArrowRight />
                    </Button>
                    <Button secondary onClick={() => setAuthMode("register")}>
                      Account aanmaken
                    </Button>
                  </div>
                  <button
                    onClick={() => {
                      setIsGuest(true);
                      setStep(2);
                    }}
                    className="welcome-text-button mt-5"
                  >
                    Doorgaan als gast (zonder account)
                  </button>
                  {renderHistory(localHistory, true)}
                </div>
              ) : (
                <div className="mt-7">
                  {accountLoading ? (
                    <div className="flex justify-center py-8">
                      <span className="spinner size-7" />
                    </div>
                  ) : (
                    <>
                      {serverConfig?.hasKey ? (
                        <>
                          <div className="saved-config-badge mx-auto" role="status">
                            <Lock />
                            <span>
                              Opgeslagen AI-configuratie: <strong>{serverConfig.provider}</strong> (
                              {serverConfig.model}) · Sleutel ••••{serverConfig.keyHint}
                            </span>
                          </div>
                          <Button onClick={() => setStep(4)} className="mx-auto mt-4 flex">
                            Ga door met opgeslagen sleutel <ArrowRight />
                          </Button>
                          <button
                            onClick={() => setStep(2)}
                            className="welcome-text-button mx-auto mt-4 block"
                          >
                            Instellingen wijzigen
                          </button>
                        </>
                      ) : (
                        <Button onClick={() => setStep(2)} className="mx-auto flex">
                          AI-configuratie instellen <ArrowRight />
                        </Button>
                      )}
                    </>
                  )}
                  {accountError && <p className="error-message mt-4 text-center">{accountError}</p>}
                  {!accountLoading && renderHistory(combinedHistory)}
                </div>
              )}
              {providersError && (
                <p className="mt-5 text-center text-sm text-[#B42318]">{providersError}</p>
              )}
            </div>
          )}

          {step === 2 && (
            <div>
              <StepHeading
                eyebrow="AI-instellingen"
                title="Kies je AI-provider"
                description="Selecteer de provider waarmee je jouw werkboek wilt structureren."
              />
              <div className="space-y-3">
                {providers.length === 0 && !providersError && (
                  <div className="flex justify-center py-10">
                    <span className="spinner size-7" />
                  </div>
                )}
                {providers.map((item) => (
                  <button
                    key={item.name}
                    onClick={() => selectProvider(item)}
                    className={`provider-card ${provider === item.name ? "selected" : ""}`}
                  >
                    <span className="provider-mark">{item.name.slice(0, 1).toUpperCase()}</span>
                    <span className="min-w-0 flex-1 text-left">
                      <strong>{item.name}</strong>
                      <small>{item.model || "Zelf configureren"}</small>
                    </span>
                    <span className="radio-dot">{provider === item.name && <span />}</span>
                  </button>
                ))}
              </div>
              {providersError && <p className="error-message mt-4">{providersError}</p>}
              {provider && (
                <div className="mt-6 grid gap-4 sm:grid-cols-2">
                  <label className="field-label">
                    Model / deployment
                    <input
                      value={model}
                      onChange={(event) => setModel(event.target.value)}
                      placeholder="Bijv. gpt-4o-mini"
                    />
                  </label>
                  <label className="field-label">
                    Base-URL
                    <input
                      value={baseUrl}
                      onChange={(event) => setBaseUrl(event.target.value)}
                      placeholder="https://…"
                    />
                  </label>
                </div>
              )}
              <Button
                onClick={() => setStep(3)}
                disabled={!provider || !model || !baseUrl}
                className="mt-7 w-full"
              >
                Ga door <ArrowRight />
              </Button>
            </div>
          )}

          {step === 3 && (
            <div className="py-3">
              <StepHeading
                eyebrow="Veilige koppeling"
                title="Koppel je API-sleutel"
                description={
                  token
                    ? "Je sleutel wordt versleuteld door de server en nooit opnieuw in platte tekst getoond."
                    : "Als gast wordt je sleutel alleen voor deze sessie gebruikt."
                }
              />
              <label className="field-label">
                API-sleutel
                <div className="relative mt-2">
                  <input
                    type={showKey ? "text" : "password"}
                    value={apiKey}
                    onChange={(event) => {
                      setApiKey(event.target.value);
                      setKeyError("");
                    }}
                    className="!mt-0 !pr-12"
                    placeholder={
                      serverConfig?.hasKey
                        ? `Opgeslagen sleutel (••••${serverConfig.keyHint}) — laat leeg om te behouden of typ een nieuwe sleutel`
                        : "Plak hier je API-sleutel"
                    }
                    autoComplete="off"
                  />
                  <button
                    type="button"
                    onClick={() => setShowKey((value) => !value)}
                    className="eye-button"
                    aria-label={showKey ? "Verberg API-sleutel" : "Toon API-sleutel"}
                  >
                    <Eye hidden={showKey} />
                  </button>
                </div>
              </label>
              {keyError && <p className="error-message mt-3">{keyError}</p>}
              {token && (
                <label className="remember-row mt-5">
                  <span className="min-w-0 flex-1">
                    <strong>Instellingen en sleutel versleuteld bewaren in mijn account</strong>
                    <small>Beschikbaar op je volgende bezoek</small>
                  </span>
                  <input
                    type="checkbox"
                    checked={saveToAccount}
                    onChange={(event) => setSaveToAccount(event.target.checked)}
                  />
                  <span className="toggle" aria-hidden="true">
                    <span />
                  </span>
                </label>
              )}
              <div className="privacy-note mt-5">
                <Lock className="mt-0.5 size-4 shrink-0 text-[#0071E3]" />
                <span>
                  {token
                    ? "Je API-sleutel wordt versleuteld in je account opgeslagen. De browser ontvangt daarna alleen een gemaskeerde sleutelindicatie."
                    : "Gastmodus bewaart geen AI-configuratie. Verwerkte bestanden worden maximaal 7 dagen versleuteld op dit apparaat bewaard."}
                </span>
              </div>
              <Button
                onClick={continueWithKey}
                disabled={testingKey || (!apiKey.trim() && !serverConfig?.hasKey)}
                className="mt-7 w-full"
              >
                {testingKey ? (
                  <>
                    <span className="spinner size-4 border-white/40 border-t-white" /> Controleren…
                  </>
                ) : (
                  <>
                    {apiKey.trim() ? "Controleer en ga door" : "Ga door met opgeslagen sleutel"}{" "}
                    <ArrowRight />
                  </>
                )}
              </Button>
            </div>
          )}

          {step === 4 && (
            <div>
              <StepHeading
                eyebrow="Je bestand"
                title="Kies een Excel-bestand"
                description="Upload de lijst die je wilt omzetten naar een gestructureerd CRM-werkboek."
              />
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                className="hidden"
                onChange={(event: ChangeEvent<HTMLInputElement>) =>
                  acceptFile(event.target.files?.[0])
                }
              />
              <div
                className={`drop-zone ${dragging ? "dragging" : ""} ${file ? "has-file" : ""}`}
                onDragOver={(event) => {
                  event.preventDefault();
                  setDragging(true);
                }}
                onDragLeave={() => setDragging(false)}
                onDrop={handleDrop}
                onClick={() => fileInputRef.current?.click()}
                role="button"
                tabIndex={0}
                onKeyDown={(event) => {
                  if (event.key === "Enter" || event.key === " ") fileInputRef.current?.click();
                }}
              >
                <span className="file-icon-wrap">
                  {file ? <Check className="size-7" /> : <FileIcon />}
                </span>
                {file ? (
                  <>
                    <strong className="mt-4 max-w-full truncate px-4 text-base">{file.name}</strong>
                    <span className="mt-1 text-sm text-[#6E6E73]">
                      {(file.size / 1024 / 1024).toFixed(2)} MB · klik om te vervangen
                    </span>
                  </>
                ) : (
                  <>
                    <strong className="mt-4 text-base">Sleep je .xlsx-bestand hierheen</strong>
                    <span className="mt-1 text-sm text-[#6E6E73]">
                      of klik om te kiezen · maximaal 25 MB
                    </span>
                  </>
                )}
              </div>
              {fileError && <p className="error-message mt-3">{fileError}</p>}
              <div className="mt-5 flex flex-col gap-4 rounded-2xl bg-[#F5F5F7] p-4 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-start gap-2.5 text-sm text-[#3A3A3C]">
                  <span className="mt-0.5 flex size-5 shrink-0 items-center justify-center rounded-full bg-[#DDF4E7] text-[#168A45]">
                    <Check className="size-3.5" />
                  </span>
                  <span>Alleen kolomnamen en de eerste N rijen worden naar de AI gestuurd.</span>
                </div>
                <label className="flex shrink-0 items-center gap-2 text-sm font-medium text-[#3A3A3C]">
                  Voorbeeldrijen
                  <select
                    value={contextRows}
                    onChange={(event) => setContextRows(Number(event.target.value))}
                  >
                    {[1, 2, 3, 4, 5, 8, 10].map((number) => (
                      <option key={number} value={number}>
                        {number}
                      </option>
                    ))}
                  </select>
                </label>
              </div>
              <div className="mt-4">
                <span className="field-label mb-2 block">Prompt-modus</span>
                <div className="prompt-mode" role="radiogroup" aria-label="Prompt-modus">
                  <button
                    type="button"
                    role="radio"
                    aria-checked={promptMode === "recommended"}
                    className={`prompt-mode-option ${promptMode === "recommended" ? "selected" : ""}`}
                    onClick={() => setPromptMode("recommended")}
                  >
                    <span className="prompt-mode-header">
                      <span className="prompt-mode-title">Standaard prompt + aanvullingen</span>
                      <span className="prompt-mode-badge">Aanbevolen</span>
                    </span>
                    <span className="prompt-mode-desc">
                      Gebruikt de ingebouwde CRM-structuur (6 tabbladen, keuzelijsten en
                      opmaak) en voegt het optionele tekstveld toe als aanvullende instructie.
                    </span>
                  </button>
                  <button
                    type="button"
                    role="radio"
                    aria-checked={promptMode === "custom_only"}
                    className={`prompt-mode-option ${promptMode === "custom_only" ? "selected" : ""}`}
                    onClick={() => setPromptMode("custom_only")}
                  >
                    <span className="prompt-mode-header">
                      <span className="prompt-mode-title">Volledig eigen prompt</span>
                    </span>
                    <span className="prompt-mode-desc">
                      Negeert de standaard CRM-mapping; jouw prompt bepaalt volledig welke
                      tabbladen en kolommen worden gegenereerd.
                    </span>
                  </button>
                </div>
              </div>
              {promptMode === "custom_only" ? (
                <div className="mt-4">
                  <label className="field-label">
                    <span className="mb-2 block">
                      Jouw eigen prompt <span className="text-[#B42318]">*</span>
                    </span>
                    <textarea
                      value={customInstructions}
                      maxLength={MAX_CUSTOM_INSTRUCTIONS}
                      onChange={(event) => {
                        setCustomInstructions(event.target.value);
                        if (event.target.value.trim()) setInstructionsError("");
                      }}
                      placeholder="Beschrijf hier exact welke tabbladen en kolommen je in het resultaatbestand wilt, bijv. 'Maak een nieuw tabblad Overzicht met per plaats het aantal actieve bedrijven'..."
                      rows={6}
                      required
                    />
                    <span className="char-counter">
                      {customInstructions.length}/{MAX_CUSTOM_INSTRUCTIONS}
                    </span>
                  </label>
                  <p className="hint-text">
                    In deze modus bepaalt jouw prompt volledig welke tabbladen en kolommen in
                    het resultaatbestand komen.
                  </p>
                  <button
                    type="button"
                    className="button-secondary template-button"
                    onClick={() => {
                      setCustomInstructions(CUSTOM_ONLY_TEMPLATE);
                      setInstructionsError("");
                    }}
                  >
                    Laad voorbeeldsjabloon
                  </button>
                  {instructionsError && <p className="error-message mt-3">{instructionsError}</p>}
                </div>
              ) : (
                <div className="mt-4">
                  <Accordion title="Extra AI-instructies (optioneel)">
                    <label className="field-label">
                      <textarea
                        value={customInstructions}
                        maxLength={MAX_CUSTOM_INSTRUCTIONS}
                        onChange={(event) => setCustomInstructions(event.target.value)}
                        placeholder="Bijv. 'Negeer rijen met status Gestopt' of 'Koppel kolom X aan Opmerkingen'..."
                        rows={4}
                      />
                      <span className="char-counter">
                        {customInstructions.length}/{MAX_CUSTOM_INSTRUCTIONS}
                      </span>
                    </label>
                  </Accordion>
                </div>
              )}
              <Button
                onClick={processFile}
                disabled={!file || (promptMode === "custom_only" && !customInstructions.trim())}
                className="mt-6 w-full"
              >
                Verwerk bestand <ArrowRight />
              </Button>
            </div>
          )}

          {step === 5 && processing && (
            <div
              className="flex min-h-[450px] flex-col items-center justify-center text-center"
              aria-live="polite"
            >
              <div className="processing-orbit">
                <span />
                <span />
                <span />
              </div>
              <h1 className="mt-8 text-2xl font-semibold tracking-[-0.02em] text-[#1D1D1F]">
                Even geduld
              </h1>
              <p key={statusIndex} className="status-enter mt-3 text-[15px] text-[#6E6E73]">
                {statuses[statusIndex]}
              </p>
              <div className="mt-8 flex gap-2">
                {statuses.map((_, index) => (
                  <span
                    key={index}
                    className={`status-dot ${index === statusIndex ? "active" : ""}`}
                  />
                ))}
              </div>
            </div>
          )}

          {step === 5 && !processing && processError && (
            <div className="flex min-h-[430px] flex-col items-center justify-center text-center">
              <div className="flex size-16 items-center justify-center rounded-full bg-[#FDE8E7] text-2xl font-medium text-[#B42318]">
                !
              </div>
              <h1 className="title mt-6">Dat is niet gelukt</h1>
              <p className="subtitle mt-3 max-w-md">{processError}</p>
              <Button onClick={() => setStep(4)} className="mt-7">
                Probeer opnieuw
              </Button>
            </div>
          )}

          {step === 5 && !processing && result && (
            <div>
              <div className="text-center">
                <div className="success-check mx-auto">
                  <Check className="size-8" />
                </div>
                <h1 className="title mt-5">Je werkboek is gereed</h1>
                <p className="subtitle mt-2">
                  Download je bestanden of bekijk de details hieronder.
                </p>
              </div>
              <div className="mt-7 grid gap-3 sm:grid-cols-2">
                {result.download_url && (
                  <button
                    className="download-button primary"
                    onClick={() =>
                      downloadFile(result.download_url!, result.filename || "werkboek.xlsx")
                    }
                  >
                    <Download />
                    <span>
                      <small>CRM-werkboek</small>
                      {result.filename || "Download werkboek"}
                    </span>
                  </button>
                )}
                {result.macro_download_url && (
                  <button
                    className="download-button"
                    onClick={() =>
                      downloadFile(result.macro_download_url!, result.macro_filename || "macro.bas")
                    }
                  >
                    <Download />
                    <span>
                      <small>Macrobestand</small>
                      {result.macro_filename || "Download macro"}
                    </span>
                  </button>
                )}
              </div>
              <div className="mt-6 space-y-3">
                <Accordion title="Macro-installatiestappen">
                  <div className="prose-content whitespace-pre-wrap">
                    {displayValue(result.macro_instructions)}
                  </div>
                </Accordion>
                <Accordion title="Voorbeeldweergave">
                  <Preview data={result.preview} />
                </Accordion>
                <Accordion title="Broncode bekijken">
                  <div className="space-y-5">
                    <CodePanel label="Werkboekcode" value={result.code} />
                    <CodePanel label="Macrocode" value={result.macro_code} />
                  </div>
                </Accordion>
              </div>
              <Button onClick={backToOverview} className="mt-6 w-full">
                Terug naar overzicht
              </Button>
            </div>
          )}
        </div>

        {step > 1 && step < 5 && isGuest && (
          <div className="mt-7 border-t border-black/6 pt-5 text-center">
            <span className="text-xs text-[#86868B]">
              Gastmodus · gegevens worden niet opgeslagen
            </span>
          </div>
        )}
      </section>
      <p className="mx-auto mt-5 text-center text-xs text-[#86868B]">
        Excel Sorteren · Veilig, persoonlijk en doelgericht
      </p>
    </main>
  );
}
