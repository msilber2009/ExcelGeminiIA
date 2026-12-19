/* global globalThis, window */
import type { ApiSecrets, AppSettings } from "../types";

const STORAGE_KEY = "gemini_excel_addin_settings_v1";

export const DEFAULT_MODEL = "gemini-helium";

export const SUGGESTED_MODELS = [
  "gemini-helium",
  "gemini-4-hydrogen",
  "gemini-4-neon",
  "gemini-4-carbon",
  "gemini-3.8-flash",
  "gemini-3.5-flash",
  "gemini-2.5-flash",
];

export const DEFAULT_SETTINGS: AppSettings = {
  provider: "vertex-ai",
  model: DEFAULT_MODEL,
  thinkingLevel: "default",
  alwaysConfirmWrites: true,
};

interface OfficeRuntimeGlobal {
  storage?: {
    getItem(key: string): Promise<string | null>;
    setItem(key: string, value: string): Promise<void>;
    removeItem(key: string): Promise<void>;
  };
}

function getOfficeRuntimeStorage(): OfficeRuntimeGlobal["storage"] | undefined {
  const maybeRuntime = (globalThis as unknown as { OfficeRuntime?: OfficeRuntimeGlobal })
    .OfficeRuntime;
  if (maybeRuntime && maybeRuntime.storage && typeof maybeRuntime.storage.getItem === "function") {
    return maybeRuntime.storage;
  }
  return undefined;
}

export async function loadSettings(): Promise<AppSettings> {
  let raw: string | null = null;
  const officeStorage = getOfficeRuntimeStorage();
  if (officeStorage) {
    try {
      raw = await officeStorage.getItem(STORAGE_KEY);
    } catch {
      raw = null;
    }
  }
  if (!raw && typeof window !== "undefined" && window.localStorage) {
    raw = window.localStorage.getItem(STORAGE_KEY);
  }
  if (!raw) {
    return { ...DEFAULT_SETTINGS };
  }
  try {
    const parsed = JSON.parse(raw) as Partial<AppSettings>;
    return {
      ...DEFAULT_SETTINGS,
      ...parsed,
      model: parsed.model && parsed.model.trim() ? parsed.model.trim() : DEFAULT_MODEL,
    };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export async function saveSettings(settings: AppSettings): Promise<void> {
  const serialized = JSON.stringify(settings);
  const officeStorage = getOfficeRuntimeStorage();
  if (officeStorage) {
    try {
      await officeStorage.setItem(STORAGE_KEY, serialized);
    } catch {
      // Fallback to localStorage below
    }
  }
  if (typeof window !== "undefined" && window.localStorage) {
    window.localStorage.setItem(STORAGE_KEY, serialized);
  }
}

export async function wipeAllSecrets(settings: AppSettings): Promise<AppSettings> {
  const cleaned: AppSettings = {
    provider: settings.provider,
    model: settings.model,
    thinkingLevel: settings.thinkingLevel,
    alwaysConfirmWrites: settings.alwaysConfirmWrites,
  };
  await saveSettings(cleaned);
  return cleaned;
}

export function hasStoredCredentials(settings: AppSettings): boolean {
  if (settings.encryptedVault) {
    return true;
  }
  if (!settings.plainSecrets) {
    return false;
  }
  return isSecretsConfigured(settings.provider, settings.plainSecrets);
}

export function isSecretsConfigured(
  provider: AppSettings["provider"],
  secrets: ApiSecrets | null
): boolean {
  if (!secrets) {
    return false;
  }
  if (provider === "gemini-api") {
    return Boolean(secrets.geminiApiKey && secrets.geminiApiKey.trim().length > 10);
  }
  return Boolean(
    secrets.vertexProjectId?.trim() &&
    secrets.vertexLocation?.trim() &&
    secrets.vertexServiceAccountEmail?.trim() &&
    secrets.vertexPrivateKey?.includes("PRIVATE KEY")
  );
}

/**
 * Parses a pasted GCP Service Account JSON file into Vertex credentials.
 */
export function parseServiceAccountJson(rawJson: string): {
  projectId: string;
  clientEmail: string;
  privateKey: string;
} {
  let parsed: Record<string, unknown>;
  try {
    parsed = JSON.parse(rawJson.trim()) as Record<string, unknown>;
  } catch {
    throw new Error("Le texte collé n'est pas un JSON de compte de service GCP valide.");
  }

  const projectId = typeof parsed.project_id === "string" ? parsed.project_id.trim() : "";
  const clientEmail = typeof parsed.client_email === "string" ? parsed.client_email.trim() : "";
  const privateKey =
    typeof parsed.private_key === "string" ? parsed.private_key.replace(/\\n/g, "\n").trim() : "";

  if (!projectId || !clientEmail || !privateKey.includes("PRIVATE KEY")) {
    throw new Error(
      "Champs manquants dans le JSON GCP (project_id, client_email, private_key requis)."
    );
  }

  return { projectId, clientEmail, privateKey };
}

export type ImportedCredentials =
  | {
      provider: "vertex-ai";
      projectId: string;
      clientEmail: string;
      privateKey: string;
    }
  | {
      provider: "gemini-api";
      apiKey: string;
    };

/**
 * Auto-detects and parses either a GCP Service Account JSON file or a .env/.txt file
 * containing GEMINI_API_KEY=... or a raw AIza... key.
 */
export function parseImportedKeyFile(rawContent: string): ImportedCredentials {
  const trimmed = rawContent.trim();
  if (!trimmed) {
    throw new Error("Le fichier importé est vide.");
  }

  if (trimmed.startsWith("{")) {
    const parsed = parseServiceAccountJson(trimmed);
    return {
      provider: "vertex-ai",
      ...parsed,
    };
  }

  const envMatch = /^\s*(?:export\s+)?GEMINI_API_KEY\s*=\s*["']?([^\s"'\r\n]+)["']?/m.exec(trimmed);
  if (envMatch && envMatch[1]) {
    return {
      provider: "gemini-api",
      apiKey: envMatch[1].trim(),
    };
  }

  const rawKeyMatch = /\b(AIza[0-9A-Za-z_-]{20,})\b/.exec(trimmed);
  if (rawKeyMatch && rawKeyMatch[1]) {
    return {
      provider: "gemini-api",
      apiKey: rawKeyMatch[1].trim(),
    };
  }

  throw new Error(
    "Format non reconnu. Sélectionnez un fichier JSON de compte de service GCP ou un fichier .env/.txt contenant GEMINI_API_KEY."
  );
}
