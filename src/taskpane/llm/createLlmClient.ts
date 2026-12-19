import type { ApiSecrets, AppSettings, LlmClient } from "../types";
import { GeminiApiClient } from "./geminiApiClient";
import { VertexAiClient } from "./vertexAiClient";

export function createLlmClient(settings: AppSettings, secrets: ApiSecrets | null): LlmClient {
  if (!secrets) {
    throw new Error(
      "Identifiants non disponibles. Déverrouillez le coffre ou configurez vos Réglages."
    );
  }

  if (settings.provider === "gemini-api") {
    return new GeminiApiClient(secrets.geminiApiKey || "");
  }

  return new VertexAiClient({
    projectId: secrets.vertexProjectId || "",
    location: secrets.vertexLocation || "europe-west1",
    serviceAccountEmail: secrets.vertexServiceAccountEmail || "",
    privateKeyPem: secrets.vertexPrivateKey || "",
  });
}

export function formatFriendlyError(err: unknown): string {
  const raw = err instanceof Error ? err.message : String(err);
  const lower = raw.toLowerCase();

  if (
    lower.includes("api_key_invalid") ||
    lower.includes("api key not valid") ||
    lower.includes("401")
  ) {
    return `Clé API ou identifiants invalides. Vérifiez votre configuration dans les Réglages.\n\nDétail : ${raw}`;
  }
  if (lower.includes("429") || lower.includes("quota") || lower.includes("resource_exhausted")) {
    return `Quota API dépassé (429). Patientez quelques secondes ou vérifiez la facturation du projet Google.\n\nDétail : ${raw}`;
  }
  if (lower.includes("404") || lower.includes("not found")) {
    return `Modèle introuvable (${raw}). Vérifiez le nom du modèle dans les Réglages (ex. gemini-2.5-flash).`;
  }
  if (
    lower.includes("failed to fetch") ||
    lower.includes("networkerror") ||
    lower.includes("cors")
  ) {
    return `Erreur réseau ou CORS lors de l'appel à l'API Google. Vérifiez votre connexion internet (en mode Vertex AI, si un proxy/pare-feu bloque OAuth2, essayez le mode Clé API Google AI Studio).\n\nDétail : ${raw}`;
  }
  return raw;
}
