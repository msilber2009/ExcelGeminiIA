/* global btoa, atob, globalThis, TextEncoder, BufferSource, fetch, URLSearchParams */
import type {
  JsonSchemaProperty,
  LlmClient,
  LlmMessage,
  LlmResponse,
  LlmToolDefinition,
  ThinkingLevel,
  ToolCallRequest,
} from "../types";

export interface VertexConfig {
  projectId: string;
  location: string;
  serviceAccountEmail: string;
  privateKeyPem: string;
}

interface CachedToken {
  accessToken: string;
  expiresAtMs: number;
}

function base64UrlEncodeBytes(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 1) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function base64UrlEncodeString(value: string): string {
  return base64UrlEncodeBytes(new TextEncoder().encode(value));
}

function pemToPkcs8Bytes(pem: string): Uint8Array {
  const cleaned = pem
    .replace(/\\n/g, "\n")
    .replace(/-----BEGIN [A-Z ]+-----/g, "")
    .replace(/-----END [A-Z ]+-----/g, "")
    .replace(/\s+/g, "");
  const binary = atob(cleaned);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function toVertexSchema(prop: JsonSchemaProperty): Record<string, unknown> {
  const schema: Record<string, unknown> = {
    type: prop.type.toUpperCase(),
  };
  if (prop.description) {
    schema.description = prop.description;
  }
  if (prop.enum) {
    schema.enum = prop.enum;
  }
  if (prop.items) {
    schema.items = toVertexSchema(prop.items);
  }
  if (prop.properties) {
    const mapped: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(prop.properties)) {
      mapped[k] = toVertexSchema(v);
    }
    schema.properties = mapped;
  }
  if (prop.required && prop.required.length > 0) {
    schema.required = prop.required;
  }
  return schema;
}

function toVertexContents(messages: LlmMessage[]): Array<Record<string, unknown>> {
  const contents: Array<Record<string, unknown>> = [];
  for (const msg of messages) {
    const parts: Array<Record<string, unknown>> = [];
    if (msg.text && msg.text.length > 0) {
      parts.push({ text: msg.text });
    }
    if (msg.toolCalls && msg.toolCalls.length > 0) {
      for (const call of msg.toolCalls) {
        const part: Record<string, unknown> = {
          functionCall: {
            name: call.name,
            args: call.args,
          },
        };
        if (call.thoughtSignature) {
          part.thoughtSignature = call.thoughtSignature;
        }
        parts.push(part);
      }
    }
    if (msg.toolResults && msg.toolResults.length > 0) {
      for (const res of msg.toolResults) {
        parts.push({
          functionResponse: {
            name: res.name,
            response: res.result,
          },
        });
      }
    }
    if (parts.length > 0) {
      contents.push({
        role: msg.role,
        parts,
      });
    }
  }
  return contents;
}

function buildVertexThinkingConfig(level: ThinkingLevel): { thinkingBudget: number } | undefined {
  switch (level) {
    case "off":
      return { thinkingBudget: 0 };
    case "low":
      return { thinkingBudget: 1024 };
    case "medium":
      return { thinkingBudget: 4096 };
    case "high":
      return { thinkingBudget: 12000 };
    default:
      return undefined;
  }
}

export class VertexAiClient implements LlmClient {
  private readonly cfg: VertexConfig;
  private cachedToken: CachedToken | null = null;

  constructor(cfg: VertexConfig) {
    if (!cfg.projectId || !cfg.location || !cfg.serviceAccountEmail || !cfg.privateKeyPem) {
      throw new Error("Configuration Vertex AI incomplète. Vérifiez les Réglages.");
    }
    this.cfg = cfg;
  }

  private async getAccessToken(): Promise<string> {
    if (this.cachedToken && Date.now() < this.cachedToken.expiresAtMs) {
      return this.cachedToken.accessToken;
    }

    const nowSec = Math.floor(Date.now() / 1000);
    const header = base64UrlEncodeString(JSON.stringify({ alg: "RS256", typ: "JWT" }));
    const claimSet = base64UrlEncodeString(
      JSON.stringify({
        iss: this.cfg.serviceAccountEmail,
        scope: "https://www.googleapis.com/auth/cloud-platform",
        aud: "https://oauth2.googleapis.com/token",
        iat: nowSec,
        exp: nowSec + 3600,
      })
    );
    const signingInput = `${header}.${claimSet}`;

    const keyBytes = pemToPkcs8Bytes(this.cfg.privateKeyPem);
    const cryptoKey = await globalThis.crypto.subtle.importKey(
      "pkcs8",
      keyBytes as BufferSource,
      { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
      false,
      ["sign"]
    );
    const signatureBuffer = await globalThis.crypto.subtle.sign(
      "RSASSA-PKCS1-v1_5",
      cryptoKey,
      new TextEncoder().encode(signingInput)
    );
    const assertion = `${signingInput}.${base64UrlEncodeBytes(new Uint8Array(signatureBuffer))}`;

    const tokenRes = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
        assertion,
      }),
    });

    if (!tokenRes.ok) {
      const errText = await tokenRes.text().catch(() => "");
      throw new Error(
        `Échec authentification GCP OAuth2 (${tokenRes.status}) : ${errText.slice(0, 240)}`
      );
    }

    const tokenJson = (await tokenRes.json()) as { access_token?: string; expires_in?: number };
    if (!tokenJson.access_token) {
      throw new Error("Jeton d'accès GCP introuvable dans la réponse OAuth2.");
    }

    const expiresInMs = Math.max(60, (tokenJson.expires_in ?? 3600) - 300) * 1000;
    this.cachedToken = {
      accessToken: tokenJson.access_token,
      expiresAtMs: Date.now() + expiresInMs,
    };
    return tokenJson.access_token;
  }

  private endpointUrl(model: string): string {
    const loc = encodeURIComponent(this.cfg.location.trim());
    const proj = encodeURIComponent(this.cfg.projectId.trim());
    const mdl = encodeURIComponent(model.trim());
    const host =
      loc === "global" ? "aiplatform.googleapis.com" : `${loc}-aiplatform.googleapis.com`;
    return `https://${host}/v1/projects/${proj}/locations/${loc}/publishers/google/models/${mdl}:generateContent`;
  }

  async generate(params: {
    systemPrompt: string;
    messages: LlmMessage[];
    tools: LlmToolDefinition[];
    model: string;
    thinkingLevel: ThinkingLevel;
  }): Promise<LlmResponse> {
    const token = await this.getAccessToken();
    const thinkingConfig = buildVertexThinkingConfig(params.thinkingLevel);

    const body: Record<string, unknown> = {
      systemInstruction: {
        parts: [{ text: params.systemPrompt }],
      },
      contents: toVertexContents(params.messages),
      generationConfig: {
        ...(thinkingConfig ? { thinkingConfig } : {}),
      },
    };

    if (params.tools.length > 0) {
      body.tools = [
        {
          functionDeclarations: params.tools.map((tool) => ({
            name: tool.name,
            description: tool.description,
            parameters: toVertexSchema({
              type: "object",
              properties: tool.parameters.properties,
              required: tool.parameters.required,
            }),
          })),
        },
      ];
    }

    const res = await fetch(this.endpointUrl(params.model), {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(body),
    });

    if (!res.ok) {
      const errText = await res.text().catch(() => "");
      throw new Error(`Erreur Vertex AI (${res.status}) : ${errText.slice(0, 300)}`);
    }

    const json = (await res.json()) as {
      candidates?: Array<{
        content?: {
          parts?: Array<{
            text?: string;
            thought?: boolean;
            thoughtSignature?: string;
            functionCall?: { name?: string; args?: Record<string, unknown> };
          }>;
        };
      }>;
    };

    const parts = json.candidates?.[0]?.content?.parts ?? [];
    const textParts: string[] = [];
    const toolCalls: ToolCallRequest[] = [];

    for (let i = 0; i < parts.length; i += 1) {
      const part = parts[i];
      if (part.text && !part.thought) {
        textParts.push(part.text);
      }
      if (part.functionCall && part.functionCall.name) {
        toolCalls.push({
          id: `vcall_${Date.now()}_${i}`,
          name: part.functionCall.name,
          args: part.functionCall.args || {},
          thoughtSignature: part.thoughtSignature,
        });
      }
    }

    return {
      text: textParts.join("\n").trim(),
      toolCalls,
    };
  }

  async testConnection(model: string): Promise<string> {
    const response = await this.generate({
      systemPrompt: "Tu es un test de connectivité.",
      messages: [{ role: "user", text: "Réponds uniquement par OK." }],
      tools: [],
      model,
      thinkingLevel: "off",
    });
    return `Connexion Vertex AI réussie (${this.cfg.projectId} / ${model}) : ${response.text || "OK"}`;
  }
}
