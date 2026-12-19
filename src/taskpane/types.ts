export type ProviderId = "gemini-api" | "vertex-ai";

export type ThinkingLevel = "default" | "off" | "low" | "medium" | "high";

export interface ApiSecrets {
  geminiApiKey?: string;
  vertexProjectId?: string;
  vertexLocation?: string;
  vertexServiceAccountEmail?: string;
  vertexPrivateKey?: string;
}

export interface EncryptedVaultPayload {
  version: 1;
  saltBase64: string;
  ivBase64: string;
  ciphertextBase64: string;
  iterations: number;
}

export interface AppSettings {
  provider: ProviderId;
  model: string;
  thinkingLevel: ThinkingLevel;
  alwaysConfirmWrites: boolean;
  /** Encrypted secrets when a master password is set. */
  encryptedVault?: EncryptedVaultPayload;
  /** Unencrypted local secrets if the user opted out of a master password. */
  plainSecrets?: ApiSecrets;
}

export interface ToolCallRequest {
  id: string;
  name: string;
  args: Record<string, unknown>;
  /** Preserved opaque signature returned by Gemini 2.5+/3 thinking models. */
  thoughtSignature?: string;
}

export interface ToolCallResult {
  id: string;
  name: string;
  result: Record<string, unknown>;
}

export interface LlmMessage {
  role: "user" | "model";
  text?: string;
  toolCalls?: ToolCallRequest[];
  toolResults?: ToolCallResult[];
}

export interface JsonSchemaProperty {
  type: "string" | "number" | "integer" | "boolean" | "array" | "object";
  description?: string;
  enum?: string[];
  items?: JsonSchemaProperty;
  properties?: Record<string, JsonSchemaProperty>;
  required?: string[];
}

export interface LlmToolDefinition {
  name: string;
  description: string;
  parameters: {
    type: "object";
    properties: Record<string, JsonSchemaProperty>;
    required?: string[];
  };
}

export interface LlmResponse {
  text: string;
  toolCalls: ToolCallRequest[];
}

export interface LlmClient {
  generate(params: {
    systemPrompt: string;
    messages: LlmMessage[];
    tools: LlmToolDefinition[];
    model: string;
    thinkingLevel: ThinkingLevel;
  }): Promise<LlmResponse>;
  testConnection(model: string): Promise<string>;
}

export interface WritePreview {
  toolName: string;
  actionLabel: string;
  sheetName: string;
  rangeAddress?: string;
  overwriteCount: number;
  previewRows?: string[][];
  details?: string;
}

export interface ToolExecutionSummary {
  toolName: string;
  rangeLabel: string;
  summary: string;
  isWrite: boolean;
  rejected?: boolean;
  error?: boolean;
}
