import { GoogleGenAI, Type } from "@google/genai";
import type { Content, FunctionDeclaration, Part, Schema } from "@google/genai";
import type {
  JsonSchemaProperty,
  LlmClient,
  LlmMessage,
  LlmResponse,
  LlmToolDefinition,
  ThinkingLevel,
  ToolCallRequest,
} from "../types";

function mapSchemaType(type: JsonSchemaProperty["type"]): Type {
  switch (type) {
    case "string":
      return Type.STRING;
    case "number":
      return Type.NUMBER;
    case "integer":
      return Type.INTEGER;
    case "boolean":
      return Type.BOOLEAN;
    case "array":
      return Type.ARRAY;
    case "object":
      return Type.OBJECT;
  }
}

function toGenAiSchema(prop: JsonSchemaProperty): Schema {
  const schema: Schema = {
    type: mapSchemaType(prop.type),
  };
  if (prop.description) {
    schema.description = prop.description;
  }
  if (prop.enum) {
    schema.enum = prop.enum;
  }
  if (prop.items) {
    schema.items = toGenAiSchema(prop.items);
  }
  if (prop.properties) {
    const mappedProps: Record<string, Schema> = {};
    for (const [key, value] of Object.entries(prop.properties)) {
      mappedProps[key] = toGenAiSchema(value);
    }
    schema.properties = mappedProps;
  }
  if (prop.required && prop.required.length > 0) {
    schema.required = prop.required;
  }
  return schema;
}

function toFunctionDeclarations(tools: LlmToolDefinition[]): FunctionDeclaration[] {
  return tools.map((tool) => ({
    name: tool.name,
    description: tool.description,
    parameters: toGenAiSchema({
      type: "object",
      properties: tool.parameters.properties,
      required: tool.parameters.required,
    }),
  }));
}

function toGenAiContents(messages: LlmMessage[]): Content[] {
  const contents: Content[] = [];
  for (const msg of messages) {
    const parts: Part[] = [];
    if (msg.text && msg.text.length > 0) {
      parts.push({ text: msg.text });
    }
    if (msg.toolCalls && msg.toolCalls.length > 0) {
      for (const call of msg.toolCalls) {
        const part: Part & { thoughtSignature?: string } = {
          functionCall: {
            id: call.id,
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
            id: res.id,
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

function buildThinkingConfig(level: ThinkingLevel): { thinkingBudget: number } | undefined {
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

export class GeminiApiClient implements LlmClient {
  private readonly ai: GoogleGenAI;

  constructor(apiKey: string) {
    if (!apiKey || !apiKey.trim()) {
      throw new Error("Clé API Gemini manquante. Configurez-la dans les Réglages.");
    }
    this.ai = new GoogleGenAI({ apiKey: apiKey.trim() });
  }

  async generate(params: {
    systemPrompt: string;
    messages: LlmMessage[];
    tools: LlmToolDefinition[];
    model: string;
    thinkingLevel: ThinkingLevel;
  }): Promise<LlmResponse> {
    const thinkingConfig = buildThinkingConfig(params.thinkingLevel);

    const response = await this.ai.models.generateContent({
      model: params.model,
      contents: toGenAiContents(params.messages),
      config: {
        systemInstruction: params.systemPrompt,
        tools:
          params.tools.length > 0
            ? [{ functionDeclarations: toFunctionDeclarations(params.tools) }]
            : undefined,
        ...(thinkingConfig ? { thinkingConfig } : {}),
      },
    });

    const candidate = response.candidates?.[0];
    const parts = candidate?.content?.parts ?? [];

    const textParts: string[] = [];
    const toolCalls: ToolCallRequest[] = [];

    for (let i = 0; i < parts.length; i += 1) {
      const part = parts[i] as Part & { thought?: boolean; thoughtSignature?: string };
      if (part.text && !part.thought) {
        textParts.push(part.text);
      }
      if (part.functionCall && part.functionCall.name) {
        toolCalls.push({
          id: part.functionCall.id || `call_${Date.now()}_${i}`,
          name: part.functionCall.name,
          args: (part.functionCall.args as Record<string, unknown>) || {},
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
    const response = await this.ai.models.generateContent({
      model,
      contents: "Réponds uniquement par OK.",
    });
    const text = response.text?.trim() || "OK";
    return `Connexion Google AI Studio réussie (${model}) : ${text}`;
  }
}
