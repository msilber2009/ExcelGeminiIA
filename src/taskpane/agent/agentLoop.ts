import { EXCEL_TOOL_DEFINITIONS, isWriteTool } from "../excel/tools";
import type {
  LlmClient,
  LlmMessage,
  ThinkingLevel,
  ToolCallRequest,
  ToolCallResult,
  ToolExecutionSummary,
  WritePreview,
} from "../types";
import { EXCEL_SYSTEM_PROMPT } from "./systemPrompt";

export const MAX_TOOL_CALLS_PER_TURN = 15;

export interface ToolRunner {
  buildWritePreview(toolName: string, args: Record<string, unknown>): Promise<WritePreview>;
  execute(
    toolName: string,
    args: Record<string, unknown>
  ): Promise<{ result: Record<string, unknown>; rangeLabel: string; summary: string }>;
}

export type WriteConfirmationDecision = "approve" | "approve-turn" | "reject";

export interface AgentTurnCallbacks {
  onStatus?(status: string): void;
  onWriteConfirm(preview: WritePreview): Promise<WriteConfirmationDecision | boolean>;
  onToolExecuted?(summary: ToolExecutionSummary): void;
}

export interface AgentTurnParams {
  client: LlmClient;
  history: LlmMessage[];
  userText: string;
  model: string;
  thinkingLevel: ThinkingLevel;
  alwaysConfirmWrites: boolean;
  toolRunner: ToolRunner;
  callbacks: AgentTurnCallbacks;
}

export interface AgentTurnResult {
  assistantText: string;
  updatedHistory: LlmMessage[];
  toolCallCount: number;
}

function getRangeLabelFromArgs(args: Record<string, unknown>): string {
  const feuille = typeof args.feuille === "string" ? args.feuille : "";
  const plage = typeof args.plage === "string" ? args.plage : "";
  if (feuille && plage) return `${feuille}!${plage}`;
  if (feuille) return feuille;
  if (typeof args.nom === "string" && args.nom) return args.nom;
  return "Classeur";
}

export async function runAgentTurn(params: AgentTurnParams): Promise<AgentTurnResult> {
  const messages: LlmMessage[] = [...params.history, { role: "user", text: params.userText }];
  let totalToolCalls = 0;
  const turnState = { autoApproveWrites: false };

  while (true) {
    params.callbacks.onStatus?.("Gemini réfléchit...");

    const response = await params.client.generate({
      systemPrompt: EXCEL_SYSTEM_PROMPT,
      messages,
      tools: EXCEL_TOOL_DEFINITIONS,
      model: params.model,
      thinkingLevel: params.thinkingLevel,
    });

    if (response.toolCalls.length === 0) {
      const finalText = response.text || "(Réponse vide du modèle.)";
      messages.push({ role: "model", text: finalText });
      return {
        assistantText: finalText,
        updatedHistory: messages,
        toolCallCount: totalToolCalls,
      };
    }

    messages.push({
      role: "model",
      text: response.text || undefined,
      toolCalls: response.toolCalls,
    });

    const toolResults: ToolCallResult[] = [];

    for (const call of response.toolCalls) {
      totalToolCalls += 1;
      if (totalToolCalls > MAX_TOOL_CALLS_PER_TURN) {
        const limitMsg = `Limite de sécurité atteinte (${MAX_TOOL_CALLS_PER_TURN} appels d'outils par message).`;
        toolResults.push({
          id: call.id,
          name: call.name,
          result: { erreur: limitMsg },
        });
        params.callbacks.onToolExecuted?.({
          toolName: call.name,
          rangeLabel: getRangeLabelFromArgs(call.args),
          summary: limitMsg,
          isWrite: isWriteTool(call.name),
          error: true,
        });
        continue;
      }

      const result = await executeSingleCall(call, params, turnState);
      toolResults.push(result);
    }

    messages.push({
      role: "user",
      toolResults,
    });

    if (totalToolCalls >= MAX_TOOL_CALLS_PER_TURN) {
      const stopText =
        "J'ai atteint la limite de sécurité de 15 appels d'outils pour ce message. Dis-moi si tu veux que je continue l'opération.";
      messages.push({ role: "model", text: stopText });
      return {
        assistantText: stopText,
        updatedHistory: messages,
        toolCallCount: totalToolCalls,
      };
    }
  }
}

async function executeSingleCall(
  call: ToolCallRequest,
  params: AgentTurnParams,
  turnState: { autoApproveWrites: boolean }
): Promise<ToolCallResult> {
  const write = isWriteTool(call.name);
  const fallbackRange = getRangeLabelFromArgs(call.args);

  if (write && params.alwaysConfirmWrites && !turnState.autoApproveWrites) {
    params.callbacks.onStatus?.(`Confirmation requise pour ${call.name}...`);
    try {
      const preview = await params.toolRunner.buildWritePreview(call.name, call.args);
      const decision = await params.callbacks.onWriteConfirm(preview);
      const approved = decision === true || decision === "approve" || decision === "approve-turn";
      if (decision === "approve-turn") {
        turnState.autoApproveWrites = true;
      }
      if (!approved) {
        params.callbacks.onToolExecuted?.({
          toolName: call.name,
          rangeLabel: preview.rangeAddress
            ? `${preview.sheetName}!${preview.rangeAddress}`
            : preview.sheetName,
          summary: "Refusé par l'utilisateur",
          isWrite: true,
          rejected: true,
        });
        return {
          id: call.id,
          name: call.name,
          result: { statut: "refusé par l'utilisateur" },
        };
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      params.callbacks.onToolExecuted?.({
        toolName: call.name,
        rangeLabel: fallbackRange,
        summary: `Erreur de préparation : ${message}`,
        isWrite: true,
        error: true,
      });
      return {
        id: call.id,
        name: call.name,
        result: { erreur: message },
      };
    }
  }

  params.callbacks.onStatus?.(`Exécution dans Excel : ${call.name}...`);
  try {
    const executed = await params.toolRunner.execute(call.name, call.args);
    params.callbacks.onToolExecuted?.({
      toolName: call.name,
      rangeLabel: executed.rangeLabel,
      summary: executed.summary,
      isWrite: write,
      error: Boolean(executed.result.erreur),
    });
    return {
      id: call.id,
      name: call.name,
      result: executed.result,
    };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    params.callbacks.onToolExecuted?.({
      toolName: call.name,
      rangeLabel: fallbackRange,
      summary: `Erreur : ${message}`,
      isWrite: write,
      error: true,
    });
    return {
      id: call.id,
      name: call.name,
      result: { erreur: message },
    };
  }
}
