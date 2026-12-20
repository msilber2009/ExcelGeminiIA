import { describe, expect, it } from "vitest";
import { decryptSecrets, encryptSecrets } from "../src/taskpane/crypto/vault";
import { parseServiceAccountJson } from "../src/taskpane/storage/settingsStore";
import { renderMarkdown } from "../src/taskpane/ui/markdown";
import { normalizeValuesMatrix } from "../src/taskpane/excel/excelExecutor";
import { MAX_TOOL_CALLS_PER_TURN, runAgentTurn } from "../src/taskpane/agent/agentLoop";
import { LlmClient, LlmResponse, WritePreview } from "../src/taskpane/types";

describe("AES-256-GCM Vault", () => {
  it("encrypts and decrypts secrets with the right master password", async () => {
    const secrets = {
      geminiApiKey: "AIzaSyTestKey1234567890",
      vertexProjectId: "my-gcp-project",
      vertexLocation: "europe-west1",
    };
    const encrypted = await encryptSecrets(secrets, "mon-code-secret");
    expect(encrypted.ciphertextBase64).not.toContain("AIzaSy");

    const decrypted = await decryptSecrets(encrypted, "mon-code-secret");
    expect(decrypted).toEqual(secrets);
  });

  it("rejects decryption with a wrong password", async () => {
    const encrypted = await encryptSecrets({ geminiApiKey: "AIzaSySecret" }, "bon-mdp");
    await expect(decryptSecrets(encrypted, "mauvais-mdp")).rejects.toThrow("Mot de passe maître incorrect");
  });
});

describe("Service Account JSON parser", () => {
  it("extracts project_id, client_email and private_key", () => {
    const raw = JSON.stringify({
      project_id: "lumapps-internal-vertex",
      client_email: "bot@lumapps-internal-vertex.iam.gserviceaccount.com",
      private_key: "-----BEGIN PRIVATE KEY-----\\nABC\\n-----END PRIVATE KEY-----\\n",
    });
    const parsed = parseServiceAccountJson(raw);
    expect(parsed.projectId).toBe("lumapps-internal-vertex");
    expect(parsed.clientEmail).toBe("bot@lumapps-internal-vertex.iam.gserviceaccount.com");
    expect(parsed.privateKey).toContain("-----BEGIN PRIVATE KEY-----\nABC");
  });
});

describe("Markdown renderer", () => {
  it("escapes raw HTML to prevent XSS and renders bold, list, and table", () => {
    const md = [
      "Total : **120,50 €** <script>alert(1)</script>",
      "",
      "| Catégorie | Montant |",
      "| --- | --- |",
      "| Courses | `80 €` |",
    ].join("\n");

    const html = renderMarkdown(md);
    expect(html).not.toContain("<script>");
    expect(html).toContain("&lt;script&gt;");
    expect(html).toContain("<strong>120,50 €</strong>");
    expect(html).toContain('<table class="md-table">');
    expect(html).toContain("<code>80 €</code>");
  });

  it("renders #### headings, tables without preceding blank line, hr, blockquote, and strikethrough", () => {
    const md = [
      "#### Détail par catégorie",
      "Voici le résumé :",
      "| Poste | Montant |",
      "| :--- | ---: |",
      "| **Loyer** | 950 € |",
      "| ~~Ancien~~ | 0 € |",
      "---",
      "> Note : chiffres issus de `Budget!B2:C10`",
    ].join("\n");

    const html = renderMarkdown(md);
    expect(html).not.toContain("####");
    expect(html).toContain('<h6 class="md-h4">Détail par catégorie</h6>');
    expect(html).toContain('<table class="md-table">');
    expect(html).toContain("<td><strong>Loyer</strong></td>");
    expect(html).toContain("<del>Ancien</del>");
    expect(html).toContain("<hr />");
    expect(html).toContain("<blockquote>Note : chiffres issus de <code>Budget!B2:C10</code></blockquote>");
  });
});

describe("Excel matrix normalizer", () => {
  it("keeps formulas as strings and converts numeric strings to numbers", () => {
    const matrix = normalizeValuesMatrix([
      ["Catégorie", "Montant"],
      ["Courses", "42.5"],
      ["Total", "=SUM(B2:B2)"],
    ]);
    expect(matrix).toEqual([
      ["Catégorie", "Montant"],
      ["Courses", 42.5],
      ["Total", "=SUM(B2:B2)"],
    ]);
  });

  it("rejects ragged 2D arrays", () => {
    expect(() => normalizeValuesMatrix([["A", "B"], ["C"]])).toThrow("même nombre de colonnes");
  });
});

describe("Agent loop", () => {
  it("executes read tools without confirmation and returns final answer", async () => {
    let callIdx = 0;
    const responses: LlmResponse[] = [
      {
        text: "",
        toolCalls: [{ id: "1", name: "lister_feuilles", args: {} }],
      },
      {
        text: "Votre classeur contient la feuille Budget.",
        toolCalls: [],
      },
    ];

    const client: LlmClient = {
      generate: async () => responses[callIdx++],
      testConnection: async () => "OK",
    };

    let confirmCalled = false;
    const result = await runAgentTurn({
      client,
      history: [],
      userText: "Quelles feuilles ai-je ?",
      model: "gemini-2.5-flash",
      thinkingLevel: "default",
      alwaysConfirmWrites: true,
      toolRunner: {
        buildWritePreview: async () => ({
          toolName: "",
          actionLabel: "",
          sheetName: "",
          overwriteCount: 0,
        }),
        execute: async () => ({
          result: { feuilles: [{ nom: "Budget" }] },
          rangeLabel: "Classeur",
          summary: "1 feuille",
        }),
      },
      callbacks: {
        onWriteConfirm: async () => {
          confirmCalled = true;
          return true;
        },
      },
    });

    expect(confirmCalled).toBe(false);
    expect(result.assistantText).toBe("Votre classeur contient la feuille Budget.");
    expect(result.toolCallCount).toBe(1);
  });

  it("sends 'refusé par l'utilisateur' to the model when a write is rejected", async () => {
    const seenMessages: unknown[] = [];
    let callIdx = 0;
    const client: LlmClient = {
      generate: async (params) => {
        seenMessages.push(JSON.parse(JSON.stringify(params.messages)));
        if (callIdx++ === 0) {
          return {
            text: "",
            toolCalls: [{ id: "w1", name: "creer_feuille", args: { nom: "Synthèse" } }],
          };
        }
        return { text: "Bien noté, je n'ai rien créé.", toolCalls: [] };
      },
      testConnection: async () => "OK",
    };

    let executedWrite = false;
    const result = await runAgentTurn({
      client,
      history: [],
      userText: "Crée une feuille Synthèse",
      model: "gemini-2.5-flash",
      thinkingLevel: "default",
      alwaysConfirmWrites: true,
      toolRunner: {
        buildWritePreview: async (): Promise<WritePreview> => ({
          toolName: "creer_feuille",
          actionLabel: "Créer une feuille",
          sheetName: "Synthèse",
          overwriteCount: 0,
        }),
        execute: async () => {
          executedWrite = true;
          return { result: { ok: true }, rangeLabel: "Synthèse", summary: "Créée" };
        },
      },
      callbacks: {
        onWriteConfirm: async () => false,
      },
    });

    expect(executedWrite).toBe(false);
    expect(result.assistantText).toBe("Bien noté, je n'ai rien créé.");
    const secondTurnMsgs = seenMessages[1] as Array<{ toolResults?: Array<{ result: Record<string, unknown> }> }>;
    const toolResMsg = secondTurnMsgs.find((m) => m.toolResults);
    expect(toolResMsg?.toolResults?.[0].result).toEqual({ statut: "refusé par l'utilisateur" });
  });

  it("stops after MAX_TOOL_CALLS_PER_TURN safety limit", async () => {
    const client: LlmClient = {
      generate: async () => ({
        text: "",
        toolCalls: [{ id: "loop", name: "lister_feuilles", args: {} }],
      }),
      testConnection: async () => "OK",
    };

    const result = await runAgentTurn({
      client,
      history: [],
      userText: "Boucle infinie",
      model: "gemini-2.5-flash",
      thinkingLevel: "default",
      alwaysConfirmWrites: true,
      toolRunner: {
        buildWritePreview: async () => ({
          toolName: "",
          actionLabel: "",
          sheetName: "",
          overwriteCount: 0,
        }),
        execute: async () => ({
          result: { ok: true },
          rangeLabel: "Classeur",
          summary: "OK",
        }),
      },
      callbacks: {
        onWriteConfirm: async () => true,
      },
    });

    expect(result.toolCallCount).toBe(MAX_TOOL_CALLS_PER_TURN);
    expect(result.assistantText).toContain("15 appels d'outils");
  });
});
