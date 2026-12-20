/* global Office, document, HTMLElement, HTMLInputElement, HTMLSelectElement, HTMLTextAreaElement, HTMLButtonElement */
import { runAgentTurn } from "./agent/agentLoop";
import type { WriteConfirmationDecision } from "./agent/agentLoop";
import { decryptSecrets, encryptSecrets } from "./crypto/vault";
import { buildWritePreview, executeExcelTool } from "./excel/excelExecutor";
import { createLlmClient, formatFriendlyError } from "./llm/createLlmClient";
import {
  createConversationId,
  deleteConversation,
  deriveConversationTitle,
  loadChatStore,
  saveChatStore,
  upsertConversation,
} from "./storage/chatStore";
import type { ChatStoreState, SavedConversation, UiTimelineItem } from "./storage/chatStore";
import {
  DEFAULT_MODEL,
  hasStoredCredentials,
  isSecretsConfigured,
  loadSettings,
  parseImportedKeyFile,
  parseServiceAccountJson,
  saveSettings,
  wipeAllSecrets,
} from "./storage/settingsStore";
import type {
  ApiSecrets,
  AppSettings,
  LlmMessage,
  ProviderId,
  ThinkingLevel,
  ToolExecutionSummary,
  WritePreview,
} from "./types";
import { renderMarkdown } from "./ui/markdown";

let currentSettings: AppSettings;
let unlockedSecrets: ApiSecrets | null = null;
let chatStore: ChatStoreState = { activeId: null, conversations: [] };
let activeConvId: string | null = null;
let activeConvTitle = "Nouvelle conversation";
let activeConvCreatedAt = Date.now();
let conversationHistory: LlmMessage[] = [];
let activeTimeline: UiTimelineItem[] = [];
let isBusy = false;

function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) {
    throw new Error(`Élément DOM introuvable : #${id}`);
  }
  return el as T;
}

function showView(view: "chat" | "settings" | "unlock" | "history"): void {
  byId("view-chat").classList.toggle("hidden", view !== "chat");
  byId("view-settings").classList.toggle("hidden", view !== "settings");
  byId("view-unlock").classList.toggle("hidden", view !== "unlock");
  byId("view-history").classList.toggle("hidden", view !== "history");
}

function updateHeaderAndBanner(): void {
  byId("active-model-badge").textContent = `${currentSettings.model} (${
    currentSettings.provider === "vertex-ai" ? "Vertex" : "AI Studio"
  })`;

  const hasVault = Boolean(currentSettings.encryptedVault);
  byId("btn-lock").classList.toggle("hidden", !hasVault || !unlockedSecrets);

  const ready = isSecretsConfigured(currentSettings.provider, unlockedSecrets);
  byId("setup-banner").classList.toggle("hidden", ready);
}

function setStatus(text: string | null): void {
  const bar = byId("status-bar");
  if (!text) {
    bar.classList.add("hidden");
    return;
  }
  byId("status-text").textContent = text;
  bar.classList.remove("hidden");
}

function clearEmptyState(): void {
  const container = byId("chat-messages");
  const empty = container.querySelector(".empty-state");
  if (empty) {
    empty.remove();
  }
}

function scrollChatToBottom(): void {
  const container = byId("chat-messages");
  container.scrollTop = container.scrollHeight;
}

function appendUserMessage(text: string): void {
  clearEmptyState();
  const div = document.createElement("div");
  div.className = "msg msg-user";
  div.textContent = text;
  byId("chat-messages").appendChild(div);
  scrollChatToBottom();
}

function appendAssistantMessage(markdownText: string): void {
  clearEmptyState();
  const div = document.createElement("div");
  div.className = "msg msg-assistant";
  div.innerHTML = renderMarkdown(markdownText);
  byId("chat-messages").appendChild(div);
  scrollChatToBottom();
}

function appendErrorMessage(text: string): void {
  clearEmptyState();
  const div = document.createElement("div");
  div.className = "msg msg-error";
  div.textContent = text;
  byId("chat-messages").appendChild(div);
  scrollChatToBottom();
}

function appendToolSummary(info: ToolExecutionSummary): void {
  clearEmptyState();
  const details = document.createElement("details");
  details.className = "tool-item";
  if (info.rejected) {
    details.classList.add("tool-rejected");
  } else if (info.error) {
    details.classList.add("tool-error");
  } else if (info.isWrite) {
    details.classList.add("tool-write");
  }

  const summary = document.createElement("summary");
  summary.textContent = `${info.toolName} · ${info.rangeLabel}`;

  const body = document.createElement("div");
  body.className = "tool-meta";
  body.textContent = info.summary;

  details.appendChild(summary);
  details.appendChild(body);
  byId("chat-messages").appendChild(details);
  scrollChatToBottom();
}

function requestWriteConfirmation(preview: WritePreview): Promise<WriteConfirmationDecision> {
  clearEmptyState();
  return new Promise((resolve) => {
    const card = document.createElement("div");
    card.className = "confirm-card";

    const title = document.createElement("div");
    title.className = "confirm-title";
    title.textContent = `Confirmation requise : ${preview.actionLabel}`;
    card.appendChild(title);

    const target = document.createElement("div");
    target.className = "confirm-target";
    target.textContent = preview.rangeAddress
      ? `${preview.sheetName}!${preview.rangeAddress}`
      : preview.sheetName;
    card.appendChild(target);

    if (preview.details) {
      const det = document.createElement("div");
      det.className = "muted";
      det.textContent = preview.details;
      card.appendChild(det);
    }

    if (preview.overwriteCount > 0) {
      const warn = document.createElement("div");
      warn.className = "overwrite-warning";
      warn.textContent = `Attention : écrase ${preview.overwriteCount} cellule(s) non vide(s).`;
      card.appendChild(warn);
    }

    if (preview.previewRows && preview.previewRows.length > 0) {
      const wrap = document.createElement("div");
      wrap.className = "md-table-wrap";
      const table = document.createElement("table");
      table.className = "md-table";
      const tbody = document.createElement("tbody");
      for (const row of preview.previewRows) {
        const tr = document.createElement("tr");
        for (const cell of row) {
          const td = document.createElement("td");
          td.textContent = cell;
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      table.appendChild(tbody);
      wrap.appendChild(table);
      card.appendChild(wrap);
    }

    const actions = document.createElement("div");
    actions.className = "row-actions";

    const btnApply = document.createElement("button");
    btnApply.type = "button";
    btnApply.className = "btn btn-primary";
    btnApply.textContent = "Appliquer";

    const btnApplyAll = document.createElement("button");
    btnApplyAll.type = "button";
    btnApplyAll.className = "btn btn-secondary";
    btnApplyAll.textContent = "Tout autoriser (ce message)";

    const btnReject = document.createElement("button");
    btnReject.type = "button";
    btnReject.className = "btn btn-danger-ghost";
    btnReject.textContent = "Refuser";

    const finalize = (decision: WriteConfirmationDecision) => {
      btnApply.disabled = true;
      btnApplyAll.disabled = true;
      btnReject.disabled = true;
      actions.remove();
      const status = document.createElement("div");
      status.className = "confirm-status";
      if (decision === "approve-turn") {
        status.textContent = "Approuvé en lot pour tout ce message.";
      } else if (decision === "approve") {
        status.textContent = "Action approuvée.";
      } else {
        status.textContent = "Action refusée par l'utilisateur.";
      }
      card.appendChild(status);
      resolve(decision);
    };

    btnApply.addEventListener("click", () => finalize("approve"));
    btnApplyAll.addEventListener("click", () => finalize("approve-turn"));
    btnReject.addEventListener("click", () => finalize("reject"));

    actions.appendChild(btnApply);
    actions.appendChild(btnApplyAll);
    actions.appendChild(btnReject);
    card.appendChild(actions);

    byId("chat-messages").appendChild(card);
    scrollChatToBottom();
  });
}

function populateSettingsForm(): void {
  const providerSelect = byId<HTMLSelectElement>("select-provider");
  providerSelect.value = currentSettings.provider;
  toggleProviderFields(currentSettings.provider);

  byId<HTMLInputElement>("input-model").value = currentSettings.model || DEFAULT_MODEL;
  byId<HTMLSelectElement>("select-thinking").value = currentSettings.thinkingLevel || "default";
  byId<HTMLInputElement>("check-confirm-writes").checked = currentSettings.alwaysConfirmWrites;

  byId<HTMLInputElement>("input-gemini-key").value = unlockedSecrets?.geminiApiKey || "";
  byId<HTMLInputElement>("input-vertex-project").value = unlockedSecrets?.vertexProjectId || "";
  byId<HTMLInputElement>("input-vertex-location").value =
    unlockedSecrets?.vertexLocation || "europe-west1";
  byId<HTMLInputElement>("input-vertex-email").value =
    unlockedSecrets?.vertexServiceAccountEmail || "";
  byId<HTMLTextAreaElement>("input-vertex-key").value = unlockedSecrets?.vertexPrivateKey || "";
  byId<HTMLInputElement>("input-master-password").value = "";
  byId<HTMLTextAreaElement>("input-sa-json").value = "";

  setSettingsFeedback(null, "success");
}

function toggleProviderFields(provider: ProviderId): void {
  byId("fields-vertex").classList.toggle("hidden", provider !== "vertex-ai");
  byId("fields-gemini-api").classList.toggle("hidden", provider !== "gemini-api");
}

function setSettingsFeedback(message: string | null, kind: "success" | "error"): void {
  const box = byId("settings-feedback");
  if (!message) {
    box.classList.add("hidden");
    return;
  }
  box.textContent = message;
  box.className = `alert ${kind === "success" ? "alert-success" : "alert-error"}`;
}

function readSecretsFromForm(): ApiSecrets {
  return {
    geminiApiKey: byId<HTMLInputElement>("input-gemini-key").value.trim(),
    vertexProjectId: byId<HTMLInputElement>("input-vertex-project").value.trim(),
    vertexLocation: byId<HTMLInputElement>("input-vertex-location").value.trim() || "europe-west1",
    vertexServiceAccountEmail: byId<HTMLInputElement>("input-vertex-email").value.trim(),
    vertexPrivateKey: byId<HTMLTextAreaElement>("input-vertex-key")
      .value.replace(/\\n/g, "\n")
      .trim(),
  };
}

async function persistActiveConversation(): Promise<void> {
  if (activeTimeline.length === 0) return;
  if (!activeConvId) {
    activeConvId = createConversationId();
    activeConvCreatedAt = Date.now();
  }
  const conv: SavedConversation = {
    id: activeConvId,
    title: activeConvTitle,
    createdAt: activeConvCreatedAt,
    updatedAt: Date.now(),
    llmHistory: conversationHistory,
    timeline: activeTimeline,
  };
  chatStore = upsertConversation(chatStore, conv);
  await saveChatStore(chatStore);
}

function renderActiveTimeline(): void {
  const container = byId("chat-messages");
  container.innerHTML = "";
  if (activeTimeline.length === 0) {
    container.innerHTML = `
      <div class="empty-state">
        <p class="empty-title">Prêt à piloter votre classeur</p>
        <p class="muted">
          Exemples : « Résume mes dépenses du mois par catégorie » ou « Crée une feuille Synthèse avec des
          formules SUMIFS ».
        </p>
      </div>
    `;
    return;
  }
  for (const item of activeTimeline) {
    if (item.kind === "user") {
      appendUserMessage(item.text);
    } else if (item.kind === "assistant") {
      appendAssistantMessage(item.markdown);
    } else if (item.kind === "tool") {
      appendToolSummary(item.info);
    } else if (item.kind === "error") {
      appendErrorMessage(item.text);
    }
  }
}

function openConversation(conv: SavedConversation): void {
  activeConvId = conv.id;
  activeConvTitle = conv.title;
  activeConvCreatedAt = conv.createdAt;
  conversationHistory = [...conv.llmHistory];
  activeTimeline = [...conv.timeline];
  chatStore = { ...chatStore, activeId: conv.id };
  void saveChatStore(chatStore);
  renderActiveTimeline();
  showView("chat");
}

function renderHistoryView(): void {
  const list = byId("history-list");
  list.innerHTML = "";

  if (chatStore.conversations.length === 0) {
    const empty = document.createElement("p");
    empty.className = "muted";
    empty.textContent = "Aucune conversation enregistrée pour le moment.";
    list.appendChild(empty);
    return;
  }

  for (const conv of chatStore.conversations) {
    const card = document.createElement("div");
    card.className = "history-card";
    if (conv.id === activeConvId) {
      card.classList.add("history-active");
    }

    const main = document.createElement("div");
    main.className = "history-main";

    const title = document.createElement("div");
    title.className = "history-title";
    title.textContent = conv.title;

    const msgCount = conv.timeline.filter((t) => t.kind === "user").length;
    const dateStr = new Date(conv.updatedAt).toLocaleString("fr-FR", {
      day: "2-digit",
      month: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
    });
    const meta = document.createElement("div");
    meta.className = "history-meta";
    meta.textContent = `${dateStr} · ${msgCount} question(s)${conv.id === activeConvId ? " · active" : ""}`;

    main.appendChild(title);
    main.appendChild(meta);
    main.addEventListener("click", () => openConversation(conv));

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "history-delete";
    delBtn.title = "Supprimer cette conversation";
    delBtn.textContent = "✕";
    delBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      const wasActive = conv.id === activeConvId;
      chatStore = deleteConversation(chatStore, conv.id);
      void saveChatStore(chatStore);
      if (wasActive) {
        const next = chatStore.conversations[0];
        if (next) {
          openConversation(next);
          showView("history");
        } else {
          resetConversation();
        }
      }
      renderHistoryView();
    });

    card.appendChild(main);
    card.appendChild(delBtn);
    list.appendChild(card);
  }
}

async function handleSendMessage(): Promise<void> {
  if (isBusy) return;
  const input = byId<HTMLTextAreaElement>("chat-input");
  const text = input.value.trim();
  if (!text) return;

  if (!isSecretsConfigured(currentSettings.provider, unlockedSecrets)) {
    appendErrorMessage(
      "Aucune clé API configurée. Ouvrez Réglages pour renseigner votre API Gemini ou Vertex AI."
    );
    return;
  }

  input.value = "";
  if (activeTimeline.length === 0) {
    activeConvTitle = deriveConversationTitle(text);
  }
  activeTimeline.push({ kind: "user", text });
  appendUserMessage(text);
  void persistActiveConversation();

  isBusy = true;
  byId<HTMLButtonElement>("btn-send").disabled = true;

  try {
    const client = createLlmClient(currentSettings, unlockedSecrets);
    const turn = await runAgentTurn({
      client,
      history: conversationHistory,
      userText: text,
      model: currentSettings.model,
      thinkingLevel: currentSettings.thinkingLevel,
      alwaysConfirmWrites: currentSettings.alwaysConfirmWrites,
      toolRunner: {
        buildWritePreview,
        execute: executeExcelTool,
      },
      callbacks: {
        onStatus: (status) => setStatus(status),
        onWriteConfirm: (preview) => requestWriteConfirmation(preview),
        onToolExecuted: (summary) => {
          activeTimeline.push({ kind: "tool", info: summary });
          appendToolSummary(summary);
          void persistActiveConversation();
        },
      },
    });
    conversationHistory = turn.updatedHistory;
    activeTimeline.push({ kind: "assistant", markdown: turn.assistantText });
    appendAssistantMessage(turn.assistantText);
    await persistActiveConversation();
  } catch (err) {
    const friendly = formatFriendlyError(err);
    activeTimeline.push({ kind: "error", text: friendly });
    appendErrorMessage(friendly);
    await persistActiveConversation();
  } finally {
    isBusy = false;
    byId<HTMLButtonElement>("btn-send").disabled = false;
    setStatus(null);
  }
}

function resetConversation(): void {
  activeConvId = null;
  activeConvTitle = "Nouvelle conversation";
  activeConvCreatedAt = Date.now();
  conversationHistory = [];
  activeTimeline = [];
  chatStore = { ...chatStore, activeId: null };
  void saveChatStore(chatStore);
  renderActiveTimeline();
}

function bindEvents(): void {
  // Chat submit + Enter / Shift+Enter
  byId("form-chat").addEventListener("submit", (e) => {
    e.preventDefault();
    void handleSendMessage();
  });

  byId<HTMLTextAreaElement>("chat-input").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      void handleSendMessage();
    }
  });

  byId("btn-history").addEventListener("click", () => {
    if (!isBusy) {
      renderHistoryView();
      showView("history");
    }
  });

  byId("btn-close-history").addEventListener("click", () => {
    if (currentSettings.encryptedVault && !unlockedSecrets) {
      showView("unlock");
    } else {
      showView("chat");
    }
  });

  byId("btn-clear-history").addEventListener("click", () => {
    chatStore = { activeId: null, conversations: [] };
    void saveChatStore(chatStore);
    resetConversation();
    renderHistoryView();
  });

  byId("btn-new-chat").addEventListener("click", () => {
    if (!isBusy) {
      resetConversation();
      showView("chat");
    }
  });

  byId("btn-settings").addEventListener("click", () => {
    populateSettingsForm();
    showView("settings");
  });

  byId("btn-close-settings").addEventListener("click", () => {
    if (currentSettings.encryptedVault && !unlockedSecrets) {
      showView("unlock");
    } else {
      showView("chat");
    }
  });

  byId("btn-lock").addEventListener("click", () => {
    unlockedSecrets = null;
    updateHeaderAndBanner();
    byId<HTMLInputElement>("input-unlock-password").value = "";
    byId("unlock-error").classList.add("hidden");
    showView("unlock");
  });

  byId<HTMLSelectElement>("select-provider").addEventListener("change", (e) => {
    const val = (e.target as HTMLSelectElement).value as ProviderId;
    toggleProviderFields(val);
  });

  const fileInput = byId<HTMLInputElement>("input-import-file");
  byId("btn-import-file").addEventListener("click", () => {
    fileInput.value = "";
    fileInput.click();
  });

  fileInput.addEventListener("change", async () => {
    const file = fileInput.files?.[0];
    if (!file) return;
    try {
      const content = await file.text();
      const imported = parseImportedKeyFile(content);
      const providerSelect = byId<HTMLSelectElement>("select-provider");
      providerSelect.value = imported.provider;
      toggleProviderFields(imported.provider);

      if (imported.provider === "vertex-ai") {
        byId<HTMLInputElement>("input-vertex-project").value = imported.projectId;
        byId<HTMLInputElement>("input-vertex-email").value = imported.clientEmail;
        byId<HTMLTextAreaElement>("input-vertex-key").value = imported.privateKey;
        if (!byId<HTMLInputElement>("input-vertex-location").value.trim()) {
          byId<HTMLInputElement>("input-vertex-location").value = "europe-west1";
        }
        setSettingsFeedback(
          `Compte de service GCP importé depuis « ${file.name} » (${imported.projectId}). Cliquez sur Enregistrer ou Tester la connexion.`,
          "success"
        );
      } else {
        byId<HTMLInputElement>("input-gemini-key").value = imported.apiKey;
        setSettingsFeedback(
          `Clé API Gemini importée depuis « ${file.name} ». Cliquez sur Enregistrer ou Tester la connexion.`,
          "success"
        );
      }
    } catch (err) {
      setSettingsFeedback(err instanceof Error ? err.message : String(err), "error");
    }
  });

  byId("btn-parse-sa").addEventListener("click", () => {
    try {
      const raw = byId<HTMLTextAreaElement>("input-sa-json").value;
      const parsed = parseServiceAccountJson(raw);
      byId<HTMLInputElement>("input-vertex-project").value = parsed.projectId;
      byId<HTMLInputElement>("input-vertex-email").value = parsed.clientEmail;
      byId<HTMLTextAreaElement>("input-vertex-key").value = parsed.privateKey;
      byId<HTMLTextAreaElement>("input-sa-json").value = "";
      setSettingsFeedback(
        "Champs du compte de service extraits. Cliquez sur Enregistrer.",
        "success"
      );
    } catch (err) {
      setSettingsFeedback(err instanceof Error ? err.message : String(err), "error");
    }
  });

  byId("form-settings").addEventListener("submit", async (e) => {
    e.preventDefault();
    try {
      const provider = byId<HTMLSelectElement>("select-provider").value as ProviderId;
      const model = byId<HTMLInputElement>("input-model").value.trim() || DEFAULT_MODEL;
      const thinkingLevel = byId<HTMLSelectElement>("select-thinking").value as ThinkingLevel;
      const alwaysConfirmWrites = byId<HTMLInputElement>("check-confirm-writes").checked;
      const masterPassword = byId<HTMLInputElement>("input-master-password").value;
      const secrets = readSecretsFromForm();

      const nextSettings: AppSettings = {
        provider,
        model,
        thinkingLevel,
        alwaysConfirmWrites,
      };

      if (masterPassword) {
        nextSettings.encryptedVault = await encryptSecrets(secrets, masterPassword);
      } else {
        nextSettings.plainSecrets = secrets;
      }

      await saveSettings(nextSettings);
      currentSettings = nextSettings;
      unlockedSecrets = secrets;
      updateHeaderAndBanner();
      setSettingsFeedback(
        masterPassword
          ? "Réglages enregistrés et identifiants chiffrés (AES-256-GCM)."
          : "Réglages enregistrés en stockage local.",
        "success"
      );
    } catch (err) {
      setSettingsFeedback(err instanceof Error ? err.message : String(err), "error");
    }
  });

  byId("btn-test-connection").addEventListener("click", async () => {
    setSettingsFeedback("Test de connexion en cours...", "success");
    try {
      const provider = byId<HTMLSelectElement>("select-provider").value as ProviderId;
      const model = byId<HTMLInputElement>("input-model").value.trim() || DEFAULT_MODEL;
      const tempSettings: AppSettings = {
        ...currentSettings,
        provider,
        model,
      };
      const client = createLlmClient(tempSettings, readSecretsFromForm());
      const result = await client.testConnection(model);
      setSettingsFeedback(result, "success");
    } catch (err) {
      setSettingsFeedback(formatFriendlyError(err), "error");
    }
  });

  const handleWipe = async () => {
    currentSettings = await wipeAllSecrets(currentSettings);
    unlockedSecrets = null;
    updateHeaderAndBanner();
    populateSettingsForm();
    setSettingsFeedback("Tous les identifiants locaux ont été effacés.", "success");
    showView("settings");
  };

  byId("btn-wipe-secrets").addEventListener("click", () => {
    void handleWipe();
  });

  byId("btn-unlock-wipe").addEventListener("click", () => {
    void handleWipe();
  });

  byId("form-unlock").addEventListener("submit", async (e) => {
    e.preventDefault();
    const errBox = byId("unlock-error");
    errBox.classList.add("hidden");
    const pwd = byId<HTMLInputElement>("input-unlock-password").value;
    if (!currentSettings.encryptedVault) {
      showView("chat");
      return;
    }
    try {
      unlockedSecrets = await decryptSecrets(currentSettings.encryptedVault, pwd);
      byId<HTMLInputElement>("input-unlock-password").value = "";
      updateHeaderAndBanner();
      showView("chat");
    } catch (err) {
      errBox.textContent = err instanceof Error ? err.message : String(err);
      errBox.classList.remove("hidden");
    }
  });
}

async function initApp(): Promise<void> {
  currentSettings = await loadSettings();
  chatStore = await loadChatStore();
  bindEvents();

  // Restore last active conversation automatically (e.g. after switching Gemini <-> Claude)
  if (chatStore.activeId) {
    const saved = chatStore.conversations.find((c) => c.id === chatStore.activeId);
    if (saved) {
      activeConvId = saved.id;
      activeConvTitle = saved.title;
      activeConvCreatedAt = saved.createdAt;
      conversationHistory = [...saved.llmHistory];
      activeTimeline = [...saved.timeline];
      renderActiveTimeline();
    }
  }

  if (currentSettings.encryptedVault) {
    unlockedSecrets = null;
    updateHeaderAndBanner();
    showView("unlock");
  } else {
    unlockedSecrets = currentSettings.plainSecrets || null;
    updateHeaderAndBanner();
    showView(hasStoredCredentials(currentSettings) ? "chat" : "chat");
  }
}

Office.onReady(() => {
  void initApp();
});
