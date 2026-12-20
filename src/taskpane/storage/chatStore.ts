/* global globalThis, window */
import type { LlmMessage, ToolExecutionSummary } from "../types";

const CHAT_STORAGE_KEY = "gemini_excel_addin_chats_v1";
const MAX_CONVERSATIONS = 30;

export type UiTimelineItem =
  | { kind: "user"; text: string }
  | { kind: "assistant"; markdown: string }
  | { kind: "tool"; info: ToolExecutionSummary }
  | { kind: "error"; text: string };

export interface SavedConversation {
  id: string;
  title: string;
  createdAt: number;
  updatedAt: number;
  llmHistory: LlmMessage[];
  timeline: UiTimelineItem[];
}

export interface ChatStoreState {
  activeId: string | null;
  conversations: SavedConversation[];
}

interface OfficeRuntimeGlobal {
  storage?: {
    getItem(key: string): Promise<string | null>;
    setItem(key: string, value: string): Promise<void>;
  };
}

function getOfficeStorage(): OfficeRuntimeGlobal["storage"] | undefined {
  const rt = (globalThis as unknown as { OfficeRuntime?: OfficeRuntimeGlobal }).OfficeRuntime;
  if (rt && rt.storage && typeof rt.storage.getItem === "function") {
    return rt.storage;
  }
  return undefined;
}

export function createConversationId(): string {
  return `chat_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
}

export function deriveConversationTitle(firstUserMessage: string): string {
  const cleaned = firstUserMessage.replace(/\s+/g, " ").trim();
  if (!cleaned) return "Nouvelle conversation";
  return cleaned.length > 56 ? `${cleaned.slice(0, 53)}...` : cleaned;
}

export async function loadChatStore(): Promise<ChatStoreState> {
  let raw: string | null = null;
  const officeStorage = getOfficeStorage();
  if (officeStorage) {
    try {
      raw = await officeStorage.getItem(CHAT_STORAGE_KEY);
    } catch {
      raw = null;
    }
  }
  if (!raw && typeof window !== "undefined" && window.localStorage) {
    raw = window.localStorage.getItem(CHAT_STORAGE_KEY);
  }
  if (!raw) {
    return { activeId: null, conversations: [] };
  }
  try {
    const parsed = JSON.parse(raw) as Partial<ChatStoreState>;
    const conversations = Array.isArray(parsed.conversations) ? parsed.conversations : [];
    const activeId =
      typeof parsed.activeId === "string" && conversations.some((c) => c.id === parsed.activeId)
        ? parsed.activeId
        : conversations[0]?.id || null;
    return { activeId, conversations };
  } catch {
    return { activeId: null, conversations: [] };
  }
}

export async function saveChatStore(state: ChatStoreState): Promise<void> {
  const sorted = [...state.conversations]
    .sort((a, b) => b.updatedAt - a.updatedAt)
    .slice(0, MAX_CONVERSATIONS);

  const normalized: ChatStoreState = {
    activeId: state.activeId,
    conversations: sorted,
  };

  const serialized = JSON.stringify(normalized);
  const officeStorage = getOfficeStorage();
  if (officeStorage) {
    try {
      await officeStorage.setItem(CHAT_STORAGE_KEY, serialized);
    } catch {
      // Fallback below
    }
  }
  if (typeof window !== "undefined" && window.localStorage) {
    try {
      window.localStorage.setItem(CHAT_STORAGE_KEY, serialized);
    } catch {
      // If quota exceeded, trim oldest conversations and retry once
      if (sorted.length > 5) {
        normalized.conversations = sorted.slice(0, 5);
        window.localStorage.setItem(CHAT_STORAGE_KEY, JSON.stringify(normalized));
      }
    }
  }
}

export function upsertConversation(state: ChatStoreState, conv: SavedConversation): ChatStoreState {
  const others = state.conversations.filter((c) => c.id !== conv.id);
  return {
    activeId: conv.id,
    conversations: [conv, ...others].slice(0, MAX_CONVERSATIONS),
  };
}

export function deleteConversation(state: ChatStoreState, id: string): ChatStoreState {
  const remaining = state.conversations.filter((c) => c.id !== id);
  const nextActive = state.activeId === id ? remaining[0]?.id || null : state.activeId;
  return {
    activeId: nextActive,
    conversations: remaining,
  };
}
