// Type declarations for `npm run typecheck`. Not shipped: the build inlines the
// runtime files and these globals become private bundle variables.

interface Model {
  readonly tone: string;
  /** Tone sent when Work IQ is on, or null when the model has none (the default is used). */
  readonly workIQTone: string | null;
  readonly default?: boolean;
  readonly label: string;
  readonly badge: string;
  readonly budgetPrefix: string | null;
}

type Scenario = "OfficeWebPaidCopilot" | "OfficeWebIncludedCopilot" | "officeweb" | "Unknown";
type AllowanceLevel = "normal" | "warn" | "critical";

/** Saved per-conversation choices, keyed by a hash of the ConversationId. */
type ConversationTones = Record<string, { tone: string; at: number }>;

interface ConnectionInfo { scenario: Scenario; conversationId: string | null; workIQ: boolean }

interface SocketState extends ConnectionInfo {
  socketId: number;
  queue: unknown[];
  timer: ReturnType<typeof setTimeout> | null;
}

interface CopilotMetadata {
  final: boolean;
  expiresAt?: string;
  metering?: Record<string, number>;
  conversation?: { used: number; limit: number };
  result?: string;
  origin?: string;
}

/** Readings for one conversation, as kept by the isolated script. */
interface Observed {
  appliedTone?: string;
  /** The tone Copilot's own model menu last sent in this conversation (lowercased). */
  menuTone?: string;
  /** Whether the last request in this conversation used Work IQ. */
  workIQ?: boolean;
  result?: string;
  origin?: string;
  conversation?: { used: number; limit: number };
  expiresAt?: string;
  warning?: string;
  /** When this reading last changed (ms). Newer saved or live readings win. */
  at?: number;
}

/** Saved per-conversation readings, keyed by a hash of the ConversationId. */
type ConversationReadings = Record<string, Observed & { at: number }>;

/** Last reported allowances, shared by every tab. */
interface Usage { metering: Record<string, number>; quotaAt: number; meteringAt: Record<string, number> }

interface ConversationView {
  capacity: string;
  capacityTitle: string;
  used: number | null;
  limit: number | null;
  percent: number | null;
  nearLimit: boolean;
  expiry: string | null;
  expiresSoon: boolean;
  expiryText: string;
  expiryTitle: string;
}

interface Core {
  MODELS: readonly Model[];
  DEFAULT_TONE: string;
  /** Build id shared by every bundle; "source" when unbundled. */
  BUILD: string;
  newest<T extends { at?: number }>(entries: Record<string, T>): Record<string, T>;
  modelFor(tone: unknown): Model | undefined;
  nativeModelFor(tone: unknown): Model | undefined;
  safeMenuTone(value: unknown): string | null;
  connectionInfo(rawURL: string): ConnectionInfo | null;
  safeScenario(value: unknown): Scenario;
  safeConversationId(value: unknown): string | null;
  conversationFromPath(pathname: unknown): string | null;
  allowanceLevel(remaining: number | null): AllowanceLevel;
  lowestAllowance(tone: unknown, metering: Record<string, number> | undefined): number | null;
  isChat(frame: unknown): boolean;
  requestFor(tone: unknown, workIQ?: boolean): { model: Model; tone: string } | null;
  parseRecords(data: unknown): any[];
  rewrite<T>(data: T, tone: unknown | ((native: unknown) => unknown), workIQ?: boolean): { data: T | string; tones: string[]; chats: number; workIQ: boolean };
  parseMetering(raw: unknown): Record<string, number>;
  allowanceFor(tone: unknown, metering: Record<string, number> | undefined): { daily: number | null; weekly: number | null } | null;
  allowanceAt(tone: unknown, meteringAt: Record<string, number> | undefined): number | null;
  meteringTimes(raw: unknown, metering: Record<string, number>, fallback: number): Record<string, number>;
  readMetadata(frame: any): CopilotMetadata[];
  count(value: unknown): number | null;
  parseExpiry(value: unknown): string | null;
  conversationView(conversation: unknown, expiresAt: unknown, now?: number): ConversationView;
  allowedOrigins: readonly string[];
  allowedResults: readonly string[];
}

interface PopupState {
  tone: string;
  loaded: boolean;
  saving: boolean;
  connected: boolean;
  hookReady: boolean;
  error: string;
  observed: Observed & { metering?: Record<string, number>; meteringAt?: Record<string, number>; quotaAt?: number; scenario?: string };
  conversation: { key: string } | null;
  newChat: { tone: string | null } | null;
  conversationTone: string | null;
  /** Warning when the worker or tab runs another build than the popup. */
  outdated: string;
  /** Turn Copilot's Work IQ switch off in each new chat (opt-in, saved as workIQOff). */
  workIQOff: boolean;
  /** Copilot's Work IQ switch as the tab last read it, or null if it wasn't found. */
  workIQSwitch: "on" | "off" | null;
}

interface Panel {
  mount(host: HTMLElement, handlers: { onConversationSelect(tone: string | null): void; onWorkIQOffChange(on: boolean): void }): { update(state: PopupState): void };
}

declare var M365ExtenderModels: Model[];
declare var M365ExtenderBuild: string | undefined;
declare var M365ExtenderCore: Core;
declare var M365ExtenderPanel: Panel;
