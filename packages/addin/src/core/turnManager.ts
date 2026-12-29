import type { UIMessage } from '@gemini-office/shared';
import type { ApprovalDecision } from './agentRunner';

export interface ActiveTurnHandle {
  readonly token: string;
  readonly controller: AbortController;
  readonly signal: AbortSignal;
  hasInFlightWrite: boolean;
  requestApproval: (callId: string) => Promise<ApprovalDecision>;
  isCurrent: () => boolean;
  finish: () => boolean;
}

/**
 * Coordinates abort controllers, approval resolvers, and conversation message snapshots
 * per conversation turn so stopping Turn A while an in-flight tool is settling and
 * immediately starting Turn B can NEVER let Turn A's cleanup clear Turn B's controller,
 * pending approvals, or persisted conversation history.
 */
export class TurnLifecycleManager {
  private active: {
    token: string;
    controller: AbortController;
    approvals: Map<string, (d: ApprovalDecision) => void>;
    hasInFlightWrite: boolean;
  } | null = null;
  private seq = 0;
  private conversationMessages = new Map<string, UIMessage[]>();
  private conversationVersions = new Map<string, number>();
  private serverVersions = new Map<string, number>();

  isActive(): boolean {
    return this.active !== null;
  }

  getActiveToken(): string | null {
    return this.active?.token ?? null;
  }

  /**
   * Syncs the last server-acknowledged disk version for `convId` (e.g. after getConversation or saveConversation).
   */
  setServerVersion(convId: string, version: number | undefined): void {
    if (typeof version === 'number' && Number.isFinite(version) && version >= 0) {
      const prev = this.serverVersions.get(convId) ?? 0;
      if (version > prev) {
        this.serverVersions.set(convId, version);
      }
    }
  }

  getServerVersion(convId: string): number | undefined {
    return this.serverVersions.get(convId);
  }

  /**
   * Explicitly replaces the cached message list for `convId` (used when deliberately truncating
   * and re-sending a read-only turn, or when loading a conversation from disk).
   */
  replaceConversationMessages(convId: string, messages: UIMessage[], serverVersion?: number): number {
    this.conversationMessages.set(convId, [...messages]);
    const nextVer = (this.conversationVersions.get(convId) ?? 0) + 1;
    this.conversationVersions.set(convId, nextVer);
    if (typeof serverVersion === 'number' && Number.isFinite(serverVersion) && serverVersion >= 0) {
      this.serverVersions.set(convId, serverVersion);
    }
    return nextVer;
  }

  /**
   * Records a new turn's baseline conversation messages while preserving any messages
   * already registered for this conversation ID. Returns the monotonic client version.
   */
  registerConversationMessages(convId: string, messages: UIMessage[]): number {
    const prev = this.conversationMessages.get(convId);
    const merged = this.mergeMessagesPreserveOrder(prev, messages);
    this.conversationMessages.set(convId, merged);
    const nextVer = (this.conversationVersions.get(convId) ?? 0) + 1;
    this.conversationVersions.set(convId, nextVer);
    return nextVer;
  }

  /**
   * Patches a single assistant message inside the latest tracked message list for `convId`
   * without dropping messages added by newer turns, and returns the merged snapshot + version.
   */
  patchConversationMessage(
    convId: string,
    message: UIMessage,
    fallbackMessages: UIMessage[],
  ): { messages: UIMessage[]; version: number } {
    const current = this.conversationMessages.get(convId);
    let next: UIMessage[];
    if (!current || current.length === 0) {
      next = this.mergeMessagesPreserveOrder(fallbackMessages, [message]);
    } else {
      let found = false;
      next = current.map((m) => {
        if (m.id === message.id) {
          found = true;
          return message;
        }
        return m;
      });
      if (!found) {
        next = this.mergeMessagesPreserveOrder(current, fallbackMessages);
        next = next.map((m) => (m.id === message.id ? message : m));
        if (!next.some((m) => m.id === message.id)) {
          next = [...next, message];
        }
      }
    }
    this.conversationMessages.set(convId, next);
    const nextVer = (this.conversationVersions.get(convId) ?? 0) + 1;
    this.conversationVersions.set(convId, nextVer);
    return { messages: next, version: nextVer };
  }

  getConversationVersion(convId: string): number {
    return this.conversationVersions.get(convId) ?? 0;
  }

  private mergeMessagesPreserveOrder(
    existing: UIMessage[] | undefined,
    incoming: UIMessage[],
  ): UIMessage[] {
    if (!existing || existing.length === 0) {
      return [...incoming];
    }
    const incomingById = new Map(incoming.map((m) => [m.id, m]));
    const seen = new Set<string>();
    const out: UIMessage[] = [];
    for (const m of existing) {
      const updated = incomingById.get(m.id);
      out.push(updated ?? m);
      seen.add(m.id);
    }
    for (const m of incoming) {
      if (!seen.has(m.id)) {
        out.push(m);
        seen.add(m.id);
      }
    }
    return out;
  }

  startTurn(): ActiveTurnHandle {
    const token = `turn_${++this.seq}_${Date.now().toString(36)}`;
    const controller = new AbortController();
    const approvals = new Map<string, (d: ApprovalDecision) => void>();
    const session = {
      token,
      controller,
      approvals,
      hasInFlightWrite: false,
    };
    this.active = session;

    return {
      token,
      controller,
      signal: controller.signal,
      get hasInFlightWrite() {
        return session.hasInFlightWrite;
      },
      set hasInFlightWrite(val: boolean) {
        session.hasInFlightWrite = val;
      },
      requestApproval: (callId: string) =>
        new Promise<ApprovalDecision>((resolve) => {
          if (controller.signal.aborted) {
            resolve('reject');
            return;
          }
          approvals.set(callId, resolve);
        }),
      isCurrent: () => this.active?.token === token,
      finish: () => {
        for (const [, resolver] of approvals.entries()) {
          resolver('reject');
        }
        approvals.clear();
        if (this.active?.token === token) {
          this.active = null;
          return true;
        }
        return false;
      },
    };
  }

  /**
   * Stops only the currently active turn. Returns whether a host write was already in flight.
   */
  stopActiveTurn(): { stopped: boolean; hadInFlightWrite: boolean; token?: string } {
    const current = this.active;
    if (!current) {
      return { stopped: false, hadInFlightWrite: false };
    }
    const hadInFlightWrite = current.hasInFlightWrite;
    const token = current.token;
    // Detach immediately so a subsequent startTurn() gets a completely isolated session
    this.active = null;
    current.controller.abort();
    for (const [, resolver] of current.approvals.entries()) {
      resolver('reject');
    }
    current.approvals.clear();
    return { stopped: true, hadInFlightWrite, token };
  }

  resolveApproval(callId: string, decision: ApprovalDecision): boolean {
    const current = this.active;
    if (!current) return false;
    const resolver = current.approvals.get(callId);
    if (!resolver) return false;
    current.approvals.delete(callId);
    resolver(decision);
    return true;
  }
}
