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
 * Coordinates abort controllers and approval resolvers per conversation turn so
 * stopping Turn A while an in-flight tool is settling and immediately starting Turn B
 * can NEVER let Turn A's cleanup clear Turn B's controller or pending approvals.
 */
export class TurnLifecycleManager {
  private active: {
    token: string;
    controller: AbortController;
    approvals: Map<string, (d: ApprovalDecision) => void>;
    hasInFlightWrite: boolean;
  } | null = null;
  private seq = 0;

  isActive(): boolean {
    return this.active !== null;
  }

  getActiveToken(): string | null {
    return this.active?.token ?? null;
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
