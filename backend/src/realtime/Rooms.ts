// Who is in which room, and how a message reaches all of them. One server process
// needs nothing but memory; several behind a load balancer share this through Redis
// (RedisRooms). The sockets themselves stay with the Broadcaster of their process.
import type { UserInfo } from "@cw/shared";

export interface Member {
  siteId: string;
  user?: UserInfo | undefined;
  selection: unknown;
}

export interface Rooms {
  /** Receive what is sent to a room, by this process or another. Once this resolves,
   *  nothing sent afterwards is missed. Called once per room. */
  subscribe(room: string, deliver: (message: string) => void): Promise<void>;
  unsubscribe(room: string): void;
  send(room: string, message: string): void;

  /** A connection is in the room from now until `leave`, or until its process dies. */
  enter(room: string, connection: string): Promise<void>;
  leave(room: string, connection: string): Promise<void>;
  /** What the others should know about a connection. */
  describe(room: string, connection: string, member: Member): Promise<void>;
  members(room: string): Promise<Map<string, Member>>;

  /** Whether the room has been empty for `idleMs`. True for one caller only, and only
   *  once until somebody enters again. */
  claimEnd(room: string, idleMs: number): Promise<boolean>;
  /** Claims every room whose processes died before they could: see claimEnd. */
  sweep(idleMs: number): Promise<string[]>;

  /** Called after messages may have been lost, in one room or in all of them, so that
   *  clients can catch up. */
  onInterrupted?: (room?: string) => void;
  close(): Promise<void>;
}

export class MemoryRooms implements Rooms {
  private readonly listeners = new Map<string, (message: string) => void>();
  private readonly present = new Map<string, Map<string, Member | null>>();
  private readonly open = new Set<string>();

  async subscribe(room: string, deliver: (message: string) => void): Promise<void> {
    this.listeners.set(room, deliver);
  }
  unsubscribe(room: string): void {
    this.listeners.delete(room);
  }
  send(room: string, message: string): void {
    this.listeners.get(room)?.(message);
  }

  async enter(room: string, connection: string): Promise<void> {
    const here = this.present.get(room) ?? new Map<string, Member | null>();
    this.present.set(room, here.set(connection, null));
    this.open.add(room);
  }
  async leave(room: string, connection: string): Promise<void> {
    const here = this.present.get(room);
    here?.delete(connection);
    if (here?.size === 0) this.present.delete(room);
  }
  async describe(room: string, connection: string, member: Member): Promise<void> {
    const here = this.present.get(room);
    if (here?.has(connection)) here.set(connection, member);
  }
  async members(room: string): Promise<Map<string, Member>> {
    return new Map([...(this.present.get(room) ?? [])].filter((e): e is [string, Member] => e[1] !== null));
  }

  async claimEnd(room: string): Promise<boolean> {
    return !this.present.has(room) && this.open.delete(room);
  }
  async sweep(): Promise<string[]> {
    return []; // if this process died, so did the rooms
  }
  async close(): Promise<void> {}
}
