import { App } from '@modelcontextprotocol/ext-apps';

export interface CallToolOptions {
  timeoutMs?: number;
  priority?: 'high' | 'normal';
}

const DEFAULT_TIMEOUT_MS = 60_000;
const LONG_TOOL_TIMEOUTS: Record<string, number> = {
  app_open_file: 240_000,
  app_open_uploaded_file: 240_000,
  app_upload_commit: 240_000,
  app_pick_local_file: 190_000,
};

/**
 * MCP App RPC wrapper with:
 * - Max-3 priority concurrency semaphore (urgent open/search/extract/current-page ahead of prefetch)
 * - Explicit per-tool timeouts aligned with Antigravity's 240s host config (avoids SDK 60s cutoff)
 * - Clean error text extraction when structuredContent is missing
 */
export class RpcClient {
  readonly app: App;
  private activeRpcCount = 0;
  private readonly maxConcurrentRpc = 3;
  private highQueue: Array<() => void> = [];
  private normalQueue: Array<() => void> = [];

  constructor() {
    this.app = new App(
      { name: 'OfficePreview', version: '1.2.0' },
      {},
      { autoResize: false },
    );
  }

  private async acquireSlot(priority: 'high' | 'normal'): Promise<void> {
    if (this.activeRpcCount < this.maxConcurrentRpc) {
      this.activeRpcCount++;
      return;
    }
    await new Promise<void>((resolve) => {
      const wake = () => {
        this.activeRpcCount++;
        resolve();
      };
      if (priority === 'high') {
        this.highQueue.push(wake);
      } else {
        this.normalQueue.push(wake);
      }
    });
  }

  private releaseSlot(): void {
    this.activeRpcCount = Math.max(0, this.activeRpcCount - 1);
    const next = this.highQueue.shift() ?? this.normalQueue.shift();
    if (next) next();
  }

  async callTool<T = Record<string, unknown>>(
    name: string,
    args: Record<string, unknown> = {},
    opts: CallToolOptions = {},
  ): Promise<T & { ok?: boolean; error?: string }> {
    const priority = opts.priority ?? 'normal';
    const timeout = opts.timeoutMs ?? LONG_TOOL_TIMEOUTS[name] ?? DEFAULT_TIMEOUT_MS;

    await this.acquireSlot(priority);
    try {
      const res = await this.app.callServerTool(
        { name, arguments: args },
        { timeout },
      );
      const sc = (res as { structuredContent?: unknown })?.structuredContent;
      if (sc && typeof sc === 'object') {
        return sc as T & { ok?: boolean; error?: string };
      }
      // Fallback: extract real error message from text content instead of swallowing it
      const contentArr = (res as { content?: Array<{ type?: string; text?: string }> })
        ?.content;
      const firstText = contentArr?.find((c) => c?.type === 'text' && c.text)?.text;
      return {
        ok: false,
        error: firstText?.replace(/^Error:\s*/i, '').trim() || '服务器未返回有效数据',
      } as T & { ok?: boolean; error?: string };
    } finally {
      this.releaseSlot();
    }
  }

  async readHostResourceBase64(uri: string): Promise<string> {
    const readRes = await this.app.readServerResource({ uri }, { timeout: 120_000 });
    const first = readRes?.contents?.[0] as
      | { blob?: string; text?: string }
      | undefined;

    if (first?.blob) return first.blob;
    if (typeof first?.text === 'string' && first.text.length > 0) {
      const bytes = new TextEncoder().encode(first.text);
      const chunks: string[] = [];
      const STEP = 32768;
      for (let i = 0; i < bytes.length; i += STEP) {
        chunks.push(String.fromCharCode(...bytes.subarray(i, i + STEP)));
      }
      return btoa(chunks.join(''));
    }
    return '';
  }
}
