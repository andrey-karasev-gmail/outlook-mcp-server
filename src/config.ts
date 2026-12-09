function requireEnv(name: string): string {
  const value = process.env[name]?.trim();
  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
  return value;
}

function parseNumber(name: string, fallback: number): number {
  const raw = process.env[name]?.trim();
  if (!raw) {
    return fallback;
  }

  const parsed = Number(raw);
  if (!Number.isInteger(parsed) || parsed <= 0) {
    throw new Error(`Invalid number in ${name}: ${raw}`);
  }

  return parsed;
}

export interface OutlookConfig {
  clientId: string;
  clientSecret: string;
  tenantId: string;
  refreshToken?: string;
  /** Path of the JSON state file holding the latest rotated refresh
   * token. Defaults to <cwd>/data/refresh-token.json when unset. */
  tokenStatePath?: string;
  mailbox: string;
  batchSize: number;
  /** MCP transport: "stdio" (default, local) or "http" (remote, for hosting). */
  transport: "stdio" | "http";
  httpPort: number;
  /** Shared secret checked as a Bearer <redacted> when transport is "http".
   * When unset, the bearer check is skipped (Cloudflare Access OAuth is the
   * auth layer) and the server binds localhost only. */
  httpToken?: string;
  /** Bind address for the HTTP transport. Defaults to 127.0.0.1 when no
   * httpToken is set, 0.0.0.0 otherwise. */
  httpBind?: string;
}

function parseTransport(): "stdio" | "http" {
  const raw = process.env.MCP_TRANSPORT?.trim().toLowerCase();
  if (!raw || raw === "stdio") {
    return "stdio";
  }
  if (raw === "http") {
    return "http";
  }
  throw new Error(`Invalid MCP_TRANSPORT: ${raw} (expected "stdio" or "http")`);
}

export function getConfig(): OutlookConfig {
  return {
    clientId: requireEnv("OUTLOOK_CLIENT_ID"),
    clientSecret: requireEnv("OUTLOOK_CLIENT_SECRET"),
    tenantId: process.env.OUTLOOK_TENANT_ID || "common",
    refreshToken: process.env.OUTLOOK_REFRESH_TOKEN,
    tokenStatePath: process.env.OUTLOOK_TOKEN_STATE_PATH?.trim() || undefined,
    mailbox: process.env.OUTLOOK_MAILBOX?.trim() || "Inbox",
    batchSize: parseNumber("OUTLOOK_BATCH_SIZE", 20),
    transport: parseTransport(),
    httpPort: parseNumber("MCP_HTTP_PORT", 3000),
    httpToken: process.env.MCP_HTTP_TOKEN?.trim() || undefined,
    httpBind: process.env.MCP_HTTP_BIND?.trim() || undefined
  };
}
