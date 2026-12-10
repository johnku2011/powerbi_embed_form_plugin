export interface ApiConfig {
  port: number;
  spMode: "mock" | "onprem";
  allowedSpHosts: string[];
  defaultRecordKeyField: string;
  submittedByField: string;
  httpsKeyPath?: string;
  httpsCertPath?: string;
  spAuthMode: "ntlm" | "basic" | "header";
  spUsername: string;
  spPassword: string;
  spDomain: string;
  spWorkstation: string;
  spAuthHeader: string;
  spAllowInsecureTls: boolean;
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): ApiConfig {
  const allowedSpHosts = (env.ALLOWED_SP_HOSTS ?? "sp.corp.local,intranet.corp.local")
    .split(",")
    .map((h) => h.trim().toLowerCase())
    .filter(Boolean);

  return {
    port: Number(env.PORT ?? 8443),
    spMode: env.SP_MODE === "onprem" ? "onprem" : "mock",
    allowedSpHosts,
    defaultRecordKeyField: env.DEFAULT_RECORD_KEY_FIELD?.trim() || "RecordKey",
    submittedByField: env.SUBMITTED_BY_FIELD?.trim() || "SubmittedBy",
    httpsKeyPath: env.HTTPS_KEY_PATH?.trim() || undefined,
    httpsCertPath: env.HTTPS_CERT_PATH?.trim() || undefined,
    spAuthMode:
      env.SP_AUTH_MODE === "basic" || env.SP_AUTH_MODE === "header"
        ? env.SP_AUTH_MODE
        : "ntlm",
    spUsername: env.SP_USERNAME ?? "",
    spPassword: env.SP_PASSWORD ?? "",
    spDomain: env.SP_DOMAIN ?? "",
    spWorkstation: env.SP_WORKSTATION ?? "",
    spAuthHeader: env.SP_AUTH_HEADER ?? "",
    spAllowInsecureTls: env.SP_ALLOW_INSECURE_TLS === "true",
  };
}
