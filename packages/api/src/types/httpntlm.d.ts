declare module "httpntlm" {
  interface NtlmOptions {
    url: string;
    username?: string;
    password?: string;
    domain?: string;
    workstation?: string;
    headers?: Record<string, string>;
    body?: string;
    agent?: unknown;
  }

  interface NtlmResponse {
    statusCode: number;
    body: string | Buffer;
    headers: Record<string, string | string[] | undefined>;
  }

  type NtlmCallback = (err: Error | null, res: NtlmResponse) => void;

  const httpntlm: {
    get(options: NtlmOptions, callback: NtlmCallback): void;
    post(options: NtlmOptions, callback: NtlmCallback): void;
  };

  export default httpntlm;
}
