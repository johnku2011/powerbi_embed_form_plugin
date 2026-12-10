import "dotenv/config";
import fs from "fs";
import http from "http";
import https from "https";
import { loadConfig } from "./config";
import { createApp } from "./app";
import { MockSharePointAdapter } from "./adapters/MockSharePointAdapter";
import {
  SharePointOnPremAdapter,
  createOnPremTransport,
} from "./adapters/SharePointOnPremAdapter";

const config = loadConfig();

const adapter =
  config.spMode === "onprem"
    ? new SharePointOnPremAdapter({
        transport: createOnPremTransport(config),
        submittedByField: config.submittedByField,
      })
    : new MockSharePointAdapter({
        defaultRecordKeyField: config.defaultRecordKeyField,
        submittedByField: config.submittedByField,
      });

const app = createApp({ config, adapter });

if (config.httpsKeyPath && config.httpsCertPath) {
  const key = fs.readFileSync(config.httpsKeyPath);
  const cert = fs.readFileSync(config.httpsCertPath);
  https.createServer({ key, cert }, app).listen(config.port, () => {
    console.log(
      `[easyform-api] HTTPS listening on https://localhost:${config.port} (mode=${config.spMode})`
    );
  });
} else {
  http.createServer(app).listen(config.port, () => {
    console.log(
      `[easyform-api] HTTP listening on http://localhost:${config.port} (mode=${config.spMode})`
    );
    console.log(
      "[easyform-api] Note: Configure HTTPS_KEY_PATH and HTTPS_CERT_PATH for PBIRS production."
    );
  });
}
