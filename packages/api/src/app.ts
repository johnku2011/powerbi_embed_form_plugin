import express, { type Express } from "express";
import type { ApiConfig } from "./config";
import type { SharePointAdapter } from "./adapters/SharePointAdapter";
import { createFormsRouter } from "./routes/forms";

export function createApp(deps: { config: ApiConfig; adapter: SharePointAdapter }): Express {
  const app = express();

  app.use((req, res, next) => {
    const origin = req.headers.origin;
    res.setHeader("Access-Control-Allow-Origin", origin ?? "*");
    res.setHeader("Vary", "Origin");
    res.setHeader("Access-Control-Allow-Methods", "GET, POST, PUT, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");
    res.setHeader("Access-Control-Allow-Private-Network", "true");

    if (req.method === "OPTIONS") {
      res.status(204).end();
      return;
    }
    next();
  });

  app.use(express.json({ limit: "1mb" }));

  app.get("/health", (_req, res) => {
    res.json({ status: "ok", mode: deps.config.spMode });
  });

  app.use("/api", createFormsRouter(deps));

  return app;
}
