import https from "node:https";
import fs from "node:fs/promises";
import path from "node:path";
import { app, dialog, safeStorage, shell } from "electron";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { WordLibrary } from "./word-library";
import { GitHubSync, type SyncConfig } from "./word-sync";
const exec = promisify(execFile);
const origin = "https://localhost:43129";
export async function startWordHost() {
  const root = path.join(app.getPath("userData"), "word");
  await fs.mkdir(root, { recursive: true, mode: 0o700 });
  const cert = path.join(root, "localhost.pem"),
    key = path.join(root, "localhost-key.pem");
  try {
    await fs.access(cert);
    await fs.access(key);
  } catch {
    await exec("/usr/bin/openssl", [
      "req",
      "-x509",
      "-newkey",
      "rsa:2048",
      "-nodes",
      "-keyout",
      key,
      "-out",
      cert,
      "-days",
      "365",
      "-subj",
      "/CN=localhost",
      "-addext",
      "subjectAltName=DNS:localhost,IP:127.0.0.1",
    ]);
    await fs.chmod(key, 0o600);
  }
  const library = new WordLibrary(path.join(root, "library"));
  const tokenPath = path.join(root, "github-token");
  const token = async () => {
    if (!safeStorage.isEncryptionAvailable())
      throw new Error("Keychain недоступен");
    try {
      return safeStorage.decryptString(await fs.readFile(tokenPath));
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code === "ENOENT") return "";
      throw e;
    }
  };
  const configPath = path.join(root, "sync.json");
  let config: SyncConfig = { enabled: false, owner: "", repo: "", branch: "" };
  try {
    config = JSON.parse(await fs.readFile(configPath, "utf8"));
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== "ENOENT") throw e;
  }
  const sync = new GitHubSync(library, token);
  let syncStatus: unknown = { status: "disabled" };
  const synchronize = async () => {
    try {
      syncStatus = await sync.run(config);
    } catch (e) {
      syncStatus = { error: (e as Error).message };
    }
    return syncStatus;
  };
  const server = https.createServer(
    { cert: await fs.readFile(cert), key: await fs.readFile(key) },
    async (req, res) => {
      res.setHeader("Cache-Control", "no-store");
      res.setHeader("X-Content-Type-Options", "nosniff");
      try {
        if (
          req.headers.host !== "localhost:43129" ||
          (req.headers.origin && req.headers.origin !== origin)
        ) {
          res.writeHead(403).end();
          return;
        }
        const url = new URL(req.url ?? "/", origin);
        if (url.pathname.startsWith("/api/")) {
          // Custom header enforces same-origin requests: no CORS/preflight permission is granted.
          if (req.headers["x-stf-client"] !== "word") {
            res.writeHead(403).end();
            return;
          }
          let raw = "";
          for await (const chunk of req) {
            raw += chunk;
            if (raw.length > 85 * 1024 * 1024)
              throw new Error("Слишком большой запрос");
          }
          const body = raw ? JSON.parse(raw) : {};
          let result: unknown;
          if (req.method === "GET" && url.pathname === "/api/library")
            result = await library.list();
          else if (req.method === "GET" && url.pathname === "/api/document")
            result = await library.load(url.searchParams.get("id") ?? "");
          else if (req.method === "POST" && url.pathname === "/api/document")
            result = await library.save(body);
          else if (req.method === "GET" && url.pathname === "/api/revisions")
            result = await library.revisions(url.searchParams.get("id") ?? "");
          else if (req.method === "POST" && url.pathname === "/api/restore")
            result = await library.restore(
              body.id,
              body.revision,
              body.expectedRevision,
            );
          else if (req.method === "POST" && url.pathname === "/api/resolve")
            result = await sync.resolve(
              config,
              body.id,
              body.expectedRevision,
              body.choice,
            );
          else if (req.method === "GET" && url.pathname === "/api/sync")
            result = { config, status: syncStatus };
          else if (req.method === "POST" && url.pathname === "/api/sync") {
            if (
              typeof body.enabled !== "boolean" ||
              !["owner", "repo", "branch"].every(
                (k) => typeof body[k] === "string",
              )
            )
              throw new Error("Некорректные настройки синхронизации");
            config = {
              enabled: body.enabled,
              owner: body.owner,
              repo: body.repo,
              branch: body.branch,
            };
            await fs.writeFile(configPath, JSON.stringify(config), {
              mode: 0o600,
            });
            result = await synchronize();
          } else if (req.method === "POST" && url.pathname === "/api/token") {
            if (!safeStorage.isEncryptionAvailable())
              throw new Error("Keychain недоступен; токен не сохранён");
            if (typeof body.token !== "string" || body.token.length > 512)
              throw new Error("Некорректный токен");
            if (body.token)
              await fs.writeFile(
                tokenPath,
                safeStorage.encryptString(body.token),
                { mode: 0o600 },
              );
            else await fs.rm(tokenPath, { force: true });
            result = { saved: !!body.token };
          } else {
            res.writeHead(404).end();
            return;
          }
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify(result));
          return;
        }
        const dist = path.join(__dirname, "../dist");
        const relative = decodeURIComponent(
          url.pathname === "/" ? "/word.html" : url.pathname,
        );
        const target = path.resolve(dist, `.${relative}`);
        if (!target.startsWith(dist + path.sep)) {
          res.writeHead(403).end();
          return;
        }
        const types: Record<string, string> = {
          ".html": "text/html; charset=utf-8",
          ".js": "text/javascript",
          ".css": "text/css",
          ".png": "image/png",
          ".xml": "application/xml",
        };
        res.setHeader(
          "Content-Type",
          types[path.extname(target)] ?? "application/octet-stream",
        );
        res.end(await fs.readFile(target));
      } catch (e) {
        res
          .writeHead(400, { "Content-Type": "application/json" })
          .end(JSON.stringify({ error: (e as Error).message }));
      }
    },
  );
  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(43129, "127.0.0.1", resolve);
  });
  const timer = setInterval(() => void synchronize(), 60000);
  app.on("before-quit", () => {
    clearInterval(timer);
    server.close();
  });
  return {
    open: () => shell.openExternal(origin),
    install: async () => {
      const destination = path.join(
        app.getPath("home"),
        "Library/Containers/com.microsoft.Word/Data/Documents/wef",
      );
      await fs.mkdir(destination, { recursive: true });
      await fs.copyFile(
        path.join(__dirname, "../dist/office/manifest.xml"),
        path.join(destination, "stf-licensebuilder.xml"),
      );
      await shell.openPath(cert);
      await dialog.showMessageBox({
        message:
          "Манифест установлен. В Связке ключей добавьте сертификат localhost и включите доверие SSL. Затем перезапустите Word → Вставка → Надстройки → Мои надстройки. Приложение LicenseConstructor должно оставаться открытым.",
        detail:
          "Это локальный сертификат данного Mac. Установка доверия требует подтверждения macOS. Полная работа без сети зависит от доступности Office.js в Word.",
      });
    },
    uninstall: async () => {
      await fs.rm(
        path.join(
          app.getPath("home"),
          "Library/Containers/com.microsoft.Word/Data/Documents/wef/stf-licensebuilder.xml",
        ),
        { force: true },
      );
      await dialog.showMessageBox({
        message:
          "Надстройка удалена. Документы сохранены. Сертификат localhost при необходимости удалите в Связке ключей.",
      });
    },
  };
}
