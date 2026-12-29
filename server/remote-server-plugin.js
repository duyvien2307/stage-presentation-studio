import os from "node:os";
import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pptxCacheRoot = path.join(os.tmpdir(), "stage-pptx-hd-cache");
const renderScriptPath = path.join(__dirname, "render-pptx.ps1");

function getLanIPv4Addresses() {
  const interfaces = os.networkInterfaces();
  const candidates = [];
  for (const [name, entries] of Object.entries(interfaces)) {
    if (!entries) continue;
    const isVirtual = /vEthernet|VirtualBox|VMware|WSL|Hyper-V|Loopback/i.test(name);
    for (const entry of entries) {
      if (entry.family !== "IPv4" || entry.internal) continue;
      if (entry.address.startsWith("169.254.")) continue;
      candidates.push({
        name,
        address: entry.address,
        priority: isVirtual ? 2 : entry.address.startsWith("192.168.") ? 0 : 1
      });
    }
  }
  candidates.sort((a, b) => a.priority - b.priority);
  return candidates.map((item) => item.address);
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let raw = "";
    req.on("data", (chunk) => {
      raw += chunk;
      if (raw.length > 1024 * 64) {
        reject(new Error("Payload too large"));
      }
    });
    req.on("end", () => {
      if (!raw) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch (error) {
        reject(error);
      }
    });
    req.on("error", reject);
  });
}

function sendSse(res, event, data) {
  if (!res || res.writableEnded) return;
  res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
}

function streamRequestToTempAndHash(req, maxBytes = 4 * 1024 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    fs.mkdirSync(pptxCacheRoot, { recursive: true });
    const tempPath = path.join(pptxCacheRoot, `_upload-${crypto.randomUUID()}.pptx`);
    const writeStream = fs.createWriteStream(tempPath);
    const hasher = crypto.createHash("sha1");
    let total = 0;
    let settled = false;

    const fail = (err) => {
      if (settled) return;
      settled = true;
      req.unpipe?.(writeStream);
      writeStream.destroy();
      try { fs.rmSync(tempPath, { force: true }); } catch {}
      reject(err);
    };

    req.on("data", (chunk) => {
      if (settled) return;
      total += chunk.length;
      if (total > maxBytes) {
        req.destroy();
        fail(new Error("File too large (max 4 GB)"));
        return;
      }
      hasher.update(chunk);
      if (!writeStream.write(chunk)) {
        req.pause();
      }
    });

    writeStream.on("drain", () => {
      if (!settled) req.resume();
    });

    req.on("end", () => {
      if (settled) return;
      writeStream.end(() => {
        if (settled) return;
        settled = true;
        resolve({ tempPath, hash: hasher.digest("hex").slice(0, 16) });
      });
    });

    req.on("error", fail);
    writeStream.on("error", fail);
  });
}

function runPowerPointExport(inputPath, outDir) {
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      renderScriptPath,
      "-InputPath",
      inputPath,
      "-OutDir",
      outDir
    ], { windowsHide: true });

    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (d) => { stdout += d.toString(); });
    child.stderr.on("data", (d) => { stderr += d.toString(); });
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) {
        return reject(new Error(stderr || `PowerPoint export exited with ${code}`));
      }
      try {
        const lines = stdout.trim().split(/\r?\n/);
        resolve(JSON.parse(lines[lines.length - 1]));
      } catch (err) {
        reject(new Error(`Invalid export output: ${err.message}`));
      }
    });
  });
}

function createRemoteMiddleware() {
  const sessions = new Map();

  function getSession(sessionId) {
    let session = sessions.get(sessionId);
    if (!session) {
      session = {
        presenter: null,
        remotes: new Set(),
        state: {
          title: "Untitled presentation",
          slideCount: 0,
          slideIndex: 0,
          animationStep: 0,
          effectCount: 0,
          freezeActive: false,
          standbyActive: false,
          videoLoop: false,
          videoRemaining: 0,
          autoplay: false,
          musicPlaying: false,
          musicMuted: false,
          activeAudioName: "",
          audioTracks: [],
          aspectMode: "auto",
          wingAspectMode: "9:16",
          screens: {
            main: { open: false },
            left: { open: false, mode: "mirror" },
            right: { open: false, mode: "mirror" }
          },
          hasContent: false,
          activeQueueIndex: -1,
          queue: []
        }
      };
      sessions.set(sessionId, session);
    }
    return session;
  }

  function broadcastRemoteCount(session) {
    sendSse(session.presenter, "remote-count", { count: session.remotes.size });
  }

  return async (req, res, next) => {
    if (req.url?.startsWith("/api/pptx/")) {
      const url = new URL(req.url, `http://${req.headers.host || "localhost"}`);

      if (req.method === "GET" && url.pathname.startsWith("/api/pptx/slide/")) {
        const parts = url.pathname.replace("/api/pptx/slide/", "").split("/");
        const deckId = parts[0]?.replace(/[^a-zA-Z0-9_-]/g, "");
        const slideNum = Number(parts[1]);
        const stepNum = parts[2] !== undefined ? Number(parts[2]) : null;
        if (
          !deckId ||
          !Number.isInteger(slideNum) ||
          slideNum < 1 ||
          (stepNum !== null && (!Number.isInteger(stepNum) || stepNum < 0))
        ) {
          res.statusCode = 400;
          res.end("Invalid slide request");
          return;
        }
        const fileName = stepNum !== null ? `slide-${slideNum}-step-${stepNum}.png` : `slide-${slideNum}.png`;
        const imgPath = path.join(pptxCacheRoot, deckId, fileName);
        if (!fs.existsSync(imgPath)) {
          res.statusCode = 404;
          res.end("Slide not found");
          return;
        }
        res.setHeader("Content-Type", "image/png");
        res.setHeader("Cache-Control", "public, max-age=3600");
        fs.createReadStream(imgPath).pipe(res);
        return;
      }

      if (req.method === "POST" && url.pathname === "/api/pptx/render") {
        if (process.platform !== "win32" || !fs.existsSync(renderScriptPath)) {
          res.statusCode = 501;
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ ok: false, error: "PowerPoint desktop engine requires Windows." }));
          return;
        }
        try {
          const { tempPath, hash } = await streamRequestToTempAndHash(req);
          const outDir = path.join(pptxCacheRoot, hash);
          const metaPath = path.join(outDir, "meta.json");
          const pptxPath = path.join(outDir, "deck.pptx");
          let meta = fs.existsSync(metaPath) ? JSON.parse(fs.readFileSync(metaPath, "utf8")) : null;
          if (meta && Array.isArray(meta.transitions) && Array.isArray(meta.steps)) {
            try { fs.rmSync(tempPath, { force: true }); } catch {}
          } else {
            fs.mkdirSync(outDir, { recursive: true });
            fs.renameSync(tempPath, pptxPath);
            meta = await runPowerPointExport(pptxPath, outDir);
            fs.writeFileSync(metaPath, JSON.stringify(meta));
          }
          const slides = Array.from({ length: meta.count }, (_, idx) => `/api/pptx/slide/${hash}/${idx + 1}`);
          const slideSteps = Array.isArray(meta.steps)
            ? meta.steps.map((count, idx) =>
                count > 0
                  ? Array.from({ length: count + 1 }, (_, stepIdx) => `/api/pptx/slide/${hash}/${idx + 1}/${stepIdx}`)
                  : []
              )
            : [];
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ ok: true, deckId: hash, ...meta, slides, slideSteps }));
        } catch (error) {
          console.error("[pptx-hd] render failed:", error);
          res.statusCode = 500;
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ ok: false, error: error.message }));
        }
        return;
      }

      res.statusCode = 404;
      res.end("Not found");
      return;
    }

    if (!req.url?.startsWith("/api/remote/")) {
      return next();
    }

    const url = new URL(req.url, `http://${req.headers.host || "localhost"}`);

    if (req.method === "GET" && url.pathname === "/api/remote/info") {
      res.setHeader("Content-Type", "application/json");
      res.end(JSON.stringify({
        ips: getLanIPv4Addresses(),
        host: req.headers.host || ""
      }));
      return;
    }

    if (req.method === "GET" && url.pathname === "/api/remote/events") {
      const sessionId = url.searchParams.get("session");
      const role = url.searchParams.get("role");
      if (!sessionId || (role !== "presenter" && role !== "remote")) {
        res.statusCode = 400;
        res.end("Missing session or role");
        return;
      }

      res.writeHead(200, {
        "Content-Type": "text/event-stream",
        "Cache-Control": "no-cache, no-transform",
        Connection: "keep-alive"
      });

      const session = getSession(sessionId);
      if (role === "presenter") {
        session.presenter = res;
        broadcastRemoteCount(session);
      } else {
        session.remotes.add(res);
        sendSse(res, "state", session.state);
        broadcastRemoteCount(session);
      }

      const heartbeat = setInterval(() => {
        if (!res.writableEnded) res.write(": ping\n\n");
      }, 25000);

      req.on("close", () => {
        clearInterval(heartbeat);
        if (role === "presenter") {
          if (session.presenter === res) session.presenter = null;
        } else {
          session.remotes.delete(res);
          broadcastRemoteCount(session);
        }
        if (!session.presenter && session.remotes.size === 0) {
          sessions.delete(sessionId);
        }
      });
      return;
    }

    if (req.method === "POST" && url.pathname === "/api/remote/state") {
      try {
        const body = await readJsonBody(req);
        if (!body.session) {
          res.statusCode = 400;
          res.end("Missing session");
          return;
        }
        const session = getSession(body.session);
        session.state = { ...session.state, ...body.state };
        for (const remoteRes of session.remotes) {
          sendSse(remoteRes, "state", session.state);
        }
        res.setHeader("Content-Type", "application/json");
        res.end(JSON.stringify({ ok: true }));
      } catch {
        res.statusCode = 400;
        res.end("Invalid JSON");
      }
      return;
    }

    if (req.method === "POST" && url.pathname === "/api/remote/command") {
      try {
        const body = await readJsonBody(req);
        if (!body.session || !body.action) {
          res.statusCode = 400;
          res.end("Missing session or action");
          return;
        }
        const session = getSession(body.session);
        sendSse(session.presenter, "command", {
          action: body.action,
          payload: body.payload ?? null
        });
        res.setHeader("Content-Type", "application/json");
        res.end(JSON.stringify({ ok: true, connected: Boolean(session.presenter) }));
      } catch {
        res.statusCode = 400;
        res.end("Invalid JSON");
      }
      return;
    }

    res.statusCode = 404;
    res.end("Not found");
  };
}

export function remoteControlPlugin() {
  const middleware = createRemoteMiddleware();
  return {
    name: "stage-remote-control",
    configureServer(server) {
      server.middlewares.use(middleware);
    },
    configurePreviewServer(server) {
      server.middlewares.use(middleware);
    }
  };
}
