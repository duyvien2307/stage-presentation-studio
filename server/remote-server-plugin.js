import os from "node:os";
import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pptxCacheRoot = path.join(os.tmpdir(), "stage-pptx-hd-cache");
const renderScriptPath = path.join(__dirname, "render-pptx.ps1");
const controllerScriptPath = path.join(__dirname, "ppt-controller.ps1");
const liveTempRoot = path.join(os.tmpdir(), `stage-ppt-live-${process.pid}`);

const REMOTE_ALLOWED_ACTIONS = new Set([
  "next", "prev", "first", "skip-effects", "slide-jump", "slide-toggle-hide",
  "queue-play", "queue-prev", "queue-next", "video-toggle",
  "toggle-freeze", "toggle-standby", "toggle-video-loop",
  "toggle-autoplay", "toggle-music", "audio-fade", "audio-mute", "audio-play-track",
  "screen-open", "screen-close", "present-all", "wing-mode", "aspect-main", "aspect-wing"
]);

function cleanupStaleLiveTempDirs() {
  try {
    const tmp = os.tmpdir();
    for (const entry of fs.readdirSync(tmp, { withFileTypes: true })) {
      if (entry.isDirectory() && entry.name.startsWith("stage-ppt-live-")) {
        try {
          fs.rmSync(path.join(tmp, entry.name), { recursive: true, force: true });
        } catch {}
      }
    }
  } catch {}
}

function isLocalhostRequest(req) {
  const addr = req.socket?.remoteAddress || "";
  const isLocalIp = addr === "127.0.0.1" || addr === "::1" || addr === "::ffff:127.0.0.1";
  if (!isLocalIp) return false;
  const origin = req.headers?.origin;
  if (!origin) return true;
  return /^https?:\/\/(localhost|127\.0\.0\.1|\[::1\])(:\d+)?$/i.test(origin);
}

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
  cleanupStaleLiveTempDirs();
  const sessions = new Map();
  const remoteToken = crypto.randomBytes(24).toString("hex");
  let pptChild = null;
  let pptReadyPromise = null;
  let pptPending = null;
  let pptQueue = Promise.resolve();
  let pptStdoutBuf = "";
  let currentLiveTempFile = null;

  function removeLiveTempFile() {
    if (currentLiveTempFile) {
      try { fs.rmSync(currentLiveTempFile, { force: true }); } catch {}
      currentLiveTempFile = null;
    }
  }

  function cleanupAllLiveResources() {
    removeLiveTempFile();
    try { fs.rmSync(liveTempRoot, { recursive: true, force: true }); } catch {}
    if (pptChild) {
      try { pptChild.stdin.write(JSON.stringify({ action: "quit" }) + "\n"); } catch {}
      try { pptChild.kill(); } catch {}
      pptChild = null;
    }
  }

  process.once("exit", cleanupAllLiveResources);
  process.once("SIGINT", () => { cleanupAllLiveResources(); process.exit(0); });
  process.once("SIGTERM", () => { cleanupAllLiveResources(); process.exit(0); });

  function resetPptController(reason) {
    if (pptPending) {
      clearTimeout(pptPending.timer);
      pptPending.reject(new Error(reason || "PowerPoint controller disconnected"));
      pptPending = null;
    }
    if (pptChild) {
      try { pptChild.kill(); } catch {}
      pptChild = null;
    }
    pptReadyPromise = null;
    pptStdoutBuf = "";
  }

  function ensurePptController() {
    if (pptChild && !pptChild.killed && pptReadyPromise) {
      return pptReadyPromise;
    }
    if (process.platform !== "win32" || !fs.existsSync(controllerScriptPath)) {
      return Promise.reject(new Error("PowerPoint Live requires Windows with PowerPoint installed."));
    }
    pptStdoutBuf = "";
    const child = spawn("powershell.exe", [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      controllerScriptPath
    ], { windowsHide: true });
    pptChild = child;

    pptReadyPromise = new Promise((resolveReady, rejectReady) => {
      const readyTimer = setTimeout(() => {
        resetPptController("PowerPoint controller startup timed out");
        rejectReady(new Error("PowerPoint controller startup timed out"));
      }, 10000);

      child.stdout.setEncoding("utf8");
      child.stdout.on("data", (chunk) => {
        pptStdoutBuf += chunk;
        let idx;
        while ((idx = pptStdoutBuf.indexOf("\n")) !== -1) {
          const line = pptStdoutBuf.slice(0, idx).trim();
          pptStdoutBuf = pptStdoutBuf.slice(idx + 1);
          if (!line) continue;
          let parsed;
          try {
            parsed = JSON.parse(line);
          } catch {
            continue;
          }
          if (parsed.state === "ready" && !pptPending) {
            clearTimeout(readyTimer);
            resolveReady(child);
            continue;
          }
          if (pptPending) {
            clearTimeout(pptPending.timer);
            const pending = pptPending;
            pptPending = null;
            pending.resolve(parsed);
          }
        }
      });

      child.stderr.on("data", (d) => {
        const msg = d.toString().trim();
        if (msg) console.error("[ppt-controller]", msg);
      });

      child.on("error", (err) => {
        clearTimeout(readyTimer);
        resetPptController(err.message);
        rejectReady(err);
      });

      child.on("close", (code) => {
        clearTimeout(readyTimer);
        resetPptController(`PowerPoint controller exited (code ${code ?? "unknown"})`);
      });
    });

    return pptReadyPromise;
  }

  function sendPptCommand(cmd, timeoutMs = 10000) {
    const run = async () => {
      const child = await ensurePptController();
      return await new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          resetPptController("PowerPoint did not respond in time (timeout)");
        }, timeoutMs);
        pptPending = { resolve, reject, timer };
        try {
          child.stdin.write(JSON.stringify(cmd) + "\n", "utf8");
        } catch (err) {
          clearTimeout(timer);
          pptPending = null;
          resetPptController(err.message);
          reject(err);
        }
      });
    };
    pptQueue = pptQueue.then(run, run);
    return pptQueue;
  }

  function streamLiveUpload(req, maxBytes = 4 * 1024 * 1024 * 1024) {
    return new Promise((resolve, reject) => {
      fs.mkdirSync(liveTempRoot, { recursive: true });
      const filePath = path.join(liveTempRoot, `deck-${Date.now()}-${crypto.randomUUID().slice(0, 6)}.pptx`);
      const writeStream = fs.createWriteStream(filePath);
      let total = 0;
      let settled = false;
      const fail = (err) => {
        if (settled) return;
        settled = true;
        req.unpipe?.(writeStream);
        writeStream.destroy();
        try { fs.rmSync(filePath, { force: true }); } catch {}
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
        if (!writeStream.write(chunk)) req.pause();
      });
      writeStream.on("drain", () => { if (!settled) req.resume(); });
      req.on("end", () => {
        if (settled) return;
        writeStream.end(() => {
          if (settled) return;
          settled = true;
          resolve(filePath);
        });
      });
      req.on("error", fail);
      writeStream.on("error", fail);
    });
  }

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
    if (req.url?.startsWith("/api/ppt/")) {
      if (!isLocalhostRequest(req)) {
        res.statusCode = 403;
        res.setHeader("Content-Type", "application/json");
        res.end(JSON.stringify({ ok: false, error: "Forbidden: localhost only" }));
        return;
      }
      const url = new URL(req.url, `http://${req.headers.host || "localhost"}`);

      if (req.method === "POST" && url.pathname === "/api/ppt/upload") {
        let uploadedPath = null;
        try {
          uploadedPath = await streamLiveUpload(req);
          removeLiveTempFile();
          currentLiveTempFile = uploadedPath;
          const result = await sendPptCommand({ action: "open", path: uploadedPath }, 25000);
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify(result));
        } catch (error) {
          if (uploadedPath && uploadedPath === currentLiveTempFile) removeLiveTempFile();
          else if (uploadedPath) { try { fs.rmSync(uploadedPath, { force: true }); } catch {} }
          res.statusCode = 500;
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ ok: false, error: error.message }));
        }
        return;
      }

      if (req.method === "POST" && url.pathname === "/api/ppt/command") {
        try {
          const body = await readJsonBody(req);
          const allowed = new Set(["start", "next", "previous", "goto", "black", "stop", "status"]);
          if (!body?.action || !allowed.has(body.action)) {
            res.statusCode = 400;
            res.setHeader("Content-Type", "application/json");
            res.end(JSON.stringify({ ok: false, error: "Invalid PPT command" }));
            return;
          }
          const result = await sendPptCommand(body, body.action === "start" ? 15000 : 8000);
          if (body.action === "stop") {
            removeLiveTempFile();
          }
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify(result));
        } catch (error) {
          res.statusCode = 500;
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ ok: false, error: error.message }));
        }
        return;
      }

      if (req.method === "GET" && url.pathname === "/api/ppt/status") {
        try {
          const result = await sendPptCommand({ action: "status" }, 5000);
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify(result));
        } catch (error) {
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
          if (meta && meta.version === 2 && Array.isArray(meta.transitions) && Array.isArray(meta.steps)) {
            try { fs.rmSync(tempPath, { force: true }); } catch {}
          } else {
            fs.mkdirSync(outDir, { recursive: true });
            fs.renameSync(tempPath, pptxPath);
            meta = await runPowerPointExport(pptxPath, outDir);
            fs.writeFileSync(metaPath, JSON.stringify(meta));
          }
          const slides = Array.from({ length: meta.count }, (_, idx) => `/api/pptx/slide/${hash}/${idx + 1}`);
          const slideSteps = Array.isArray(meta.steps)
            ? meta.steps.map((entry, idx) => {
                const count = typeof entry === "number" ? entry : (entry?.count || 0);
                const effects = Array.isArray(entry?.effects) ? entry.effects : [];
                if (count <= 0) return [];
                return Array.from({ length: count + 1 }, (_, stepIdx) => ({
                  url: `/api/pptx/slide/${hash}/${idx + 1}/${stepIdx}`,
                  effect: stepIdx > 0 ? (effects[stepIdx - 1]?.effect || "fade") : "appear",
                  duration: stepIdx > 0 ? (effects[stepIdx - 1]?.duration || 280) : 0
                }));
              })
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
      if (!isLocalhostRequest(req)) {
        res.statusCode = 403;
        res.end("Forbidden");
        return;
      }
      res.setHeader("Content-Type", "application/json");
      res.end(JSON.stringify({
        ips: getLanIPv4Addresses(),
        host: req.headers.host || "",
        token: remoteToken
      }));
      return;
    }

    if (req.method === "GET" && url.pathname === "/api/remote/events") {
      const sessionId = url.searchParams.get("session");
      const role = url.searchParams.get("role");
      const token = url.searchParams.get("token");
      if (!sessionId || (role !== "presenter" && role !== "remote")) {
        res.statusCode = 400;
        res.end("Missing session or role");
        return;
      }
      if (role === "remote" && token !== remoteToken) {
        res.statusCode = 403;
        res.end("Invalid remote token");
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
      if (!isLocalhostRequest(req)) {
        res.statusCode = 403;
        res.end("Forbidden");
        return;
      }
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
        if (body.token !== remoteToken) {
          res.statusCode = 403;
          res.end("Invalid remote token");
          return;
        }
        if (!body.session || !body.action || !REMOTE_ALLOWED_ACTIONS.has(body.action)) {
          res.statusCode = 400;
          res.end("Invalid session or action");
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
