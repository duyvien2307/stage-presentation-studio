import os from "node:os";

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
          autoplay: false,
          musicPlaying: false,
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
