const path = require("path");
const fs = require("fs");
const http = require("http");
const { build, parseCfgText } = require("./lib.js");

const PORT = parseInt(process.env.PORT, 10) || 3000;
const PUBLIC_DIR = path.join(__dirname, "public");

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
};

function sanitizeFilename(name) {
  const base = String(name || "plan-konspekt")
    .replace(/[\\/]+/g, "-")
    .replace(/[^\w\-.[\]А-Яа-яЁё\s()]/g, "")
    .trim()
    .replace(/\s+/g, " ");
  if (!/\.[dD][oO][cC][xX]$/.test(base)) return base + ".docx";
  return base;
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on("data", (c) => {
      size += c.length;
      if (size > limit) {
        reject(new Error("body_too_large"));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function sendText(res, status, text, contentType) {
  res.writeHead(status, { "Content-Type": contentType || "text/plain; charset=utf-8" });
  res.end(text);
}

const server = http.createServer(async (req, res) => {
  const url = (req.url || "/").split("?")[0];

  try {
    if (req.method === "GET") {
      if (url === "/" || url === "/index.html") {
        res.writeHead(200, { "Content-Type": MIME[".html"] });
        res.end(fs.readFileSync(path.join(PUBLIC_DIR, "index.html")));
        return;
      }
      const staticFile = path.resolve(PUBLIC_DIR, "." + url.replace(/^\/+/, "/"));
      if (staticFile.startsWith(PUBLIC_DIR) && fs.existsSync(staticFile) && fs.statSync(staticFile).isFile()) {
        res.writeHead(200, { "Content-Type": MIME[path.extname(staticFile)] || "application/octet-stream" });
        res.end(fs.readFileSync(staticFile));
        return;
      }
      sendText(res, 404, "Not found");
      return;
    }

    if (req.method === "POST" && url === "/generate") {
      const ct = (req.headers["content-type"] || "").toLowerCase();
      let text = "";
      if (ct.includes("application/json")) {
        const body = await readBody(req, 4 * 1024 * 1024);
        try {
          text = JSON.parse(body).text || "";
        } catch {
          sendText(res, 400, "Некорректный JSON");
          return;
        }
      } else {
        const body = await readBody(req, 4 * 1024 * 1024);
        text = decodeURIComponent(body.replace(/\+/g, " ")).replace(/^text=/, "");
      }

      if (!text.trim()) {
        sendText(res, 400, "Пустой конфиг. Вставь содержимое config.txt");
        return;
      }

      const { cfg } = parseCfgText(text);
      const missing = ["subject", "theme", "lesson"].filter((k) => !cfg[k]);
      if (missing.length) {
        sendText(res, 400, "Не хватает обязательных полей: " + missing.join(", "));
        return;
      }
      if (!cfg.questions.length) {
        sendText(res, 400, "Нет учебных вопросов (q1=, q2= ...)");
        return;
      }
      if (!cfg.totalMin || isNaN(cfg.totalMin)) {
        sendText(res, 400, "Нет или неверное поле totalMin=");
        return;
      }

      const filename = sanitizeFilename(cfg.filename || "plan-konspekt");
      const { buffer } = await build({ ...cfg, filename, writeToDisk: false });

      res.writeHead(200, {
        "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Disposition": `attachment; filename*=UTF-8''${encodeURIComponent(filename)}`,
        "Content-Length": buffer.length,
      });
      res.end(buffer);
      return;
    }

    sendText(res, 404, "Not found");
  } catch (err) {
    console.error(err);
    if (err.message === "body_too_large") {
      sendText(res, 413, "Конфиг слишком большой");
    } else {
      sendText(res, 500, "Внутренняя ошибка сервера: " + (err.message || err));
    }
  }
});

server.listen(PORT, () => {
  console.log("План-конспект сервер слушает http://localhost:" + PORT);
});