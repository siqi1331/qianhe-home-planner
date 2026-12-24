import { createServer } from "node:http";
import { readFile, stat } from "node:fs/promises";
import { extname, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL(".", import.meta.url)));
const host = "127.0.0.1";
const port = Number(process.env.PORT || 4173);
const contentTypes = new Map([
  [".html", "text/html; charset=utf-8"],
  [".css", "text/css; charset=utf-8"],
  [".js", "text/javascript; charset=utf-8"],
  [".mjs", "text/javascript; charset=utf-8"],
  [".svg", "image/svg+xml"],
  [".webp", "image/webp"],
  [".png", "image/png"],
  [".jpg", "image/jpeg"],
]);

const securityHeaders = {
  "X-Content-Type-Options": "nosniff",
  "Referrer-Policy": "no-referrer",
  "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
  "Cross-Origin-Resource-Policy": "same-origin",
  "Content-Security-Policy": "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; worker-src 'self' blob:; object-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
  "Cache-Control": "no-store",
};

function send(res, status, message) {
  const body = Buffer.from(message);
  res.writeHead(status, {
    ...securityHeaders,
    "Content-Type": "text/plain; charset=utf-8",
    "Content-Length": body.byteLength,
  });
  res.end(body);
}

const server = createServer(async (req, res) => {
  if (req.method !== "GET" && req.method !== "HEAD") {
    send(res, 405, "此本地预览只支持读取页面。");
    return;
  }

  const authority = req.headers.host;
  const localAuthorities = new Set([`127.0.0.1:${port}`, `localhost:${port}`, "127.0.0.1", "localhost", `[::1]:${port}`, "[::1]"]);
  if (!localAuthorities.has(authority)) {
    send(res, 403, "本地预览只接受来自当前电脑的请求。");
    return;
  }

  let pathname;
  try {
    pathname = decodeURIComponent(new URL(req.url || "/", `http://${host}:${port}`).pathname);
  } catch {
    send(res, 400, "无法识别请求路径。");
    return;
  }
  if (pathname.includes("\\") || pathname.includes("\0")) {
    send(res, 400, "无法识别请求路径。");
    return;
  }

  const requested = resolve(root, `.${pathname === "/" ? "/index.html" : pathname}`);
  if (requested !== root && !requested.startsWith(root + sep)) {
    send(res, 403, "此预览仅提供项目中的静态页面。");
    return;
  }

  try {
    if (!(await stat(requested)).isFile()) {
      send(res, 404, "找不到这个页面文件。");
      return;
    }
    const body = await readFile(requested);
    res.writeHead(200, {
      ...securityHeaders,
      "Content-Type": contentTypes.get(extname(requested).toLowerCase()) || "application/octet-stream",
      "Content-Length": body.byteLength,
    });
    res.end(req.method === "HEAD" ? undefined : body);
  } catch {
    send(res, 404, "找不到这个页面文件。");
  }
});

server.listen(port, host, () => {
  process.stdout.write(`本地预览已启动。\n打开 http://${host}:${port}/\n按 Ctrl+C 停止。\n`);
});
server.on("error", error => {
  if (error?.code === "EADDRINUSE") {
    process.stderr.write(`端口 ${port} 已占用。可以先停止已有预览，或设置 PORT 使用其他端口。\n`);
    process.exitCode = 1;
  } else {
    process.stderr.write(`本地预览无法启动。${error.message}\n`);
    process.exitCode = 1;
  }
});
