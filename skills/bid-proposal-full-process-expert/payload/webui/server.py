# -*- coding: utf-8 -*-
"""
本地隐私版标书 —— 零依赖 Web 界面服务端（仅用 Python 标准库）

特性：
  · 绑定 127.0.0.1，文件全程不出本机、不联网、不调用任何云端 API；
  · 上传招标文件 → /api/extract 调 extract.py 抽取文本（同进程 importlib）；
  · /api/gen 接收 facts/interpret JSON，调用对应脚本生成 .docx / .html 并直接下载；
  · 不使用 subprocess、不创建临时目录：所有处理在当前进程内完成。

启动：
  python3 ~/.workbuddy/skills/local-privacy-bid/webui/server.py
然后浏览器打开 http://127.0.0.1:8777
"""
import base64, importlib.util, json, os, re, sys, traceback
from urllib.parse import quote
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
SCRIPTS = os.path.join(SKILL_DIR, "scripts")
UPLOADS = os.path.join(HERE, "uploads")
OUTPUTS = os.path.join(HERE, "outputs")
PORT = 8777

os.makedirs(UPLOADS, exist_ok=True)
os.makedirs(OUTPUTS, exist_ok=True)


def safe_name(name):
    name = os.path.basename(name or "file")
    name = re.sub(r"[^\w一-鿿.\-]", "_", name)
    return name or "file"


def load_script(name):
    """同进程加载 scripts/<name>.py，返回模块对象（避免创建子进程）。"""
    path = os.path.join(SCRIPTS, name + ".py")
    spec = importlib.util.spec_from_file_location("lpb_" + name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def run_script(name, args_list):
    """同进程执行脚本：通过 importlib 加载并以 main() 入口调用。"""
    mod = load_script(name)
    old_argv = sys.argv[:]
    sys.argv = [name + ".py"] + list(args_list)
    try:
        mod.main()
    finally:
        sys.argv = old_argv


class Handler(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json; charset=utf-8", headers=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        try:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            if headers:
                for k, v in headers.items():
                    self.send_header(k, v)
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(body)
        except Exception as e:
            print("SEND ERR:", repr(e), flush=True)

    def log_message(self, *args):
        pass

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            try:
                with open(os.path.join(HERE, "app.html"), "rb") as f:
                    self._send(200, f.read(), "text/html; charset=utf-8")
            except FileNotFoundError:
                self._send(500, json.dumps({"error": "app.html 缺失"}))
            return
        self._send(404, json.dumps({"error": "not found"}))

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", 0) or 0)
            raw = self.rfile.read(length) if length else b""
            try:
                data = json.loads(raw)
            except Exception as e:
                self._send(400, json.dumps({"error": "JSON 解析失败: %s" % e}))
                return
            if self.path == "/api/extract":
                self.api_extract(data)
            elif self.path == "/api/gen":
                self.api_gen(data)
            else:
                self._send(404, json.dumps({"error": "unknown endpoint"}))
        except Exception as e:
            self._send(500, json.dumps({"error": "服务器异常", "detail": traceback.format_exc()[:3000]}))

    def api_extract(self, data):
        fn = safe_name(data.get("filename", "招标文件"))
        b64 = data.get("data", "")
        try:
            blob = base64.b64decode(b64)
        except Exception as e:
            self._send(400, json.dumps({"error": "文件解码失败: %s" % e}))
            return
        src = os.path.join(UPLOADS, fn)
        with open(src, "wb") as f:
            f.write(blob)
        out_txt = os.path.join(OUTPUTS, "抽取文本.txt")
        try:
            run_script("extract", [src, "--out", out_txt])
        except SystemExit as e:
            self._send(500, json.dumps({"error": "抽取失败（退出码 %s）" % e.code,
                                          "detail": "可能未安装 PDF 读取库 pypdf，请按提示先手动安装"}))
            return
        except Exception as e:
            self._send(500, json.dumps({"error": "抽取异常", "detail": traceback.format_exc()[:2000]}))
            return
        try:
            text = open(out_txt, encoding="utf-8").read()
        except Exception:
            text = ""
        self._send(200, json.dumps({
            "text": text,
            "chars": len(text),
            "src": os.path.basename(src),
        }, ensure_ascii=False))

    def api_gen(self, data):
        action = data.get("action")
        try:
            if action in ("tech", "biz", "docx", "compliance"):
                facts_text = data.get("facts", "")
                if not facts_text or not facts_text.strip():
                    self._send(400, json.dumps({"error": "缺少 facts.json 内容"}))
                    return
                facts_path = os.path.join(OUTPUTS, "_facts.json")
                with open(facts_path, "w", encoding="utf-8") as f:
                    f.write(facts_text)
                if action == "tech":
                    out_name, out_path = "技术方案.docx", os.path.join(OUTPUTS, "技术方案.docx")
                    args = ["--facts", facts_path, "--out", out_path]
                    if data.get("pages"):
                        args += ["--pages", str(int(data["pages"]))]
                    if data.get("trim"):
                        args += ["--trim"]
                elif action == "biz":
                    out_name, out_path = "商务部分填写框架.docx", os.path.join(OUTPUTS, "商务部分填写框架.docx")
                    args = ["--facts", facts_path, "--out", out_path]
                elif action == "docx":
                    out_name, out_path = "投标文件.docx", os.path.join(OUTPUTS, "投标文件.docx")
                    args = ["--facts", facts_path, "--out", out_path]
                else:  # compliance
                    docx_path = os.path.join(OUTPUTS, "投标文件.docx")
                    if data.get("docx_b64"):
                        dn = safe_name(data.get("docx_name", "投标文件.docx"))
                        docx_path = os.path.join(OUTPUTS, dn)
                        with open(docx_path, "wb") as f:
                            f.write(base64.b64decode(data["docx_b64"]))
                    else:
                        run_script("gen_docx", ["--facts", facts_path, "--out", docx_path])
                    out_name, out_path = "合规审查.html", os.path.join(OUTPUTS, "合规审查.html")
                    args = ["--facts", facts_path, "--docx", docx_path, "--out", out_path]
            elif action == "interpret":
                interp_text = data.get("interpret", "")
                if not interp_text or not interp_text.strip():
                    self._send(400, json.dumps({"error": "缺少 interpret.json 内容"}))
                    return
                interp_path = os.path.join(OUTPUTS, "_interpret.json")
                with open(interp_path, "w", encoding="utf-8") as f:
                    f.write(interp_text)
                out_name, out_path = "解读报告.html", os.path.join(OUTPUTS, "解读报告.html")
                args = ["--facts", interp_path, "--out", out_path]
            else:
                self._send(400, json.dumps({"error": "未知 action: %s" % action}))
                return

            script_name = {"tech": "gen_tech_solution", "biz": "gen_biz_framework",
                           "docx": "gen_docx", "compliance": "compliance",
                           "interpret": "interpret_html"}[action]
            run_script(script_name, args)
            if not os.path.exists(out_path):
                self._send(500, json.dumps({"error": "产物未生成"}))
                return
            with open(out_path, "rb") as f:
                blob = f.read()
            ctype = ("application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                     if out_name.endswith(".docx") else "text/html; charset=utf-8")
            disp = 'attachment; filename="%s"; filename*=UTF-8\'\'%s' % (
                re.sub(r'[^\x20-\x7e]', '_', out_name), quote(out_name))
            self._send(200, blob, ctype, {"Content-Disposition": disp})
        except SystemExit as e:
            self._send(500, json.dumps({"error": "生成脚本退出码 %s" % e.code}))
        except Exception as e:
            self._send(500, json.dumps({"error": "处理异常", "detail": traceback.format_exc()[:3000]}))


def main():
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print("本地隐私版标书 Web 已启动： http://127.0.0.1:%d" % PORT, flush=True)
    print("文件全程在本机处理，不联网。按 Ctrl+C 停止。", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。", flush=True)


if __name__ == "__main__":
    main()