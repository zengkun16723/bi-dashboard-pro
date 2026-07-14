# -*- coding: utf-8 -*-
"""BI看板Pro - Flask后端"""
import json, os, sys, uuid, subprocess, re, traceback, signal, threading
from datetime import datetime
from pathlib import Path
from flask import Flask, jsonify, render_template, request, send_from_directory

app = Flask(__name__, static_folder="static", template_folder="templates")
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024
BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "output"
HISTORY_FILE = BASE_DIR / "history.json"
SCRIPTS_DIR = BASE_DIR / "scripts"
try:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
except Exception as e:
    print(f"[Warning] Cannot create dirs: {e}")
    # Fallback to temp directory
    import tempfile
    UPLOAD_DIR = Path(tempfile.gettempdir()) / "bi_dashboard_uploads"
    OUTPUT_DIR = Path(tempfile.gettempdir()) / "bi_dashboard_output"
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"[Fallback] Using temp dirs: {UPLOAD_DIR}, {OUTPUT_DIR}")


def load_history():
    if HISTORY_FILE.exists():
        try:
            return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
    return []


def save_history(h):
    HISTORY_FILE.write_text(json.dumps(h, ensure_ascii=False, indent=2), encoding="utf-8")


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/generate", methods=["POST"])
def api_generate():
    logs = []
    def log(m):
        logs.append(f"[{datetime.now().strftime('%H:%M:%S')}] {m}")

    try:
        if "file" not in request.files:
            return jsonify({"ok": False, "error": "未选择文件"}), 400

        f = request.files["file"]
        if not f.filename:
            return jsonify({"ok": False, "error": "文件名为空"}), 400

        ext = Path(f.filename).suffix.lower()
        if ext not in (".xlsx", ".xls"):
            return jsonify({"ok": False, "error": "仅支持Excel文件(.xlsx/.xls)"}), 400

        # 保存上传文件
        upload_name = f"{uuid.uuid4().hex[:12]}{ext}"
        upload_path = UPLOAD_DIR / upload_name
        # 确保目录存在
        UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        f.save(str(upload_path))
        if not upload_path.exists():
            return jsonify({"ok": False, "error": f"文件保存失败，目录: {UPLOAD_DIR}", "logs": logs}), 500
        log(f"文件已上传: {f.filename} ({upload_path.stat().st_size // 1024}KB)")

        # 获取参数
        title = request.form.get("title", "").strip()
        owner = request.form.get("owner", "").strip()
        date_range = request.form.get("date_range", "").strip()

        # 调用子进程生成看板
        cmd = [sys.executable, str(SCRIPTS_DIR / "extract_and_generate.py"), str(upload_path), str(OUTPUT_DIR)]
        if title:
            cmd.extend(["--title", title])
        if date_range:
            cmd.extend(["--date", date_range])
        if owner:
            cmd.extend(["--owner", owner])

        log("启动生成进程...")
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=300, cwd=str(SCRIPTS_DIR), env=env)

        if result.stdout:
            for line in result.stdout.strip().split("\n")[-15:]:
                log(line.strip())
        if result.returncode != 0:
            err = result.stderr[-500:] if result.stderr else "未知错误"
            log(f"错误: {err}")
            return jsonify({"ok": False, "error": err, "logs": logs}), 500

        # 查找生成的HTML
        htmls = sorted(OUTPUT_DIR.glob("*.html"), key=lambda p: p.stat().st_mtime, reverse=True)
        if not htmls:
            return jsonify({"ok": False, "error": "未找到生成的HTML文件", "logs": logs}), 500

        out_file = htmls[0]
        out_name = out_file.name
        log(f"看板生成完成: {out_name} ({out_file.stat().st_size // 1024}KB)")

        # 记录历史
        entry = {
            "id": uuid.uuid4().hex[:12],
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "filename": f.filename,
            "title": title or "产品周报BI看板",
            "owner": owner,
            "output_name": out_name,
            "output_url": f"/output/{out_name}",
            "size_kb": out_file.stat().st_size // 1024,
        }
        h = load_history()
        h.insert(0, entry)
        save_history(h[:200])

        return jsonify({"ok": True, "output_name": out_name, "output_url": f"/output/{out_name}",
                        "size_kb": entry["size_kb"], "logs": logs, "history": entry})

    except Exception as e:
        log(f"异常: {e}")
        log(traceback.format_exc()[-300:])
        return jsonify({"ok": False, "error": str(e), "logs": logs}), 500


@app.route("/api/history")
def api_history():
    return jsonify(load_history())


@app.route("/api/history/clear", methods=["POST"])
def api_history_clear():
    save_history([])
    return jsonify({"ok": True})


@app.route("/api/output-files")
def api_output_files():
    files = []
    for p in sorted(OUTPUT_DIR.glob("*.html"), key=lambda x: x.stat().st_mtime, reverse=True):
        files.append({"name": p.name, "url": f"/output/{p.name}",
                      "size_kb": round(p.stat().st_size / 1024, 1),
                      "time": datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")})
    return jsonify(files)


@app.route("/api/delete-output", methods=["POST"])
def api_delete_output():
    try:
        data = request.get_json(silent=True) or {}
        fn = data.get("filename", "").strip()
        if not fn:
            return jsonify({"ok": False, "error": "缺少filename"}), 400
        p = OUTPUT_DIR / fn
        if p.exists():
            p.unlink()
        return jsonify({"ok": True})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/output/<path:filename>")
def serve_output(filename):
    return send_from_directory(str(OUTPUT_DIR), filename)


# === 心跳机制 ===
# 前端每5秒发一次心跳，后端120秒没收到就自动退出
# 超时设长（120秒）避免大文件上传/生成看板时浏览器节流导致误杀
_last_heartbeat = [None]

@app.route("/api/heartbeat", methods=["POST"])
def api_heartbeat():
    _last_heartbeat[0] = datetime.now()
    return jsonify({"ok": True})

def _heartbeat_watcher():
    """后台线程：监控心跳，超时退出。"""
    import time as _t
    started = datetime.now()
    while True:
        _t.sleep(10)
        now = datetime.now()
        if _last_heartbeat[0] is None:
            # 还没收到第一次心跳，给120秒宽限期
            if (now - started).total_seconds() > 120:
                print("[heartbeat] 120秒未收到首次心跳，退出")
                os._exit(0)
            continue
        elapsed = (now - _last_heartbeat[0]).total_seconds()
        if elapsed > 120:
            print(f"[heartbeat] {elapsed:.0f}秒未收到心跳，退出")
            os._exit(0)

# 启动心跳监控线程
threading.Thread(target=_heartbeat_watcher, daemon=True).start()


if __name__ == "__main__":
    print("=" * 50)
    print("  BI看板Pro 启动中...")
    print("  访问地址: http://127.0.0.1:5100")
    print("=" * 50)
    app.run(host="127.0.0.1", port=5100, debug=False)
