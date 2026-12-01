# -*- coding: utf-8 -*-
"""
投保数据汇总工具 - 桌面版（本地 Web 服务 + 浏览器界面）

启动方式：
  python3 insurance_web.py

技术模型：
  1. 启动 Flask 服务，只监听 127.0.0.1（外部机器访问不到，数据不出本机）
  2. 自动打开系统默认浏览器加载该地址
  3. 页面上传 Excel → 后端汇总 → 浏览器下载结果
  4. 处理完成后点页面上的「退出程序」按钮结束后台服务

不使用 pywebview 原生窗口：它依赖 pythonnet(.NET)，PyInstaller 打包后兼容性差。
后续若要做成内网服务，把 Flask 应用部署到内网服务器即可，前端页面无需改动。
"""

import os
import socket
import sys
import tempfile
import threading
import time
import traceback
import uuid
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from merge_insurance import build_result_df, write_excel

APP_TITLE = "投保数据汇总工具"
MAX_UPLOAD_MB = 200


def resource_path(relative):
    """获取资源绝对路径。PyInstaller 打包后资源在 sys._MEIPASS 临时目录中。"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)


def find_free_port():
    """找一个空闲端口，避免端口冲突导致启动失败。"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


app = Flask(
    __name__,
    template_folder=resource_path("templates"),
    static_folder=resource_path("static"),
)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024
app.json.ensure_ascii = False  # 日志中文原样返回，不被转义成 \uXXXX

# 上传/输出文件分目录存放，关闭程序后可被系统回收。
# 两者必须隔离：下载接口按 "{token}_*.xlsx" 定位输出文件。若混在同一目录，
# 中文文件名经 secure_filename 过滤后（如 "11月数据（麒麟系统）.xlsx" → "11.xlsx"）
# 在 Windows NTFS 的名称排序中恒排在含中文的输出文件之前，导致下载到原始输入文件。
WORK_DIR = Path(tempfile.gettempdir()) / "insurance_tool"
INPUT_DIR = WORK_DIR / "input"
OUTPUT_DIR = WORK_DIR / "output"
for _d in (WORK_DIR, INPUT_DIR, OUTPUT_DIR):
    _d.mkdir(parents=True, exist_ok=True)


def log_path():
    """日志放在 exe 同目录，方便同事直接找到并发回排查。"""
    try:
        base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
        return base / "运行日志.txt"
    except Exception:
        return WORK_DIR / "运行日志.txt"


def _log(msg):
    """写运行日志。--windowed 打包后无控制台，日志是唯一的排查依据。"""
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    try:
        with open(log_path(), "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass
    try:
        print(line)  # stdout 为 None 时 CPython 的 print 是空操作，不会抛异常
    except Exception:
        pass


def show_error(title, message):
    """--windowed 无控制台，异常必须弹窗才能被看见。"""
    _log(f"[ERROR] {title}: {message}")
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, message, title, 0x10)
        except Exception:
            pass


page_loaded = threading.Event()


@app.route("/")
def index():
    page_loaded.set()  # 标记页面已被浏览器成功加载，用于启动自检
    return render_template("index.html", title=APP_TITLE, max_mb=MAX_UPLOAD_MB)


@app.route("/api/process", methods=["POST"])
def api_process():
    """接收上传的 Excel，返回汇总结果与下载地址"""
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "没有收到文件"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"ok": False, "error": "文件名为空"}), 400

    suffix = Path(file.filename).suffix.lower()
    if suffix not in (".xlsx", ".xls"):
        return jsonify({"ok": False, "error": f"不支持的文件类型：{suffix}，请上传 xlsx 或 xls"}), 400

    # 用 uuid 前缀避免多用户/多次上传重名冲突。
    # 注意: secure_filename 会把中文文件名过滤成近似空名（"11月数据（麒麟系统）.xlsx"→"11.xlsx"），
    # 这只影响内部存储名；输出文件名仍用用户上传时的原始文件名。
    token = uuid.uuid4().hex[:8]
    safe_name = secure_filename(file.filename) or f"input{suffix}"
    src_path = INPUT_DIR / f"{token}_{safe_name}"
    file.save(str(src_path))

    try:
        logs = []
        result_df = build_result_df(str(src_path), log=logs.append)

        if len(result_df) == 0:
            return jsonify({"ok": False, "error": "汇总结果为空，请检查文件内容是否正确"}), 400

        out_name = f"{Path(file.filename).stem}_汇总.xlsx"
        out_path = OUTPUT_DIR / f"{token}_{out_name}"
        write_excel(result_df, str(out_path))
        _log(f"处理完成: token={token} 输入={file.filename} 输出={out_name} 汇总行数={len(result_df)}")

        return jsonify({
            "ok": True,
            "rows": len(result_df),
            "days": int(result_df["保障天数"].sum()),
            "logs": logs,
            # 只传 token，文件名由服务端读取，避免中文文件名走 URL 传参出错
            "download_url": f"/download?token={token}",
            "filename": out_name,
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({"ok": False, "error": str(e).replace("\n", " ")}), 500


@app.route("/download")
def download():
    """下载处理结果。只在输出目录定位，绝不返回用户上传的原始文件。"""
    token = request.args.get("token", "").strip()
    # token 只允许十六进制字符，防止路径穿越
    if not token or not all(c in "0123456789abcdef" for c in token):
        return "无效的请求", 400

    # 输入文件存放在 INPUT_DIR，这里只查 OUTPUT_DIR，天然隔离
    matches = sorted(
        OUTPUT_DIR.glob(f"{token}_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not matches:
        return "文件不存在或已过期，请重新处理", 404

    path = matches[0]
    original_name = path.name[len(token) + 1:]  # 去掉 "{token}_" 前缀还原文件名
    _log(f"下载: token={token} 文件={original_name} 大小={path.stat().st_size}B")
    return send_file(str(path), as_attachment=True, download_name=original_name)


@app.route("/api/quit", methods=["POST"])
def api_quit():
    """页面请求退出程序"""
    threading.Timer(0.6, _force_exit).start()
    return jsonify({"ok": True})


def _force_exit():
    os._exit(0)


def start_flask(port):
    """Flask 服务跑在后台线程。异常必须记录，--windowed 下否则会静默失败。"""
    import logging
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    try:
        app.run(host="127.0.0.1", port=port, debug=False, threaded=True, use_reloader=False)
    except Exception:
        _log("Flask 服务异常退出:\n" + traceback.format_exc())


def open_browser(url):
    """自动打开浏览器；失败时用 Windows 的 startfile 兜底。"""
    try:
        import webbrowser
        result = webbrowser.open(url)
        _log(f"webbrowser.open 返回 {result}（无异常即视为已尝试打开）")
        return True
    except Exception:
        _log("webbrowser.open 异常:\n" + traceback.format_exc())

    if sys.platform == "win32":
        try:
            os.startfile(url)
            _log("os.startfile 兜底打开成功")
            return True
        except Exception:
            _log("os.startfile 也失败:\n" + traceback.format_exc())
    return False


def main():
    _log("=" * 60)
    _log(f"程序启动 | 平台={sys.platform} | 打包={getattr(sys, 'frozen', False)}")
    _log(f"运行目录: {log_path().parent}")
    _log(f"模板目录: {app.template_folder}")

    port = find_free_port()
    url = f"http://127.0.0.1:{port}"
    _log(f"分配端口: {port}，访问地址: {url}")

    server = threading.Thread(target=start_flask, args=(port,), daemon=True)
    server.start()

    # 等 Flask 真正就绪，同时监控线程是否意外退出
    ready = False
    for i in range(100):  # 最多 10 秒，给 pandas 等大库导入留足时间
        if not server.is_alive():
            _log("Flask 线程已退出，服务启动失败")
            show_error("服务启动失败", f"后台服务未能启动。\n\n请把此文件发回排查：\n{log_path()}")
            return
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.2):
                ready = True
                break
        except OSError:
            time.sleep(0.1)

    if not ready:
        _log("等待超时：服务未在 10 秒内就绪")
        show_error("服务启动超时", f"请重试；若反复出现，把此文件发回排查：\n{log_path()}")
        return

    _log(f"服务已就绪（第 {i + 1} 次探测）")

    if open_browser(url):
        _log("浏览器打开流程完成；处理完请点页面底部「退出程序」结束后台服务")
    else:
        show_error(
            "无法自动打开浏览器",
            f"请手动复制下面地址到浏览器打开：\n\n{url}\n\n排查日志：{log_path()}",
        )

    # 保活 + 自检：页面长期未加载时主动提示（浏览器未打开 / 代理拦截本地地址）
    warned = False
    elapsed = 0
    try:
        while True:
            time.sleep(1)
            elapsed += 1

            if not warned and elapsed >= 15 and not page_loaded.is_set():
                warned = True
                _log("15 秒内首页未被访问，页面可能未成功打开")
                show_error(
                    "页面似乎没有打开",
                    f"请手动复制下面地址到浏览器打开：\n\n{url}\n\n"
                    f"若提示“无法访问”，多半是公司网络代理拦截了本地地址，\n"
                    f"请暂时关闭代理，或换一个浏览器再试。\n\n排查日志：{log_path()}",
                )

            if not server.is_alive():
                _log("Flask 线程意外退出，程序结束")
                show_error("服务已停止", f"后台服务意外退出，请把此文件发回排查：\n{log_path()}")
                return
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    try:
        main()
    except Exception:
        show_error("程序启动失败", traceback.format_exc())
