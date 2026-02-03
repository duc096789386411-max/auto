# -*- coding: utf-8 -*-
import json, os, re, struct, subprocess, sys, time

PACKAGE_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
CAPTURE_PATH = os.path.join(PACKAGE_ROOT, "bigseller_auth.json")
LOG_DIR = os.path.join(PACKAGE_ROOT, "logs")
os.makedirs(LOG_DIR, exist_ok=True)

PORT = 8501
APP_PATH = os.path.join(PACKAGE_ROOT, "app", "app_notion_pro.py")
PID_FILE = os.path.join(PACKAGE_ROOT, ".streamlit_pid")

def read_message():
    raw_len = sys.stdin.buffer.read(4)
    if not raw_len:
        return None
    msg_len = struct.unpack("<I", raw_len)[0]
    data = sys.stdin.buffer.read(msg_len)
    return json.loads(data.decode("utf-8", errors="replace"))

def send_message(obj):
    data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
    sys.stdout.buffer.write(struct.pack("<I", len(data)))
    sys.stdout.buffer.write(data)
    sys.stdout.buffer.flush()

def _run(cmd: str) -> str:
    p = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    return (p.stdout or "") + (p.stderr or "")

def get_listening_pids(port: int):
    out = _run(f'netstat -ano | findstr :{port}')
    pids = set()
    for line in out.splitlines():
        if "LISTENING" not in line.upper():
            continue
        parts = re.split(r"\s+", line.strip())
        if len(parts) >= 5 and parts[-1].isdigit():
            pids.add(int(parts[-1]))
    return sorted(pids)

def taskkill(pid: int):
    _run(f"taskkill /PID {pid} /F")

def kill_port(port: int):
    for pid in get_listening_pids(port):
        taskkill(pid)

def atomic_write_json(path: str, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)

def find_python():
    venv = os.path.join(PACKAGE_ROOT, ".venv", "Scripts", "python.exe")
    if os.path.isfile(venv):
        return venv
    return sys.executable

def wait_port(port: int, timeout: float = 8.0) -> bool:
    """Wait until http://127.0.0.1:{port} responds (Streamlit health)."""
    import socket
    t0 = time.time()
    while time.time() - t0 < timeout:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.4):
                return True
        except Exception:
            time.sleep(0.25)
    return False

def tail_file(path: str, max_bytes: int = 4096) -> str:
    try:
        if not os.path.isfile(path):
            return ""
        with open(path, "rb") as f:
            f.seek(0, os.SEEK_END)
            size = f.tell()
            f.seek(max(0, size - max_bytes), os.SEEK_SET)
            return f.read().decode("utf-8", errors="replace")
    except Exception:
        return ""

def start_streamlit_hidden():
    py = find_python()
    if not os.path.isfile(APP_PATH):
        raise FileNotFoundError(f"App not found: {APP_PATH}")

    out_log = os.path.join(LOG_DIR, "streamlit_stdout.log")
    err_log = os.path.join(LOG_DIR, "streamlit_stderr.log")
    stdout = open(out_log, "a", encoding="utf-8")
    stderr = open(err_log, "a", encoding="utf-8")

    cmd = [py, "-m", "streamlit", "run", APP_PATH, "--server.port", str(PORT), "--server.headless", "true"]

    creationflags = 0
    if os.name == "nt":
        creationflags = subprocess.CREATE_NO_WINDOW

    p = subprocess.Popen(cmd, cwd=PACKAGE_ROOT, stdout=stdout, stderr=stderr, creationflags=creationflags)
    try:
        with open(PID_FILE, "w", encoding="utf-8") as f:
            f.write(str(p.pid))
    except Exception:
        pass
    return p.pid

def main():
    msg = read_message()
    if not msg:
        return

    if msg.get("action") != "RUN":
        send_message({"ok": False, "error": "Unsupported action"})
        return

    curl_text = (msg.get("curl") or "").strip()
    if not curl_text:
        send_message({"ok": False, "error": "Empty curl"})
        return

    # 1) lưu curl
    atomic_write_json(CAPTURE_PATH, {"curl": curl_text})

    # 2) tắt toàn bộ app đang LISTEN port 8501
    kill_port(PORT)

    # 3) chạy streamlit ẩn
    pid = start_streamlit_hidden()
    # 4) đợi port lên (để biết chắc app chạy)
    if not wait_port(PORT, timeout=10.0):
        out_log = os.path.join(LOG_DIR, "streamlit_stdout.log")
        err_log = os.path.join(LOG_DIR, "streamlit_stderr.log")
        tail = tail_file(err_log) or tail_file(out_log)
        send_message({
            "ok": False,
            "error": "Streamlit không lên port 8501 (10s). Xem logs/streamlit_*.log.",
            "pid": pid,
            "tail": tail[-1500:]
        })
        return

    send_message({"ok": True, "pid": pid, "url": f"http://127.0.0.1:{PORT}"})

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        try:
            send_message({"ok": False, "error": str(e)})
        except Exception:
            pass
