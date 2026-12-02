import os
import pathlib
import subprocess
import sys
import time


def lianjieShu(port: int) -> int:
    try:
        out = subprocess.run(
            ["netstat", "-ano"], capture_output=True, text=True,
            encoding="gbk", errors="replace",
        ).stdout
    except Exception:
        return -1

    count = 0
    for line in out.splitlines():
        if "ESTABLISHED" not in line or f":{port}" not in line:
            continue
        parts = line.split()
        if len(parts) < 4:
            continue
        local = parts[1]
        if local.rsplit(":", 1)[-1] == str(port):
            count += 1
    return count


def jinchengHuo(pid: int) -> bool:
    if not pid:
        return True
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"PID eq {pid}"], capture_output=True, text=True,
            encoding="gbk", errors="replace",
        ).stdout
    except Exception:
        return True
    return str(pid) in out


def main() -> int:
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8501
    target = int(sys.argv[2]) if len(sys.argv) > 2 else 0
    grace = float(os.environ.get("WATCHDOG_GRACE", "60"))
    interval = 3.0

    idle_since = None
    seen_client = False
    started_at = time.time()

    while True:
        if not jinchengHuo(target):
            return 0

        count = lianjieShu(port)

        if count > 0:
            seen_client = True
            idle_since = None
        elif count == 0:
            if seen_client:
                if idle_since is None:
                    idle_since = time.time()
                elif time.time() - idle_since >= grace:
                    break
            elif time.time() - started_at > 180:
                break

        time.sleep(interval)

    if target:
        subprocess.run(["taskkill", "/PID", str(target), "/T", "/F"],
                       capture_output=True)

    try:
        pid_file = pathlib.Path(".streamlit.pid")
        if pid_file.exists() and pid_file.read_text(encoding="utf-8").strip() == str(target):
            pid_file.unlink()
    except Exception:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
