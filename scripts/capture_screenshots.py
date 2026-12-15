"""
Tự động chạy và chụp bộ ảnh minh họa hệ thống đang hoạt động thực tế (Đề tài 22 - CS330):
1. img_4_5_cli_pytest_running.png: Kết quả chạy thật pytest -v (6/6 PASSED) & đối chứng dữ liệu Mức S (1M clicks).
2. img_4_1_dashboard_funnel.png: Dashboard Streamlit (Tab 1 - Phễu Funnel & KPI tổng hợp UTC+7).
3. img_4_2_dashboard_revenue.png: Dashboard Streamlit (Tab 2 - Doanh thu thuần F03 & 3 đỉnh Sale).
4. img_4_3_dashboard_f04.png: Dashboard Streamlit (Tab 3 - Top sản phẩm Xem nhiều Mua ít F04).
5. img_4_4_dashboard_f05_stream.png: Dashboard Streamlit (Tab 4 - Click 5 phút Near Real-Time F05).
"""

import base64
import html
import json
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
from pathlib import Path

_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import websocket

from src.common.config_loader import PROJECT_ROOT


def _find_edge_exe() -> Path:
    for p in (
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    ):
        if p.exists():
            return p
    raise FileNotFoundError("Khong tim thay Microsoft Edge!")


def _open_edge_cdp(port: int, tmp_dir: Path):
    edge_exe = _find_edge_exe()
    proc = subprocess.Popen(
        [
            str(edge_exe),
            "--headless=new",
            "--disable-gpu",
            f"--remote-debugging-port={port}",
            "--remote-allow-origins=*",
            f"--user-data-dir={tmp_dir}",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-sync",
            "--inprivate",
            "about:blank",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    ws_url = None
    for _ in range(30):
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json", timeout=2) as resp:
                targets = json.loads(resp.read().decode("utf-8"))
            pages = [t for t in targets if t.get("type") == "page"]
            if pages:
                ws_url = pages[0]["webSocketDebuggerUrl"]
                break
        except Exception:
            time.sleep(0.25)
    if not ws_url:
        proc.terminate()
        raise RuntimeError("Khong ket noi duoc CDP cua Edge Headless!")
    ws = websocket.create_connection(ws_url, timeout=45)
    return proc, ws


def _cdp_helper(ws):
    state = {"id": 0}

    def call(method: str, params: dict) -> dict:
        state["id"] += 1
        mid = state["id"]
        ws.send(json.dumps({"id": mid, "method": method, "params": params}))
        while True:
            obj = json.loads(ws.recv())
            if obj.get("id") == mid:
                if "error" in obj:
                    raise RuntimeError(f"CDP error {method}: {obj['error']}")
                return obj.get("result", {})

    return call


def capture_cli_terminal_image(fig_dir: Path) -> None:
    """Chạy thật pytest -v & verify_generated trên scale_S (hoặc data_sample) và chụp ảnh Terminal sắc nét."""
    py_exe = str(PROJECT_ROOT / ".venv" / "Scripts" / "python.exe")
    pytest_exe = str(PROJECT_ROOT / ".venv" / "Scripts" / "pytest.exe")

    p1 = subprocess.run(
        [pytest_exe, "-v"],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert p1.returncode == 0, f"Pytest failed:\n{p1.stdout}\n{p1.stderr}"

    dataset_rel = "data_generated/scale_S" if (PROJECT_ROOT / "data_generated" / "scale_S" / "ground_truth.json").exists() else "data_sample"
    p2 = subprocess.run(
        [py_exe, "generator/verify_generated.py", "--input", dataset_rel],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert p2.returncode == 0, f"Verify dataset failed:\n{p2.stdout}\n{p2.stderr}"

    f02_sum_path = PROJECT_ROOT / "data_lake" / "serving" / "f02_f04_summary.json"
    f02_text = ""
    if f02_sum_path.exists():
        f02_obj = json.loads(f02_sum_path.read_text(encoding="utf-8"))
        f02_text = (
            f"\nPS E:\\CS330_261IS33002_Nhom22_Project22> Get-Content data_lake\\serving\\f02_f04_summary.json\n"
            f"{json.dumps(f02_obj, indent=2, ensure_ascii=False)}"
        )

    terminal_log = (
        f"PS E:\\CS330_261IS33002_Nhom22_Project22> .\\.venv\\Scripts\\pytest.exe -v\n"
        f"{p1.stdout.strip()}\n\n"
        f"PS E:\\CS330_261IS33002_Nhom22_Project22> .\\.venv\\Scripts\\python.exe generator\\verify_generated.py --input {dataset_rel}\n"
        f"{p2.stdout.strip()}"
        f"{f02_text}"
    )

    tmp_dir = Path(tempfile.mkdtemp(prefix="cs330_term_"))
    proc, ws = _open_edge_cdp(9233, tmp_dir)
    try:
        cdp = _cdp_helper(ws)
        cdp("Page.enable", {})
        html_doc = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"/>
<style>
  body {{ margin:0; padding:18px; background:#0F172A; font-family: 'Cascadia Mono', 'Consolas', monospace; }}
  .win {{ border-radius:10px; overflow:hidden; box-shadow: 0 12px 32px rgba(0,0,0,0.45); border:1px solid #334155; }}
  .bar {{ background:#1E293B; padding:10px 14px; display:flex; align-items:center; gap:8px; color:#E2E8F0; font-size:13px; font-family:'Segoe UI', sans-serif; }}
  .dot {{ width:12px; height:12px; border-radius:50%; display:inline-block; }}
  .pre {{ background:#0B1220; color:#E2E8F0; padding:16px 20px; font-size:13.2px; line-height:1.45; white-space:pre-wrap; margin:0; }}
</style>
</head>
<body>
  <div class="win">
    <div class="bar">
      <span class="dot" style="background:#EF4444"></span>
      <span class="dot" style="background:#F59E0B"></span>
      <span class="dot" style="background:#10B981"></span>
      <span style="margin-left:8px;font-weight:600;">Windows PowerShell — CS330 Project 22 Verification Console</span>
    </div>
    <pre class="pre">{html.escape(terminal_log)}</pre>
  </div>
</body></html>"""
        hpath = tmp_dir / "term.html"
        hpath.write_text(html_doc, encoding="utf-8")
        cdp("Emulation.setDeviceMetricsOverride", {"width": 1200, "height": 960, "deviceScaleFactor": 2, "mobile": False})
        cdp("Page.navigate", {"url": hpath.as_uri()})
        time.sleep(0.4)
        res_h = cdp(
            "Runtime.evaluate",
            {"expression": "Math.ceil(document.querySelector('.win').getBoundingClientRect().height + 36)", "returnByValue": True},
        )
        cap_h = min(1300, max(520, int(res_h.get("result", {}).get("value", 760))))
        cdp("Emulation.setDeviceMetricsOverride", {"width": 1200, "height": cap_h, "deviceScaleFactor": 2, "mobile": False})
        time.sleep(0.2)
        shot = cdp("Page.captureScreenshot", {"format": "png", "captureBeyondViewport": False})
        (fig_dir / "img_4_5_cli_pytest_running.png").write_bytes(base64.b64decode(shot["data"]))
        print("  [OK] Capture CLI Verification -> img_4_5_cli_pytest_running.png")
    finally:
        ws.close()
        proc.terminate()
        try:
            proc.wait(timeout=4)
        except Exception:
            proc.kill()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def capture_streamlit_tabs(fig_dir: Path) -> None:
    """Khởi chạy Streamlit thật trên cổng 8511 và chụp 4 Tab chính của Dashboard."""
    st_exe = str(PROJECT_ROOT / ".venv" / "Scripts" / "streamlit.exe")
    port = 8511
    st_proc = subprocess.Popen(
        [
            st_exe,
            "run",
            "src/dashboard/app.py",
            "--server.port",
            str(port),
            "--server.headless",
            "true",
            "--browser.gatherUsageStats",
            "false",
        ],
        cwd=str(PROJECT_ROOT),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    tmp_dir = Path(tempfile.mkdtemp(prefix="cs330_dash_"))
    edge_proc = None
    ws = None
    try:
        # Đợi Streamlit HTTP sẵn sàng
        ready = False
        for _ in range(40):
            try:
                with urllib.request.urlopen(f"http://localhost:{port}/_stcore/health", timeout=2) as r:
                    if r.status == 200:
                        ready = True
                        break
            except Exception:
                time.sleep(0.4)
        if not ready:
            raise RuntimeError("Streamlit khong khoi dong kip tren cong 8511!")

        edge_proc, ws = _open_edge_cdp(9234, tmp_dir)
        cdp = _cdp_helper(ws)
        cdp("Page.enable", {})
        cdp("Emulation.setDeviceMetricsOverride", {"width": 1440, "height": 900, "deviceScaleFactor": 2, "mobile": False})
        cdp("Page.navigate", {"url": f"http://localhost:{port}/"})

        # Đợi Dashboard render đầy đủ KPI & Plotly (không được chứa Traceback/ModuleNotFoundError)
        loaded_ok = False
        for _ in range(50):
            res = cdp(
                "Runtime.evaluate",
                {
                    "expression": """(() => {
                        const txt = document.body ? document.body.innerText : '';
                        if (txt.includes('Traceback') || txt.includes('ModuleNotFoundError')) {
                            return {error: txt.slice(0, 400)};
                        }
                        const plots = document.querySelectorAll('.js-plotly-plot').length;
                        const ready = txt.includes('Doanh thu thuần') && plots >= 1;
                        return {ready, plots};
                    })()""",
                    "returnByValue": True,
                },
            )
            val = res.get("result", {}).get("value") or {}
            if "error" in val:
                raise RuntimeError(f"Streamlit UI bi loi runtime:\n{val['error']}")
            if val.get("ready"):
                loaded_ok = True
                break
            time.sleep(0.5)

        if not loaded_ok:
            raise RuntimeError("Het thoi gian cho Dashboard Streamlit tai bieu do!")

        time.sleep(1.5)
        tab_files = [
            (0, "img_4_1_dashboard_funnel.png", "F02 Session Funnel"),
            (1, "img_4_2_dashboard_revenue.png", "F03 Net Revenue"),
            (2, "img_4_3_dashboard_f04.png", "F04 High-View Low-Conversion"),
            (3, "img_4_4_dashboard_f05_stream.png", "F05 Near Real-Time Streaming"),
        ]
        for tab_idx, out_name, desc in tab_files:
            if tab_idx > 0:
                cdp(
                    "Runtime.evaluate",
                    {
                        "expression": f"""(() => {{
                            const tabs = document.querySelectorAll('button[role="tab"]');
                            if (tabs[{tab_idx}]) tabs[{tab_idx}].click();
                            window.scrollTo(0, 0);
                        }})()""",
                        "returnByValue": True,
                    },
                )
                time.sleep(1.8)

            shot = cdp("Page.captureScreenshot", {"format": "png", "captureBeyondViewport": False})
            (fig_dir / out_name).write_bytes(base64.b64decode(shot["data"]))
            print(f"  [OK] Capture Dashboard Tab {tab_idx+1} ({desc}) -> {out_name}")
    finally:
        if ws is not None:
            ws.close()
        if edge_proc is not None:
            edge_proc.terminate()
            try:
                edge_proc.wait(timeout=4)
            except Exception:
                edge_proc.kill()
        st_proc.terminate()
        try:
            st_proc.wait(timeout=5)
        except Exception:
            st_proc.kill()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def main() -> None:
    fig_dir = PROJECT_ROOT / "reports" / "figures"
    fig_dir.mkdir(parents=True, exist_ok=True)
    capture_cli_terminal_image(fig_dir)
    capture_streamlit_tabs(fig_dir)
    print("============================================================")
    print(f"[OK] Hoan tat chup 5 anh minh hoa he thong dang chay tai {fig_dir}")
    print("============================================================")


if __name__ == "__main__":
    main()
