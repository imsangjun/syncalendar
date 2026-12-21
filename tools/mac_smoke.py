"""Mac 화면 점검 (CI 용): 데모 일정으로 각 레이아웃·보기·창을 열어 보고 화면을 찍음.
문제가 있으면 GitHub 주석(::error::)으로 남기고 실패로 끝남."""
import os
import subprocess
import sys
import time
import traceback

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
out = sys.argv[1] if len(sys.argv) > 1 else "smoke"
os.makedirs(out, exist_ok=True)

import syncalendar as w  # noqa: E402

w.save_config = lambda cfg: None
w.CalendarWidget._start_tray = lambda self: None
errors = []
orig_log = w.log_error
w.log_error = lambda msg: (errors.append(msg), orig_log(msg))


def shot(name):
    subprocess.run(["screencapture", "-x", os.path.join(out, name + ".png")], check=False)


def run_case(layout, theme):
    w.load_config = lambda: dict(w.DEFAULT_CONFIG, x=80, y=80, layout=layout, theme=theme, bubble=True,
                                 view="month", accounts=[dict(id="demo-naver", type="naver", name="네이버",
                                                              username="u")])
    app = w.CalendarWidget(demo=True)
    res = {}

    def pump(s):
        e = time.time() + s
        while time.time() < e:
            app.root.update()
            time.sleep(0.01)

    def body():
        try:
            pump(1.0)
            assert w.IS_MAC, "not mac"
            assert app.bubble is not None and app.bubble.mac, "floating button not transparent"
            shot(f"{layout}_{theme}_month")
            for v in ("week", "day"):
                app.set_mode(v)
                pump(0.4)
                shot(f"{layout}_{theme}_{v}")
            app.set_mode("month")
            if layout == "standard":
                app.open_settings()
                pump(0.6)
                shot(f"{layout}_{theme}_settings")
                app._settings_dlg.done()
                app.open_add_event()
                pump(0.6)
                shot(f"{layout}_{theme}_add")
                app.minimize()
                pump(0.3)
                app.show_overlay()
                pump(0.3)
                app.toggle_full()
                pump(0.4)
                shot(f"{layout}_{theme}_full")
                app.toggle_full()
            res["ok"] = True
        except Exception:
            res["err"] = traceback.format_exc()
        finally:
            app.root.destroy()

    app.root.after(100, body)
    app.root.mainloop()
    return res


failed = False
for layout, theme in (("standard", "light"), ("month", "dark"), ("mini", "light"), ("agenda", "dark")):
    r = run_case(layout, theme)
    if not r.get("ok"):
        failed = True
        msg = (r.get("err") or "no result").strip().replace("\n", "%0A")
        print(f"::error title=smoke {layout}/{theme}::{msg}")
    else:
        print(f"OK {layout}/{theme}")
for e in errors:
    if "keyring" in e or "fetch" in e:
        continue
    print(f"::warning title=log_error::{e}")
sys.exit(1 if failed else 0)
