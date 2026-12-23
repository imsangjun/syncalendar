# -*- coding: utf-8 -*-
"""
Syncalendar — 캘린더 바탕화면 위젯 (Windows)

- 네이버 캘린더(CalDAV), Google 캘린더(OAuth), iCal(.ics) 주소, 일반 CalDAV(iCloud 등)의
  일정을 한 위젯에 모아 바탕화면에 달력 + 일정 목록으로 보여 줍니다.
- 비밀번호/토큰은 Windows 자격 증명 관리자(keyring)에 저장됩니다.
- 실행:  pythonw syncalendar.py      (데모: --demo)
"""
from __future__ import annotations

import calendar as pycal
import ctypes
import json
import math
import os
import queue
import sys
import threading
import traceback
import uuid
import webbrowser
from dataclasses import dataclass, asdict
from datetime import date, datetime, time, timedelta, timezone
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, messagebox

APP_NAME = "Syncalendar"
APP_TITLE = "Syncalendar"
LEGACY_NAME = "NaverCalendarWidget"  # 예전 이름: 설정 폴더 · 저장된 비밀번호 · 자동 실행을 이어받음
DEFAULT_SERVER = "https://caldav.calendar.naver.com/"
NAVER_CAL_WEB = "https://calendar.naver.com/"
IS_WIN = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"
if IS_MAC:
    CONFIG_DIR = os.path.join(os.path.expanduser("~/Library/Application Support"), APP_NAME)
else:
    CONFIG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), APP_NAME)
CONFIG_PATH = os.path.join(CONFIG_DIR, "config.json")
CACHE_PATH = os.path.join(CONFIG_DIR, "cache.json")
LOG_PATH = os.path.join(CONFIG_DIR, "error.log")
KEYRING_SERVICE = APP_NAME
LEGACY_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), LEGACY_NAME)


def _keyring_get(key: str) -> str | None:
    """새 이름으로 찾고, 없으면 예전 이름에서 찾아 새 이름으로 옮겨 둠."""
    import keyring
    v = keyring.get_password(KEYRING_SERVICE, key)
    if v is None:
        v = keyring.get_password(LEGACY_NAME, key)
        if v is not None:
            try:
                keyring.set_password(KEYRING_SERVICE, key, v)
            except Exception:
                pass
    return v


def migrate_legacy() -> None:
    """예전 이름(NaverCalendarWidget)으로 쓰던 설정·자동 실행을 새 이름으로 옮김 (한 번만)."""
    try:
        if not os.path.exists(CONFIG_DIR) and os.path.isdir(LEGACY_DIR):
            import shutil
            shutil.copytree(LEGACY_DIR, CONFIG_DIR)
    except Exception:
        pass
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_READ | winreg.KEY_SET_VALUE) as k:
            try:
                winreg.QueryValueEx(k, LEGACY_NAME)
            except FileNotFoundError:
                return
            winreg.DeleteValue(k, LEGACY_NAME)
            winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ, autostart_command())
    except Exception:
        pass

WEEKDAYS = ["월", "화", "수", "목", "금", "토", "일"]
PALETTE = ["#03C75A", "#4A7DFF", "#FF6B6B", "#FFA94D", "#9775FA",
           "#20C997", "#F06595", "#868E96", "#FCC419", "#15AABF"]

THEMES = {
    "light": dict(bg="#FFFFFF", fg="#1E1E1E", sub="#8A8F98", line="#ECEEF1",
                  hover="#F3F5F7", sun="#E5484D", sat="#3E7BFA",
                  today_bg="#03C75A", today_fg="#FFFFFF", sel="#D3F5E2",
                  other="#C4C8CE", accent="#03C75A", header_bg="#FFFFFF",
                  today_cell="#FFFFFF", today_hi="#D9F2C2", sel_cell="#EDF7F0", today_num="#02A44D",
                  seg="#F1F3F5", seg_on="#FFFFFF", border="#E1E4E8"),
    "dark": dict(bg="#1F2125", fg="#ECEDEE", sub="#8D939C", line="#2E3136",
                 hover="#2A2D32", sun="#FF6B6E", sat="#6EA0FF",
                 today_bg="#03C75A", today_fg="#FFFFFF", sel="#1E3D2C",
                 other="#4A4F57", accent="#03C75A", header_bg="#1F2125",
                 today_cell="#1F2125", today_hi="#2F4D2B", sel_cell="#25302A", today_num="#3DD68C",
                 seg="#2A2D32", seg_on="#3B3F46", border="#3A3E45"),
}

THEME_LABELS = {"light": "라이트", "dark": "다크", "system": "시스템 설정 따르기"}

DEFAULT_CONFIG = {
    "username": "",
    "server": DEFAULT_SERVER,
    "refresh_minutes": 10,
    "opacity": 0.97,
    "topmost": False,
    "theme": "light",
    "layout": "standard",   # standard | mini | month | agenda
    "size": "medium",       # small | medium | large
    "bubble": True,         # 화면 위 플로팅 버튼
    "bubble_x": None,
    "bubble_y": None,
    "x": None,
    "y": None,
    "accounts": None,         # 연결된 계정 목록 (네이버 · Google · iCal · CalDAV)
    "view": "month",          # 보기: day | week | month
    "notify": True,           # 캘린더 변경 알림
    "notify_kinds": {"add": True, "change": True, "delete": True},
    "notify_style": "toast",  # toast(위젯 알림창) | windows(알림 센터)
    "notify_sound": True,
    "notify_mute_until": None,
    "notify_off_accounts": [],
    "notify_off_cals": [],
    "day_click": "bottom",    # 날짜 클릭: bottom(아래 표시) | page(날짜 페이지) | window(새 창)
    "hidden_calendars": [],   # 숨길 캘린더 URL 목록
    "calendar_colors": {},    # url -> color
}


# ----------------------------------------------------------------------------
# 공통 유틸
# ----------------------------------------------------------------------------
def log_error(msg: str) -> None:
    try:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")
    except Exception:
        pass


def load_config() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg.update(json.load(f))
    except FileNotFoundError:
        pass
    except Exception as e:
        log_error(f"config load: {e}")
    migrate_accounts(cfg)
    return cfg


def save_config(cfg: dict) -> None:
    os.makedirs(CONFIG_DIR, exist_ok=True)
    tmp = CONFIG_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(tmp, CONFIG_PATH)


def get_password(username: str) -> str | None:
    if not username:
        return None
    try:
        return _keyring_get(username)
    except Exception as e:
        log_error(f"keyring get: {e}")
        return None


def set_password(username: str, password: str) -> None:
    import keyring
    keyring.set_password(KEYRING_SERVICE, username, password)


def local_tz():
    return datetime.now().astimezone().tzinfo


def to_local_naive(value) -> datetime | date:
    """icalendar 값(date/datetime, aware/naive)을 로컬 naive datetime 또는 date로."""
    if isinstance(value, datetime):
        if value.tzinfo is not None:
            return value.astimezone(local_tz()).replace(tzinfo=None)
        return value
    return value  # date (종일)


# ----------------------------------------------------------------------------
# 일정 모델
# ----------------------------------------------------------------------------
@dataclass
class Event:
    title: str
    start: str          # ISO (date 또는 datetime)
    end: str
    all_day: bool
    calendar: str       # 캘린더 이름
    cal_url: str
    color: str
    location: str = ""
    description: str = ""
    read_only: bool = False
    account: str = ""       # 계정 id
    uid: str = ""           # 서비스의 일정 id (변경 알림 비교용)
    href: str = ""          # CalDAV: 일정 파일 주소 (수정 · 삭제용)
    eid: str = ""           # Google: 이 일정(회차)의 id (수정 · 삭제용)
    recurring: bool = False  # 반복 일정

    @property
    def start_dt(self) -> datetime:
        return datetime.fromisoformat(self.start)

    @property
    def end_dt(self) -> datetime:
        return datetime.fromisoformat(self.end)

    def days(self) -> list[date]:
        """이 일정이 걸쳐 있는 날짜 목록."""
        s = self.start_dt.date()
        e = self.end_dt
        if self.all_day:
            last = e.date() - timedelta(days=1)  # 종일 일정 DTEND는 다음날(배타적)
        else:
            last = (e - timedelta(seconds=1)).date() if e > self.start_dt else s
        last = max(last, s)
        out, d = [], s
        while d <= last and len(out) < 370:
            out.append(d)
            d += timedelta(days=1)
        return out

    def time_label(self, on_day: date) -> str:
        if self.all_day:
            return "종일"
        s, e = self.start_dt, self.end_dt
        if s.date() == on_day:
            return s.strftime("%H:%M")
        if e.date() == on_day:
            return "~" + e.strftime("%H:%M")
        return "종일"


# ----------------------------------------------------------------------------
# CalDAV 연동
# ----------------------------------------------------------------------------
class DAVError(Exception):
    def __init__(self, status: int, method: str, url: str, body: bytes = b""):
        self.status, self.method, self.url, self.body = status, method, url, body
        reason = {401: "Unauthorized", 403: "Forbidden", 404: "Not Found",
                  500: "Internal Server Error"}.get(status, "")
        super().__init__(f"HTTP {status} {reason} ({method} {url})")


DAV_NS = {"d": "DAV:", "c": "urn:ietf:params:xml:ns:caldav",
          "cs": "http://calendarserver.org/ns/", "ic": "http://apple.com/ns/ical/"}

# 네이버 서버에서 동작이 확인된 형태(접두사 붙은 네임스페이스)로 요청 본문을 작성
XML_PRINCIPAL = ("<?xml version='1.0' encoding='utf-8'?>"
                 "<D:propfind xmlns:D='DAV:'><D:prop><D:current-user-principal/></D:prop></D:propfind>")
XML_HOMESET = ("<?xml version='1.0' encoding='utf-8'?>"
               "<D:propfind xmlns:D='DAV:' xmlns:C='urn:ietf:params:xml:ns:caldav'>"
               "<D:prop><C:calendar-home-set/></D:prop></D:propfind>")
XML_CALENDARS = ("<?xml version='1.0' encoding='utf-8'?>"
                 "<D:propfind xmlns:D='DAV:' xmlns:C='urn:ietf:params:xml:ns:caldav' "
                 "xmlns:CS='http://calendarserver.org/ns/' xmlns:IC='http://apple.com/ns/ical/'>"
                 "<D:prop><D:resourcetype/><D:displayname/><CS:getctag/><IC:calendar-color/>"
                 "<C:supported-calendar-component-set/></D:prop></D:propfind>")
XML_QUERY = ("<?xml version='1.0' encoding='utf-8'?>"
             "<C:calendar-query xmlns:D='DAV:' xmlns:C='urn:ietf:params:xml:ns:caldav'>"
             "<D:prop><D:getetag/><C:calendar-data/></D:prop>"
             "<C:filter><C:comp-filter name='VCALENDAR'><C:comp-filter name='VEVENT'>"
             "<C:time-range start='{start}' end='{end}'/>"
             "</C:comp-filter></C:comp-filter></C:filter></C:calendar-query>")
XML_MULTIGET = ("<?xml version='1.0' encoding='utf-8'?>"
                "<C:calendar-multiget xmlns:D='DAV:' xmlns:C='urn:ietf:params:xml:ns:caldav'>"
                "<D:prop><D:getetag/><C:calendar-data/></D:prop>{hrefs}</C:calendar-multiget>")


class NaverCalDAV:
    """CalDAV 클라이언트 (네이버에서 검증된 요청 형식 · iCloud 등 일반 CalDAV 도 사용)."""

    def __init__(self, server: str, username: str, password: str):
        import base64
        from urllib.parse import urlsplit
        self.base = server.strip() or DEFAULT_SERVER
        if not self.base.endswith("/"):
            self.base += "/"
        p = urlsplit(self.base)
        self.origin = f"{p.scheme}://{p.netloc}"
        self.username = username
        self.auth = "Basic " + base64.b64encode(f"{username}:{password}".encode("utf-8")).decode("ascii")
        self.trace: list[str] = []
        self._cals: list[dict] | None = None

    # ---------- HTTP ----------
    def _abs(self, href: str) -> str:
        from urllib.parse import urljoin
        return urljoin(self.origin + "/", href.strip())

    def _request(self, method: str, url: str, body: str | bytes | None = None, depth: int | None = None,
                 ctype: str = "application/xml; charset=utf-8", headers: dict | None = None) -> bytes:
        import urllib.request
        import urllib.error
        data = body.encode("utf-8") if isinstance(body, str) else body
        for _ in range(4):  # 리다이렉트 최대 3번
            h = {"Authorization": self.auth, "User-Agent": f"{APP_NAME}/1.1", "Accept": "*/*"}
            if data is not None:
                h["Content-Type"] = ctype
            if depth is not None:
                h["Depth"] = str(depth)
            if headers:
                h.update(headers)
            req = urllib.request.Request(url, data=data, method=method, headers=h)
            try:
                with urllib.request.urlopen(req, timeout=30) as r:
                    self.trace.append(f"{method} {url} -> {r.status}")
                    return r.read()
            except urllib.error.HTTPError as e:
                self.trace.append(f"{method} {url} -> {e.code}")
                loc = e.headers.get("Location")
                if e.code in (301, 302, 303, 307, 308) and loc:
                    from urllib.parse import urljoin
                    url = urljoin(url, loc)
                    continue
                raise DAVError(e.code, method, url, e.read()[:4000])
        raise DAVError(310, method, url)

    def _propfind(self, url: str, body: str, depth: int):
        import xml.etree.ElementTree as ET
        return ET.fromstring(self._request("PROPFIND", url, body, depth))

    @staticmethod
    def _find_href(root, path: str) -> str | None:
        el = root.find(path, DAV_NS)
        if el is not None and el.text and el.text.strip():
            return el.text.strip()
        return None

    # ---------- 탐색 ----------
    def _try(self, fn, *args):
        """401(로그인 실패)은 즉시 올리고, 그 밖의 오류는 None 으로 돌려 다음 후보를 시도."""
        try:
            return fn(*args)
        except DAVError as e:
            if e.status == 401:
                raise
            return None
        except Exception as e:  # XML 파싱 오류 등
            self.trace.append(f"  ({type(e).__name__}: {e})")
            return None

    def _discover_home(self) -> str:
        uid = self.username.split("@")[0]
        principal = None
        for url in (self.base, self.base + "principals/", self.origin + "/.well-known/caldav"):
            root = self._try(self._propfind, url, XML_PRINCIPAL, 0)
            if root is not None:
                principal = self._find_href(root, ".//d:current-user-principal/d:href")
                if principal:
                    break
        from urllib.parse import urljoin
        candidates = []
        if principal:
            candidates.append(urljoin(url, principal))
        candidates.append(f"{self.origin}/principals/users/{uid}/")
        for purl in candidates:
            root = self._try(self._propfind, purl, XML_HOMESET, 0)
            if root is not None:
                home = self._find_href(root, ".//c:calendar-home-set/d:href")
                if home:
                    return urljoin(purl, home)
        # 네이버의 알려진 경로로 추정
        return f"{self.origin}/caldav/{uid}/calendar/"

    def calendars(self) -> list[dict]:
        from urllib.parse import urljoin
        if self._cals is not None:
            return self._cals
        home = self._discover_home()
        root = self._propfind(home, XML_CALENDARS, 1)
        out = []
        for resp in root.findall("d:response", DAV_NS):
            href = self._find_href(resp, "d:href")
            if not href:
                continue
            if resp.find(".//d:resourcetype/c:calendar", DAV_NS) is None:
                continue
            comps = [c.get("name", "").upper() for c in resp.findall(".//c:supported-calendar-component-set/c:comp", DAV_NS)]
            if comps and "VEVENT" not in comps:
                continue  # 할 일(VTODO) 전용 목록 제외
            name_el = resp.find(".//d:displayname", DAV_NS)
            name = (name_el.text or "").strip() if name_el is not None else ""
            color_el = resp.find(".//ic:calendar-color", DAV_NS)
            color = (color_el.text or "").strip() if color_el is not None else ""
            if color.startswith("#") and len(color) == 9:
                color = color[:7]
            if not (color.startswith("#") and len(color) == 7):
                color = ""
            out.append(dict(url=urljoin(home, href), name=name or f"캘린더 {len(out) + 1}", color=color,
                            writable=True))
        # 서버가 색을 안 주는 캘린더: 서버가 보내는 순서와 상관없이 항상 같은 색이 되도록 주소 순으로 배정
        used = {c["color"].upper() for c in out if c["color"]}
        free = [p for p in PALETTE if p.upper() not in used] or PALETTE
        for i, c in enumerate(sorted((c for c in out if not c["color"]), key=lambda c: c["url"])):
            c["color"] = free[i % len(free)]
        self._cals = out
        return out

    # ---------- 일정 ----------
    @staticmethod
    def _utc(d: date) -> str:
        dt = datetime.combine(d, time.min).replace(tzinfo=local_tz()).astimezone(timezone.utc)
        return dt.strftime("%Y%m%dT%H%M%SZ")

    def _calendar_data(self, cal_url: str, start: date, end: date) -> list[tuple[str, str]]:
        import xml.etree.ElementTree as ET
        from xml.sax.saxutils import escape
        body = XML_QUERY.format(start=self._utc(start), end=self._utc(end))
        root = ET.fromstring(self._request("REPORT", cal_url, body, 1))
        datas, missing = [], []
        for resp in root.findall("d:response", DAV_NS):
            href = self._find_href(resp, "d:href")
            cd = resp.find(".//c:calendar-data", DAV_NS)
            if cd is not None and cd.text and cd.text.strip():
                datas.append((href or "", cd.text))
            elif href and not href.endswith("/"):
                missing.append(href)
        # calendar-data 를 주지 않는 서버면 multiget 으로 다시 받아옴
        for i in range(0, len(missing), 40):
            hrefs = "".join(f"<D:href>{escape(h)}</D:href>" for h in missing[i:i + 40])
            r2 = ET.fromstring(self._request("REPORT", cal_url, XML_MULTIGET.format(hrefs=hrefs), 1))
            for resp in r2.findall("d:response", DAV_NS):
                cd = resp.find(".//c:calendar-data", DAV_NS)
                if cd is not None and cd.text and cd.text.strip():
                    datas.append((self._find_href(resp, "d:href") or "", cd.text))
        return datas

    def fetch_events(self, start: date, end: date, hidden: set[str],
                     color_override: dict) -> tuple[list[Event], list[dict]]:
        import icalendar
        import recurring_ical_events

        cals = self.calendars()
        events: list[Event] = []
        s_dt = datetime.combine(start, time.min)
        e_dt = datetime.combine(end, time.min)
        for c in cals:
            if c["url"] in hidden:
                continue
            color = color_override.get(c["url"], c["color"])
            try:
                datas = self._calendar_data(c["url"], start, end)
            except DAVError as ex:
                if ex.status == 401:
                    raise
                log_error(f"query {c['name']}: {ex}")
                continue
            for href, data in datas:
                try:
                    ical = icalendar.Calendar.from_ical(data)
                    rec = any(v.get("RRULE") is not None or v.get("RDATE") is not None
                              or v.get("RECURRENCE-ID") is not None for v in ical.walk("VEVENT"))
                    for comp in recurring_ical_events.of(ical).between(s_dt, e_dt):
                        ev = self._to_event(comp, c["name"], c["url"], color)
                        if ev:
                            ev.href, ev.recurring = href, rec
                            events.append(ev)
                except Exception as ex:
                    log_error(f"parse event: {ex}")
        events.sort(key=lambda e: (e.start_dt, not e.all_day))
        return events, [dict(c) for c in cals]

    @staticmethod
    def _to_event(comp, cal_name, cal_url, color) -> Event | None:
        return ical_to_event(comp, cal_name, cal_url, color)

    @staticmethod
    def _set_times(comp, start, end, all_day: bool):
        if all_day:
            comp.add("dtstart", start)
            comp.add("dtend", end)
        else:
            # 로컬 시간을 UTC로 변환해 저장 (VTIMEZONE 없이도 모든 서버가 이해함)
            comp.add("dtstart", start.replace(tzinfo=local_tz()).astimezone(timezone.utc))
            comp.add("dtend", end.replace(tzinfo=local_tz()).astimezone(timezone.utc))

    def add_event(self, cal_url: str, title: str, start: datetime | date,
                  end: datetime | date, all_day: bool, location: str = "", description: str = "") -> None:
        import icalendar
        uid = f"{uuid.uuid4()}"
        cal = icalendar.Calendar()
        cal.add("prodid", f"-//{APP_NAME}//KO")
        cal.add("version", "2.0")
        ev = icalendar.Event()
        ev.add("uid", uid)
        ev.add("dtstamp", datetime.now(timezone.utc))
        ev.add("summary", title)
        if location:
            ev.add("location", location)
        if description:
            ev.add("description", description)
        self._set_times(ev, start, end, all_day)
        cal.add_component(ev)
        url = cal_url if cal_url.endswith("/") else cal_url + "/"
        self._request("PUT", url + uid + ".ics", cal.to_ical(),
                      ctype="text/calendar; charset=utf-8", headers={"If-None-Match": "*"})

    def update_event(self, ev: Event, title: str, start, end, all_day: bool, location: str = "",
                     description: str | None = None) -> None:
        """서버의 원본을 받아 바꾼 항목만 고쳐 다시 저장 (알림 · 참석자 등 다른 정보는 그대로)."""
        import icalendar
        if not ev.href:
            raise RuntimeError("일정 위치를 몰라 수정할 수 없습니다. 새로고침 후 다시 시도하세요.")
        url = self._abs(ev.href)
        cal = icalendar.Calendar.from_ical(self._request("GET", url, headers={"Accept": "text/calendar"}))
        vevs = list(cal.walk("VEVENT"))
        comp = next((v for v in vevs if str(v.get("UID", "")) == ev.uid and v.get("RECURRENCE-ID") is None),
                    vevs[0] if vevs else None)
        if comp is None:
            raise RuntimeError("서버에서 일정을 찾을 수 없습니다. 새로고침 후 다시 시도하세요.")
        keys = ["SUMMARY", "LOCATION", "DTSTART", "DTEND", "DURATION", "DTSTAMP", "LAST-MODIFIED", "SEQUENCE"]
        if description is not None:
            keys.append("DESCRIPTION")
        seq = int(str(comp.get("SEQUENCE", 0) or 0) or 0)
        for k in keys:
            comp.pop(k, None)
        comp.add("summary", title)
        if location:
            comp.add("location", location)
        if description:
            comp.add("description", description)
        self._set_times(comp, start, end, all_day)
        now = datetime.now(timezone.utc)
        comp.add("dtstamp", now)
        comp.add("last-modified", now)
        comp.add("sequence", seq + 1)
        self._request("PUT", url, cal.to_ical(), ctype="text/calendar; charset=utf-8")

    def delete_event(self, ev: Event) -> None:
        if not ev.href:
            raise RuntimeError("일정 위치를 몰라 삭제할 수 없습니다. 새로고침 후 다시 시도하세요.")
        self._request("DELETE", self._abs(ev.href))


# ----------------------------------------------------------------------------
# 여러 계정 (네이버 · Google · iCal 주소 · 일반 CalDAV)
# ----------------------------------------------------------------------------
ACCOUNT_TYPES = {
    "naver": "네이버",
    "google": "Google",
    "ics": "iCal 주소 (읽기 전용)",
    "caldav": "CalDAV (iCloud 등)",
}

GOOGLE_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token"
GOOGLE_API = "https://www.googleapis.com/calendar/v3"
GOOGLE_SCOPES = "openid email https://www.googleapis.com/auth/calendar"
GOOGLE_CONSOLE = "https://console.cloud.google.com/apis/credentials"


def google_day_url(d: date) -> str:
    return f"https://calendar.google.com/calendar/r/day/{d.year}/{d.month}/{d.day}"


def when_text(ev: "Event") -> str:
    s, en = ev.start_dt, ev.end_dt
    if ev.all_day:
        last = en.date() - timedelta(days=1)
        return "하루 종일" if last <= s.date() else f"{s.month}/{s.day} ~ {last.month}/{last.day} 종일"
    if s.date() == en.date() or en <= s:
        return f"{s:%H:%M} ~ {en:%H:%M}" if en > s else f"{s:%H:%M}"
    return f"{s.month}/{s.day} {s:%H:%M} ~ {en.month}/{en.day} {en:%H:%M}"


def account_label(acct: dict) -> str:
    if acct.get("nick"):
        return acct["nick"]
    t = acct.get("type")
    if t == "naver":
        return "네이버"
    if t == "google":
        return "Google"
    return acct.get("name") or ACCOUNT_TYPES.get(t, t)


def account_desc(acct: dict) -> str:
    t = acct.get("type")
    who = acct.get("username") or acct.get("email") or acct.get("name") or ""
    return f"{ACCOUNT_TYPES.get(t, t)} · {who}" if who else ACCOUNT_TYPES.get(t, t)


def migrate_accounts(cfg: dict) -> None:
    """예전 설정(네이버 계정 하나)을 계정 목록 형식으로 옮김."""
    if isinstance(cfg.get("accounts"), list):
        return
    cfg["accounts"] = []
    if cfg.get("username"):
        cfg["accounts"].append(dict(id="naver", type="naver", name="네이버", username=cfg["username"],
                                    server=cfg.get("server") or DEFAULT_SERVER, secret_key=cfg["username"]))


def _secret_key(acct: dict) -> str:
    return acct.get("secret_key") or acct["id"]


def get_secret(acct: dict) -> str | None:
    try:
        return _keyring_get(_secret_key(acct))
    except Exception as e:
        log_error(f"keyring get: {e}")
        return None


def set_secret(acct: dict, value: str) -> None:
    import keyring
    keyring.set_password(KEYRING_SERVICE, _secret_key(acct), value)


def delete_secret(acct: dict) -> None:
    try:
        import keyring
        keyring.delete_password(KEYRING_SERVICE, _secret_key(acct))
    except Exception:
        pass


def ical_to_event(comp, cal_name, cal_key, color, read_only=False) -> Event | None:
    """icalendar VEVENT → Event"""
    if comp.get("DTSTART") is None:
        return None
    if str(comp.get("STATUS", "")).upper() == "CANCELLED":
        return None
    start = comp.decoded("DTSTART")
    if comp.get("DTEND") is not None:
        end = comp.decoded("DTEND")
    elif comp.get("DURATION") is not None:
        end = start + comp.decoded("DURATION")
    else:
        end = start + (timedelta(days=1) if not isinstance(start, datetime) else timedelta(0))
    all_day = not isinstance(start, datetime)
    start = to_local_naive(start)
    end = to_local_naive(end)
    if all_day:
        start = datetime.combine(start, time.min)
        end = datetime.combine(end if not isinstance(end, datetime) else end.date(), time.min)
        if end <= start:
            end = start + timedelta(days=1)
    title = str(comp.get("SUMMARY", "")).strip() or "(제목 없음)"
    return Event(title=title, start=start.isoformat(), end=end.isoformat(), all_day=all_day,
                 calendar=cal_name, cal_url=cal_key, color=color,
                 location=str(comp.get("LOCATION", "") or ""),
                 description=str(comp.get("DESCRIPTION", "") or "")[:1000], read_only=read_only,
                 uid=str(comp.get("UID", "") or ""))


def _http(method: str, url: str, data=None, headers: dict | None = None, form: bool = False,
          timeout: int = 30) -> bytes:
    import urllib.request
    import urllib.error
    import urllib.parse
    h = {"User-Agent": f"{APP_NAME}/1.2"}
    body = None
    if data is not None:
        if form:
            body = urllib.parse.urlencode(data).encode("utf-8")
            h["Content-Type"] = "application/x-www-form-urlencoded"
        else:
            body = json.dumps(data).encode("utf-8")
            h["Content-Type"] = "application/json; charset=utf-8"
    h.update(headers or {})
    req = urllib.request.Request(url, data=body, method=method, headers=h)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return r.read()
    except urllib.error.HTTPError as e:
        raise DAVError(e.code, method, url.split("?")[0], e.read()[:4000])


def _http_json(*a, **kw) -> dict:
    raw = _http(*a, **kw)
    return json.loads(raw) if raw else {}


def _utc_rfc3339(d: date) -> str:
    dt = datetime.combine(d, time.min).replace(tzinfo=local_tz()).astimezone(timezone.utc)
    return dt.strftime("%Y-%m-%dT%H:%M:%SZ")


class GoogleCalendar:
    """Google Calendar API v3 (OAuth 새로고침 토큰 사용)."""

    def __init__(self, client_id: str, client_secret: str, refresh_token: str, account_id: str = "google"):
        self.client_id, self.client_secret, self.refresh_token = client_id, client_secret, refresh_token
        self.account_id = account_id
        self._access: str | None = None
        self._exp = 0.0
        self._cals: list[dict] | None = None
        self.trace: list[str] = []

    def _token(self) -> str:
        import time as _t
        if self._access and _t.time() < self._exp - 60:
            return self._access
        try:
            tok = _http_json("POST", GOOGLE_TOKEN_URL, dict(
                client_id=self.client_id, client_secret=self.client_secret,
                refresh_token=self.refresh_token, grant_type="refresh_token"), form=True)
        except DAVError as e:
            self.trace.append(f"token refresh -> {e.status}")
            if e.status in (400, 401):
                raise DAVError(401, "POST", "Google 토큰 갱신 (다시 로그인 필요)", e.body)
            raise
        self._access = tok["access_token"]
        self._exp = _t.time() + int(tok.get("expires_in", 3600))
        return self._access

    def _api(self, method: str, path: str, params: dict | None = None, body: dict | None = None) -> dict:
        import urllib.parse
        url = GOOGLE_API + path + ("?" + urllib.parse.urlencode(params) if params else "")
        for attempt in (0, 1):
            try:
                r = _http_json(method, url, body, headers={"Authorization": "Bearer " + self._token(),
                                                           "Accept": "application/json"})
                self.trace.append(f"{method} {path} -> ok")
                return r
            except DAVError as e:
                self.trace.append(f"{method} {path} -> {e.status}")
                if e.status == 401 and attempt == 0:
                    self._access = None
                    continue
                raise
        return {}

    def calendars(self) -> list[dict]:
        if self._cals is not None:
            return self._cals
        items, token = [], None
        while True:
            params = {"maxResults": 250}
            if token:
                params["pageToken"] = token
            r = self._api("GET", "/users/me/calendarList", params)
            items += r.get("items", [])
            token = r.get("nextPageToken")
            if not token:
                break
        out = []
        for i, it in enumerate(items):
            out.append(dict(url=f"google:{self.account_id}:{it['id']}", gid=it["id"],
                            name=it.get("summaryOverride") or it.get("summary") or it["id"],
                            color=it.get("backgroundColor") or PALETTE[i % len(PALETTE)],
                            writable=it.get("accessRole") in ("owner", "writer")))
        self._cals = out
        return out

    def fetch_events(self, start: date, end: date, hidden: set[str], color_override: dict):
        import urllib.parse
        cals = self.calendars()
        events: list[Event] = []
        for c in cals:
            if c["url"] in hidden:
                continue
            color = color_override.get(c["url"], c["color"])
            token = None
            while True:
                params = dict(timeMin=_utc_rfc3339(start), timeMax=_utc_rfc3339(end), singleEvents="true",
                              orderBy="startTime", maxResults=2500)
                if token:
                    params["pageToken"] = token
                try:
                    r = self._api("GET", f"/calendars/{urllib.parse.quote(c['gid'], safe='')}/events", params)
                except DAVError as ex:
                    if ex.status == 401:
                        raise
                    log_error(f"google events {c['name']}: {ex}")
                    break
                for it in r.get("items", []):
                    ev = self._to_event(it, c, color)
                    if ev:
                        events.append(ev)
                token = r.get("nextPageToken")
                if not token:
                    break
        events.sort(key=lambda e: (e.start_dt, not e.all_day))
        return events, [dict(c) for c in cals]

    @staticmethod
    def _to_event(it: dict, c: dict, color: str) -> Event | None:
        if it.get("status") == "cancelled":
            return None
        s, e = it.get("start") or {}, it.get("end") or {}
        try:
            if "date" in s:
                all_day = True
                sd = datetime.combine(date.fromisoformat(s["date"]), time.min)
                ed = datetime.combine(date.fromisoformat(e.get("date", s["date"])), time.min)
                if ed <= sd:
                    ed = sd + timedelta(days=1)
            else:
                all_day = False
                sd = to_local_naive(datetime.fromisoformat(s["dateTime"].replace("Z", "+00:00")))
                ed = to_local_naive(datetime.fromisoformat(e.get("dateTime", s["dateTime"]).replace("Z", "+00:00")))
        except Exception:
            return None
        return Event(title=(it.get("summary") or "").strip() or "(제목 없음)", start=sd.isoformat(),
                     end=ed.isoformat(), all_day=all_day, calendar=c["name"], cal_url=c["url"], color=color,
                     location=it.get("location", "") or "", description=(it.get("description") or "")[:1000],
                     read_only=not c.get("writable", True),
                     uid=it.get("recurringEventId") or it.get("id", ""), eid=it.get("id", ""),
                     recurring=bool(it.get("recurringEventId")))

    def _cal_path(self, cal_key: str) -> str:
        import urllib.parse
        c = next((x for x in self.calendars() if x["url"] == cal_key), None)
        if c is None:
            raise RuntimeError("캘린더를 찾을 수 없습니다.")
        return f"/calendars/{urllib.parse.quote(c['gid'], safe='')}/events"

    @staticmethod
    def _times(body: dict, start, end, all_day: bool):
        if all_day:
            body["start"], body["end"] = {"date": start.isoformat()}, {"date": end.isoformat()}
        else:
            body["start"] = {"dateTime": start.replace(tzinfo=local_tz()).isoformat()}
            body["end"] = {"dateTime": end.replace(tzinfo=local_tz()).isoformat()}

    def add_event(self, cal_key: str, title: str, start, end, all_day: bool, location: str = "",
                  description: str = "") -> None:
        body = {"summary": title}
        if location:
            body["location"] = location
        if description:
            body["description"] = description
        self._times(body, start, end, all_day)
        self._api("POST", self._cal_path(cal_key), body=body)

    def update_event(self, ev: Event, title: str, start, end, all_day: bool, location: str = "",
                     description: str | None = None) -> None:
        import urllib.parse
        if not ev.eid:
            raise RuntimeError("새로고침 후 다시 시도하세요.")
        body = {"summary": title, "location": location}
        if description is not None:
            body["description"] = description
        self._times(body, start, end, all_day)
        self._api("PATCH", self._cal_path(ev.cal_url) + "/" + urllib.parse.quote(ev.eid, safe=""), body=body)

    def delete_event(self, ev: Event) -> None:
        import urllib.parse
        if not ev.eid:
            raise RuntimeError("새로고침 후 다시 시도하세요.")
        self._api("DELETE", self._cal_path(ev.cal_url) + "/" + urllib.parse.quote(ev.eid, safe=""))


def google_oauth_flow(client_id: str, client_secret: str, open_browser=None, timeout: int = 300,
                      should_stop=None) -> dict:
    """브라우저로 Google 로그인 → 새로고침 토큰 받기 (PKCE + 127.0.0.1 루프백)."""
    import base64
    import hashlib
    import secrets
    import time as _t
    import urllib.parse
    from http.server import BaseHTTPRequestHandler, HTTPServer

    verifier = base64.urlsafe_b64encode(secrets.token_bytes(32)).rstrip(b"=").decode()
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    state = secrets.token_urlsafe(16)
    result: dict = {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            ok = False
            if q.get("state", [None])[0] == state:
                result["code"] = q.get("code", [None])[0]
                result["error"] = q.get("error", [None])[0]
                ok = bool(result["code"])
            msg = ("<h2>✅ Google 연결 완료</h2><p>이 탭을 닫고 위젯으로 돌아가세요.</p>" if ok else
                   "<h2>연결이 취소되었거나 실패했습니다</h2><p>위젯에서 다시 시도하세요.</p>")
            body = (f"<!doctype html><meta charset='utf-8'><title>{APP_TITLE}</title>"
                    f"<body style='font-family:sans-serif;padding:48px;color:#222'>{msg}</body>").encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *a):
            pass

    srv = HTTPServer(("127.0.0.1", 0), Handler)
    srv.timeout = 1
    redirect = f"http://127.0.0.1:{srv.server_address[1]}"
    url = GOOGLE_AUTH_URL + "?" + urllib.parse.urlencode(dict(
        client_id=client_id, redirect_uri=redirect, response_type="code", scope=GOOGLE_SCOPES,
        access_type="offline", prompt="consent", code_challenge=challenge, code_challenge_method="S256",
        state=state))
    (open_browser or webbrowser.open)(url)
    deadline = _t.time() + timeout
    try:
        while "code" not in result and _t.time() < deadline:
            if should_stop and should_stop():
                break
            srv.handle_request()
    finally:
        srv.server_close()
    if not result.get("code"):
        raise RuntimeError("Google 로그인이 취소되었거나 시간이 초과되었습니다.")
    tok = _http_json("POST", GOOGLE_TOKEN_URL, dict(
        code=result["code"], client_id=client_id, client_secret=client_secret, redirect_uri=redirect,
        grant_type="authorization_code", code_verifier=verifier), form=True)
    if not tok.get("refresh_token"):
        raise RuntimeError("Google 이 새로고침 토큰을 주지 않았습니다. 다시 시도하세요.")
    email = ""
    try:
        payload = tok.get("id_token", "").split(".")[1]
        payload += "=" * (-len(payload) % 4)
        email = json.loads(base64.urlsafe_b64decode(payload)).get("email", "")
    except Exception:
        pass
    return dict(refresh_token=tok["refresh_token"], email=email)


class ICSCalendar:
    """iCal(.ics) 주소 구독 — 읽기 전용 (Google '비공개 주소', Outlook 게시 캘린더 등)."""

    def __init__(self, url: str, name: str, color: str, account_id: str):
        url = url.strip()
        if url.lower().startswith("webcal://"):
            url = "https://" + url[len("webcal://"):]
        self.url, self.name, self.color, self.account_id = url, name, color, account_id
        self.trace: list[str] = []

    def calendars(self) -> list[dict]:
        return [dict(url=f"ics:{self.account_id}", name=self.name, color=self.color, writable=False)]

    def fetch_events(self, start: date, end: date, hidden: set[str], color_override: dict):
        import icalendar
        import recurring_ical_events
        cals = self.calendars()
        c = cals[0]
        if c["url"] in hidden:
            return [], cals
        raw = _http("GET", self.url, headers={"Accept": "text/calendar, */*"})
        self.trace.append(f"GET ics -> {len(raw)} bytes")
        ical = icalendar.Calendar.from_ical(raw)
        color = color_override.get(c["url"], c["color"])
        events = []
        s_dt, e_dt = datetime.combine(start, time.min), datetime.combine(end, time.min)
        for comp in recurring_ical_events.of(ical).between(s_dt, e_dt):
            try:
                ev = ical_to_event(comp, c["name"], c["url"], color, read_only=True)
                if ev:
                    events.append(ev)
            except Exception as ex:
                log_error(f"ics parse: {ex}")
        events.sort(key=lambda e: (e.start_dt, not e.all_day))
        return events, cals

    def add_event(self, *a, **kw):
        raise RuntimeError("iCal 주소 캘린더는 읽기 전용입니다.")

    update_event = delete_event = add_event


def make_provider(acct: dict, secret: str | None = None):
    """계정 설정 → 일정 제공자 객체. 로그인 정보가 없으면 None."""
    secret = secret if secret is not None else get_secret(acct)
    if not secret:
        return None
    t = acct.get("type")
    if t in ("naver", "caldav"):
        return NaverCalDAV(acct.get("server") or DEFAULT_SERVER, acct.get("username", ""), secret)
    if t == "google":
        data = json.loads(secret)
        return GoogleCalendar(acct.get("client_id", ""), data.get("client_secret", ""),
                              data.get("refresh_token", ""), acct["id"])
    if t == "ics":
        return ICSCalendar(secret, acct.get("name") or "iCal", acct.get("color") or PALETTE[3], acct["id"])
    return None


# ----------------------------------------------------------------------------
# 데모 데이터 (--demo)
# ----------------------------------------------------------------------------
def demo_events(start: date, end: date) -> tuple[list[Event], list[dict]]:
    nv = dict(account="demo-naver", account_label="네이버", writable=True)
    gg = dict(account="demo-google", account_label="Google", writable=True)
    cals = [dict(url="demo:1", name="내 캘린더", color="#03C75A", **nv),
            dict(url="demo:2", name="회사", color="#4A7DFF", **nv),
            dict(url="demo:3", name="가족", color="#FF6B6B", **nv),
            dict(url="demo:4", name="네이버 예약", color="#EBFAE3", **nv),
            dict(url="demo:5", name="Gmail 개인", color="#7986CB", **gg),
            dict(url="demo:6", name="대한민국 공휴일", color="#0B8043", account="demo-ics",
                 account_label="공휴일 (iCal)", writable=False)]
    t = date.today()

    def mk(title, d, h=None, m=0, dur=60, cal=0, days=1, loc=""):
        if h is None:
            s = datetime.combine(d, time.min)
            e = s + timedelta(days=days)
            ad = True
        else:
            s = datetime.combine(d, time(h, m))
            e = s + timedelta(minutes=dur)
            ad = False
        c = cals[cal]
        return Event(title, s.isoformat(), e.isoformat(), ad, c["name"], c["url"], c["color"], loc,
                     account=c["account"], read_only=not c["writable"])

    evs = [
        mk("주간 팀 회의", t, 10, 0, 60, 1, loc="3층 회의실"),
        mk("점심 약속 - 지민", t, 12, 30, 90, 0),
        mk("헬스장", t, 19, 0, 60, 0),
        mk("연말 휴가", t + timedelta(days=3), cal=0, days=3),
        mk("엄마 생신", t + timedelta(days=1), cal=2),
        mk("분기 보고서 마감", t + timedelta(days=2), 17, 0, 30, 1),
        mk("치과 예약", t + timedelta(days=5), 15, 0, 30, 0),
        mk("송년회", t + timedelta(days=4), 18, 30, 180, 1),
        mk("프로젝트 킥오프", t + timedelta(days=9), 14, 0, 60, 1),
        mk("가족 여행", t + timedelta(days=12), cal=2, days=2),
        mk("스터디", t - timedelta(days=2), 20, 0, 90, 0),
        mk("1:1 면담", t - timedelta(days=5), 11, 0, 30, 1),
        mk("디자인 리뷰", t + timedelta(days=2), 9, 30, 60, 1),
        mk("고객사 미팅", t + timedelta(days=2), 13, 0, 90, 1),
        mk("저녁 약속", t + timedelta(days=2), 19, 0, 120, 0),
        mk("주간 회고 작성", t + timedelta(days=2), 16, 0, 30, 1),
        mk("네이버 예약 - 미용실", t + timedelta(days=6), 11, 0, 60, 3),
        mk("요가 클래스", t, 7, 30, 60, 4),
        mk("항공권 체크인", t + timedelta(days=2), 8, 0, 30, 4),
        mk("기념일 저녁", t + timedelta(days=8), 19, 30, 120, 4, loc="을지로"),
        mk("공휴일", t + timedelta(days=11), cal=5),
    ]
    evs = [e for e in evs if e.end_dt.date() >= start and e.start_dt.date() <= end]
    evs.sort(key=lambda e: (e.start_dt, not e.all_day))
    return evs, cals


# ----------------------------------------------------------------------------
# Windows 도우미
# ----------------------------------------------------------------------------
def ui_scale(widget) -> float:
    """논리 px → 화면 px 배율."""
    if IS_MAC:
        return 1.0
    return widget.winfo_fpixels("1i") / 96.0


def hwnd_of(widget) -> int:
    """Windows 창 핸들 (다른 OS 에서는 0)."""
    if not IS_WIN:
        return 0
    try:
        return ctypes.windll.user32.GetParent(widget.winfo_id())
    except Exception:
        return 0


def system_theme() -> str:
    """OS 의 앱 테마 ("light" / "dark"). 알 수 없으면 light."""
    try:
        if IS_WIN:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
                v, _ = winreg.QueryValueEx(k, "AppsUseLightTheme")
            return "light" if v else "dark"
        if IS_MAC:
            import subprocess
            r = subprocess.run(["defaults", "read", "-g", "AppleInterfaceStyle"],
                               capture_output=True, text=True, timeout=2)
            return "dark" if "dark" in r.stdout.lower() else "light"
    except Exception:
        pass
    return "light"


def style_titlebar(win, dark: bool, _tries: int = 0):
    """창 제목 표시줄을 테마에 맞춤 (Windows 10/11 다크 제목 표시줄, Mac 은 darkaqua)."""
    try:
        if IS_MAC:
            win.tk.call("::tk::unsupported::MacWindowStyle", "appearance", win._w,
                        "darkaqua" if dark else "aqua")
            return
        if not IS_WIN:
            return
        win.update_idletasks()
        hwnd = hwnd_of(win)
        if not hwnd:
            if _tries < 20:
                win.after(30, lambda: style_titlebar(win, dark, _tries + 1))
            return
        val = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (19 = 구버전 Windows 10)
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    ctypes.c_void_p(hwnd), attr, ctypes.byref(val), ctypes.sizeof(val)) == 0:
                break
        # 이미 보이는 창은 테두리를 다시 그려야 바로 바뀜
        SWP = 0x0001 | 0x0002 | 0x0004 | 0x0010 | 0x0020  # NOSIZE|NOMOVE|NOZORDER|NOACTIVATE|FRAMECHANGED
        ctypes.windll.user32.SetWindowPos(ctypes.c_void_p(hwnd), None, 0, 0, 0, 0, SWP)
    except Exception:
        pass


def open_path(path: str) -> None:
    """파일·폴더를 OS 기본 프로그램으로 열기."""
    if IS_WIN:
        os.startfile(path)
    else:
        import subprocess
        subprocess.Popen(["open" if IS_MAC else "xdg-open", path])


def enable_dpi_awareness():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def set_rounded_corners(hwnd: int):
    """Windows 11 둥근 모서리 (지원하지 않으면 무시)."""
    try:
        DWMWA_WINDOW_CORNER_PREFERENCE = 33
        DWMWCP_ROUND = ctypes.c_int(2)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            ctypes.c_void_p(hwnd), DWMWA_WINDOW_CORNER_PREFERENCE,
            ctypes.byref(DWMWCP_ROUND), ctypes.sizeof(DWMWCP_ROUND))
    except Exception:
        pass


def set_toolwindow(hwnd: int):
    """작업 표시줄/Alt+Tab 에 나타나지 않도록 WS_EX_TOOLWINDOW 지정."""
    try:
        GWL_EXSTYLE = -20
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_APPWINDOW = 0x00040000
        user32 = ctypes.windll.user32
        style = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        style = (style | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW
        user32.SetWindowLongW(hwnd, GWL_EXSTYLE, style)
    except Exception:
        pass


RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"


def autostart_command() -> str:
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}"'
    exe = sys.executable
    pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.path.exists(pyw):
        exe = pyw
    return f'"{exe}" "{os.path.abspath(__file__)}"'


MAC_AGENT = os.path.expanduser("~/Library/LaunchAgents/com.syncalendar.app.plist")


def _mac_program() -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable]
    return [sys.executable, os.path.abspath(__file__)]


def is_autostart() -> bool:
    if IS_MAC:
        return os.path.exists(MAC_AGENT)
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            winreg.QueryValueEx(k, APP_NAME)
            return True
    except Exception:
        return False


def set_autostart(enabled: bool):
    if IS_MAC:  # 로그인할 때 실행 (LaunchAgent)
        if enabled:
            import plistlib
            os.makedirs(os.path.dirname(MAC_AGENT), exist_ok=True)
            with open(MAC_AGENT, "wb") as fp:
                plistlib.dump({"Label": "com.syncalendar.app", "ProgramArguments": _mac_program(),
                               "RunAtLoad": True}, fp)
        elif os.path.exists(MAC_AGENT):
            os.remove(MAC_AGENT)
        return
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if enabled:
            winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ, autostart_command())
        else:
            try:
                winreg.DeleteValue(k, APP_NAME)
            except FileNotFoundError:
                pass


def make_icon_image(size=64):
    """트레이 아이콘: 초록 사각형 위 달력 모양."""
    from PIL import Image, ImageDraw
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    r = size // 6
    d.rounded_rectangle([2, 2, size - 3, size - 3], radius=r, fill="#03C75A")
    d.rectangle([size * 0.18, size * 0.32, size * 0.82, size * 0.80], fill="white")
    for i in range(3):
        for j in range(2):
            x = size * (0.25 + i * 0.19)
            y = size * (0.42 + j * 0.18)
            d.rectangle([x, y, x + size * 0.11, y + size * 0.10], fill="#03C75A")
    d.rectangle([size * 0.30, size * 0.16, size * 0.36, size * 0.32], fill="white")
    d.rectangle([size * 0.64, size * 0.16, size * 0.70, size * 0.32], fill="white")
    return img


# ----------------------------------------------------------------------------
# 위젯 UI
# ----------------------------------------------------------------------------
FONT_FAMILY = "Apple SD Gothic Neo" if IS_MAC else "맑은 고딕"
# 페이퍼로지(Paperlogy)는 굵기별로 글꼴 이름이 따로 등록됨
PAPERLOGY = [("페이퍼로지 4 Regular", "페이퍼로지 6 SemiBold"),
             ("Paperlogy 4 Regular", "Paperlogy 6 SemiBold")]


def pick_fonts(root) -> tuple[str, str, bool]:
    """(본문 글꼴, 굵은 글꼴, 굵게 속성 필요 여부)"""
    fams = set(tkfont.families(root))
    for reg, bold in PAPERLOGY:
        if reg in fams:
            return reg, (bold if bold in fams else reg), bold not in fams
    return FONT_FAMILY, FONT_FAMILY, True

# 레이아웃: (이름, 기본 너비, 기본 높이)  — 크기는 항상 고정, 일정 수와 무관
LAYOUTS = {
    "standard": ("기본 (달력 + 그날 일정)", 300, 532),
    "mini": ("미니 달력", 252, 304),
    "month": ("큰 달력 (칸에 일정 제목)", 660, 632),
    "agenda": ("일정 목록", 290, 472),
}
SIZES = {"small": ("작게", 0.85), "medium": ("보통", 1.0), "large": ("크게", 1.2)}
EDGE_CURSORS = {"n": "size_ns", "s": "size_ns", "e": "size_we", "w": "size_we",
                "nw": "size_nw_se", "se": "size_nw_se", "ne": "size_ne_sw", "sw": "size_ne_sw"}
RADIUS = 7  # 버튼 · 색 막대 · 칩 · 배지 · 카드 모서리 곡률 (논리 px, 모두 같은 값)
DAY_CLICK = {"bottom": "아래에 그날 일정 표시", "page": "날짜 페이지로 넘어가기", "window": "새 창으로 열기"}


def _rgb(c: str) -> tuple[int, int, int]:
    c = c.lstrip("#")
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def luminance(c: str) -> float:
    try:
        r, g, b = _rgb(c)
    except Exception:
        return 0.5
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def mix(c1: str, c2: str, t: float) -> str:
    a, b = _rgb(c1), _rgb(c2)
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def vivid(c: str) -> str:
    """흰 배경에서 안 보이는 아주 연한 캘린더 색은 진하게 보정."""
    try:
        lum = luminance(c)
    except Exception:
        return "#03C75A"
    if lum > 0.78:
        return mix(c, "#000000", min(0.6, (lum - 0.55) * 1.6))
    return c


def text_on(c: str) -> str:
    return "#FFFFFF" if luminance(c) < 0.65 else "#1E1E1E"


class CalendarWidget:
    def __init__(self, demo: bool = False):
        self.demo = demo
        self.cfg = load_config()
        self._sys_theme = system_theme()
        self.theme = THEMES[self.theme_name()]
        self.events: list[Event] = []
        self.cal_info: list[dict] = []
        self.fetched_range: tuple[date, date] | None = None
        self.today = date.today()
        self.view_year, self.view_month = self.today.year, self.today.month
        self.selected = self.today
        self.status = ""
        self.fetching = False
        self.auth_blocked: set[str] = set()  # 로그인 실패한 계정은 자동 새로고침에서 제외 (계정 보호)
        self.acct_status: dict[str, str] = {}
        self.day_page: date | None = None      # '날짜 페이지' 보기 중인 날짜
        self.page_offset = 0
        self._settings_dlg = None
        self.view = self.cfg.get("view") if self.cfg.get("view") in ("day", "week", "month") else "month"
        self.full = False                     # 전체 화면
        self._full_geom = None
        self._btn_base: dict = {}
        self._btn_imgs: dict = {}
        self._blink_items: list = []
        self._seg_x: dict = {}
        self._seg_anim = None
        self._img_cache: dict = {}
        self._blink_job = None
        self._op_track = None
        self._sliding = False
        self._press_tags = ()
        self._nbase = None                    # 변경 알림 비교 기준 (마지막 동기화 결과)
        self._own_adds: set = set()           # 위젯에서 직접 추가한 일정은 알리지 않음
        self._own_edits: set = set()          # 위젯에서 직접 고치거나 지운 일정도 알리지 않음
        self._resizing = None                 # 창 가장자리를 끌어 크기 조절 중
        self._rs_job = None
        self.q: queue.Queue = queue.Queue()
        self.tray = None
        self.canvas = None
        self.agenda_offset = 0
        self._ev_index: list[tuple[Event, date]] = []
        self._hover_btn = None
        self._tip = None
        self._tip_key = None
        self._tip_job = None
        self._dragging = False
        self._moved = False
        self.overlay = False
        self._was_visible = True
        self.bubble = None

        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        try:  # 대화상자 제목 표시줄 아이콘 (exe 에 포함된 아이콘 사용)
            if getattr(sys, "frozen", False):
                self.root.iconbitmap(default=sys.executable)
        except Exception:
            pass
        self.root.overrideredirect(True)
        self.root.attributes("-alpha", float(self.cfg.get("opacity", 0.97)))
        self.root.attributes("-topmost", bool(self.cfg.get("topmost")))

        try:
            reg, _, _ = pick_fonts(self.root)
            for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
                tkfont.nametofont(name).configure(family=reg)
        except Exception:
            pass
        self._build_menu()
        self._build()
        self._load_cache()
        self.render()
        self._place_window()

        self.root.update_idletasks()
        if IS_WIN:
            hwnd = hwnd_of(self.root)
            set_toolwindow(hwnd)
            set_rounded_corners(hwnd)
        if IS_MAC:
            self._mac_setup()

        self.root.after(200, self._poll_queue)
        self.root.after(300, self.refresh)
        self.root.after(60_000, self._tick)
        self.root.after(5_000, self._watch_system_theme)
        self._schedule_auto_refresh()
        self._start_tray()
        self._apply_bubble()
        self.root.bind("<Escape>", self._on_escape)

        if not self.demo and not self.cfg.get("accounts"):
            self.root.after(500, self.open_settings)

    # ---------------- 크기/글꼴 ----------------
    @property
    def layout(self) -> str:
        lay = self.cfg.get("layout", "standard")
        return lay if lay in LAYOUTS else "standard"

    def px(self, v: float) -> int:
        return int(round(v * self.k))

    def _setup_metrics(self):
        dpi = ui_scale(self.root)
        size = SIZES.get(self.cfg.get("size", "medium"), SIZES["medium"])[1]
        self.k = dpi * size
        _, bw, bh = LAYOUTS[self.layout]
        self.W, self.H = self.px(bw), self.px(bh)
        if self.full and self._full_geom:
            self.W, self.H = self._full_geom[2], self._full_geom[3]

        reg, bfam, need_weight = pick_fonts(self.root)
        self.font_family, self.bold_family, self.need_weight = reg, bfam, need_weight
        if not self.full and self.layout == "month" and self.cfg.get("day_click", "bottom") == "bottom":
            # 아래 '그날 일정' 칸만큼 키움 (화면보다 커지지 않게)
            room = self.root.winfo_screenheight() - self.H - self.px(70)
            self.H += max(0, min(self.px(130), room))
        cs = (self.cfg.get("custom_sizes") or {}).get(self._size_key())
        if cs and not self.full:  # 가장자리를 끌어 바꾼 크기 (글자 크기 설정에 맞춰 함께 커지고 작아짐)
            self.W, self.H = self.px(cs[0]), self.px(cs[1])

        def f(n, bold=False):
            return tkfont.Font(root=self.root, family=bfam if bold else reg, size=-max(8, self.px(n)),
                               weight="bold" if (bold and need_weight) else "normal")
        self.f_title = f(17, True)
        self.f_base = f(12.5)
        self.f_bold = f(12.5, True)
        self.f_small = f(11)
        self.f_tiny = f(10)
        self.f_day = f(12.5)
        self.f_day_b = f(12.5, True)
        self.f_icon = f(15)
        self.f_icon_s = f(13.5)
        self.f_arrow = f(21)
        self.f_seg = f(11)
        self.f_seg_b = f(11, True)
        self.f_num = f(17, True)
        self.f_now = f(9.5, True)

    # ---------------- 기본 구성 ----------------
    def _build(self):
        t = self.theme
        self._setup_metrics()
        self.root.configure(bg=t["bg"])
        self.canvas = tk.Canvas(self.root, width=self.W, height=self.H, bg=t["bg"],
                                highlightthickness=0, bd=0)
        self.canvas.pack(fill="both", expand=True)
        self.root.geometry(self._geom())
        c = self.canvas
        c.bind("<ButtonPress-1>", self._on_press)
        c.bind("<B1-Motion>", self._on_drag)
        c.bind("<ButtonRelease-1>", self._on_release)
        c.bind("<Double-Button-1>", self._on_double)
        c.bind("<Motion>", self._on_motion)
        c.bind("<Leave>", lambda e: (self._set_hover(None), self._hide_tip(), self._hl(self.canvas, None),
                                     self.canvas.configure(cursor="") if not self._resizing else None))
        c.bind("<MouseWheel>", self._on_wheel)
        c.bind("<Button-3>", self._popup_menu)
        if IS_MAC:
            c.bind("<Button-2>", self._popup_menu)
            c.bind("<Control-Button-1>", self._popup_menu)

    def _size_key(self) -> str:
        lay = self.layout
        return lay + ("|panel" if lay == "month" and self.cfg.get("day_click", "bottom") == "bottom" else "")

    def reset_size(self):
        (self.cfg.get("custom_sizes") or {}).pop(self._size_key(), None)
        self._save_cfg()
        self._rebuild()

    def _edge_at(self, x, y):
        """창 가장자리(크기 조절 자리)인지: n s e w nw ne sw se 또는 None"""
        if self.full or self.canvas is None:
            return None
        W, H = self.canvas.winfo_width(), self.canvas.winfo_height()
        z, zc = self.px(6), self.px(14)
        v = "n" if y < z else "s" if y >= H - z else ""
        h = "w" if x < z else "e" if x >= W - z else ""
        if v and not h:
            h = "w" if x < zc else "e" if x >= W - zc else ""
        elif h and not v:
            v = "n" if y < zc else "s" if y >= H - zc else ""
        return (v + h) or None

    def _rs_render(self):
        self._rs_job = None
        self.render()

    def _geom(self) -> str:
        if self.full and self._full_geom:
            fx, fy, _, _ = self._full_geom
            return f"{self.W}x{self.H}+{fx}+{fy}"
        return f"{self.W}x{self.H}"

    def _rebuild(self):
        x, y = self.root.winfo_x(), self.root.winfo_y()
        self._hide_tip()
        if self.canvas is not None:
            self.canvas.destroy()
        self.theme = THEMES[self.theme_name()]
        self._build()
        self.render()
        self.root.geometry(self._geom() if self.full else f"{self.W}x{self.H}+{x}+{y}")
        self.var_layout.set(self.layout)
        self.var_size.set(self.cfg.get("size", "medium"))
        self.var_click.set(self.cfg.get("day_click", "bottom"))
        DayWindow.redraw_open(restyle=True)

    def _build_menu(self):
        self.menu = tk.Menu(self.root, tearoff=0)
        self.menu.add_command(label="새로고침", command=self.refresh)
        self.menu.add_command(label="일정 추가…", command=self.open_add_event)
        self.menu.add_command(label="오늘로 이동", command=self.go_today)
        self.menu.add_command(label="전체 화면 / 창 모드", command=self.toggle_full)
        self.menu.add_command(label="웹 캘린더 열기", command=lambda: self.open_web())
        self.menu.add_separator()
        self.var_layout = tk.StringVar(value=self.cfg.get("layout", "standard"))
        self.var_size = tk.StringVar(value=self.cfg.get("size", "medium"))
        m_lay = tk.Menu(self.menu, tearoff=0)
        for key, (label, _, _) in LAYOUTS.items():
            m_lay.add_radiobutton(label=label, value=key, variable=self.var_layout,
                                  command=lambda k=key: self.set_view(layout=k))
        m_size = tk.Menu(self.menu, tearoff=0)
        for key, (label, _) in SIZES.items():
            m_size.add_radiobutton(label=label, value=key, variable=self.var_size,
                                   command=lambda k=key: self.set_view(size=k))
        m_size.add_separator()
        m_size.add_command(label="창 크기 원래대로 (가장자리를 끌어 바꾼 크기 지우기)", command=self.reset_size)
        self.var_click = tk.StringVar(value=self.cfg.get("day_click", "bottom"))
        m_click = tk.Menu(self.menu, tearoff=0)
        for key, label in DAY_CLICK.items():
            m_click.add_radiobutton(label=label, value=key, variable=self.var_click,
                                    command=lambda k=key: self.set_day_click(k))
        self.menu.add_cascade(label="레이아웃", menu=m_lay)
        self.menu.add_cascade(label="크기", menu=m_size)
        self.menu.add_cascade(label="날짜를 누르면", menu=m_click)
        self.var_theme = tk.StringVar(value=self.cfg.get("theme", "light"))
        m_theme = tk.Menu(self.menu, tearoff=0)
        for key, label in THEME_LABELS.items():
            m_theme.add_radiobutton(label=label, value=key, variable=self.var_theme,
                                    command=lambda k=key: self.set_theme(k))
        self.menu.add_cascade(label="테마", menu=m_theme)
        self.var_top = tk.BooleanVar(value=bool(self.cfg.get("topmost")))
        self.menu.add_checkbutton(label="항상 위에 표시", variable=self.var_top, command=self._toggle_topmost)
        self.var_notify = tk.BooleanVar(value=bool(self.cfg.get("notify", True)))
        self.menu.add_checkbutton(label="변경 알림 받기", variable=self.var_notify,
                                  command=lambda: self.set_notify(self.var_notify.get()))
        self.menu.add_command(label="설정…", command=self.open_settings)
        self.var_bubble = tk.BooleanVar(value=bool(self.cfg.get("bubble", True)))
        self.menu.add_checkbutton(label="플로팅 버튼 표시", variable=self.var_bubble, command=self._toggle_bubble)
        self.menu.add_command(label="최소화", command=self.minimize)
        self.menu.add_separator()
        self.menu.add_command(label="종료", command=self.quit)

    def theme_name(self) -> str:
        """실제로 그릴 테마: 설정이 '시스템'이면 OS 테마를 따름."""
        t = self.cfg.get("theme", "light")
        if t == "system":
            return getattr(self, "_sys_theme", "light")
        return t if t in THEMES else "light"

    def is_dark(self) -> bool:
        return self.theme_name() == "dark"

    def set_theme(self, mode: str):
        self.cfg["theme"] = mode
        if hasattr(self, "var_theme"):
            self.var_theme.set(mode)
        self._save_cfg()
        self._sys_theme = system_theme()
        self.apply_theme()

    def apply_theme(self):
        """위젯을 새 테마로 다시 그리고, 열린 창의 제목 표시줄·설정 창도 맞춤."""
        self._rebuild()
        dark = self.is_dark()
        for top in self.root.winfo_children():
            if isinstance(top, tk.Toplevel) and not top.overrideredirect():
                style_titlebar(top, dark)
        if self.bubble:
            try:
                self.bubble.draw()
            except Exception:
                pass
        dlg = getattr(self, "_settings_dlg", None)
        if dlg is not None and dlg.alive():
            dlg.build()

    def _watch_system_theme(self):
        """'시스템 설정 따르기'일 때 OS 테마가 바뀌면 따라 바꿈."""
        if self.cfg.get("theme") == "system":
            t = system_theme()
            if t != self._sys_theme:
                self._sys_theme = t
                self.apply_theme()
        self.root.after(5_000, self._watch_system_theme)

    def set_day_click(self, mode: str):
        old = self.cfg.get("day_click", "bottom")
        self.cfg["day_click"] = mode
        self.var_click.set(mode)
        self._save_cfg()
        self.day_page = None
        if self.layout == "month" and (old == "bottom") != (mode == "bottom"):
            self._rebuild()
        else:
            self.render()

    def set_view(self, layout: str | None = None, size: str | None = None):
        self.day_page = None
        if layout:
            self.cfg["layout"] = layout
        if size:
            self.cfg["size"] = size
        self._save_cfg()
        self._rebuild()
        self._ensure_range()

    def _place_window(self):
        self.root.update_idletasks()
        w, h = self.W, self.H
        x, y = self.cfg.get("x"), self.cfg.get("y")
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        if x is None or y is None or not (-w + 40 < x < sw - 40 and 0 <= y < sh - 40):
            x, y = sw - w - 24, 24
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    # ---------------- 그리기 도우미 ----------------
    def _fit(self, text: str, font, maxw: float) -> str:
        if maxw <= 0:
            return ""
        if font.measure(text) <= maxw:
            return text
        lo, hi = 0, len(text)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if font.measure(text[:mid] + "…") <= maxw:
                lo = mid
            else:
                hi = mid - 1
        return text[:lo] + "…" if lo else ""

    def _rrect(self, x0, y0, x1, y1, r, **kw):
        r = max(0, min(r, (x1 - x0) / 2, (y1 - y0) / 2))
        pts = [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1,
               x1 - r, y1, x0 + r, y1, x0, y1, x0, y1 - r, x0, y0 + r, x0, y0]
        return self.canvas.create_polygon(pts, smooth=True, **kw)

    def _ev_tag(self, ev: Event, d: date) -> str:
        self._ev_index.append((ev, d))
        return f"ev:{len(self._ev_index) - 1}"

    def col(self, ev: Event) -> str:
        return vivid(ev.color) if not self.is_dark() else ev.color

    def grid_range(self) -> tuple[date, date]:
        first = date(self.view_year, self.view_month, 1)
        offset = (first.weekday() + 1) % 7  # 일요일 시작
        start = first - timedelta(days=offset)
        return start, start + timedelta(days=42)

    def events_on(self, d: date) -> list[Event]:
        return [e for e in self.events if d in e.days()]

    def _by_day(self) -> dict[date, list[Event]]:
        out: dict[date, list[Event]] = {}
        for ev in self.events:
            for d in ev.days():
                out.setdefault(d, []).append(ev)
        for lst in out.values():
            lst.sort(key=lambda e: (not e.all_day, e.start_dt))
        return out

    def _day_label(self, d: date) -> str:
        wd = WEEKDAYS[d.weekday()]
        if d == self.today:
            return f"오늘 · {d.month}월 {d.day}일 ({wd})"
        if d == self.today + timedelta(days=1):
            return f"내일 · {d.month}월 {d.day}일 ({wd})"
        return f"{d.month}월 {d.day}일 ({wd})"

    # ---------------- 공통 영역 ----------------
    VIEW_NAMES = {"day": "일", "week": "주", "month": "월"}

    @property
    def eff_layout(self) -> str:
        """전체 화면에서는 큰 달력 모양으로 그림."""
        return "month" if self.full else self.layout

    def _week_start(self, d: date) -> date:
        return d - timedelta(days=(d.weekday() + 1) % 7)  # 일요일 시작

    def week_of_month(self, ws: date) -> tuple[int, int, int]:
        """주의 가운데 날이 속한 달 기준 몇째 주 (그 달의 날이 더 많은 쪽 달에 속함)."""
        mid = ws + timedelta(days=3)
        fws = self._week_start(mid.replace(day=1))
        if (fws + timedelta(days=3)).month != mid.month:
            fws += timedelta(days=7)
        return mid.year, mid.month, (ws - fws).days // 7 + 1

    def _view_titles(self) -> list[str]:
        """긴 제목부터 짧은 제목 순 (자리에 맞는 것을 씀)."""
        if self.view == "day":
            d = self.selected
            wd = WEEKDAYS[d.weekday()]
            return [f"{d.year}년 {d.month}월 {d.day}일 ({wd})", f"{d.month}월 {d.day}일 ({wd})",
                    f"{d.month}/{d.day} ({wd})"]
        if self.view == "week":
            y, m, n = self.week_of_month(self._week_start(self.selected))
            return [f"{y}년 {m}월 {n}주차", f"{m}월 {n}주차", f"{n}주차"]
        return [f"{self.view_year}년 {self.view_month}월", f"{self.view_year % 100}년 {self.view_month}월",
                f"{self.view_month}월"]

    # ---------------- 둥근 도형 · 선 아이콘 (안티앨리어싱 이미지) ----------------
    @property
    def R(self) -> float:
        """모든 버튼 · 색 막대 · 칩 · 배지에 쓰는 같은 곡률."""
        return RADIUS * self.k

    def _rimg(self, w, h, r, fill, outline=None, ow=1.2):
        w, h = max(2, int(round(w))), max(2, int(round(h)))
        r = max(0.0, min(float(r), w / 2, h / 2))
        key = ("r", w, h, round(r, 1), fill, outline, ow)
        img = self._img_cache.get(key)
        if img is None:
            from PIL import Image, ImageColor, ImageDraw, ImageTk
            s = 4
            base = fill or outline
            im = Image.new("RGBA", (w * s, h * s), (ImageColor.getrgb(base) + (0,)) if base else (0, 0, 0, 0))
            d = ImageDraw.Draw(im)
            box = (0, 0, w * s - 1, h * s - 1)
            if not base:
                pass  # 완전히 투명 (마우스를 올렸을 때만 보이는 버튼 배경)
            elif outline:
                lw = max(s, int(round(ow * self.k * s)))
                d.rounded_rectangle(box, radius=r * s, fill=fill, outline=outline, width=lw)
            else:
                d.rounded_rectangle(box, radius=r * s, fill=fill)
            img = ImageTk.PhotoImage(im.resize((w, h), Image.LANCZOS), master=self.root)
            self._img_cache[key] = img
        return img

    def _round(self, x0, y0, x1, y1, fill, outline=None, tags=(), canvas=None, r=None, ow=1.2):
        c = canvas or self.canvas
        img = self._rimg(x1 - x0, y1 - y0, self.R if r is None else r, fill, outline, ow)
        return c.create_image(round(x0), round(y0), anchor="nw", image=img, tags=tags)

    def _circle(self, cx, cy, r, fill, outline=None, ow=1.2, tags=(), canvas=None, state="normal"):
        """매끈한 원 (tk 의 oval 은 계단이 생김)."""
        dd = max(2, int(round(2 * r)))
        img = self._rimg(dd, dd, dd / 2, fill, outline, ow)
        return (canvas or self.canvas).create_image(round(cx - dd / 2), round(cy - dd / 2), anchor="nw", image=img,
                                                    tags=tags, state=state)

    def _tint_img(self, w, h, r, rgba):
        key = ("tint", w, h, round(r, 1), rgba)
        img = self._img_cache.get(key)
        if img is None:
            from PIL import Image, ImageDraw, ImageTk
            s = 4
            im = Image.new("RGBA", (w * s, h * s), rgba[:3] + (0,))
            ImageDraw.Draw(im).rounded_rectangle((0, 0, w * s - 1, h * s - 1), radius=r * s, fill=rgba)
            img = ImageTk.PhotoImage(im.resize((w, h), Image.LANCZOS), master=self.root)
            self._img_cache[key] = img
        return img

    def _hl(self, c, key):
        """마우스가 올라간 일정 위에 반투명 둥근 막(살짝 어둡게) — 어디를 누르는지 보이게."""
        if getattr(c, "_hl_key", None) == key and (key is None or c.find_withtag("evhl")):
            return
        c.delete("evhl")
        c._hl_key = key
        if not key:
            return
        bb = c.bbox(key)
        if not bb:
            return
        # 일정 블록·칩 이미지가 있으면 그 모양에 꼭 맞게, 글자만 있는 줄이면 약간 여유를 둠
        shape = None
        for it in c.find_withtag(key):
            if c.type(it) == "image":
                b2 = c.bbox(it)
                if b2 and (shape is None or (b2[2] - b2[0]) * (b2[3] - b2[1]) > (shape[2] - shape[0]) * (shape[3] - shape[1])):
                    shape = b2
        if shape and (shape[2] - shape[0]) * (shape[3] - shape[1]) >= 0.5 * (bb[2] - bb[0]) * (bb[3] - bb[1]):
            x0, y0, x1, y1 = shape[0] + 1, shape[1] + 1, shape[2] - 1, shape[3] - 1
        else:
            x0, y0, x1, y1 = bb[0] - self.px(4), bb[1] - self.px(1), bb[2] + self.px(4), bb[3] + self.px(1)
        w, h = int(x1 - x0), int(y1 - y0)
        if w < 4 or h < 4:
            return
        dark = self.is_dark()
        img = self._tint_img(w, h, min(self.R, h / 2), (255, 255, 255, 26) if dark else (0, 0, 0, 20))
        c.create_image(int(x0), int(y0), anchor="nw", image=img, tags=("evhl",), state="disabled")

    def _bar(self, x, y0, y1, color, tags=(), canvas=None):
        """일정 색 강조 막대 (끝이 둥근 막대)."""
        w = max(3, self.px(4))
        return self._round(x, y0, x + w, y1, color, tags=tags, canvas=canvas)

    def _badge(self, cx, cy, w, h, r, color, tags=()):
        return self._round(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2, color, tags=tags)

    def _blink_bg(self, x0, y0, x1, y1, tags=(), base=None):
        """오늘 칸 배경 (평소엔 배경색 · 선택하면 은은한 색, 오늘 버튼을 누르면 깜빡임)."""
        w, h = round(x1 - x0), round(y1 - y0)
        base = base or self.theme["today_cell"]
        it = self.canvas.create_image(round(x0), round(y0), anchor="nw", tags=tuple(tags) + ("todaybg",),
                                      image=self._rimg(w, h, self.R, base))
        self._blink_items.append((it, w, h, base))
        return it

    def _line_icon(self, name: str, color: str, size: int | None = None, angle: int = 0):
        """Iconoir 느낌의 얇은 선 아이콘 (24 격자, 둥근 끝). angle: 시계 방향 회전(도)."""
        size = size or self.px(18)
        key = ("ico", name, color, size, angle)
        img = self._img_cache.get(key)
        if img is not None:
            return img
        from PIL import Image, ImageColor, ImageDraw, ImageTk
        s = 4
        S = size * s
        im = Image.new("RGBA", (S, S), ImageColor.getrgb(color) + (0,))
        d = ImageDraw.Draw(im)
        lw = max(s, int(round(1.6 * self.k * s)))
        u = S / 24.0

        def bg_or(_c):
            return ImageColor.getrgb(_c) + (0,)

        def line(*pts, close=False):
            p = [(x * u, y * u) for x, y in pts]
            if close:
                p.append(p[0])
            d.line(p, fill=color, width=lw, joint="curve")
            if not close:
                for x, y in (p[0], p[-1]):
                    d.ellipse((x - lw / 2, y - lw / 2, x + lw / 2, y + lw / 2), fill=color)
        if name == "refresh":
            # 오른쪽에서 시작해 아래 → 왼쪽 → 위로 도는 원호, 오른쪽 위 모서리에 'ㄱ' 화살촉
            rr = 7.6
            pts = [(12 + rr * math.cos(math.radians(a)), 12 + rr * math.sin(math.radians(a))) for a in range(0, 316, 5)]
            line(*pts, (19.6, 8.6))
            line((19.6, 4.2), (19.6, 8.6), (15.2, 8.6))
        elif name == "user":  # 계정: 머리 + 어깨
            d.ellipse((8.4 * u, 3.8 * u, 15.6 * u, 11 * u), outline=color, width=lw)
            d.arc((5 * u, 14.4 * u, 19 * u, 28.4 * u), 180, 360, fill=color, width=lw)
            line((5, 21.4), (5, 20.6))
            line((19, 21.4), (19, 20.6))
        elif name == "sliders":  # 일반: 조절 막대 두 줄
            line((4, 8), (20, 8))
            line((4, 16), (20, 16))
            for cx_, cy_ in ((9, 8), (15, 16)):
                rr_ = 2.6
                d.ellipse(((cx_ - rr_) * u, (cy_ - rr_) * u, (cx_ + rr_) * u, (cy_ + rr_) * u), fill=bg_or(color),
                          outline=color, width=lw)
        elif name == "palette":  # 모양: 겹친 세 원 (색)
            for cx_, cy_ in ((12, 8.8), (8.7, 14.6), (15.3, 14.6)):
                rr_ = 4.9
                d.ellipse(((cx_ - rr_) * u, (cy_ - rr_) * u, (cx_ + rr_) * u, (cy_ + rr_) * u), outline=color, width=lw)
        elif name == "bell":  # 알림
            line((6, 16.5), (6, 11), close=False)
            d.arc((6 * u, 5 * u, 18 * u, 17 * u), 180, 360, fill=color, width=lw)
            line((18, 11), (18, 16.5))
            line((4.6, 16.8), (19.4, 16.8))
            d.arc((9.6 * u, 17.4 * u, 14.4 * u, 22.2 * u), 0, 180, fill=color, width=lw)
            line((12, 3.4), (12, 5))
        elif name == "widget":  # 위젯: 네 칸
            for x_, y_ in ((4, 4), (13.4, 4), (4, 13.4), (13.4, 13.4)):
                d.rounded_rectangle((x_ * u, y_ * u, (x_ + 6.6) * u, (y_ + 6.6) * u), radius=1.8 * u,
                                    outline=color, width=lw)
        elif name == "info":  # 정보: 원 + i
            d.ellipse((3.6 * u, 3.6 * u, 20.4 * u, 20.4 * u), outline=color, width=lw)
            line((12, 11.2), (12, 16.4))
            d.ellipse((10.85 * u, 6.9 * u, 13.15 * u, 9.2 * u), fill=color)
        elif name == "contrast":  # 불투명도: 반쯤 채운 원
            d.ellipse((4 * u, 4 * u, 20 * u, 20 * u), outline=color, width=lw)
            d.pieslice((4 * u, 4 * u, 20 * u, 20 * u), 90, 270, fill=color)
        elif name == "settings":
            pts = []
            for i in range(8):
                a = i * 45
                for da, rr in ((-22.5, 6.6), (-10, 6.6), (-7, 9.2), (7, 9.2), (10, 6.6)):
                    pts.append((12 + rr * math.cos(math.radians(a + da)), 12 + rr * math.sin(math.radians(a + da))))
            line(*pts, close=True)
            d.ellipse((9 * u, 9 * u, 15 * u, 15 * u), outline=color, width=lw)
        elif name == "minimize":
            line((6, 12), (18, 12))
        elif name == "expand":
            for seg in (((4, 9), (4, 4), (9, 4)), ((15, 4), (20, 4), (20, 9)),
                        ((20, 15), (20, 20), (15, 20)), ((9, 20), (4, 20), (4, 15))):
                line(*seg)
        elif name == "collapse":
            for seg in (((9, 4), (9, 9), (4, 9)), ((15, 4), (15, 9), (20, 9)),
                        ((20, 15), (15, 15), (15, 20)), ((4, 15), (9, 15), (9, 20))):
                line(*seg)
        elif name == "plus":
            line((12, 6), (12, 18))
            line((6, 12), (18, 12))
        elif name == "left":
            line((14.5, 6), (8.5, 12), (14.5, 18))
        elif name == "right":
            line((9.5, 6), (15.5, 12), (9.5, 18))
        if angle:
            im = im.rotate(-angle, resample=Image.BICUBIC)
        img = ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS), master=self.root)
        self._img_cache[key] = img
        return img

    def _spin_refresh(self, step: int = 0):
        """동기화하는 동안 새로고침 아이콘을 천천히 돌림."""
        self._spin_job = None
        if not self.fetching or self.canvas is None:
            return
        for it in self.canvas.find_withtag("ico:refresh"):
            self.canvas.itemconfigure(it, image=self._line_icon("refresh", self.theme["sub"], None, (step * 30) % 360))
        self._spin_job = self.root.after(70, lambda: self._spin_refresh(step + 1))

    def _btn_bg(self, key, x0, y0, x1, y1, base=None, r=None, outline=""):
        t = self.theme
        w, h = round(x1 - x0), round(y1 - y0)
        rr = self.R if r is None else r
        norm = self._rimg(w, h, rr, base or None, outline or None)
        hov = self._rimg(w, h, rr, mix(base or t["bg"], t["fg"], 0.07), outline or None)
        self._btn_imgs[key] = (norm, hov)
        self.canvas.create_image(round(x0), round(y0), anchor="nw", image=norm,
                                 tags=(f"btn:{key}", f"btnbg:{key}"))

    def _icon_btn(self, key, x0, cy, w, h, icon, color, size=None, base=None):
        self._btn_bg(key, x0, cy - h / 2, x0 + w, cy + h / 2, base=base)
        self.canvas.create_image(round(x0 + w / 2), round(cy), image=self._line_icon(icon, color, size),
                                 tags=(f"btn:{key}", f"ico:{key}"))
        if key == "refresh" and self.fetching and not getattr(self, "_spin_job", None):
            self._spin_refresh()

    def _set_hover(self, key):
        if key == self._hover_btn:
            return
        for k, i in ((self._hover_btn, 0), (key, 1)):
            if k and k in self._btn_imgs:
                self.canvas.itemconfigure(f"btnbg:{k}", image=self._btn_imgs[k][i])
        self._hover_btn = key

    def _draw_header(self) -> int:
        """1줄: [일|주|월] ··· 새로고침 설정 최소화 전체화면 / 2줄: ‹ 2026년 12월 › ··· 오늘 ＋"""
        t, c, P = self.theme, self.canvas, self.px(12)
        R1, R2 = self.px(32), self.px(42)
        c.create_rectangle(0, 0, self.W, R1 + R2, fill=t["bg"], outline="", tags=("drag",))
        # --- 1줄 왼쪽: 보기 전환 (선택 표시가 미끄러지듯 이동)
        cy = R1 / 2 + self.px(2)
        segw = [self.f_seg.measure(n) + self.px(18) for n in self.VIEW_NAMES.values()]
        sx = P - self.px(2)
        self._round(sx, cy - self.px(12), sx + sum(segw) + self.px(4), cy + self.px(12), t["seg"], tags=("drag",))
        xx = sx + self.px(2)
        self._seg_x = {}
        for key, w in zip(self.VIEW_NAMES, segw):
            self._seg_x[key] = xx
            if self.view != key:
                self._btn_bg(f"v_{key}", xx, cy - self.px(10), xx + w, cy + self.px(10))
            xx += w
        for key, w in zip(self.VIEW_NAMES, segw):
            x0 = self._seg_x[key]
            if self.view == key:
                self._round(x0, cy - self.px(10), x0 + w, cy + self.px(10), t["seg_on"],
                            tags=(f"btn:v_{key}", "segon"))
        for key, w in zip(self.VIEW_NAMES, segw):
            on = self.view == key
            c.create_text(self._seg_x[key] + w / 2, cy, text=self.VIEW_NAMES[key],
                          font=self.f_seg_b if on else self.f_seg, fill=t["fg"] if on else t["sub"],
                          tags=(f"btn:v_{key}",))
        # --- 1줄 오른쪽: 창 버튼들
        x = self.W - self.px(6)
        bw, bh = self.px(30), self.px(26)
        for key, icon in (("full", "collapse" if self.full else "expand"), ("min", "minimize"),
                          ("settings", "settings"), ("refresh", "refresh")):
            x -= bw
            self._icon_btn(key, x, cy, bw, bh, icon, t["sub"])
        # --- 2줄 오른쪽: 오늘, ＋
        cy = R1 + R2 / 2
        x = self.W - P + self.px(4)
        if self.W >= self.px(280):
            aw = self.px(30)
            self._icon_btn("add", x - aw, cy, aw, self.px(28), "plus", t["sub"], self.px(20))
            x -= aw + self.px(4)
        tw = self.f_small.measure("오늘") + self.px(20)
        self._btn_bg("today", x - tw, cy - self.px(13), x, cy + self.px(13), outline=t["border"])
        c.create_text(x - tw / 2, cy, text="오늘", font=self.f_small, fill=t["fg"], tags=("btn:today",))
        right = x - tw - self.px(8)
        # --- 2줄 왼쪽: ‹ 제목 ›  (화살표가 날짜 바로 양옆)
        aw = self.px(26)
        x = P - self.px(7)
        avail = right - x - 2 * aw - self.px(6)
        titles = self._view_titles()
        title = next((s for s in titles if self.f_title.measure(s) <= avail), None) or \
            self._fit(titles[-1], self.f_title, avail)
        self._icon_btn("prev", x, cy, aw, self.px(28), "left", t["fg"], self.px(20))
        tx = x + aw + self.px(3)
        c.create_text(tx, cy, anchor="w", text=title, font=self.f_title, fill=t["fg"], tags=("drag", "title"))
        nx = tx + self.f_title.measure(title) + self.px(3)
        self._icon_btn("next", nx, cy, aw, self.px(28), "right", t["fg"], self.px(20))
        return R1 + R2

    def _slide_seg(self, dx):
        """보기 전환 때 선택 표시를 이전 자리에서 새 자리로 부드럽게 이동."""
        from time import monotonic
        token = object()
        self._seg_anim = token
        t0, dur = monotonic(), 0.18
        self.canvas.move("segon", dx, 0)
        state = [dx]

        def step():
            if self._seg_anim is not token or self.canvas is None:
                return
            p = min(1.0, (monotonic() - t0) / dur)
            target = dx * (1 - (1 - (1 - p) ** 3))
            self.canvas.move("segon", target - state[0], 0)
            state[0] = target
            if p < 1:
                self.root.after(12, step)
        self.root.after(12, step)

    def _op_x(self, op: float) -> float:
        sx0, sx1, _ = self._op_track
        return sx0 + (min(1.0, max(0.4, op)) - 0.4) / 0.6 * (sx1 - sx0)

    def _draw_footer(self) -> int:
        """상태 · 투명도 슬라이더 · 웹 링크. 위쪽 y 좌표를 돌려줌."""
        t, c, P = self.theme, self.canvas, self.px(12)
        fh = self.px(28)
        y = self.H - fh / 2
        c.create_line(P, self.H - fh, self.W - P, self.H - fh, fill=t["line"])
        link = self._web_label() if self.W >= self.px(280) else "열기 ↗"
        c.create_text(self.W - P, y, text=link, anchor="e", font=self.f_tiny, fill=t["accent"], tags=("btn:web",))
        x = self.W - P - self.f_tiny.measure(link) - self.px(12)
        sw = self.px(58)
        sx0, sx1 = x - sw, x
        self._op_track = (sx0, sx1, y)
        tg = ("opslider",)
        c.create_rectangle(sx0 - self.px(22), y - self.px(10), sx1 + self.px(6), y + self.px(10), fill=t["bg"],
                           outline="", tags=tg)
        ix = sx0 - self.px(13)
        c.create_image(round(ix), round(y), image=self._line_icon("contrast", t["sub"], self.px(14)), tags=tg)
        lw = max(2, self.px(3))
        c.create_line(sx0, y, sx1, y, fill=t["border"], width=lw, capstyle="round", tags=tg)
        kx = self._op_x(float(self.cfg.get("opacity", 0.97)))
        c.create_line(sx0, y, kx, y, fill=t["accent"], width=lw, capstyle="round", tags=tg + ("opfill",))
        self._circle(kx, y, self.px(6), "#FFFFFF", t["accent"], 1.6, tags=tg + ("opknob",))
        st = "동기화 중…" if self.fetching else self.status
        color = "#E5484D" if st.startswith("⚠") else t["sub"]
        c.create_text(P, y, text=self._fit(st, self.f_tiny, sx0 - self.px(26) - P),
                      anchor="w", font=self.f_tiny, fill=color, tags=("status",))
        return self.H - fh

    def _slide_to(self, x: float):
        sx0, sx1, y = self._op_track
        v = min(1.0, max(0.0, (x - sx0) / max(1, sx1 - sx0)))
        self.set_opacity(round(0.4 + 0.6 * v, 2), save=False)

    def set_opacity(self, op: float, save=True):
        op = min(1.0, max(0.4, op))
        self.cfg["opacity"] = op
        self.root.attributes("-alpha", op)
        if self.canvas is not None and getattr(self, "_op_track", None):
            sx0, sx1, y = self._op_track
            kx = self._op_x(op)
            dd = max(2, int(round(2 * self.px(6))))
            self.canvas.coords("opfill", sx0, y, kx, y)
            self.canvas.coords("opknob", round(kx - dd / 2), round(y - dd / 2))
        if save:
            self._save_cfg()
        dlg = self._settings_dlg
        if dlg is not None and dlg.alive():
            dlg.opacity_changed(op)

    def _draw_grid(self, x0: float, y0: float, x1: float, y1: float, chips: bool):
        t, c = self.theme, self.canvas
        start, _ = self.grid_range()
        by_day = self._by_day()
        wd_h = self.px(22)
        cw = (x1 - x0) / 7
        for i, name in enumerate(["일", "월", "화", "수", "목", "금", "토"]):
            fg = t["sun"] if i == 0 else t["sat"] if i == 6 else t["sub"]
            c.create_text(x0 + cw * (i + 0.5), y0 + wd_h / 2, text=name, font=self.f_tiny, fill=fg)
        gy = y0 + wd_h
        ch = (y1 - gy) / 6
        if chips:
            for r in range(7):
                c.create_line(x0, gy + r * ch, x1, gy + r * ch, fill=t["line"])
        for r in range(6):
            for i in range(7):
                d = start + timedelta(days=r * 7 + i)
                tag = f"day:{d.isoformat()}"
                is_today = d == self.today
                cx0, cy0 = x0 + i * cw, gy + r * ch
                cx1, cy1 = cx0 + cw, cy0 + ch
                in_month = d.month == self.view_month
                sel = d == self.selected and not is_today
                fg = t["other"] if not in_month else t["sun"] if i == 0 else t["sat"] if i == 6 else t["fg"]
                if is_today:
                    fg = t["today_fg"]
                evs = by_day.get(d, [])
                if chips:
                    c.create_rectangle(cx0 + 1, cy0 + 1, cx1 - 1, cy1 - 1, fill=t["bg"], outline="", tags=(tag,))
                    box = (cx0 + self.px(2), cy0 + self.px(2), cx1 - self.px(2), cy1 - self.px(2))
                    if is_today:
                        self._blink_bg(*box, tags=(tag,), base=t["sel_cell"] if d == self.selected else None)
                    elif sel:
                        self._round(*box, t["sel_cell"], tags=(tag,))
                    if is_today:  # 오늘: 모서리가 둥근 네모 배지
                        bw_ = max(self.f_day_b.measure(str(d.day)) + self.px(10), self.px(24))
                        bx, by = cx0 + self.px(3) + bw_ / 2, cy0 + self.px(3) + self.px(11)
                        self._badge(bx, by, bw_, self.px(22), self.px(7), t["today_bg"], (tag,))
                        c.create_text(bx, by, text=str(d.day), fill=t["today_fg"], tags=(tag,), font=self.f_day_b)
                    else:
                        c.create_text(cx0 + self.px(6), cy0 + self.px(4), text=str(d.day), anchor="nw", fill=fg,
                                      tags=(tag,), font=self.f_day)
                    self._draw_chips(evs, d, cx0, cy0 + self.px(23), cx1, cy1 - self.px(1), in_month, tag)
                else:
                    c.create_rectangle(cx0, cy0, cx1, cy1, fill=t["bg"], outline="", tags=(tag,))
                    box = (cx0 + self.px(2), cy0 + self.px(2), cx1 - self.px(2), cy1 - self.px(2))
                    if is_today:
                        self._blink_bg(*box, tags=(tag,), base=t["sel_cell"] if d == self.selected else None)
                    elif sel:
                        self._round(*box, t["sel_cell"], tags=(tag,))
                    ny = cy0 + ch * 0.40
                    if is_today:
                        side = min(cw - self.px(8), ch * 0.62, self.px(30))
                        side = max(side, self.f_day_b.measure(str(d.day)) + self.px(8))
                        self._badge((cx0 + cx1) / 2, ny, side, min(side, ch * 0.62), self.px(7),
                                    t["today_bg"], (tag,))
                    c.create_text((cx0 + cx1) / 2, ny, text=str(d.day), fill=fg, tags=(tag,),
                                  font=self.f_day_b if is_today else self.f_day)
                    if evs:
                        colors = []
                        for ev in evs:
                            if self.col(ev) not in colors:
                                colors.append(self.col(ev))
                        colors = colors[:3]
                        dr, gap = self.px(2.2), self.px(6)
                        dy = cy0 + ch * 0.80
                        sx = (cx0 + cx1) / 2 - gap * (len(colors) - 1) / 2
                        for j, colr in enumerate(colors):
                            dc = colr if in_month else t["other"]
                            self._circle(sx + j * gap, dy, dr, dc, tags=(tag,))

    def _draw_chips(self, evs, d, x0, y0, x1, y1, in_month, tag):
        t, c = self.theme, self.canvas
        rh = self.px(16.5)
        avail = max(0, int((y1 - y0) // rh))
        if not evs or avail == 0:
            return
        show = evs if len(evs) <= avail else evs[: max(0, avail - 1)]
        pad = self.px(3)
        y = y0
        for ev in show:
            etag = self._ev_tag(ev, d)
            colr = self.col(ev)
            if not in_month:
                colr = mix(colr, t["bg"], 0.55)
            if ev.all_day or len(ev.days()) > 1:
                self._round(x0 + pad, y, x1 - pad, y + rh - self.px(2), colr, tags=(tag, etag))
                c.create_text(x0 + pad + self.px(4), y + (rh - self.px(2)) / 2, anchor="w",
                              text=self._fit(ev.title, self.f_tiny, x1 - x0 - 2 * pad - self.px(8)),
                              font=self.f_tiny, fill=text_on(colr), tags=(tag, etag))
            else:
                cy = y + (rh - self.px(2)) / 2
                r = self.px(3)
                self._circle(x0 + pad + self.px(2) + r, cy, r, colr, tags=(tag, etag))
                label = f"{ev.time_label(d)} {ev.title}"
                tx = x0 + pad + self.px(2) + 2 * r + self.px(3)
                c.create_text(tx, cy, anchor="w", text=self._fit(label, self.f_tiny, x1 - tx - pad),
                              font=self.f_tiny, fill=t["fg"] if in_month else t["other"], tags=(tag, etag))
            y += rh
        if len(evs) > len(show):
            c.create_text(x0 + pad + self.px(4), y + (rh - self.px(2)) / 2, anchor="w",
                          text=f"+{len(evs) - len(show)}개 더", font=self.f_tiny, fill=t["sub"], tags=(tag,))

    def _draw_event_row(self, ev, d, x0, y, x1, rh, time_w=None):
        t, c = self.theme, self.canvas
        time_w = time_w or self.px(50)
        etag = self._ev_tag(ev, d)
        c.create_rectangle(x0, y, x1, y + rh, fill=t["bg"], outline="", tags=(etag,))
        self._bar(x0, y + self.px(5), y + rh - self.px(5), self.col(ev), tags=(etag,))
        c.create_text(x0 + self.px(10), y + rh / 2, anchor="w", text=ev.time_label(d),
                      font=self.f_small, fill=t["sub"], tags=(etag,))
        tx = x0 + self.px(10) + time_w
        c.create_text(tx, y + rh / 2, anchor="w", text=self._fit(ev.title, self.f_base, x1 - tx),
                      font=self.f_base, fill=t["fg"], tags=(etag,))

    def _draw_event_rows(self, evs, d, x0, y0, x1, y1, time_w=None):
        """이벤트 목록 행들을 그리고, 넘치면 '+N개 더'. 마지막 y 반환."""
        t, c = self.theme, self.canvas
        rh = self.px(26)
        avail = max(0, int((y1 - y0) // rh))
        show = evs if len(evs) <= avail else evs[: max(0, avail - 1)]
        y = y0
        for ev in show:
            self._draw_event_row(ev, d, x0, y, x1, rh, time_w)
            y += rh
        if len(evs) > len(show):
            c.create_text(x0 + self.px(10), y + rh / 2, anchor="w", text=f"+{len(evs) - len(show)}개 더 보기",
                          font=self.f_small, fill=t["accent"], tags=("btn:daymore",))
            y += rh
        return y

    def _draw_day_panel(self, y0, y1):
        """큰 달력 아래 '그날 일정' 칸 (2단)."""
        t, c, P = self.theme, self.canvas, self.px(12)
        d = self.selected
        c.create_line(P, y0, self.W - P, y0, fill=t["line"])
        ty = y0 + self.px(18)
        c.create_text(P, ty, anchor="w", text=self._day_label(d), font=self.f_bold, fill=t["fg"])
        x = self.W - P
        for key, txt in [("daymore", "자세히"), ("add2", "＋ 추가")]:
            w = self.f_small.measure(txt) + self.px(14)
            self._btn_bg(key, x - w, ty - self.px(12), x, ty + self.px(12))
            c.create_text(x - w / 2, ty, text=txt, font=self.f_small,
                          fill=t["accent"] if key == "add2" else t["sub"], tags=(f"btn:{key}",))
            x -= w + self.px(4)
        evs = sorted(self.events_on(d), key=lambda e: (not e.all_day, e.start_dt))
        ly = ty + self.px(14)
        if not evs:
            c.create_text(P, ly + self.px(14), anchor="w", text="일정 없음 · 날짜를 두 번 클릭해 추가",
                          font=self.f_small, fill=t["sub"])
            return
        cols = 2 if self.W >= self.px(480) else 1
        rh, gap = self.px(26), self.px(18)
        per = max(1, int((y1 - ly) // rh))
        cap = per * cols
        show = evs if len(evs) <= cap else evs[: cap - 1]
        colw = (self.W - 2 * P - gap * (cols - 1)) / cols
        for i, ev in enumerate(show):
            ci, ri = divmod(i, per)
            x0 = P + ci * (colw + gap)
            self._draw_event_row(ev, d, x0, ly + ri * rh, x0 + colw, rh)
        if len(evs) > len(show):
            ci, ri = divmod(len(show), per)
            c.create_text(P + ci * (colw + gap) + self.px(10), ly + ri * rh + rh / 2, anchor="w",
                          text=f"+{len(evs) - len(show)}개 더 보기", font=self.f_small, fill=t["accent"],
                          tags=("btn:daymore",))

    def _draw_day_detail(self, c, d, x0, y0, x1, y1, offset, tag_fn=None) -> int:
        """그날 일정 자세히 (제목 + 시간 · 캘린더 · 장소). 날짜 페이지와 새 창이 함께 씀."""
        t = self.theme
        tag_fn = tag_fn or self._ev_tag
        evs = sorted(self.events_on(d), key=lambda e: (not e.all_day, e.start_dt))
        if not evs:
            c.create_text((x0 + x1) / 2, y0 + self.px(56), text="일정 없음", font=self.f_bold, fill=t["sub"])
            c.create_text((x0 + x1) / 2, y0 + self.px(80), text="＋ 버튼이나 두 번 클릭으로 추가",
                          font=self.f_small, fill=t["sub"])
            return 0
        rh = self.px(50)
        offset = max(0, min(offset, len(evs) - 1))
        fits = offset == 0 and len(evs) * rh <= (y1 - y0)
        avail = len(evs) if fits else max(1, int((y1 - y0 - self.px(18)) // rh))
        y = y0
        shown = evs[offset: offset + avail]
        for ev in shown:
            etag = tag_fn(ev, d)
            colr = self.col(ev)
            self._round(x0, y, x1, y + rh - self.px(6), mix(colr, t["bg"], 0.88), tags=(etag,), canvas=c)
            self._bar(x0 + self.px(7), y + self.px(8), y + rh - self.px(14), colr, tags=(etag,), canvas=c)
            tx = x0 + self.px(19)
            c.create_text(tx, y + self.px(13), anchor="w", text=self._fit(ev.title, self.f_bold, x1 - tx - self.px(6)),
                          font=self.f_bold, fill=t["fg"], tags=(etag,))
            meta = f"{when_text(ev)} · {ev.calendar}" + (f" · {ev.location}" if ev.location else "")
            c.create_text(tx, y + self.px(31), anchor="w", text=self._fit(meta, self.f_small, x1 - tx - self.px(6)),
                          font=self.f_small, fill=t["sub"], tags=(etag,))
            y += rh
        rest = len(evs) - offset - len(shown)
        if rest > 0:
            c.create_text((x0 + x1) / 2, y1, anchor="s", text=f"▾ {rest}개 더 · 스크롤",
                          font=self.f_tiny, fill=t["sub"])
        elif offset > 0:
            c.create_text((x0 + x1) / 2, y1, anchor="s", text="▴ 위로 스크롤", font=self.f_tiny, fill=t["sub"])
        return len(evs)

    # ---------------- 보기별 렌더링 ----------------
    def render(self):
        if self.canvas is None:
            return
        self._hide_tip()
        self.canvas.delete("all")
        self._ev_index = []
        self._hover_btn = None
        self._btn_imgs = {}
        self._blink_items = []
        self._seg_anim = None
        self._tl = None
        top = self._draw_header()
        foot = self._draw_footer()
        if self.view == "day":
            self._render_day(top, foot)
        elif self.view == "week":
            self._render_week(top, foot)
        else:
            getattr(self, f"_render_{self.eff_layout}")(top, foot)

    _render_status = render

    def _render_standard(self, top, foot):
        t, c, P = self.theme, self.canvas, self.px(12)
        gy1 = top + max(self.px(150), round((foot - top) * 0.58))
        self._draw_grid(self.px(8), top + self.px(2), self.W - self.px(8), gy1, chips=False)
        c.create_line(P, gy1 + self.px(8), self.W - P, gy1 + self.px(8), fill=t["line"])
        ty = gy1 + self.px(24)
        c.create_text(P, ty, text=self._day_label(self.selected), anchor="w", font=self.f_bold, fill=t["fg"])
        evs = self.events_on(self.selected)
        evs.sort(key=lambda e: (not e.all_day, e.start_dt))
        ly = ty + self.px(14)
        if not evs:
            c.create_text(P, ly + self.px(12), anchor="w", text="일정 없음 · 날짜를 두 번 클릭해 추가",
                          font=self.f_small, fill=t["sub"])
        else:
            self._draw_event_rows(evs, self.selected, P, ly, self.W - P, foot - self.px(2))

    def _render_mini(self, top, foot):
        self._draw_grid(self.px(6), top, self.W - self.px(6), foot - self.px(2), chips=False)

    def _render_month(self, top, foot):
        if self.cfg.get("day_click", "bottom") == "bottom":
            ph = self.px(150)
            self._draw_grid(self.px(8), top, self.W - self.px(8), foot - ph, chips=True)
            self._draw_day_panel(foot - ph + self.px(4), foot - self.px(2))
        else:
            self._draw_grid(self.px(8), top, self.W - self.px(8), foot, chips=True)

    def _render_day(self, top, foot):
        d = self.selected
        self._draw_timeline([d], self.px(8), top + self.px(2), self.W - self.px(10), foot - self.px(4))
        self._page_total = len(self.events_on(d))

    def _render_week(self, top, foot):
        ws = self._week_start(self.selected)
        self._draw_timeline([ws + timedelta(days=i) for i in range(7)], self.px(4), top + self.px(2),
                            self.W - self.px(8), foot - self.px(4))

    # ---------------- 시간 축 (일 · 주 보기) ----------------
    def _wrap_lines(self, text: str, font, w: float, n: int) -> list[str]:
        """글자 단위 줄바꿈 (한글도 자연스럽게), 최대 n줄. 넘치면 마지막 줄 말줄임."""
        if n <= 0 or w <= 4:
            return []
        lines, cur = [], ""
        for i, ch in enumerate(text):
            if cur and font.measure(cur + ch) > w:
                lines.append(cur)
                if len(lines) == n:
                    lines[-1] = self._fit(cur + text[i:], font, w)
                    return lines
                cur = ch.lstrip()
            else:
                cur += ch
        if cur:
            lines.append(cur)
        return lines

    @staticmethod
    def _lanes(items):
        """겹치는 일정은 나란히. items=[(시작, 끝, ev)] → [(시작, 끝, ev, 열, 열 수)]"""
        out, cluster, ends, cl_end = [], [], [], -1.0

        def flush():
            n = len(ends)
            out.extend((s, e, ev, col, n) for s, e, ev, col in cluster)

        for s, e, ev in sorted(items, key=lambda x: (x[0], -x[1])):
            if cluster and s >= cl_end:
                flush()
                cluster, ends, cl_end = [], [], -1.0
            col = next((i for i, end in enumerate(ends) if end <= s), None)
            if col is None:
                col = len(ends)
                ends.append(e)
            else:
                ends[col] = e
            cluster.append((s, e, ev, col))
            cl_end = max(cl_end, e)
        if cluster:
            flush()
        return out

    @staticmethod
    def _span_on(ev, d):
        """그날 안의 (시작, 끝) 시각(시간 단위). 종일이거나 하루를 다 덮으면 None."""
        if ev.all_day:
            return None
        s, e = ev.start_dt.replace(tzinfo=None), ev.end_dt.replace(tzinfo=None)
        day0 = datetime.combine(d, time.min)
        hs = max(0.0, (s - day0).total_seconds() / 3600)
        he = min(24.0, (e - day0).total_seconds() / 3600)
        if he - hs >= 23.99:
            return None
        return hs, max(he, hs)

    def _draw_timeline(self, days, x0, y0, x1, y1):
        """날짜별 열 + 왼쪽 시간 눈금. 일정은 시작~끝 길이만큼의 블록, 겹치면 나란히."""
        t, c = self.theme, self.canvas
        one = len(days) == 1
        narrow = not one and (x1 - x0) < self.px(600)
        f_ev = self.f_tiny if narrow else self.f_small
        gw = max(self.f_tiny.measure("24시"), self.f_now.measure("now") + self.px(10)) + self.px(6)
        gx = x0 + gw
        cw = (x1 - gx) / len(days)
        key = (self.view, days[0])
        if getattr(self, "_tl_key", None) != key:
            self._tl_key, self._tl_scroll = key, None
        evs_by = {d: self.events_on(d) for d in days}
        cols = [(gx + i * cw, gx + (i + 1) * cw) for i in range(len(days))]
        # --- 날짜 머리
        hh = self.px(24) if one else self.px(42)
        for d, (cx0, cx1) in zip(days, cols):
            tag = f"day:{d.isoformat()}"
            is_today = d == self.today
            if one:
                box = (x0 - self.px(2), y0 + self.px(1), x1 + self.px(2), y0 + hh - self.px(1))
                c.create_rectangle(*box, fill=t["bg"], outline="", tags=(tag, "pagebody"))
                if is_today:
                    self._blink_bg(*box, tags=(tag, "pagebody"))
                n = len(evs_by[d])
                rel = "오늘 · " if is_today else "내일 · " if d == self.today + timedelta(days=1) else ""
                c.create_text(x0 + self.px(4), y0 + hh / 2, anchor="w",
                              text=rel + (f"일정 {n}개" if n else "일정 없음 · 두 번 클릭해 추가"), font=self.f_small,
                              fill=t["today_num"] if is_today else t["sub"], tags=(tag, "pagebody"))
                continue
            box = (cx0 + self.px(1), y0, cx1 - self.px(1), y0 + hh - self.px(2))
            c.create_rectangle(*box, fill=t["bg"], outline="", tags=(tag,))
            if is_today:
                self._blink_bg(*box, tags=(tag,))
            elif d == self.selected:
                self._round(*box, None, outline=t["accent"], tags=(tag,), ow=1.5)
            wd = d.weekday()
            mx = (cx0 + cx1) / 2
            c.create_text(mx, y0 + self.px(11), text=WEEKDAYS[wd], font=self.f_tiny,
                          fill=t["sun"] if wd == 6 else t["sat"] if wd == 5 else t["sub"], tags=(tag,))
            ny = y0 + self.px(28)
            if is_today:
                nw = max(self.f_bold.measure(str(d.day)) + self.px(10), self.px(24))
                self._badge(mx, ny, nw, self.px(22), self.px(7), t["today_bg"], (tag,))
                c.create_text(mx, ny, text=str(d.day), font=self.f_bold, fill=t["today_fg"], tags=(tag,))
            else:
                c.create_text(mx, ny, text=str(d.day), font=self.f_bold,
                              fill=t["sun"] if wd == 6 else t["sat"] if wd == 5 else t["fg"], tags=(tag,))
        # --- 종일 일정 줄
        ay0 = y0 + hh
        alls = {d: [e for e in evs_by[d] if self._span_on(e, d) is None] for d in days}
        most = max(len(v) for v in alls.values())
        rows = min(most, 3 if one else 2)
        ah = (rows * self.px(16.5) + self.px(4)) if most else 0
        if most:
            c.create_text(gx - self.px(5), ay0 + self.px(8), anchor="e", text="종일", font=self.f_tiny,
                          fill=t["sub"], state="disabled")
            for d, (cx0, cx1) in zip(days, cols):
                tag = f"day:{d.isoformat()}"
                self._draw_chips(alls[d], d, cx0, ay0 + self.px(2), cx1, ay0 + ah, True, tag)
        # --- 시간 범위 (일정이 있는 시간은 모두 포함, 기본 8시~20시)
        gy0, gy1 = ay0 + ah + self.px(4), y1
        spans = {d: [(sp[0], sp[1], e) for e in evs_by[d] if (sp := self._span_on(e, d))] for d in days}
        allsp = [x for v in spans.values() for x in v]
        h0 = min([8] + [int(s) for s, _, _ in allsp])
        h1 = max([20] + [math.ceil(e) for _, e, _ in allsp])
        h0, h1 = max(0, h0), min(24, max(h1, h0 + 1))
        H = max(1, gy1 - gy0)
        min_h = self.px(26) if one else self.px(20)
        hour_h = H / (h1 - h0)
        scroll = hour_h < min_h
        top_h = h0
        if scroll:
            hour_h = min_h
            max_s = (h1 - h0) - H / hour_h
            if self._tl_scroll is None:
                now_h = datetime.now().hour if self.today in days else None
                first = min([s for s, _, _ in allsp], default=now_h if now_h is not None else 9)
                anchor = now_h if (now_h is not None and any(s <= now_h + 1 for s, _, _ in allsp)) else first
                self._tl_scroll = anchor - h0 - 1
            self._tl_scroll = max(0.0, min(float(self._tl_scroll), max_s))
            top_h = h0 + self._tl_scroll
        bot_h = top_h + H / hour_h

        def yof(h):
            return gy0 + (h - top_h) * hour_h

        for d, (cx0, cx1) in zip(days, cols):
            tags = (f"day:{d.isoformat()}", "pagebody") if one else (f"day:{d.isoformat()}",)
            c.create_rectangle(cx0, gy0, cx1, gy1, fill=t["bg"], outline="", tags=tags)
        now_y = None
        if self.today in days:
            _n = datetime.now()
            if top_h <= _n.hour + _n.minute / 60 <= bot_h:
                now_y = yof(_n.hour + _n.minute / 60)
        for h in range(math.ceil(top_h), int(bot_h) + 1):
            y = yof(h)
            c.create_line(gx, y, x1, y, fill=t["line"], state="disabled")
            if now_y is not None and abs(y - now_y) < self.px(10):
                continue  # now 표시와 겹치는 시각 글자는 생략
            if gy0 + self.px(4) <= y <= gy1 - self.px(4):
                c.create_text(gx - self.px(5), y, anchor="e", text=f"{h}시", font=self.f_tiny, fill=t["sub"],
                              state="disabled")
        if not one:
            for cx0, _ in cols[1:]:
                c.create_line(cx0, y0 + self.px(6), cx0, gy1, fill=t["line"], state="disabled")
        # --- 일정 블록
        lh = f_ev.metrics("linespace")
        min_dur = self.px(18) / hour_h
        for d, (cx0, cx1) in zip(days, cols):
            tag = f"day:{d.isoformat()}"
            items = [(s, max(e, s + min_dur), ev) for s, e, ev in spans[d]]
            above = below = 0
            inner = cw - self.px(4)
            for s, e, ev, col, n in self._lanes(items):
                ys, ye = yof(s), yof(e)
                if ye <= gy0 + self.px(2):
                    above += 1
                    continue
                if ys >= gy1 - self.px(2):
                    below += 1
                    continue
                ys, ye = max(ys, gy0), min(ye, gy1)
                bx0 = cx0 + self.px(2) + col * inner / n
                bx1 = bx0 + inner / n - (self.px(2) if n > 1 else 0)
                etag = self._ev_tag(ev, d)
                colr = self.col(ev)
                bh = ye - ys - self.px(1)
                r = max(2, min(self.R, bh / 2, (bx1 - bx0) / 2))
                self._round(bx0, ys, bx1, ys + bh, mix(colr, t["bg"], 0.80), tags=(etag, tag), r=r)
                tx = bx0 + self.px(4)
                if bh >= self.px(14) and bx1 - bx0 >= self.px(16):
                    bxx = bx0 + (self.px(2) if narrow else self.px(3))
                    self._bar(bxx, ys + self.px(3), ys + bh - self.px(3), colr, tags=(etag, tag))
                    tx = bxx + self.px(6 if narrow else 7)
                tw = bx1 - tx - self.px(1 if narrow else 3)
                if narrow:
                    lh = int(f_ev.metrics("linespace") * 0.9)
                nl = int((bh - self.px(2)) // lh)
                if tw < self.px(8):
                    continue
                when = f"{ev.start_dt:%H:%M}–{ev.end_dt:%H:%M}"
                if nl <= 0:
                    nl = 1
                if narrow:
                    lines = [(ln, t["fg"]) for ln in self._wrap_lines(ev.title, f_ev, tw, nl)]
                elif nl == 1:
                    lines = [(self._fit(f"{ev.start_dt:%H:%M} {ev.title}", f_ev, tw), t["fg"])]
                else:
                    meta = when + (f" · {ev.location}" if ev.location and one else "")
                    lines = [(ln, t["fg"]) for ln in self._wrap_lines(ev.title, f_ev, tw, nl - 1)]
                    lines.append((self._fit(meta, f_ev, tw), t["sub"]))
                ty = ys + max(self.px(1), min(self.px(3), (bh - lh * len(lines)) / 2))
                for i, (ln, fg) in enumerate(lines):
                    c.create_text(tx, ty + i * lh, anchor="nw", text=ln, font=f_ev, fill=fg, tags=(etag, tag))
            mx = (cx0 + cx1) / 2
            if above:
                c.create_text(mx, gy0 + self.px(1), anchor="n", text=f"▲ {above}", font=self.f_tiny,
                              fill=t["sub"], tags=(tag,))
            if below:
                c.create_text(mx, gy1 - self.px(1), anchor="s", text=f"▼ {below}", font=self.f_tiny,
                              fill=t["sub"], tags=(tag,))
        # --- 지금 시각
        if self.today in days:
            now = datetime.now()
            nh = now.hour + now.minute / 60
            if top_h <= nh <= bot_h:
                cx0, cx1 = cols[days.index(self.today)]
                y = yof(nh)
                col = t["today_bg"]
                if not one:  # 다른 날 칸에는 옅은 선으로 이어 줌
                    c.create_line(gx, y, x1, y, fill=mix(col, t["bg"], 0.7), width=1, state="disabled")
                c.create_line(cx0, y, cx1, y, fill=col, width=max(1, self.px(1.5)), state="disabled")
                if not one:
                    self._circle(cx0, y, self.px(3.5), col, state="disabled")
                ph = self.px(15)
                pw = self.f_now.measure("now") + self.px(10)
                px0 = gx - pw - self.px(1)
                self._round(px0, y - ph / 2, px0 + pw, y + ph / 2, col, r=ph / 2)
                c.create_text(px0 + pw / 2, y, text="now", font=self.f_now, fill=t["today_fg"], state="disabled")
        self._tl = dict(gy0=gy0, gy1=gy1, top=top_h, hour_h=hour_h, scroll=scroll)

    def _render_agenda(self, top, foot):
        t, c, P = self.theme, self.canvas, self.px(12)
        first = date(self.view_year, self.view_month, 1)
        d0 = self.today if (self.today.year, self.today.month) == (self.view_year, self.view_month) else first
        c.create_line(P, top, self.W - P, top, fill=t["line"])
        rows: list[tuple[str, date, Event | None]] = []
        by_day = self._by_day()
        for i in range(0, 31):
            d = d0 + timedelta(days=i)
            evs = by_day.get(d, [])
            if not evs and i > 0:
                continue
            rows.append(("day", d, None))
            if not evs:
                rows.append(("none", d, None))
            for ev in evs:
                rows.append(("ev", d, ev))
        rh_day, rh_ev = self.px(28), self.px(26)
        max_off = max(0, len(rows) - 1)
        self.agenda_offset = max(0, min(self.agenda_offset, max_off))
        y, bottom = top + self.px(4), foot - self.px(2)
        drawn_all = True
        for kind, d, ev in rows[self.agenda_offset:]:
            h = rh_day if kind == "day" else rh_ev
            if y + h > bottom:
                drawn_all = False
                break
            if kind == "day":
                wd = d.weekday()
                fg = t["sun"] if wd == 6 else t["sat"] if wd == 5 else t["fg"]
                if d == self.today:
                    self._blink_bg(P - self.px(5), y + self.px(3), self.W - P + self.px(5), y + h,
                                   tags=(f"day:{d.isoformat()}",))
                    fg = t["today_num"]
                c.create_text(P, y + h / 2 + self.px(2), anchor="w", text=self._day_label(d),
                              font=self.f_bold, fill=fg, tags=(f"day:{d.isoformat()}",))
            elif kind == "none":
                c.create_text(P + self.px(10), y + h / 2, anchor="w", text="일정 없음",
                              font=self.f_small, fill=t["sub"])
            else:
                self._draw_event_rows([ev], d, P, y, self.W - P, y + h + self.px(1))
            y += h
        if not drawn_all:
            c.create_text(self.W / 2, bottom - self.px(2), text="▾ 스크롤해서 더 보기", anchor="s",
                          font=self.f_tiny, fill=t["sub"])
        self._agenda_rows = len(rows)

    # ---------------- 마우스 ----------------
    def _tags_at(self) -> tuple:
        items = self.canvas.find_withtag("current")
        return self.canvas.gettags(items[0]) if items else ()

    def _on_press(self, e):
        edge = self._edge_at(e.x, e.y)
        if edge:
            self._hide_tip()
            self._resizing = dict(edge=edge, x=e.x_root, y=e.y_root, wx=self.root.winfo_x(),
                                  wy=self.root.winfo_y(), W=self.W, H=self.H)
            self._dragging = self._sliding = False
            self._press_tags = ("resize",)
            return
        tags = self._tags_at()
        self._hide_tip()
        self._moved = False
        self._press_tags = tags
        self._sliding = "opslider" in tags
        if self._sliding:
            self._slide_to(e.x)
            self._dragging = False
            return
        self._dragging = "drag" in tags and not self.full
        if self._dragging:
            self._dx = e.x_root - self.root.winfo_x()
            self._dy = e.y_root - self.root.winfo_y()
            self._px0, self._py0 = e.x_root, e.y_root

    def _on_drag(self, e):
        rs = self._resizing
        if rs:
            dx, dy, ed = e.x_root - rs["x"], e.y_root - rs["y"], rs["edge"]
            W, H, x, y = rs["W"], rs["H"], rs["wx"], rs["wy"]
            mw, mh = self.px(230), self.px(260)
            if "e" in ed:
                W = max(mw, rs["W"] + dx)
            if "w" in ed:
                W = max(mw, rs["W"] - dx)
                x = rs["wx"] + rs["W"] - W
            if "s" in ed:
                H = max(mh, rs["H"] + dy)
            if "n" in ed:
                H = max(mh, rs["H"] - dy)
                y = rs["wy"] + rs["H"] - H
            self.W, self.H = int(W), int(H)
            self.root.geometry(f"{self.W}x{self.H}+{int(x)}+{int(y)}")
            self.canvas.configure(width=self.W, height=self.H)
            if not self._rs_job:
                self._rs_job = self.root.after(16, self._rs_render)
            return
        if self._sliding:
            self._slide_to(e.x)
            return
        if not self._dragging:
            return
        if abs(e.x_root - self._px0) + abs(e.y_root - self._py0) > 3:
            self._moved = True
        if self._moved:
            self.root.geometry(f"+{e.x_root - self._dx}+{e.y_root - self._dy}")

    def _on_release(self, e):
        if self._resizing:
            self._resizing = None
            cs = self.cfg.get("custom_sizes") or {}
            cs[self._size_key()] = [round(self.W / self.k, 1), round(self.H / self.k, 1)]
            self.cfg["custom_sizes"] = cs
            self.cfg["x"], self.cfg["y"] = self.root.winfo_x(), self.root.winfo_y()
            self._save_cfg()
            self.render()
            return
        if self._sliding:
            self._sliding = False
            self._save_cfg()
            return
        if self._dragging:
            self._dragging = False
            if self._moved:
                self.cfg["x"], self.cfg["y"] = self.root.winfo_x(), self.root.winfo_y()
                self._save_cfg()
            return
        tags = self._tags_at()
        if tags != self._press_tags:
            return
        for tg in tags:
            if tg.startswith("btn:"):
                self._button(tg[4:])
                return
        for tg in tags:
            if tg.startswith("ev:"):
                i = int(tg[3:])
                if i < len(self._ev_index):
                    self.open_event(*self._ev_index[i])
                return
        for tg in tags:
            if tg.startswith("day:"):
                self._day_clicked(date.fromisoformat(tg[4:]))
                return

    def _day_clicked(self, d: date):
        mode = self.cfg.get("day_click", "bottom")
        lay = self.eff_layout
        if mode == "window" or (mode == "bottom" and self.view == "month" and lay == "agenda"):
            self._select(d)
            DayWindow.open(self, d)
        elif mode == "page" or self.view == "week" or (mode == "bottom" and lay == "mini"):
            self.open_day_page(d)
        else:
            self._select(d)

    def open_day_detail(self, d: date | None = None):
        """'더 보기' · '자세히': 설정이 '날짜 페이지'면 일 보기로, 아니면 새 창으로."""
        d = d or self.selected
        if self.cfg.get("day_click", "bottom") == "page":
            self.open_day_page(d)
        else:
            DayWindow.open(self, d)

    def open_day_page(self, d: date):
        self.page_offset = 0
        self.view = "day"
        self._select(d)

    def set_mode(self, view: str):
        """일 · 주 · 월 보기 전환."""
        old_x = self._seg_x.get(self.view)
        self.view = view
        self.cfg["view"] = view
        self._save_cfg()
        self.page_offset = 0
        self.render()
        new_x = self._seg_x.get(view)
        if old_x is not None and new_x is not None and old_x != new_x:
            self._slide_seg(old_x - new_x)
        self._ensure_range()

    def nav(self, n: int):
        if self.view == "day":
            self.page_offset = 0
            self._select(self.selected + timedelta(days=n))
        elif self.view == "week":
            self._select(self.selected + timedelta(days=7 * n))
        else:
            self.shift_month(n)

    def _on_escape(self, e=None):
        if self.view != "month":
            self.set_mode("month")
        elif self.full:
            self.toggle_full()
        elif self.overlay:
            self.hide_overlay()

    def _on_double(self, e):
        tags = self._tags_at()
        if any(tg.startswith("btn:") for tg in tags) or "opslider" in tags:
            return
        if any(tg.startswith("ev:") for tg in tags):
            return  # 한 번 클릭으로 이미 상세 창이 열림
        tl = getattr(self, "_tl", None) if self.view in ("day", "week") else None
        at = None
        if tl and tl["gy0"] <= e.y <= tl["gy1"]:
            h = tl["top"] + (e.y - tl["gy0"]) / tl["hour_h"]
            h = max(0.0, min(23.5, math.floor(h * 2) / 2))
            at = time(int(h), 30 if h % 1 else 0)
        for tg in tags:
            if tg.startswith("day:"):
                self.open_add_event(date.fromisoformat(tg[4:]), at)
                return
        if "pagebody" in tags:
            self.open_add_event(self.selected, at)

    def _button(self, key: str):
        {"prev": lambda: self.nav(-1), "next": lambda: self.nav(1),
         "today": self.go_today, "add": lambda: self.open_add_event(self.selected),
         "refresh": self.manual_refresh, "settings": self.open_settings, "min": self.minimize,
         "full": self.toggle_full, "web": lambda: self.open_web(),
         "v_day": lambda: self.set_mode("day"), "v_week": lambda: self.set_mode("week"),
         "v_month": lambda: self.set_mode("month"),
         "add2": lambda: self.open_add_event(self.selected), "daymore": lambda: self.open_day_detail(),
         }.get(key, lambda: None)()

    # ---------------- 전체 화면 ----------------
    def _work_area(self) -> tuple[int, int, int, int]:
        """위젯이 있는 모니터의 작업 영역 (작업 표시줄 제외): x, y, w, h"""
        try:
            class RECT(ctypes.Structure):
                _fields_ = [("l", ctypes.c_long), ("t", ctypes.c_long), ("r", ctypes.c_long), ("b", ctypes.c_long)]

            class MONITORINFO(ctypes.Structure):
                _fields_ = [("cbSize", ctypes.c_ulong), ("rcMonitor", RECT), ("rcWork", RECT),
                            ("dwFlags", ctypes.c_ulong)]
            if not IS_WIN:
                raise OSError("not windows")
            u = ctypes.windll.user32
            hwnd = u.GetParent(self.root.winfo_id())
            mon = u.MonitorFromWindow(hwnd, 2)
            mi = MONITORINFO()
            mi.cbSize = ctypes.sizeof(MONITORINFO)
            u.GetMonitorInfoW(mon, ctypes.byref(mi))
            r = mi.rcWork
            if r.r > r.l and r.b > r.t:
                return r.l, r.t, r.r - r.l, r.b - r.t
        except Exception as ex:
            if IS_WIN:
                log_error(f"work area: {ex}")
        if IS_MAC:  # 위쪽 메뉴 막대 · 아래 Dock 자리를 비움
            return 0, 28, self.root.winfo_screenwidth(), self.root.winfo_screenheight() - 28 - 80
        return 0, 0, self.root.winfo_screenwidth(), self.root.winfo_screenheight() - 48

    def toggle_full(self):
        """전체 화면 ↔ 창 모드."""
        if self.full:
            self.full = False
            self._rebuild()
            self._place_window()
        else:
            self._full_geom = self._work_area()
            self.full = True
            self._rebuild()
        self._ensure_range()

    # ---------------- 웹 캘린더 ----------------
    def _web_targets(self, d: date | None = None) -> list[tuple[str, str]]:
        d = d or self.selected
        out: list[tuple[str, str]] = []
        for a in self.cfg.get("accounts") or []:
            item = (("네이버 캘린더", NAVER_CAL_WEB) if a.get("type") == "naver" else
                    ("Google 캘린더", google_day_url(d)) if a.get("type") == "google" else None)
            if item and item[0] not in [o[0] for o in out]:
                out.append(item)
        return out or [("네이버 캘린더", NAVER_CAL_WEB)]

    def _web_label(self) -> str:
        tg = self._web_targets()
        return f"{tg[0][0]} ↗" if len(tg) == 1 else "웹 캘린더 ↗"

    def open_web(self, d: date | None = None):
        tg = self._web_targets(d)
        if len(tg) == 1:
            webbrowser.open(tg[0][1])
            return
        m = tk.Menu(self.root, tearoff=0)
        for label, url in tg:
            m.add_command(label=f"{label} 열기", command=lambda u=url: webbrowser.open(u))
        try:
            m.tk_popup(self.root.winfo_pointerx(), self.root.winfo_pointery())
        finally:
            m.grab_release()

    def open_event(self, ev: Event, d: date | None = None):
        """일정 상세 창 (수정 · 삭제)."""
        EventDialog(self, ev, d or ev.start_dt.date())

    def can_edit(self, ev: Event) -> tuple[bool, str]:
        if self.demo:
            return True, ""
        a = self.account_of(ev)
        typ = (a or {}).get("type")
        cal = next((c for c in self.cal_info if c["url"] == ev.cal_url), {})
        if a is None or typ == "ics" or ev.read_only or not cal.get("writable", True):
            return False, "읽기 전용 캘린더라 여기서는 바꿀 수 없어요."
        if ev.recurring:
            return False, "반복 일정은 웹 캘린더에서 바꿔 주세요. (이번만 바꿀지, 전체를 바꿀지 고를 수 있어요)"
        if (typ in ("naver", "caldav") and not ev.href) or (typ == "google" and not ev.eid):
            return False, "새로고침한 뒤 다시 열면 바꿀 수 있어요."
        return True, ""

    def web_kind(self, ev: Event) -> str:
        a = self.account_of(ev)
        return (a or {}).get("type") or ("google" if ev.account == "demo-google" else "naver" if self.demo else "")

    def open_event_web(self, ev: Event, d: date):
        a = self.account_of(ev)
        typ = (a or {}).get("type") or ("google" if ev.account == "demo-google" else "naver" if self.demo else "")
        if typ == "google":
            webbrowser.open(google_day_url(ev.start_dt.date()))
        elif typ == "naver":
            webbrowser.open(NAVER_CAL_WEB)
        else:
            self.open_day_detail(d)

    def manual_refresh(self):
        self.auth_blocked.clear()
        self.refresh()

    def _on_motion(self, e):
        if self._dragging or getattr(self, "_sliding", False) or self._resizing:
            return
        edge = self._edge_at(e.x, e.y)
        if edge:
            self.canvas.configure(cursor=EDGE_CURSORS[edge])
            self._set_hover(None)
            self._hl(self.canvas, None)
            self._hide_tip()
            self._tip_key = None
            return
        tags = self._tags_at()
        btn = next((tg[4:] for tg in tags if tg.startswith("btn:")), None)
        self._set_hover(btn)
        evk = next((tg for tg in tags if tg.startswith("ev:")), None)
        self._hl(self.canvas, evk)
        self.canvas.configure(cursor="hand2" if (btn or evk or "opslider" in tags) else "")
        key = next((tg for tg in tags if tg.startswith("ev:")), None)
        if key is None and btn:
            key = "btn:" + btn
        if key is None and "opslider" in tags:
            key = "opslider"
        if key is None and self.eff_layout == "mini" and self.view == "month":
            key = next((tg for tg in tags if tg.startswith("day:")), None)
        if key is None and "status" in tags and self.status:
            key = "status"
        if key != self._tip_key:
            self._hide_tip()
            self._tip_key = key
            if key:
                self._tip_job = self.root.after(450 if key.startswith("btn:") else 350, lambda: self._show_tip(key))

    BTN_TIPS = {"today": "오늘로 이동", "add": "일정 추가", "refresh": "새로고침", "settings": "설정",
                "min": "최소화 (플로팅 버튼만 남김)", "v_day": "일별 보기", "v_week": "주별 보기",
                "v_month": "월별 보기", "add2": "이 날짜에 일정 추가", "daymore": "그날 일정 자세히"}

    def _tip_text(self, key: str) -> str | None:
        if key == "status":
            return self.status
        if key == "opslider":
            return f"투명도 · 불투명도 {round(float(self.cfg.get('opacity', 0.97)) * 100)}%\n왼쪽으로 끌수록 투명해집니다"
        if key.startswith("btn:"):
            k = key[4:]
            unit = {"day": "날", "week": "주"}.get(self.view, "달")
            return {"prev": f"이전 {unit}", "next": f"다음 {unit}", "full": "창 모드로" if self.full else "전체 화면",
                    "web": "웹 캘린더 열기"}.get(k) or self.BTN_TIPS.get(k)
        if key.startswith("ev:"):
            i = int(key[3:])
            if i >= len(self._ev_index):
                return None
            ev, d = self._ev_index[i]
            lines = [ev.title, f"{when_text(ev)} · {ev.calendar}"]
            if ev.location:
                lines.append(f"📍 {ev.location}")
            if ev.description:
                desc = [ln.strip() for ln in ev.description.strip().splitlines() if ln.strip()][:3]
                lines += [ln[:60] for ln in desc]
            return "\n".join(lines)
        if key.startswith("day:"):
            d = date.fromisoformat(key[4:])
            evs = sorted(self.events_on(d), key=lambda e: (not e.all_day, e.start_dt))
            if not evs:
                return None
            lines = [self._day_label(d)] + [f"{e.time_label(d)}  {e.title}" for e in evs[:10]]
            if len(evs) > 10:
                lines.append(f"… +{len(evs) - 10}개")
            return "\n".join(lines)
        return None

    def _show_tip(self, key):
        self._tip_job = None
        if key != self._tip_key:
            return
        text = self._tip_text(key)
        if not text:
            return
        x, y = self.root.winfo_pointerx() + 14, self.root.winfo_pointery() + 16
        self._tip = tw = tk.Toplevel(self.root)
        tw.overrideredirect(True)
        tw.attributes("-topmost", True)
        tk.Label(tw, text=text, justify="left", font=self.f_small, bg="#2B2F36", fg="#FFFFFF",
                 padx=self.px(9), pady=self.px(6)).pack()
        tw.update_idletasks()
        sw = self.root.winfo_screenwidth()
        if x + tw.winfo_width() > sw:
            x = sw - tw.winfo_width() - 8
        tw.geometry(f"+{x}+{y}")

    def _hide_tip(self):
        if self._tip_job:
            try:
                self.root.after_cancel(self._tip_job)
            except Exception:
                pass
            self._tip_job = None
        if self._tip is not None:
            try:
                self._tip.destroy()
            except Exception:
                pass
            self._tip = None
        self._tip_key = None

    def _on_wheel(self, e):
        self._hide_tip()
        up = e.delta > 0
        if "opslider" in self._tags_at():
            self.set_opacity(float(self.cfg.get("opacity", 0.97)) + (0.05 if up else -0.05))
        elif self.view in ("day", "week"):
            tl = getattr(self, "_tl", None)
            if tl and tl["scroll"]:
                self._tl_scroll = (self._tl_scroll or 0) + (-1 if up else 1)
                self.render()
            else:
                self.nav(-1 if up else 1)
        elif self.eff_layout == "agenda":
            step = -2 if up else 2
            self.agenda_offset = max(0, min(self.agenda_offset + step, getattr(self, "_agenda_rows", 0) - 1))
            self.render()
        else:
            self.shift_month(-1 if up else 1)

    # ---------------- 날짜 이동 ----------------
    def _select(self, d: date):
        self.selected = d
        if (d.year, d.month) != (self.view_year, self.view_month):
            self.view_year, self.view_month = d.year, d.month
            self._ensure_range()
        self.render()

    def shift_month(self, n: int):
        m = self.view_month - 1 + n
        self.view_year += m // 12
        self.view_month = m % 12 + 1
        last = pycal.monthrange(self.view_year, self.view_month)[1]
        if (self.selected.year, self.selected.month) != (self.view_year, self.view_month):
            self.selected = date(self.view_year, self.view_month, min(self.selected.day, last))
            if (self.today.year, self.today.month) == (self.view_year, self.view_month):
                self.selected = self.today
        self.render()
        self._ensure_range()

    def go_today(self):
        self.today = date.today()
        self.view_year, self.view_month = self.today.year, self.today.month
        self.selected = self.today
        self.agenda_offset = 0
        self.page_offset = 0
        self.render()
        self._ensure_range()
        self._blink_today()

    def _blink_today(self, pulses: int = 3, period: float = 0.9):
        """오늘 칸을 천천히 3번 깜빡임 (연두 ↔ 진한 연두, 부드럽게)."""
        from time import monotonic
        if getattr(self, "_blink_job", None):
            try:
                self.root.after_cancel(self._blink_job)
            except Exception:
                pass
        t0 = monotonic()

        def step():
            t = self.theme
            el = monotonic() - t0
            if self.canvas is None:
                return
            done = el >= pulses * period
            v = 0.0 if done else (1 - math.cos(2 * math.pi * el / period)) / 2
            for it, w, h, base in self._blink_items:
                col = mix(base, t["today_hi"], round(v * 16) / 16)
                try:
                    self.canvas.itemconfigure(it, image=self._rimg(w, h, self.R, col))
                except tk.TclError:
                    pass
            if done:
                self._blink_job = None
                return
            self._blink_job = self.root.after(16, step)
        self._blink_job = self.root.after(60, step)

    # ---------------- 색 ----------------
    def cal_color(self, cal: dict) -> str:
        """설정에서 고른 색 > 서비스가 준 색."""
        over = self.cfg.get("calendar_colors") or {}
        return over.get(cal.get("url")) or cal.get("color") or PALETTE[0]

    def _apply_colors(self):
        cmap = {c["url"]: self.cal_color(c) for c in self.cal_info}
        for e in self.events:
            if e.cal_url in cmap:
                e.color = cmap[e.cal_url]

    def recolor(self):
        self._apply_colors()
        self._save_cache()
        self.events_changed()

    def _popup_menu(self, e):
        self._hide_tip()
        try:
            self.menu.tk_popup(e.x_root, e.y_root)
        finally:
            self.menu.grab_release()

    def _toggle_topmost(self):
        self.cfg["topmost"] = bool(self.var_top.get())
        self.root.attributes("-topmost", self.cfg["topmost"])
        self._save_cfg()

    def _tick(self):
        if date.today() != self.today:
            self.today = date.today()
            self.render()
            if self.bubble:
                self.bubble.draw()
        self.root.after(60_000, self._tick)

    def _schedule_auto_refresh(self):
        minutes = max(1, int(self.cfg.get("refresh_minutes") or 10))
        self.root.after(minutes * 60_000, self._auto_refresh)

    def _auto_refresh(self):
        self.refresh()
        self._schedule_auto_refresh()

    def _save_cfg(self):
        try:
            save_config(self.cfg)
        except Exception as e:
            log_error(f"config save: {e}")

    # ---------------- 동기화 ----------------
    def _wanted_range(self) -> tuple[date, date]:
        s, e = self.grid_range()
        today = date.today()
        return min(s, today), max(e, today + timedelta(days=32))

    def _ensure_range(self):
        s, e = self._wanted_range()
        if not self.fetched_range or s < self.fetched_range[0] or e > self.fetched_range[1]:
            self.refresh()

    def account_of(self, item) -> dict | None:
        """캘린더(dict) 또는 일정(Event)이 속한 계정."""
        aid = item.get("account") if isinstance(item, dict) else getattr(item, "account", "")
        accts = self.cfg.get("accounts") or []
        a = next((x for x in accts if x.get("id") == aid), None)
        if a is None and not aid and len(accts) == 1:
            a = accts[0]
        return a

    def refresh(self):
        if self.fetching:
            return
        start, end = self._wanted_range()
        # 오늘 기준 다가오는 일정도 항상 포함
        end = max(end, date.today() + timedelta(days=15))
        start = min(start, date.today())
        self.fetching = True
        self._render_status()
        accounts = [dict(a) for a in (self.cfg.get("accounts") or [])]
        blocked = set(self.auth_blocked)
        hidden = set(self.cfg.get("hidden_calendars", []))
        colors = dict(self.cfg.get("calendar_colors", {}))

        def work():
            try:
                if self.demo:
                    evs, cals = demo_events(start, end)
                    self.q.put(("events", (evs, cals, (start, end), {}, {})))
                    return
                if not accounts:
                    self.q.put(("error", "설정에서 캘린더 계정을 추가하세요."))
                    return
                all_evs, all_cals, errors, ok = [], [], {}, {}
                for acct in accounts:
                    label = account_label(acct)
                    if acct["id"] in blocked:
                        errors[acct["id"]] = "로그인 실패 - 설정에서 확인 후 새로고침하세요."
                        continue
                    prov = None
                    try:
                        prov = make_provider(acct)
                        if prov is None:
                            errors[acct["id"]] = "로그인 정보 없음 - 설정에서 다시 연결하세요."
                            continue
                        evs, cals = prov.fetch_events(start, end, hidden, colors)
                    except Exception as ex:
                        trace = "\n  ".join(getattr(prov, "trace", []) or [])
                        log_error(f"fetch [{label}]: {ex}\n  {trace}\n{dav_body(ex)}{traceback.format_exc()}")
                        errors[acct["id"]] = friendly_error(ex)
                        if is_auth_error(ex):
                            self.q.put(("authfail", acct["id"]))
                        continue
                    for e in evs:
                        e.account = acct["id"]
                    for c in cals:
                        c.update(account=acct["id"], account_label=label)
                        c.setdefault("writable", True)
                    all_evs += evs
                    all_cals += cals
                    ok[acct["id"]] = len(cals)
                all_evs.sort(key=lambda e: (e.start_dt, not e.all_day))
                self.q.put(("events", (all_evs, all_cals, (start, end), errors, ok)))
            except Exception as ex:
                log_error("fetch: " + traceback.format_exc())
                self.q.put(("error", friendly_error(ex)))

        threading.Thread(target=work, daemon=True).start()

    def events_changed(self):
        self.render()
        DayWindow.redraw_open()

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "events":
                    evs, cals, rng, errors, ok = payload
                    try:
                        self._check_changes(evs, cals, rng, ok)
                    except Exception:
                        log_error("notify: " + traceback.format_exc())
                    if errors:  # 실패한 계정은 이전에 받아 둔 일정을 그대로 보여 줌
                        failed = set(errors)
                        evs = evs + [e for e in self.events if e.account in failed]
                        cals = cals + [c for c in self.cal_info if c.get("account") in failed]
                        evs.sort(key=lambda e: (e.start_dt, not e.all_day))
                    self.events, self.cal_info, self.fetched_range = evs, cals, rng
                    self.fetching = False
                    accts = {a["id"]: a for a in self.cfg.get("accounts") or []}
                    self.acct_status = {aid: f"✓ 캘린더 {n}개" for aid, n in ok.items()}
                    self.acct_status.update({aid: "⚠ " + m for aid, m in errors.items()})
                    if errors:
                        self.status = "⚠ " + " / ".join(
                            f"{account_label(accts[a]) if a in accts else a}: {m}" for a, m in errors.items())
                    else:
                        self.status = f"동기화 {datetime.now():%H:%M}" + (" · 데모" if self.demo else "")
                    self._save_cache()
                    self.events_changed()
                    dlg = self._settings_dlg
                    if dlg is not None and dlg.alive():
                        dlg.fill_accounts()
                        dlg.fill_calendars(self.cal_info)
                elif kind == "authfail":
                    self.auth_blocked.add(payload)
                elif kind == "error":
                    self.fetching = False
                    self.status = "⚠ " + payload
                    self._render_status()
                elif kind == "call":
                    payload()
        except queue.Empty:
            pass
        self.root.after(200, self._poll_queue)

    # ---------------- 변경 알림 ----------------
    def _snap(self, evs, rng, accts) -> dict:
        accts = set(accts)
        return dict(rng=rng, accts=accts, hidden=set(self.cfg.get("hidden_calendars", [])),
                    evs=[e for e in evs if e.account in accts])

    @staticmethod
    def diff_events(old: dict, new: dict) -> list[tuple[str, Event, Event | None]]:
        """두 동기화 결과 비교 → [(add|change|delete, 일정, 이전 일정)]. 양쪽이 모두 받아 온 계정·기간만 비교."""
        common = old["accts"] & new["accts"]
        lo, hi = max(old["rng"][0], new["rng"][0]), min(old["rng"][1], new["rng"][1])
        if not common or lo >= hi:
            return []
        skip = old["hidden"] | new["hidden"]

        def groups(snap):
            g: dict = {}
            for e in snap["evs"]:
                if e.account not in common or e.cal_url in skip:
                    continue
                if not any(lo <= d < hi for d in e.days()):
                    continue
                g.setdefault((e.cal_url, e.uid or e.title), []).append(e)
            return g

        def sig(e):
            return (e.title, e.start, e.end, e.all_day, e.location)
        go, gn = groups(old), groups(new)
        out = []
        for k in set(go) | set(gn):
            o, n = go.get(k, []), gn.get(k, [])
            if not o:
                out.append(("add", min(n, key=lambda e: e.start), None))
            elif not n:
                out.append(("delete", min(o, key=lambda e: e.start), None))
            else:
                so, sn = {sig(e) for e in o}, {sig(e) for e in n}
                if so != sn:
                    new_ = [e for e in n if sig(e) not in so] or n
                    old_ = [e for e in o if sig(e) not in sn] or o
                    out.append(("change", min(new_, key=lambda e: e.start), min(old_, key=lambda e: e.start)))
        floor = datetime.combine(date.today(), time.min)
        out = [c for c in out if c[1].end_dt >= floor]  # 이미 지난 일정은 알리지 않음
        out.sort(key=lambda c: c[1].start)
        return out

    def _check_changes(self, evs, cals, rng, ok):
        accts = set(ok)
        if self.demo:
            accts = {e.account for e in evs} | {c.get("account") for c in cals}
        new = self._snap(evs, rng, accts)
        old, self._nbase = self._nbase, new
        if old is None or not self.cfg.get("notify", True):
            return  # 실행 후 첫 동기화는 기준만 잡음
        changes = self.diff_events(old, new)
        kinds = self.cfg.get("notify_kinds") or {}
        off_acc = set(self.cfg.get("notify_off_accounts") or [])
        off_cal = set(self.cfg.get("notify_off_cals") or [])
        keep = []
        for kind, ev, prev in changes:
            if kind == "add" and (ev.cal_url, ev.title) in self._own_adds:
                self._own_adds.discard((ev.cal_url, ev.title))  # 위젯에서 직접 추가한 일정
                continue
            if kind in ("change", "delete") and (ev.cal_url, ev.uid or ev.title) in self._own_edits:
                self._own_edits.discard((ev.cal_url, ev.uid or ev.title))  # 위젯에서 직접 고친 일정
                continue
            if not kinds.get(kind, True) or ev.account in off_acc or ev.cal_url in off_cal:
                continue
            keep.append((kind, ev, prev))
        if keep and not self.notify_muted():
            self.notify_changes(keep)

    def notify_muted(self) -> bool:
        until = self.cfg.get("notify_mute_until")
        if not until:
            return False
        try:
            if datetime.now() < datetime.fromisoformat(until):
                return True
        except Exception:
            pass
        self.cfg["notify_mute_until"] = None
        return False

    def mute_notify(self, hours: float | None = None, today: bool = False):
        if today:
            until = datetime.combine(date.today() + timedelta(days=1), time.min)
        else:
            until = datetime.now() + timedelta(hours=hours or 1)
        self.cfg["notify_mute_until"] = until.isoformat(timespec="minutes")
        self._save_cfg()
        self._notify_ui_changed()

    def unmute_notify(self):
        self.cfg["notify_mute_until"] = None
        self._save_cfg()
        self._notify_ui_changed()

    def set_notify(self, on: bool):
        self.cfg["notify"] = bool(on)
        self._save_cfg()
        self._notify_ui_changed()

    def mute_calendar(self, cal_url: str):
        off = list(self.cfg.get("notify_off_cals") or [])
        if cal_url not in off:
            off.append(cal_url)
        self.cfg["notify_off_cals"] = off
        self._save_cfg()
        self._notify_ui_changed()

    def _notify_ui_changed(self):
        try:
            self.var_notify.set(bool(self.cfg.get("notify", True)))
        except Exception:
            pass
        if self.tray is not None:
            try:
                self.tray.update_menu()
            except Exception:
                pass
        dlg = self._settings_dlg
        if dlg is not None and dlg.alive() and dlg.page == "notify":
            dlg.build()

    def notify_changes(self, changes, test=False):
        if self.cfg.get("notify_sound", True):
            try:
                if IS_WIN:
                    import winsound
                    winsound.MessageBeep(0x40)
                else:
                    self.root.bell()
            except Exception:
                pass
        if self.cfg.get("notify_style", "toast") == "windows" and self.tray is not None \
                and getattr(self.tray, "HAS_NOTIFICATION", False):
            lines = [f"{CHANGE_KIND[k][0]} · {change_when(e)} {e.title}" for k, e, _ in changes[:4]]
            if len(changes) > 4:
                lines.append(f"외 {len(changes) - 4}건")
            try:
                self.tray.notify("\n".join(lines)[:250], f"캘린더 변경 {len(changes)}건" + (" (테스트)" if test else ""))
                return
            except Exception as ex:
                log_error(f"tray notify: {ex}")
        NotifyToast.show(self, changes, test)

    # ---------------- 계정 ----------------
    def account_saved(self, new: dict, secret: str, cals: list[dict], old: dict | None):
        old_key = (old.get("secret_key") or old["id"]) if old else None
        new["secret_key"] = new["id"]
        set_secret(new, secret)  # 먼저 비밀번호/토큰 저장 (실패하면 아무것도 바꾸지 않음)
        if old_key and old_key != new["secret_key"]:
            delete_secret(dict(old))
        accts = self.cfg.setdefault("accounts", [])
        if accts is None:
            accts = self.cfg["accounts"] = []
        i = next((k for k, a in enumerate(accts) if a["id"] == new["id"]), None)
        if i is None:
            accts.append(new)
        else:
            accts[i] = new
        self._save_cfg()
        self.auth_blocked.discard(new["id"])
        self.cal_info = [c for c in self.cal_info if c.get("account") != new["id"]] + cals
        self.acct_status[new["id"]] = f"✓ 캘린더 {len(cals)}개"
        dlg = self._settings_dlg
        if dlg is not None and dlg.alive():
            dlg.fill_accounts()
            dlg.fill_calendars(self.cal_info)
        self.fetched_range = None
        self.refresh()

    def remove_account(self, acct: dict):
        delete_secret(acct)
        self.cfg["accounts"] = [a for a in self.cfg.get("accounts") or [] if a["id"] != acct["id"]]
        self._save_cfg()
        self.events = [e for e in self.events if e.account != acct["id"]]
        self.cal_info = [c for c in self.cal_info if c.get("account") != acct["id"]]
        self.acct_status.pop(acct["id"], None)
        dlg = self._settings_dlg
        if dlg is not None and dlg.alive():
            dlg.fill_accounts()
            dlg.fill_calendars(self.cal_info)
        self._save_cache()
        self.events_changed()

    def _save_cache(self):
        if self.demo:
            return
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(CACHE_PATH, "w", encoding="utf-8") as f:
                json.dump(dict(events=[asdict(e) for e in self.events], calendars=self.cal_info,
                               range=[d.isoformat() for d in self.fetched_range]), f, ensure_ascii=False)
        except Exception as e:
            log_error(f"cache save: {e}")

    def _load_cache(self):
        if self.demo:
            return
        try:
            with open(CACHE_PATH, encoding="utf-8") as f:
                data = json.load(f)
            self.events = [Event(**e) for e in data.get("events", [])]
            self.cal_info = data.get("calendars", [])
            accts = self.cfg.get("accounts") or []
            if len(accts) == 1:  # 예전 버전 캐시 (계정 구분 없음)
                for e in self.events:
                    e.account = e.account or accts[0]["id"]
                for c in self.cal_info:
                    if not c.get("account"):
                        c.update(account=accts[0]["id"], account_label=account_label(accts[0]), writable=True)
            self.status = "저장된 일정 표시 중"
        except Exception:
            pass

    def _mac_setup(self):
        """Mac: Dock 아이콘을 누르면 위젯을 다시 띄우고, ⌘Q 로 종료."""
        try:
            self.root.createcommand("::tk::mac::ReopenApplication", lambda *a: self.q.put(("call", self.show_overlay)))
            self.root.createcommand("::tk::mac::Quit", lambda *a: self.quit())
        except Exception as ex:
            log_error(f"mac setup: {ex}")

    # ---------------- 트레이 ----------------
    def _start_tray(self):
        if IS_MAC:  # Mac 은 Tk 와 메뉴 막대 아이콘을 함께 돌릴 수 없어 Dock 아이콘으로 대신함
            return
        try:
            import pystray
        except Exception:
            return

        def call(fn):
            return lambda icon=None, item=None: self.q.put(("call", fn))

        menu = pystray.Menu(
            pystray.MenuItem("위젯 열기/닫기", call(self.toggle_overlay), default=True),
            pystray.MenuItem("새로고침", call(self.refresh)),
            pystray.MenuItem("일정 추가…", call(self.open_add_event)),
            pystray.MenuItem("변경 알림 받기", call(lambda: self.set_notify(not self.cfg.get("notify", True))),
                             checked=lambda item: bool(self.cfg.get("notify", True))),
            pystray.MenuItem("설정…", call(self.open_settings)),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("종료", call(self.quit)),
        )
        try:
            self.tray = pystray.Icon(APP_NAME, make_icon_image(), APP_TITLE, menu)
            self.tray.run_detached()
        except Exception as e:
            log_error(f"tray: {e}")
            self.tray = None

    # ---------------- 최소화 / 오버레이 ----------------
    def _visible(self) -> bool:
        return self.root.state() != "withdrawn"

    def minimize(self):
        """위젯을 숨기고 플로팅 버튼(또는 트레이)만 남김."""
        if self.bubble is None and self.tray is None and not IS_MAC:  # Mac 은 Dock 아이콘으로 다시 띄움
            messagebox.showinfo(APP_TITLE, "플로팅 버튼을 켜야 최소화할 수 있습니다.", parent=self.root)
            return
        self._hide_tip()
        self.overlay = False
        self._was_visible = False
        self.root.attributes("-topmost", bool(self.cfg.get("topmost")))
        self.root.withdraw()
        if self.bubble:
            self.bubble.draw()

    hide = minimize

    def show_overlay(self):
        """다른 앱/사이트 위에 위젯을 띄움."""
        self._was_visible = self._visible() and not self.overlay
        self.root.deiconify()
        self.root.attributes("-topmost", True)
        self.root.lift()
        try:
            self.root.focus_force()
        except Exception:
            pass
        self.overlay = True
        if self.bubble:
            self.bubble.draw()
        self._ensure_range()

    def hide_overlay(self):
        self._hide_tip()
        self.overlay = False
        self.root.attributes("-topmost", bool(self.cfg.get("topmost")))
        if self._was_visible:
            self.root.lower()          # 원래처럼 바탕화면 위젯 자리로
        else:
            self.root.withdraw()
        if self.bubble:
            self.bubble.draw()

    def toggle_overlay(self):
        if self.overlay and self._visible():
            self.hide_overlay()
        else:
            self.show_overlay()

    toggle_visible = toggle_overlay

    def _toggle_bubble(self):
        self.cfg["bubble"] = bool(self.var_bubble.get())
        self._save_cfg()
        self._apply_bubble()

    def _apply_bubble(self):
        want = bool(self.cfg.get("bubble", True))
        if want and self.bubble is None:
            self.bubble = FloatingButton(self)
        elif not want and self.bubble is not None:
            self.bubble.destroy()
            self.bubble = None
            if not self._visible():
                self.root.deiconify()
        if hasattr(self, "var_bubble"):
            self.var_bubble.set(want)

    def quit(self):
        try:
            if self.tray:
                self.tray.stop()
        except Exception:
            pass
        self.root.destroy()

    # ---------------- 대화상자 ----------------
    def open_settings(self):
        SettingsDialog(self)

    def open_add_event(self, d: date | None = None, at: time | None = None):
        if not self.demo and not self.cal_info:
            messagebox.showinfo(APP_TITLE, "먼저 설정에서 캘린더 계정을 연결하세요.", parent=self.root)
            return
        AddEventDialog(self, d or self.selected, at)

    def apply_settings(self, restart_ui=False):
        self.auth_blocked.clear()
        self.var_click.set(self.cfg.get("day_click", "bottom"))
        self._apply_bubble()
        self.root.attributes("-alpha", float(self.cfg.get("opacity", 0.95)))
        self.root.attributes("-topmost", bool(self.cfg.get("topmost")))
        self.var_top.set(bool(self.cfg.get("topmost")))
        self._save_cfg()
        if restart_ui:
            self._rebuild()
        self.fetched_range = None
        self.refresh()

    def run(self):
        try:
            self.root.mainloop()
        finally:
            try:
                if self.tray:
                    self.tray.stop()
            except Exception:
                pass


def is_auth_error(ex: Exception) -> bool:
    s = f"{type(ex).__name__}: {ex}".lower()
    return "401" in s or "unauthorized" in s or "authorizationerror" in s


def dav_body(ex: Exception) -> str:
    """서버 오류 응답 본문 일부 (HTML 태그 제거) - 진단용 로그."""
    body = getattr(ex, "body", b"") or b""
    if not body:
        return ""
    import re
    txt = body.decode("utf-8", "replace")
    txt = re.sub(r"(?s)<(style|script).*?</\1>", " ", txt)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    return "  response: " + txt[:400] + "\n"


def friendly_error(ex: Exception) -> str:
    s = f"{type(ex).__name__}: {ex}"
    low = s.lower()
    if is_auth_error(ex):
        if "google" in str(getattr(ex, "url", "")).lower():
            return "Google 로그인 만료 - 설정에서 다시 로그인하세요."
        return "로그인 실패 - 아이디/비밀번호를 확인하세요."
    status = getattr(ex, "status", 0)
    body = getattr(ex, "body", b"") or b""
    if status == 403 and (b"SERVICE_DISABLED" in body or b"accessNotConfigured" in body):
        return "Google Cloud 에서 Google Calendar API 를 '사용'으로 켜세요."
    if status >= 500:
        return f"서버 오류(HTTP {status}) - 잠시 후 다시 시도하세요."
    if status:
        return f"서버 응답 오류(HTTP {status})"
    if "connection" in low or "timeout" in low or "resolve" in low or "max retries" in low:
        return "네트워크 연결을 확인하세요."
    return s[:60]


# ----------------------------------------------------------------------------
# 작은 위젯들
# ----------------------------------------------------------------------------
MAC_FONT = "AppleSDGothicNeo.ttc"


def _font_file(*names) -> str | None:
    if IS_MAC:
        dirs = [os.path.expanduser("~/Library/Fonts"), "/Library/Fonts", "/System/Library/Fonts",
                "/System/Library/Fonts/Supplemental"]
        names = names + (MAC_FONT,)
    else:
        dirs = [os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
                os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts")]
    for n in names:
        for dd in dirs:
            p = os.path.join(dd, n)
            if os.path.exists(p):
                return p
    return None


def update_layered(hwnd: int, im, alpha: int = 255) -> None:
    """RGBA 이미지를 창 모양 그대로 표시 (UpdateLayeredWindow, 픽셀마다 투명도)."""
    from ctypes import wintypes
    from PIL import Image, ImageChops
    w, h = im.size
    r, g, b, a = im.split()
    data = Image.merge("RGBA", (ImageChops.multiply(b, a), ImageChops.multiply(g, a),
                                ImageChops.multiply(r, a), a)).tobytes()  # BGRA, 미리 곱한 알파

    class BIH(ctypes.Structure):
        _fields_ = [("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
                    ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
                    ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
                    ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD)]

    class BLEND(ctypes.Structure):
        _fields_ = [("BlendOp", ctypes.c_ubyte), ("BlendFlags", ctypes.c_ubyte),
                    ("SourceConstantAlpha", ctypes.c_ubyte), ("AlphaFormat", ctypes.c_ubyte)]

    u32, g32 = ctypes.windll.user32, ctypes.windll.gdi32
    vp = ctypes.c_void_p
    u32.GetDC.restype = vp
    u32.GetDC.argtypes = [vp]
    u32.ReleaseDC.argtypes = [vp, vp]
    g32.CreateCompatibleDC.restype = vp
    g32.CreateCompatibleDC.argtypes = [vp]
    g32.CreateDIBSection.restype = vp
    g32.CreateDIBSection.argtypes = [vp, vp, ctypes.c_uint, ctypes.POINTER(vp), vp, wintypes.DWORD]
    g32.SelectObject.restype = vp
    g32.SelectObject.argtypes = [vp, vp]
    g32.DeleteObject.argtypes = [vp]
    g32.DeleteDC.argtypes = [vp]
    u32.UpdateLayeredWindow.argtypes = [vp, vp, vp, vp, vp, vp, wintypes.DWORD, vp, wintypes.DWORD]
    bih = BIH(ctypes.sizeof(BIH), w, -h, 1, 32, 0, 0, 0, 0, 0, 0)
    screen = u32.GetDC(None)
    mem = g32.CreateCompatibleDC(screen)
    bits = vp()
    bmp = g32.CreateDIBSection(mem, ctypes.byref(bih), 0, ctypes.byref(bits), None, 0)
    try:
        ctypes.memmove(bits, data, len(data))
        old = g32.SelectObject(mem, bmp)
        size, origin = wintypes.SIZE(w, h), wintypes.POINT(0, 0)
        blend = BLEND(0, 0, alpha, 1)  # AC_SRC_OVER, AC_SRC_ALPHA
        ok = u32.UpdateLayeredWindow(hwnd, screen, None, ctypes.byref(size), mem, ctypes.byref(origin), 0,
                                     ctypes.byref(blend), 2)  # ULW_ALPHA
        g32.SelectObject(mem, old)
        if not ok:
            raise OSError("UpdateLayeredWindow failed")
    finally:
        g32.DeleteObject(bmp)
        g32.DeleteDC(mem)
        u32.ReleaseDC(None, screen)


class FloatingButton:
    """항상 위에 떠 있는 작은 버튼. 누르면 위젯을 다른 창 위에 띄우거나 닫음. 끌어서 이동."""
    KEY = "#010203"  # 투명 처리할 배경색

    def __init__(self, app: "CalendarWidget"):
        self.app = app
        root = app.root
        self.k = ui_scale(root)
        self.size = int(round(50 * self.k))
        self.pad = int(round(8 * self.k))  # 위 · 오른쪽 여백: 종료(✕) 표시 자리
        self.full = self.size + self.pad
        self.hover_close = False
        self._press_close = False
        self.win = w = tk.Toplevel(root)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        self.layered = False  # 픽셀 단위 투명 창을 못 쓰면 예전 방식(투명색)으로
        self.c = tk.Canvas(w, width=self.full, height=self.full, bg=self.KEY, highlightthickness=0, bd=0,
                           cursor="hand2")
        self.c.pack()
        reg, bfam, need_weight = pick_fonts(root)
        self.f_num = tkfont.Font(root=root, family=bfam, size=-int(round(19 * self.k)),
                                 weight="bold" if need_weight else "normal")
        self.f_wd = tkfont.Font(root=root, family=reg, size=-int(round(9.5 * self.k)))
        self.hover = False
        self.c.bind("<ButtonPress-1>", self._press)
        self.c.bind("<B1-Motion>", self._drag)
        self.c.bind("<ButtonRelease-1>", self._release)
        self.c.bind("<Enter>", lambda e: self._set_hover(True))
        self.c.bind("<Leave>", lambda e: self._set_hover(False))
        self.c.bind("<Motion>", self._motion)
        self.c.bind("<Button-3>", self._menu)
        if IS_MAC:
            self.c.bind("<Button-2>", self._menu)
            self.c.bind("<Control-Button-1>", self._menu)
        self.menu = tk.Menu(w, tearoff=0)
        self.menu.add_command(label="위젯 열기/닫기", command=app.toggle_overlay)
        self.menu.add_command(label="새로고침", command=app.manual_refresh)
        self.menu.add_command(label="일정 추가…", command=app.open_add_event)
        self.menu.add_separator()
        self.menu.add_command(label="플로팅 버튼 숨기기", command=self._hide_me)
        self.menu.add_command(label="종료", command=app.quit)
        self._place()
        w.update_idletasks()
        self.mac = False
        self._mac_img = None
        if IS_MAC:
            try:
                w.attributes("-transparent", True)
                w.configure(bg="systemTransparent")
                self.c.configure(bg="systemTransparent")
                self.mac = True
            except Exception as ex_:
                log_error(f"floating mac: {ex_}")
            self.draw()
            return
        self.hwnd = hwnd_of(w)
        set_toolwindow(self.hwnd)
        try:
            u32 = ctypes.windll.user32
            u32.GetWindowLongW.restype = ctypes.c_long
            ex = u32.GetWindowLongW(self.hwnd, -20)
            u32.SetWindowLongW(self.hwnd, -20, ex | 0x80000)  # WS_EX_LAYERED
            self.layered = True
            self.draw()
        except Exception as ex_:
            log_error(f"floating layered: {ex_}")
            self.layered = False
            w.attributes("-alpha", 0.95)
            try:
                w.attributes("-transparentcolor", self.KEY)
            except Exception:
                pass
            self.draw()

    def _place(self):
        cfg = self.app.cfg
        sw, sh = self.win.winfo_screenwidth(), self.win.winfo_screenheight()
        x, y = cfg.get("bubble_x"), cfg.get("bubble_y")
        if x is None or y is None or not (0 <= x < sw - 20 and 0 <= y < sh - 20):
            x, y = sw - self.full - int(16 * self.k), int(sh * 0.55)
        self.win.geometry(f"{self.full}x{self.full}+{x}+{y}")

    def draw(self):
        if self.layered or self.mac:
            try:
                return self._draw_layered()
            except Exception as ex:
                log_error(f"floating draw: {ex}")
        return self._draw_tk()

    def _draw_layered(self):
        """버튼 전체를 4배로 그려 줄인 RGBA 이미지 → 가장자리가 바탕과 매끈하게 섞임."""
        from PIL import Image, ImageDraw, ImageFont
        s, k, F, q = self.size, self.k, self.full, 4
        active = self.app.overlay and self.app._visible()
        fill = "#02A94C" if (self.hover or active) else "#03C75A"
        m, r, oy = 2 * k, 13 * k, self.pad
        im = Image.new("RGBA", (F * q, F * q), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((m * q, (oy + m) * q, (s - m) * q, (oy + s - m) * q), radius=r * q, fill=fill)
        for fx in (0.33, 0.67):
            d.rounded_rectangle(((s * fx - 1.5 * k) * q, (oy + m + 4 * k) * q, (s * fx + 1.5 * k) * q,
                                 (oy + m + 10 * k) * q), radius=1.5 * k * q, fill="white")
        today = date.today()
        fb = _font_file("Paperlogy-7Bold.ttf", "Paperlogy-6SemiBold.ttf", "malgunbd.ttf")
        fr = _font_file("Paperlogy-4Regular.ttf", "malgun.ttf")
        try:
            f_num = ImageFont.truetype(fb, int(19 * k * q)) if fb else ImageFont.load_default()
            f_wd = ImageFont.truetype(fr, int(9.5 * k * q)) if fr else ImageFont.load_default()
        except Exception:
            f_num = f_wd = ImageFont.load_default()
        d.text((s / 2 * q, (oy + s * 0.53) * q), str(today.day), font=f_num, fill="white", anchor="mm")
        d.text((s / 2 * q, (oy + s * 0.80) * q), WEEKDAYS[today.weekday()], font=f_wd, fill="#E6FFEF", anchor="mm")
        if self.hover:  # 종료 버튼
            cx, cy, rr = self._close_xy()
            bw = 1.5 * k
            d.ellipse(((cx - rr) * q, (cy - rr) * q, (cx + rr) * q, (cy + rr) * q), fill="white")
            d.ellipse(((cx - rr + bw) * q, (cy - rr + bw) * q, (cx + rr - bw) * q, (cy + rr - bw) * q),
                      fill="#E5484D" if self.hover_close else "#4A4E55")
            dd, lw = 3.2 * k, max(q, int(1.7 * k * q))
            for (ax, ay), (bx, by) in (((cx - dd, cy - dd), (cx + dd, cy + dd)), ((cx - dd, cy + dd), (cx + dd, cy - dd))):
                d.line((ax * q, ay * q, bx * q, by * q), fill="white", width=lw)
                for px_, py_ in ((ax, ay), (bx, by)):
                    d.ellipse((px_ * q - lw / 2, py_ * q - lw / 2, px_ * q + lw / 2, py_ * q + lw / 2), fill="white")
        elif active:  # 열려 있음 표시
            x0, y0, x1, y1 = s - m - 11 * k, oy + m + 1 * k, s - m - 3 * k, oy + m + 9 * k
            d.ellipse((x0 * q, y0 * q, x1 * q, y1 * q), fill=fill)
            d.ellipse(((x0 + 1.5 * k) * q, (y0 + 1.5 * k) * q, (x1 - 1.5 * k) * q, (y1 - 1.5 * k) * q), fill="white")
        im = im.resize((F, F), Image.LANCZOS)
        if self.mac:
            from PIL import ImageTk
            self._mac_img = ImageTk.PhotoImage(im, master=self.win)
            self.c.delete("all")
            self.c.create_image(0, 0, anchor="nw", image=self._mac_img)
            return
        update_layered(self.hwnd, im, 242)

    def _draw_tk(self):
        c, s, k = self.c, self.size, self.k
        c.delete("all")
        active = self.app.overlay and self.app._visible()
        base = "#03C75A"
        fill = "#02A94C" if (self.hover or active) else base
        m = 2 * k
        r = 13 * k
        oy = self.pad
        pts = [m + r, m, s - m - r, m, s - m, m, s - m, m + r, s - m, s - m - r, s - m, s - m,
               s - m - r, s - m, m + r, s - m, m, s - m, m, s - m - r, m, m + r, m, m]
        pts = [v + (oy if i % 2 else 0) for i, v in enumerate(pts)]
        c.create_polygon(pts, smooth=True, fill=fill, outline="")
        # 달력 고리 모양
        for fx in (0.33, 0.67):
            c.create_rectangle(s * fx - 1.5 * k, oy + m + 4 * k, s * fx + 1.5 * k, oy + m + 10 * k, fill="white",
                               outline="")
        today = date.today()
        c.create_text(s / 2, oy + s * 0.53, text=str(today.day), font=self.f_num, fill="white")
        c.create_text(s / 2, oy + s * 0.80, text=WEEKDAYS[today.weekday()], font=self.f_wd, fill="#E6FFEF")
        if self.hover:  # 종료 버튼
            cx, cy, rr = self._close_xy()
            bg = "#E5484D" if self.hover_close else "#4A4E55"
            c.create_oval(cx - rr, cy - rr, cx + rr, cy + rr, fill=bg, outline="white", width=max(1, int(1.5 * k)))
            dd = 3.2 * k
            for (ax, ay), (bx, by) in (((cx - dd, cy - dd), (cx + dd, cy + dd)), ((cx - dd, cy + dd), (cx + dd, cy - dd))):
                c.create_line(ax, ay, bx, by, fill="white", width=max(1, int(round(1.7 * k))), capstyle="round")
        elif active:  # 열려 있음 표시
            c.create_oval(s - m - 11 * k, oy + m + 1 * k, s - m - 3 * k, oy + m + 9 * k, fill="white", outline=fill,
                          width=max(1, int(1.5 * k)))

    def _close_xy(self):
        k = self.k
        return self.size - 2 * k, self.pad + 2 * k, 9 * k

    def _in_close(self, x, y):
        cx, cy, rr = self._close_xy()
        return self.hover and (x - cx) ** 2 + (y - cy) ** 2 <= (rr + 2 * self.k) ** 2

    def _motion(self, e):
        v = self._in_close(e.x, e.y)
        if v != self.hover_close:
            self.hover_close = v
            self.draw()

    def _set_hover(self, v):
        self.hover = v
        if not v:
            self.hover_close = False
        self.draw()

    def _press(self, e):
        self._press_close = self._in_close(e.x, e.y)
        self._moved = False
        self._sx, self._sy = e.x_root, e.y_root
        self._dx = e.x_root - self.win.winfo_x()
        self._dy = e.y_root - self.win.winfo_y()

    def _drag(self, e):
        if self._press_close:
            return
        if abs(e.x_root - self._sx) + abs(e.y_root - self._sy) > 4:
            self._moved = True
        if self._moved:
            self.win.geometry(f"+{e.x_root - self._dx}+{e.y_root - self._dy}")

    def _release(self, e):
        if self._press_close:
            if self._in_close(e.x, e.y):
                self.app.quit()
            return
        if self._moved:
            self.app.cfg["bubble_x"], self.app.cfg["bubble_y"] = self.win.winfo_x(), self.win.winfo_y()
            self.app._save_cfg()
        else:
            self.app.toggle_overlay()

    def _menu(self, e):
        try:
            self.menu.tk_popup(e.x_root, e.y_root)
        finally:
            self.menu.grab_release()

    def _hide_me(self):
        self.app.var_bubble.set(False)
        self.app._toggle_bubble()

    def destroy(self):
        try:
            self.win.destroy()
        except Exception:
            pass


CHANGE_KIND = {"add": ("새 일정", "#03A04A"), "change": ("변경", "#3E7BFA"), "delete": ("삭제", "#E5484D")}


def change_when(ev: Event) -> str:
    s = ev.start_dt
    wd = WEEKDAYS[s.weekday()]
    if ev.all_day:
        last = ev.days()[-1]
        return f"{s.month}/{s.day}({wd}) 종일" if last == s.date() else f"{s.month}/{s.day}~{last.month}/{last.day}"
    return f"{s.month}/{s.day}({wd}) {s:%H:%M}"


class NotifyToast:
    """화면 오른쪽 아래에 잠깐 뜨는 변경 알림 창."""
    _inst = None

    @classmethod
    def show(cls, app: "CalendarWidget", changes, test=False):
        if cls._inst is not None:
            cls._inst.close()
        cls._inst = cls(app, changes, test)

    def __init__(self, app, changes, test):
        self.app, self.changes = app, changes
        t = app.theme
        px = app.px
        self._job = None
        self.win = w = tk.Toplevel(app.root)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        w.attributes("-alpha", 0.0)
        w.configure(bg=t["bg"])
        W = px(360)
        bg, fg, sub = t["bg"], t["fg"], t["sub"]

        def lab(parent, text, font, color, **kw):
            return tk.Label(parent, text=text, font=font, fg=color, bg=parent["bg"], **kw)
        box = tk.Frame(w, bg=bg, highlightthickness=1, highlightbackground=t["border"])
        box.pack(fill="both", expand=True)
        head = tk.Frame(box, bg=bg)
        head.pack(fill="x", padx=px(14), pady=(px(12), px(6)))
        try:
            from PIL import Image, ImageDraw, ImageTk
            n = px(12)
            im = Image.new("RGBA", (n * 4, n * 4), (0, 0, 0, 0))
            ImageDraw.Draw(im).rounded_rectangle((0, 0, n * 4 - 1, n * 4 - 1), radius=n * 1.2, fill=t["accent"])
            self._mark = ImageTk.PhotoImage(im.resize((n, n), Image.LANCZOS), master=w)
            tk.Label(head, image=self._mark, bg=bg).pack(side="left")
        except Exception:
            pass
        lab(head, "캘린더 변경" + (" · 테스트" if test else ""), app.f_bold, fg).pack(side="left", padx=(px(6), 0))
        lab(head, f"{len(changes)}건", app.f_small, sub).pack(side="left", padx=px(6))
        x = lab(head, "✕", app.f_small, sub, cursor="hand2")
        x.pack(side="right")
        x.bind("<ButtonRelease-1>", lambda e: self.close())
        for kind, ev, prev in changes[:4]:
            row = tk.Frame(box, bg=bg, cursor="hand2")
            row.pack(fill="x", padx=px(14), pady=px(3))
            tk.Label(row, image=app._rimg(max(3, px(4)), px(36), app.R, vivid(ev.color or t["accent"])), bg=bg,
                     bd=0).pack(side="left")
            col = tk.Frame(row, bg=bg)
            col.pack(side="left", fill="x", expand=True, padx=(px(9), 0))
            top = tk.Frame(col, bg=bg)
            top.pack(fill="x")
            name, kc = CHANGE_KIND[kind]
            lab(top, name, app.f_tiny, kc).pack(side="left")
            ttl = app._fit(ev.title, app.f_bold, W - px(110))
            lab(top, ttl, app.f_bold, sub if kind == "delete" else fg).pack(side="left", padx=(px(6), 0))
            when = change_when(ev)
            if kind == "change" and prev is not None:
                pw = change_when(prev)
                if pw != when:
                    when = f"{pw} → {when}"
                elif prev.title != ev.title:
                    when = f"'{app._fit(prev.title, app.f_tiny, px(120))}'에서 제목 변경 · {when}"
            meta = app._fit(f"{when} · {ev.calendar}", app.f_tiny, W - px(60))
            lab(col, meta, app.f_tiny, sub, anchor="w").pack(fill="x")
            for wdg in (row, col, top, *top.winfo_children(), *col.winfo_children()):
                wdg.bind("<ButtonRelease-1>", lambda e, d=ev.start_dt.date(): self.open_day(d))
        if len(changes) > 4:
            lab(box, f"외 {len(changes) - 4}건 더", app.f_tiny, sub, anchor="w").pack(fill="x", padx=px(27))
        tk.Frame(box, bg=t["line"], height=1).pack(fill="x", padx=px(14), pady=(px(8), 0))
        foot = tk.Frame(box, bg=bg)
        foot.pack(fill="x", padx=px(14), pady=(px(6), px(10)))
        off = lab(foot, "알림 끄기 ▾", app.f_tiny, sub, cursor="hand2")
        off.pack(side="left")
        off.bind("<ButtonRelease-1>", lambda e: self.menu(off))
        st = lab(foot, "알림 설정", app.f_tiny, t["accent"], cursor="hand2")
        st.pack(side="right")
        st.bind("<ButtonRelease-1>", lambda e: (self.close(), SettingsDialog(app, "notify")))

        w.update_idletasks()
        h = w.winfo_reqheight()
        wx, wy, ww, wh = app._work_area()
        w.geometry(f"{W}x{h}+{wx + ww - W - px(16)}+{wy + wh - h - px(16)}")
        try:
            hwnd = ctypes.windll.user32.GetParent(w.winfo_id())
            set_toolwindow(hwnd)
            set_rounded_corners(hwnd)
        except Exception:
            pass
        w.bind("<Enter>", lambda e: self._cancel())
        w.bind("<Leave>", lambda e: self._arm(4000))
        self._fade(0.0)
        self._arm(10000)

    def alive(self) -> bool:
        try:
            return bool(self.win.winfo_exists())
        except Exception:
            return False

    def _fade(self, a, target=1.0, step=0.12, then=None):
        if not self.alive():
            return
        a = min(target, a + step) if step > 0 else max(target, a + step)
        self.win.attributes("-alpha", a)
        if a != target:
            self.win.after(16, lambda: self._fade(a, target, step, then))
        elif then:
            then()

    def _cancel(self):
        if self._job:
            try:
                self.win.after_cancel(self._job)
            except Exception:
                pass
            self._job = None

    def _arm(self, ms):
        self._cancel()
        if self.alive():
            self._job = self.win.after(ms, self.fade_out)

    def fade_out(self):
        self._job = None
        if self.alive():
            self._fade(float(self.win.attributes("-alpha")), 0.0, -0.1, self.close)

    def open_day(self, d):
        self.close()
        app = self.app
        app._select(d)
        DayWindow.open(app, d)

    def menu(self, anchor):
        app = self.app
        self._cancel()
        m = tk.Menu(self.win, tearoff=0)
        m.add_command(label="1시간 동안 끄기", command=lambda: (app.mute_notify(1), self.close()))
        m.add_command(label="오늘은 그만 받기", command=lambda: (app.mute_notify(today=True), self.close()))
        cals = {ev.cal_url: ev.calendar for _, ev, _ in self.changes}
        for url, name in list(cals.items())[:3]:
            m.add_command(label=f"'{name}' 캘린더 알림 끄기", command=lambda u=url: (app.mute_calendar(u), self.close()))
        m.add_separator()
        m.add_command(label="변경 알림 모두 끄기", command=lambda: (app.set_notify(False), self.close()))
        m.tk_popup(anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height())

    def close(self):
        self._cancel()
        try:
            self.win.destroy()
        except Exception:
            pass
        if NotifyToast._inst is self:
            NotifyToast._inst = None


class Tooltip:
    def __init__(self, widget, text, theme):
        self.widget, self.text, self.theme, self.tip = widget, text, theme, None
        widget.bind("<Enter>", self.show, add="+")
        widget.bind("<Leave>", self.hide, add="+")

    def show(self, _e=None):
        if self.tip:
            return
        x = self.widget.winfo_rootx() + 10
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 2
        self.tip = tw = tk.Toplevel(self.widget)
        tw.overrideredirect(True)
        tw.attributes("-topmost", True)
        tk.Label(tw, text=self.text, justify="left", font=("맑은 고딕", 8),
                 bg="#333740", fg="#FFFFFF", padx=8, pady=5).pack()
        tw.geometry(f"+{x}+{y}")

    def hide(self, _e=None):
        if self.tip:
            self.tip.destroy()
            self.tip = None


class RoundBtn(tk.Canvas):
    """모서리가 둥근 버튼 (위젯과 같은 곡률, 안티앨리어싱 이미지)."""

    def __init__(self, parent, app, text="", cmd=None, *, font, fg, fill, hover=None, outline=None, icon=None,
                 width=None, height=None, padx=12, pady=6, stack=False, anchor="center", r=None):
        k = ui_scale(app.root)
        self.px = lambda v: int(round(v * k))
        self.app, self.text, self.cmd, self.fnt, self.fg = app, text, cmd, font, fg
        self.fill, self.hover, self.outline, self.icon = fill, hover, outline, icon
        self.stack, self.anchor, self.padx = stack, anchor, padx
        f = tkfont.Font(root=parent, font=font)
        self.tw, self.th = f.measure(text), f.metrics("linespace")
        iw = icon.width() if icon is not None else 0
        self.iw = iw
        if stack:
            nw, nh = max(self.tw, iw) + 2 * self.px(padx), iw + self.px(8) + self.th + 2 * self.px(pady)
        else:
            nw = self.tw + (iw + self.px(6) if icon is not None else 0) + 2 * self.px(padx)
            nh = max(self.th, iw) + 2 * self.px(pady)
        self.r = self.px(RADIUS) if r is None else r
        super().__init__(parent, width=width or nw, height=height or nh, bg=parent["bg"], highlightthickness=0,
                         bd=0, cursor="hand2")
        self._hov = False
        self.bind("<Configure>", lambda e: self.draw())
        self.bind("<Enter>", lambda e: self._set(True))
        self.bind("<Leave>", lambda e: self._set(False))
        self.bind("<ButtonRelease-1>", self._click)
        self.draw()

    enabled = True

    def set_enabled(self, v: bool):
        self.enabled = bool(v)
        self.configure(cursor="hand2" if v else "arrow")
        self.draw()

    def set_text(self, text, icon=None):
        self.text = text
        self.tw = tkfont.Font(root=self, font=self.fnt).measure(text)
        if icon is not None:
            self.icon, self.iw = icon, icon.width()
        self.draw()

    def _set(self, v):
        self._hov = v
        self.draw()

    def _click(self, e):
        if self.cmd and self.enabled and 0 <= e.x < self.winfo_width() and 0 <= e.y < self.winfo_height():
            self.cmd()

    def draw(self):
        W, H = self.winfo_width(), self.winfo_height()
        if W <= 1:
            W, H = int(self["width"]), int(self["height"])
        self.delete("all")
        fill = self.hover if (self._hov and self.hover and self.enabled) else self.fill
        fg = self.fg
        if not self.enabled:
            fill = mix(fill, self["bg"], 0.45) if fill else fill
            fg = mix(fg, self["bg"], 0.35)
        if fill or self.outline:  # fill=None 이면 평소엔 투명, 마우스를 올리면 배경
            self.create_image(0, 0, anchor="nw", image=self.app._rimg(W, H, self.r, fill, self.outline, 1.0))
        gap = self.px(6)
        if self.stack:
            top = (H - (self.iw + self.px(8) + self.th)) / 2
            self.create_image(W / 2, top + self.iw / 2, image=self.icon)
            self.create_text(W / 2, top + self.iw + self.px(8) + self.th / 2, text=self.text, font=self.fnt,
                             fill=fg)
            return
        total = self.tw + (self.iw + gap if self.icon is not None else 0)
        x = self.px(self.padx) if self.anchor == "w" else (W - total) / 2
        if self.icon is not None:
            self.create_image(x + self.iw / 2, H / 2, image=self.icon)
            x += self.iw + gap
        self.create_text(x, H / 2, anchor="w", text=self.text, font=self.fnt, fill=fg)


class SettingsDialog:
    """대시보드형 설정 창: 왼쪽 메뉴 + 오른쪽 카드. 바꾸는 즉시 위젯에 반영됨."""
    PAGES = [("account", "계정", "user"), ("general", "일반", "sliders"), ("look", "모양", "palette"),
             ("notify", "알림", "bell"), ("widget", "위젯", "widget"), ("info", "정보", "info")]
    TILES = [("naver", "네이버", "naver", None),
             ("google", "Google", "google", None),
             ("icloud", "iCloud", "caldav", dict(name="iCloud", server="https://caldav.icloud.com/")),
             ("outlook", "Outlook", "ics", dict(name="Outlook")),
             ("caldav", "CalDAV", "caldav", dict(name="CalDAV", server="")),
             ("ics", "URL 구독", "ics", dict(name="구독 캘린더"))]
    LAY_SHORT = {"standard": "기본", "mini": "미니", "month": "큰 달력", "agenda": "일정 목록"}

    def __init__(self, app: CalendarWidget, page: str = "account"):
        self.app = app
        old = getattr(app, "_settings_dlg", None)
        if old is not None and old.alive():
            old.win.deiconify()
            old.win.lift()
            old.show_page(page) if page != "account" else None
            return
        app._settings_dlg = self
        self.page = page
        self.open_ids: set[str] = set()
        self.nick_vars: dict[str, tk.StringVar] = {}
        self.hidden_changed = False
        self._imgs: dict = {}
        self.op_scale = None
        self.k = ui_scale(app.root)
        self.win = w = tk.Toplevel(app.root)
        w.title(f"{APP_TITLE} - 설정")
        style_titlebar(w, app.is_dark())
        w.resizable(False, False)
        w.attributes("-topmost", True)
        self.WW, self.WH = self.px(860), self.px(620)
        w.geometry(f"{self.WW}x{self.WH}")
        w.protocol("WM_DELETE_WINDOW", self.done)
        w.bind("<Escape>", lambda e: self.done())
        w.bind("<MouseWheel>", self._wheel)
        self.build()
        center(w, app.root)

    # ---------- 기본 ----------
    def px(self, v) -> int:
        return int(round(v * self.k))

    def alive(self) -> bool:
        try:
            return bool(self.win.winfo_exists())
        except Exception:
            return False

    @property
    def P(self) -> dict:
        if self.app.is_dark():
            return dict(bg="#1F2125", side="#18191C", card="#26292E", card2="#2C2F35", border="#35383E",
                        fg="#ECEDEE", sub="#8D939C", sel="#2B3A31", hover="#2A2D32", accent="#03C75A",
                        accent_fg="#FFFFFF", danger="#FF6B6E", ok="#3DD68C", off="#4A4F57")
        return dict(bg="#FFFFFF", side="#F5F6F8", card="#F7F8FA", card2="#FFFFFF", border="#E5E7EB",
                    fg="#1E1E1E", sub="#8A8F98", sel="#E3F6EA", hover="#ECEEF1", accent="#03C75A",
                    accent_fg="#FFFFFF", danger="#E5484D", ok="#03A04A", off="#D5D8DC")

    def font(self, size, bold=False):
        a = self.app
        return (a.bold_family if bold else a.font_family, size, "bold" if (bold and a.need_weight) else "normal")

    # ---------- 그림 (안티앨리어싱 PIL 이미지) ----------
    def _img(self, key, draw_fn, w, h):
        k = (key, w, h, self.app.theme_name())
        if k not in self._imgs:
            from PIL import Image, ImageDraw, ImageTk
            s = 4
            im = Image.new("RGBA", (w * s, h * s), (255, 255, 255, 0) if not self.app.is_dark()
                           else (30, 32, 36, 0))
            draw_fn(ImageDraw.Draw(im), s, w * s, h * s)
            self._imgs[k] = ImageTk.PhotoImage(im.resize((w, h), Image.LANCZOS), master=self.win)
        return self._imgs[k]

    @staticmethod
    def _pil_font(size):
        from PIL import ImageFont
        f = _font_file("segoeuib.ttf", "arialbd.ttf", "malgunbd.ttf", "Arial Bold.ttf")
        if f:
            try:
                return ImageFont.truetype(f, size)
            except Exception:
                pass
        return ImageFont.load_default()

    def icon(self, kind: str, size: int):
        bgc = {"naver": "#03C75A", "google": "#FFFFFF", "icloud": "#3693F3", "outlook": "#0F6CBD",
               "caldav": "#6B7280", "ics": "#F08C00"}.get(kind, "#868E96")
        letter = {"naver": "N", "google": "G", "outlook": "O", "ics": "URL"}.get(kind, "")
        fgc = "#4285F4" if kind == "google" else "#FFFFFF"

        def draw(d, s, W, H):
            r = W * 0.26
            d.rounded_rectangle((0, 0, W - 1, H - 1), radius=r, fill=bgc,
                                outline="#DADCE0" if kind == "google" else None, width=max(1, s))
            if kind == "icloud":  # 구름
                cy = H * 0.56
                d.ellipse((W * .20, cy - H * .14, W * .46, cy + H * .12), fill=fgc)
                d.ellipse((W * .34, cy - H * .28, W * .66, cy + H * .04), fill=fgc)
                d.ellipse((W * .54, cy - H * .16, W * .80, cy + H * .10), fill=fgc)
                d.rounded_rectangle((W * .22, cy - H * .04, W * .78, cy + H * .14), radius=H * .09, fill=fgc)
            elif kind == "caldav":  # 달력 모양
                d.rounded_rectangle((W * .24, H * .28, W * .76, H * .76), radius=W * .07, outline=fgc, width=2 * s)
                d.rectangle((W * .24, H * .28, W * .76, H * .40), fill=fgc)
                for x in (W * .37, W * .63):
                    d.line((x, H * .20, x, H * .32), fill=fgc, width=2 * s)
            else:
                f = self._pil_font(int(H * (0.30 if len(letter) > 1 else 0.52)))
                d.text((W / 2, H / 2), letter, font=f, fill=fgc, anchor="mm")
        return self._img(("icon", kind), draw, size, size)

    def dot(self, color: str, size: int, ring: bool = False):
        ringc = self.P["fg"]

        def draw(d, s, W, H):
            if ring:
                d.ellipse((0, 0, W - 1, H - 1), outline=ringc, width=int(1.6 * s))
                m = W * 0.2
                d.ellipse((m, m, W - 1 - m, H - 1 - m), fill=color)
            else:
                d.ellipse((0, 0, W - 1, H - 1), fill=color)
        return self._img(("dot", color, ring), draw, size, size)

    def switch_img(self, on: bool):
        P = self.P

        def draw(d, s, W, H):
            d.rounded_rectangle((0, 0, W - 1, H - 1), radius=H / 2, fill=P["accent"] if on else P["off"])
            m = H * 0.12
            x0 = W - H + m if on else m
            d.ellipse((x0, m, x0 + H - 2 * m, H - m), fill="#FFFFFF")
        return self._img(("sw", on), draw, self.px(38), self.px(22))

    def check_img(self, on: bool):
        P = self.P

        def draw(d, s, W, H):
            if on:
                d.rounded_rectangle((0, 0, W - 1, H - 1), radius=W * .25, fill=P["accent"])
                d.line((W * .24, H * .52, W * .43, H * .70, W * .76, H * .32), fill="#FFFFFF", width=int(2.2 * s),
                       joint="curve")
            else:
                d.rounded_rectangle((s, s, W - 1 - s, H - 1 - s), radius=W * .25, fill=P["card2"],
                                    outline=P["sub"], width=int(1.4 * s))
        return self._img(("chk", on), draw, self.px(18), self.px(18))

    # ---------- 작은 위젯들 ----------
    def lbl(self, parent, text, size=10, bold=False, fg=None, bg=None, **kw):
        return tk.Label(parent, text=text, font=self.font(size, bold), fg=fg or self.P["fg"],
                        bg=bg or parent["bg"], **kw)

    def toggle(self, parent, value: bool, cmd):
        lab = tk.Label(parent, image=self.switch_img(value), bg=parent["bg"], cursor="hand2")
        lab.state = value

        def flip(_e=None):
            lab.state = not lab.state
            lab.configure(image=self.switch_img(lab.state))
            cmd(lab.state)
        lab.bind("<ButtonRelease-1>", flip)
        return lab

    def btn(self, parent, text, cmd, kind="normal", size=10):
        P = self.P
        pbg = parent["bg"]
        if kind == "primary":
            return RoundBtn(parent, self.app, text, cmd, font=self.font(size, True), fg=P["accent_fg"],
                            fill=P["accent"], hover=mix(P["accent"], "#000000", 0.08), padx=16)
        if kind in ("danger", "ghost"):
            return RoundBtn(parent, self.app, text, cmd, font=self.font(size), fg=P["danger"] if kind == "danger"
                            else P["sub"], fill=None, hover=mix(pbg, P["danger"] if kind == "danger" else P["fg"], 0.08))
        return RoundBtn(parent, self.app, text, cmd, font=self.font(size), fg=P["fg"], fill=P["card2"],
                        hover=P["hover"], outline=P["border"])

    def chips(self, parent, options, current, cmd, vertical=False):
        P = self.P
        box = tk.Frame(parent, bg=parent["bg"])
        items = []
        for key, text in options:
            on = key == current
            label = (("●  " if on else "○  ") + text) if vertical else text
            b = RoundBtn(box, self.app, label, (lambda k=key: cmd(k)), font=self.font(10, on),
                         fg=P["ok"] if on else P["fg"], fill=P["sel"] if on else P["card2"],
                         hover=None if on else P["hover"], outline=P["accent"] if on else P["border"],
                         anchor="w" if vertical else "center", pady=5)
            items.append(b)
            if vertical:
                b.pack(fill="x", pady=self.px(2))
            else:
                b.pack(side="left", padx=(0, self.px(6)))
        if vertical and items:
            wmax = max(int(b["width"]) for b in items)
            for b in items:
                b.configure(width=wmax)
        return box

    def _corner_img(self, pos, inner, outer, r):
        def draw(d, s, W, H):
            d.rectangle((0, 0, W, H), fill=outer)
            box = {"nw": (0, 0, 2 * W, 2 * H), "ne": (-W, 0, W, 2 * H),
                   "sw": (0, -H, 2 * W, H), "se": (-W, -H, W, H)}[pos]
            d.ellipse(box, fill=inner)
        return self._img(("corner", pos, inner, outer), draw, r, r)

    def card(self, parent, pady=(0, 10)):
        """모서리가 둥근 카드 (버튼과 같은 곡률)."""
        P = self.P
        c = tk.Frame(parent, bg=P["card"])
        c.pack(fill="x", pady=(self.px(pady[0]), self.px(pady[1])))
        r = self.px(RADIUS)
        for pos, (rx, ry) in {"nw": (0, 0), "ne": (1, 0), "sw": (0, 1), "se": (1, 1)}.items():
            lab = tk.Label(c, image=self._corner_img(pos, P["card"], parent["bg"], r), bd=0, padx=0, pady=0,
                           highlightthickness=0, bg=parent["bg"])
            lab.place(relx=rx, rely=ry, anchor=pos)
            self._corners.append(lab)
        return c

    def _lift_corners(self):
        alive = []
        for w in self._corners:
            try:
                w.lift()
                alive.append(w)
            except tk.TclError:
                pass
        self._corners = alive

    def setting_row(self, parent, title, desc=None, first=False):
        """카드 안 한 줄: 왼쪽 제목·설명, 오른쪽 조작부 (반환된 frame 에 넣음)."""
        P = self.P
        if not first:
            tk.Frame(parent, bg=P["border"], height=1).pack(fill="x", padx=self.px(14))
        row = tk.Frame(parent, bg=P["card"])
        row.pack(fill="x", padx=self.px(16), pady=self.px(11))
        left = tk.Frame(row, bg=P["card"])
        left.pack(side="left", fill="x", expand=True)
        self.lbl(left, title, 10, True, anchor="w").pack(fill="x")
        if desc:
            self.lbl(left, desc, 9, fg=P["sub"], anchor="w", justify="left",
                     wraplength=self.px(330)).pack(fill="x", pady=(self.px(2), 0))
        right = tk.Frame(row, bg=P["card"])
        right.pack(side="right", padx=(self.px(12), 0))
        return right

    def section(self, parent, title, sub=None):
        self.lbl(parent, title, 15, True, anchor="w").pack(fill="x")
        if sub:
            self.lbl(parent, sub, 10, fg=self.P["sub"], anchor="w", justify="left",
                     wraplength=self.px(560)).pack(fill="x", pady=(self.px(3), 0))
        tk.Frame(parent, bg=parent["bg"], height=self.px(16)).pack()

    def subhead(self, parent, text, extra=None):
        row = tk.Frame(parent, bg=parent["bg"])
        row.pack(fill="x", pady=(self.px(6), self.px(8)))
        self.lbl(row, text, 11, True).pack(side="left")
        if extra:
            self.lbl(row, extra, 10, fg=self.P["sub"]).pack(side="left", padx=self.px(6))

    # ---------- 화면 구성 ----------
    def build(self):
        P = self.P
        for ch in self.win.winfo_children():
            ch.destroy()
        self.op_scale = None
        self._corners = []
        self.win.configure(bg=P["bg"])
        top = tk.Frame(self.win, bg=P["bg"], height=self.px(56))
        top.pack(fill="x")
        top.pack_propagate(False)
        back = self.lbl(top, "‹", 20, fg=P["sub"], cursor="hand2", padx=self.px(10))
        back.pack(side="left", padx=(self.px(8), 0))
        back.bind("<ButtonRelease-1>", lambda e: self.done())
        self.lbl(top, "설정", 14, True).pack(side="left")
        self.btn(top, "완료", self.done, "primary").pack(side="right", padx=self.px(18))
        tk.Frame(self.win, bg=P["border"], height=1).pack(fill="x")

        body = tk.Frame(self.win, bg=P["bg"])
        body.pack(fill="both", expand=True)
        side = tk.Frame(body, bg=P["side"], width=self.px(176))
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        tk.Frame(side, bg=P["side"], height=self.px(12)).pack()
        for key, text, ico in self.PAGES:
            on = key == self.page
            icon = self.app._line_icon(ico, P["ok"] if on else P["sub"], self.px(18))
            RoundBtn(side, self.app, text, (lambda k=key: self.show_page(k)), font=self.font(11, on), icon=icon,
                     fg=P["ok"] if on else P["fg"], fill=P["sel"] if on else None,
                     hover=None if on else P["hover"], anchor="w", padx=14, pady=8,
                     width=self.px(156)).pack(padx=self.px(10), pady=self.px(1))
        tk.Frame(body, bg=P["border"], width=1).pack(side="left", fill="y")

        holder = tk.Frame(body, bg=P["bg"])
        holder.pack(side="left", fill="both", expand=True)
        self.cv = tk.Canvas(holder, bg=P["bg"], highlightthickness=0, bd=0)
        self.sb = ttk.Scrollbar(holder, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=self.sb.set)
        self.cv.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.cv, bg=P["bg"])
        self._inner_id = self.cv.create_window(self.px(28), self.px(22), window=self.inner, anchor="nw")
        self.cv.bind("<Configure>", lambda e: (self.cv.itemconfigure(self._inner_id, width=e.width - self.px(56)),
                                               self._sync_scroll()))
        self.inner.bind("<Configure>", lambda e: self._sync_scroll())
        getattr(self, f"page_{self.page}")(self.inner)
        self._lift_corners()

    def show_page(self, key):
        self.page = key
        self.build()
        self.cv.yview_moveto(0)

    def _sync_scroll(self):
        try:
            h = self.inner.winfo_reqheight() + self.px(44)
            self.cv.configure(scrollregion=(0, 0, self.cv.winfo_width(), h))
            if h > self.cv.winfo_height() > 1:
                self.sb.pack(side="right", fill="y")
            else:
                self.sb.pack_forget()
                self.cv.yview_moveto(0)
        except tk.TclError:
            pass

    def _wheel(self, e):
        if self.inner.winfo_reqheight() + self.px(44) > self.cv.winfo_height():
            self.cv.yview_scroll(-1 if e.delta > 0 else 1, "units")

    # ---------- 계정 ----------
    def page_account(self, f):
        P = self.P
        self.section(f, "계정 및 구독", "연결한 캘린더를 한곳에서 관리합니다. 계정마다 별명, 표시할 하위 캘린더와 색을 정할 수 있어요.")
        self.subhead(f, "캘린더 계정 추가")
        grid = tk.Frame(f, bg=P["bg"])
        grid.pack(fill="x")
        for i, (key, name, kind, preset) in enumerate(self.TILES):
            grid.columnconfigure(i, weight=1, uniform="tile")
            tile = RoundBtn(grid, self.app, name, (lambda k=kind, p=preset: AccountDialog(self.app, k, preset=p)),
                            font=self.font(10), fg=P["fg"], fill=P["card"], hover=P["hover"],
                            icon=self.icon(key, self.px(34)), stack=True, pady=14, padx=4)
            tile.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else self.px(6), 0))
        self.lbl(f, "Outlook·URL 구독은 iCal(.ics) 주소로 읽기만 합니다. 일정 추가는 네이버·Google·iCloud·CalDAV 에서 됩니다.",
                 9, fg=P["sub"], anchor="w").pack(fill="x", pady=(self.px(6), 0))
        tk.Frame(f, bg=P["bg"], height=self.px(14)).pack()
        n = len(self.app.cfg.get("accounts") or [])
        self.subhead(f, "연결됨", f"{n}개" if n else None)
        self.acct_box = tk.Frame(f, bg=P["bg"])
        self.acct_box.pack(fill="x")
        self.fill_accounts()

    def _kind_icon(self, a: dict) -> str:
        t = a.get("type")
        if t == "caldav" and "icloud" in (a.get("server") or ""):
            return "icloud"
        if t == "ics" and "outlook" in (a.get("name") or "").lower():
            return "outlook"
        return t or "caldav"

    def fill_calendars(self, _cals=None):
        self.fill_accounts()

    def fill_accounts(self):
        if not self.alive() or self.page != "account" or not getattr(self, "acct_box", None):
            return
        try:
            if not self.acct_box.winfo_exists():
                return
        except tk.TclError:
            return
        P, app = self.P, self.app
        for ch in self.acct_box.winfo_children():
            ch.destroy()
        accts = app.cfg.get("accounts") or []
        if not accts:
            c = self.card(self.acct_box)
            self.lbl(c, "아직 연결된 계정이 없습니다. 위에서 연결할 캘린더를 고르세요.", 10, fg=P["sub"],
                     bg=P["card"]).pack(pady=self.px(22))
        hidden = set(app.cfg.get("hidden_calendars", []))
        for a in accts:
            cals = [c for c in app.cal_info if c.get("account") == a["id"]]
            c = self.card(self.acct_box)
            row = tk.Frame(c, bg=P["card"])
            row.pack(fill="x", padx=self.px(14), pady=self.px(12))
            tk.Label(row, image=self.icon(self._kind_icon(a), self.px(36)), bg=P["card"]).pack(side="left")
            mid = tk.Frame(row, bg=P["card"])
            mid.pack(side="left", fill="x", expand=True, padx=self.px(12))
            self.lbl(mid, account_label(a), 11, True, bg=P["card"], anchor="w").pack(fill="x")
            who = a.get("email") or a.get("username") or ACCOUNT_TYPES.get(a.get("type"), "")
            if a.get("type") == "ics":
                who = "iCal 주소 · 읽기 전용"
            sub = f"{who} · 캘린더 {len(cals)}개" if cals else who
            self.lbl(mid, sub, 9, fg=P["sub"], bg=P["card"], anchor="w").pack(fill="x")
            st = app.acct_status.get(a["id"], "")
            if st.startswith("⚠"):
                self.lbl(mid, st, 9, fg=P["danger"], bg=P["card"], anchor="w", justify="left",
                         wraplength=self.px(330)).pack(fill="x", pady=(self.px(2), 0))
            right = tk.Frame(row, bg=P["card"])
            right.pack(side="right")
            dots = tk.Frame(right, bg=P["card"])
            dots.pack(side="left", padx=(0, self.px(10)))
            for cal in [x for x in cals if x["url"] not in hidden][:5]:
                tk.Label(dots, image=self.dot(app.cal_color(cal), self.px(10)), bg=P["card"]).pack(
                    side="left", padx=self.px(1))
            opened = a["id"] in self.open_ids
            self.btn(right, "접기" if opened else "편집", lambda a=a: self._toggle_open(a)).pack(side="left")
            self.btn(right, "연결 해제", lambda a=a: self._delete(a), "danger").pack(side="left", padx=(self.px(4), 0))
            if opened:
                self._edit_area(c, a, cals, hidden)
        self._lift_corners()
        self._sync_scroll()

    def _toggle_open(self, a):
        self.open_ids.symmetric_difference_update({a["id"]})
        self.fill_accounts()

    def _edit_area(self, card, a, cals, hidden):
        P, app = self.P, self.app
        tk.Frame(card, bg=P["border"], height=1).pack(fill="x", padx=self.px(14))
        box = tk.Frame(card, bg=P["card"])
        box.pack(fill="x", padx=self.px(16), pady=(self.px(10), self.px(14)))
        # 별명
        r1 = tk.Frame(box, bg=P["card"])
        r1.pack(fill="x", pady=(0, self.px(10)))
        self.lbl(r1, "별명", 10, True, bg=P["card"], width=8, anchor="w").pack(side="left")
        v = self.nick_vars.get(a["id"])
        if v is None:
            v = self.nick_vars[a["id"]] = tk.StringVar(value=a.get("nick", ""))
        ent = tk.Entry(r1, textvariable=v, font=self.font(10), relief="flat", bg=P["card2"], fg=P["fg"],
                       insertbackground=P["fg"], highlightthickness=1, highlightbackground=P["border"],
                       highlightcolor=P["accent"], width=24)
        ent.pack(side="left", ipady=self.px(4))
        ent.bind("<Return>", lambda e: self._save_nick(a))
        self.btn(r1, "저장", lambda: self._save_nick(a)).pack(side="left", padx=self.px(6))
        self.lbl(r1, "비우면 기본 이름", 9, fg=P["sub"], bg=P["card"]).pack(side="left", padx=self.px(4))
        # 하위 캘린더
        self.lbl(box, "표시할 캘린더 · 색", 10, True, bg=P["card"], anchor="w").pack(fill="x", pady=(0, self.px(4)))
        if not cals:
            self.lbl(box, "캘린더를 불러오는 중이거나 연결에 실패했습니다.", 9, fg=P["sub"], bg=P["card"],
                     anchor="w").pack(fill="x")
        for cal in cals:
            r = tk.Frame(box, bg=P["card"])
            r.pack(fill="x", pady=self.px(1))
            on = cal["url"] not in hidden
            chk = tk.Label(r, image=self.check_img(on), bg=P["card"], cursor="hand2")
            chk.pack(side="left")
            chk.on = on
            chk.bind("<ButtonRelease-1>", lambda e, c=cal, w=chk: self._toggle_cal(c, w))
            dot = tk.Label(r, image=self.dot(app.cal_color(cal), self.px(16)), bg=P["card"], cursor="hand2")
            dot.pack(side="left", padx=(self.px(10), self.px(8)))
            dot.bind("<ButtonRelease-1>", lambda e, c=cal, w=dot: self._pick_color(c, w))
            name = cal["name"] + ("   읽기 전용" if cal.get("writable") is False else "")
            nm = self.lbl(r, name, 10, bg=P["card"], anchor="w", cursor="hand2")
            nm.pack(side="left", fill="x")
            nm.bind("<ButtonRelease-1>", lambda e, c=cal, w=chk: self._toggle_cal(c, w))
        # 로그인 정보
        r3 = tk.Frame(box, bg=P["card"])
        r3.pack(fill="x", pady=(self.px(12), 0))
        txt = "다시 로그인" if a.get("type") == "google" else "주소 바꾸기" if a.get("type") == "ics" else "로그인 정보 수정"
        self.btn(r3, txt, lambda: AccountDialog(app, a["type"], a)).pack(side="left")
        self.lbl(r3, "색은 점을 눌러 바꿉니다", 9, fg=P["sub"], bg=P["card"]).pack(side="right")

    def _save_nick(self, a):
        app = self.app
        nick = self.nick_vars[a["id"]].get().strip()
        for acct in app.cfg.get("accounts") or []:
            if acct["id"] == a["id"]:
                if nick:
                    acct["nick"] = nick
                else:
                    acct.pop("nick", None)
                label = account_label(acct)
                for c in app.cal_info:
                    if c.get("account") == acct["id"]:
                        c["account_label"] = label
        app._save_cfg()
        app._save_cache()
        self.fill_accounts()

    def _toggle_cal(self, cal, w):
        app = self.app
        w.on = not w.on
        w.configure(image=self.check_img(w.on))
        hidden = [u for u in app.cfg.get("hidden_calendars", []) if u != cal["url"]]
        if not w.on:
            hidden.append(cal["url"])
            app.events = [e for e in app.events if e.cal_url != cal["url"]]
            app.events_changed()
        else:
            self.hidden_changed = True
        app.cfg["hidden_calendars"] = hidden
        app._save_cfg()

    def _pick_color(self, cal, w):
        P, app = self.P, self.app
        pop = tk.Toplevel(self.win)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        fr = tk.Frame(pop, bg=P["card2"], highlightthickness=1, highlightbackground=P["border"])
        fr.pack()
        cur = app.cal_color(cal)
        colors = list(PALETTE) + [c for c in ("#E64980", "#7950F2", "#1C7ED6", "#2F9E44", "#E8590C") if c not in PALETTE]
        for i, col in enumerate(colors):
            b = tk.Label(fr, image=self.dot(col, self.px(20), ring=col.upper() == cur.upper()), bg=P["card2"],
                         cursor="hand2")
            b.grid(row=i // 5, column=i % 5, padx=self.px(4), pady=self.px(4))
            b.bind("<ButtonRelease-1>", lambda e, c=col: choose(c))

        def choose(col):
            app.cfg.setdefault("calendar_colors", {})[cal["url"]] = col
            app._save_cfg()
            app.recolor()
            pop.destroy()
            self.fill_accounts()
        pop.update_idletasks()
        pop.geometry(f"+{w.winfo_rootx()}+{w.winfo_rooty() + w.winfo_height() + self.px(4)}")
        pop.focus_force()
        pop.bind("<FocusOut>", lambda e: pop.destroy())
        pop.bind("<Escape>", lambda e: pop.destroy())

    def _delete(self, a):
        if not messagebox.askyesno(APP_TITLE, f"'{account_label(a)}' 연결을 해제할까요?\n\n"
                                   "위젯에서만 빠지고, 캘린더 서비스에 있는 일정은 그대로입니다.", parent=self.win):
            return
        self.open_ids.discard(a["id"])
        self.app.remove_account(a)
        self.build()

    # ---------- 일반 ----------
    def page_general(self, f):
        app, cfg = self.app, self.app.cfg
        self.section(f, "일반", "날짜를 눌렀을 때의 동작과 동기화 방식을 정합니다.")
        c = self.card(f)
        right = self.setting_row(c, "날짜를 누르면", "달력에서 날짜를 눌렀을 때 그날 일정을 보여 주는 방식", first=True)
        self.chips(right, list(DAY_CLICK.items()), cfg.get("day_click", "bottom"),
                   lambda k: (app.set_day_click(k), self.build()), vertical=True).pack()
        right = self.setting_row(c, "새로고침 간격", "서비스에서 일정을 다시 받아오는 주기")
        mins = int(cfg.get("refresh_minutes") or 10)
        opts = [(m, f"{m}분") for m in (5, 10, 30, 60)]
        if mins not in (5, 10, 30, 60):
            opts.insert(0, (mins, f"{mins}분"))
        self.chips(right, opts, mins, self._set_refresh).pack()
        right = self.setting_row(c, "지금 동기화", app.status or None)
        self.btn(right, "⟳ 새로고침", lambda: (app.manual_refresh(), self.build())).pack()
        c = self.card(f)
        right = self.setting_row(c, "Windows 시작 시 자동 실행", "컴퓨터를 켜면 위젯이 바로 뜹니다", first=True)
        self.toggle(right, is_autostart(), self._set_autostart).pack()

    def _set_refresh(self, m):
        self.app.cfg["refresh_minutes"] = int(m)
        self.app._save_cfg()
        self.build()

    def _set_autostart(self, v):
        try:
            set_autostart(bool(v))
        except Exception as ex:
            log_error(f"autostart: {ex}")
            messagebox.showerror(APP_TITLE, f"자동 실행 설정 실패: {ex}", parent=self.win)

    # ---------- 모양 ----------
    def page_look(self, f):
        app, cfg = self.app, self.app.cfg
        self.section(f, "모양", "바꾸면 위젯에 바로 적용됩니다.")
        c = self.card(f)
        right = self.setting_row(c, "테마", first=True)
        self.chips(right, [("light", "라이트"), ("dark", "다크"), ("system", "시스템")], cfg.get("theme", "light"),
                   self._set_theme).pack()
        right = self.setting_row(c, "레이아웃", LAYOUTS[app.layout][0])
        self.chips(right, list(self.LAY_SHORT.items()), app.layout,
                   lambda k: (app.set_view(layout=k), self.build())).pack()
        right = self.setting_row(c, "크기")
        self.chips(right, [(k, v[0]) for k, v in SIZES.items()], cfg.get("size", "medium"),
                   lambda k: (app.set_view(size=k), self.build())).pack()
        right = self.setting_row(c, "불투명도", "위젯 아래쪽 슬라이더로도 바꿀 수 있어요")
        P = self.P
        self.op_val = self.lbl(right, "", 10, fg=P["sub"], bg=P["card"], width=5)
        self.op_val.pack(side="right")
        sw, sh = self.px(220), self.px(26)
        self.op_scale = cv = tk.Canvas(right, width=sw, height=sh, bg=P["card"], highlightthickness=0, bd=0,
                                       cursor="hand2")
        cv.pack(side="right")
        lw = max(2, self.px(4))
        self._op_x0, self._op_x1 = self.px(10), sw - self.px(10)
        cv.create_line(self._op_x0, sh / 2, self._op_x1, sh / 2, fill=P["off"], width=lw, capstyle="round")
        cv.create_line(self._op_x0, sh / 2, self._op_x0, sh / 2, fill=P["accent"], width=lw, capstyle="round",
                       tags=("fill",))
        knob = self._img(("knob",), lambda d, s_, W, H: (
            d.ellipse((s_, s_, W - 1 - s_, H - 1 - s_), fill="#FFFFFF", outline=P["accent"], width=int(2 * s_))),
            self.px(18), self.px(18))
        cv.create_image(self._op_x0, sh / 2, image=knob, tags=("knob",))

        def move(e):
            v = min(1.0, max(0.0, (e.x - self._op_x0) / (self._op_x1 - self._op_x0)))
            app.set_opacity(round(0.4 + 0.6 * v, 2), save=False)
        cv.bind("<ButtonPress-1>", move)
        cv.bind("<B1-Motion>", move)
        cv.bind("<ButtonRelease-1>", lambda e: app._save_cfg())
        self.opacity_changed(float(cfg.get("opacity", 0.97)))

    def _set_theme(self, k):
        self.app.set_theme(k)

    def opacity_changed(self, op: float):
        cv = self.op_scale
        if cv is None:
            return
        try:
            x = self._op_x0 + (min(1.0, max(0.4, op)) - 0.4) / 0.6 * (self._op_x1 - self._op_x0)
            y = int(cv["height"]) / 2
            cv.coords("fill", self._op_x0, y, x, y)
            cv.coords("knob", x, y)
            self.op_val.configure(text=f"{round(op * 100)}%")
        except tk.TclError:
            pass

    # ---------- 알림 ----------
    def page_notify(self, f):
        P, app, cfg = self.P, self.app, self.app.cfg
        mins = int(cfg.get("refresh_minutes") or 10)
        self.section(f, "알림", "연결된 캘린더에 일정이 추가·변경·삭제되면 화면 오른쪽 아래에 알려 줍니다. "
                                f"동기화할 때(지금 {mins}분마다) 확인해요. 위젯에서 직접 추가한 일정은 알리지 않습니다.")
        c = self.card(f)
        right = self.setting_row(c, "변경 알림", "끄면 아무 알림도 뜨지 않습니다", first=True)
        self.toggle(right, bool(cfg.get("notify", True)), app.set_notify).pack()
        if app.notify_muted():
            until = datetime.fromisoformat(cfg["notify_mute_until"])
            day = "" if until.date() == date.today() else f"{until.month}/{until.day} "
            right = self.setting_row(c, "잠시 끄기", f"{day}{until:%H:%M} 까지 알림을 쉬는 중")
            self.btn(right, "다시 켜기", app.unmute_notify).pack()
        else:
            right = self.setting_row(c, "잠시 끄기", "회의 중이거나 집중할 때")
            self.chips(right, [("1", "1시간"), ("3", "3시간"), ("today", "오늘 하루")], None,
                       lambda k: app.mute_notify(today=True) if k == "today" else app.mute_notify(int(k))).pack()
        right = self.setting_row(c, "알릴 변경")
        kinds = dict(cfg.get("notify_kinds") or {})
        for key, (name, _) in CHANGE_KIND.items():
            on = kinds.get(key, True)
            lb = tk.Label(right, image=self.check_img(on), text="  " + name, compound="left", font=self.font(10),
                          fg=P["fg"], bg=P["card"], cursor="hand2")
            lb.pack(side="left", padx=(self.px(12), 0))
            lb.on = on
            lb.bind("<ButtonRelease-1>", lambda e, k=key, w=lb: self._toggle_kind(k, w))
        right = self.setting_row(c, "알림 방식", "Windows 알림 센터로 보내면 알림 기록에도 남아요")
        self.chips(right, [("toast", "위젯 알림창"), ("windows", "Windows 알림")], cfg.get("notify_style", "toast"),
                   self._set_style).pack()
        right = self.setting_row(c, "알림 소리")
        self.toggle(right, bool(cfg.get("notify_sound", True)), self._set_sound).pack()
        right = self.setting_row(c, "미리 보기", "알림이 어떻게 뜨는지 확인합니다")
        self.btn(right, "테스트 알림", self._test).pack()

        accts = cfg.get("accounts") or []
        if accts:
            tk.Frame(f, bg=P["bg"], height=self.px(8)).pack()
            self.subhead(f, "계정별 알림")
            c = self.card(f)
            off = set(cfg.get("notify_off_accounts") or [])
            for i, a in enumerate(accts):
                right = self.setting_row(c, account_label(a), account_desc(a), first=i == 0)
                self.toggle(right, a["id"] not in off, lambda v, aid=a["id"]: self._set_acct(aid, v)).pack()
        muted = cfg.get("notify_off_cals") or []
        if muted:
            names = {x["url"]: f"{x['name']} · {x.get('account_label', '')}" for x in app.cal_info}
            tk.Frame(f, bg=P["bg"], height=self.px(8)).pack()
            self.subhead(f, "알림 끈 캘린더")
            c = self.card(f)
            for i, url in enumerate(muted):
                right = self.setting_row(c, names.get(url, url), first=i == 0)
                self.btn(right, "다시 켜기", lambda u=url: self._unmute_cal(u)).pack()

    def _toggle_kind(self, key, w):
        w.on = not w.on
        w.configure(image=self.check_img(w.on))
        kinds = dict(self.app.cfg.get("notify_kinds") or {})
        kinds[key] = w.on
        self.app.cfg["notify_kinds"] = kinds
        self.app._save_cfg()

    def _set_style(self, k):
        self.app.cfg["notify_style"] = k
        self.app._save_cfg()
        self.build()

    def _set_sound(self, v):
        self.app.cfg["notify_sound"] = bool(v)
        self.app._save_cfg()

    def _set_acct(self, aid, on):
        off = [x for x in self.app.cfg.get("notify_off_accounts") or [] if x != aid]
        if not on:
            off.append(aid)
        self.app.cfg["notify_off_accounts"] = off
        self.app._save_cfg()

    def _unmute_cal(self, url):
        self.app.cfg["notify_off_cals"] = [u for u in self.app.cfg.get("notify_off_cals") or [] if u != url]
        self.app._save_cfg()
        self.build()

    def _test(self):
        app = self.app
        today = date.today()
        evs = sorted([e for e in app.events if e.end_dt.date() >= today], key=lambda e: e.start)[:3]
        if not evs:
            s = datetime.combine(today + timedelta(days=1), time(10))
            evs = [Event("예시 일정", s.isoformat(), (s + timedelta(hours=1)).isoformat(), False, "내 캘린더", "",
                         PALETTE[0])]
        sample = [("add", evs[0], None)]
        if len(evs) > 1:
            moved = Event(**{**asdict(evs[1])})
            prev = Event(**{**asdict(evs[1]), "start": (evs[1].start_dt - timedelta(hours=1)).isoformat()})
            sample.append(("change", moved, prev))
        if len(evs) > 2:
            sample.append(("delete", evs[2], None))
        app.notify_changes(sample, test=True)

    # ---------- 위젯 ----------
    def page_widget(self, f):
        app, cfg = self.app, self.app.cfg
        self.section(f, "위젯", "위젯 창이 바탕화면에서 어떻게 떠 있을지 정합니다.")
        c = self.card(f)
        right = self.setting_row(c, "항상 위에 표시", "다른 창보다 항상 앞에 둡니다", first=True)
        self.toggle(right, bool(cfg.get("topmost")), self._set_topmost).pack()
        right = self.setting_row(c, "플로팅 버튼", "화면 구석의 작은 버튼을 누르면 다른 앱 위로 위젯이 나타납니다")
        self.toggle(right, bool(cfg.get("bubble", True)), self._set_bubble).pack()
        right = self.setting_row(c, "전체 화면", "상단바의 □ 버튼으로도 전환할 수 있어요")
        self.btn(right, "창 모드로" if app.full else "전체 화면으로",
                 lambda: (app.toggle_full(), self.build())).pack()
        c = self.card(f)
        right = self.setting_row(c, "사용법", first=True)
        tips = ("· 일 / 주 / 월: 상단 왼쪽 버튼으로 보기 전환\n"
                "· ‹ 날짜 ›: 이전·다음으로 이동,  오늘: 오늘로 돌아가며 칸이 깜빡임\n"
                "· 날짜 두 번 클릭: 일정 추가,  일정 두 번 클릭: 웹에서 열기\n"
                "· 마우스 휠: 달·주 이동,  Esc: 월 보기 / 전체 화면 끝내기\n"
                "· 오른쪽 클릭: 메뉴")
        self.lbl(c, tips, 9, fg=self.P["sub"], bg=self.P["card"], justify="left", anchor="w").pack(
            fill="x", padx=self.px(16), pady=(0, self.px(12)))

    def _set_topmost(self, v):
        app = self.app
        app.cfg["topmost"] = bool(v)
        app.root.attributes("-topmost", bool(v))
        app.var_top.set(bool(v))
        app._save_cfg()

    def _set_bubble(self, v):
        app = self.app
        app.cfg["bubble"] = bool(v)
        app.var_bubble.set(bool(v))
        app._apply_bubble()
        app._save_cfg()

    # ---------- 정보 ----------
    def page_info(self, f):
        app = self.app
        self.section(f, "정보")
        c = self.card(f)
        right = self.setting_row(c, "비밀번호·로그인 정보",
                                 "Windows 자격 증명 관리자에 암호화해서 저장합니다. 설정 파일에는 들어가지 않아요.",
                                 first=True)
        right = self.setting_row(c, "설정 폴더", "설정·캐시·오류 기록이 있는 폴더")
        self.btn(right, "폴더 열기", lambda: open_path(CONFIG_DIR)).pack()
        right = self.setting_row(c, "오류 기록", "연결이 안 될 때 원인을 확인할 수 있어요")
        self.btn(right, "기록 열기", self._open_log).pack()
        right = self.setting_row(c, "웹 캘린더")
        self.btn(right, "열기 ↗", lambda: app.open_web()).pack()

    def _open_log(self):
        if os.path.exists(LOG_PATH):
            open_path(LOG_PATH)
        else:
            messagebox.showinfo(APP_TITLE, "아직 오류 기록이 없습니다.", parent=self.win)

    # ---------- 닫기 ----------
    def done(self):
        app = self.app
        try:
            self.win.destroy()
        except tk.TclError:
            pass
        app._settings_dlg = None
        if self.hidden_changed:
            app.fetched_range = None
            app.refresh()

    cancel = done


GOOGLE_HELP = (
    "Google 은 외부 앱에 비밀번호 대신 'Google 로그인(OAuth)'만 허용합니다.\n"
    "처음 한 번만, 내 Google 계정에서 '클라이언트 ID'를 만들어 주세요 (무료, 5분 정도):\n"
    "  1. 아래 'Google Cloud 콘솔 열기' → 새 프로젝트 만들기\n"
    "  2. 'API 및 서비스 > 라이브러리'에서 'Google Calendar API' 검색 → 사용\n"
    "  3. 'Google 인증 플랫폼'(OAuth 동의 화면) 시작하기: 앱 이름·내 이메일 입력, 대상 '외부'\n"
    "     → '대상'에서 '앱 게시' (게시 안 하면 테스트 사용자에 내 Gmail 을 넣어야 하고 7일마다 다시 로그인)\n"
    "  4. '클라이언트 > 클라이언트 만들기' → 애플리케이션 유형 '데스크톱 앱' → 만들기\n"
    "  5. 나온 클라이언트 ID 와 보안 비밀을 아래에 붙여넣고 'Google 로그인'\n"
    "로그인 중 'Google 에서 확인하지 않은 앱' 화면이 나오면 '고급 → (앱 이름)(으)로 이동'을 누르세요.\n"
    "※ 보기만 할 거면 'iCal 주소' 방식이 더 간단합니다 (일정 추가는 안 됨).")


class UIKit(SettingsDialog):
    """설정 창과 같은 색 · 글꼴 · 둥근 버튼을 다른 창(일정 추가, 계정 연결)에서도 씀."""

    def __init__(self, app: CalendarWidget, win):
        self.app, self.win = app, win
        self.k = ui_scale(app.root)
        self._imgs: dict = {}
        self._corners: list = []

    def entry(self, parent, var, width=24, show=""):
        P = self.P
        return tk.Entry(parent, textvariable=var, font=self.font(10), relief="flat", bg=P["card2"], fg=P["fg"],
                        insertbackground=P["fg"], highlightthickness=1, bd=self.px(5), highlightbackground=P["border"],
                        highlightcolor=P["accent"], width=width, show=show, disabledbackground=P["card"],
                        disabledforeground=P["sub"])


class PopList:
    """입력칸 아래에 뜨는 선택 목록 (스크롤 가능, 바깥을 누르면 닫힘)."""
    _cur = None

    def __init__(self, kit: UIKit, anchor, items, current, on_pick, width=None, rows=7):
        PopList.close_current()
        PopList._cur = self
        self.anchor, self.on_pick = anchor, on_pick
        P, px = kit.P, kit.px
        self.win = w = tk.Toplevel(anchor)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        w.configure(bg=P["border"])
        rh = px(30)
        W = int(width or anchor.winfo_width())
        H = min(len(items), rows) * rh + px(8)
        total = len(items) * rh + px(8)
        cv = tk.Canvas(w, width=W - 2, height=H, bg=P["card2"], highlightthickness=0, bd=0, yscrollincrement=rh)
        cv.pack(padx=1, pady=1)
        fr = tk.Frame(cv, bg=P["card2"])
        cv.create_window(0, px(4), anchor="nw", window=fr)
        for value, label, color in items:
            on = value == current
            RoundBtn(fr, kit.app, label, (lambda v=value: self.pick(v)), font=kit.font(10, on),
                     fg=P["ok"] if on else P["fg"], fill=P["sel"] if on else None, hover=P["hover"],
                     icon=kit.dot(color, px(10)) if color else None, anchor="w", padx=10, pady=4,
                     width=W - 2 - px(8), height=rh).pack(padx=px(4))
        cv.configure(scrollregion=(0, 0, W - 2, total))
        idx = next((i for i, it in enumerate(items) if it[0] == current), 0)
        if total > H:
            cv.yview_moveto(max(0, (idx - 2) * rh) / total)
        x, y = anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height() + px(4)
        if y + H > anchor.winfo_screenheight() - px(48):
            y = anchor.winfo_rooty() - H - px(6)
        w.geometry(f"+{x}+{y}")
        w.bind("<MouseWheel>", lambda e: cv.yview_scroll(-1 if e.delta > 0 else 1, "units"))
        self.top = anchor.winfo_toplevel()
        self.top.bind("<Button-1>", self._outside, add="+")

    def _outside(self, e):
        if e.widget is not self.anchor:
            self.close()

    def pick(self, v):
        self.close()
        self.on_pick(v)

    def close(self):
        if PopList._cur is self:
            PopList._cur = None
        for fn in (lambda: self.top.unbind("<Button-1>"), self.win.destroy):
            try:
                fn()
            except tk.TclError:
                pass

    @classmethod
    def close_current(cls, _e=None):
        if cls._cur is not None:
            cls._cur.close()


class AccountDialog:
    """계정 추가/수정 창 (네이버 · Google · iCal · CalDAV)."""

    def __init__(self, app: CalendarWidget, kind: str, acct: dict | None = None, preset: dict | None = None):
        self.app, self.kind, self.acct = app, kind, acct
        self.cancelled = False
        dlg = getattr(app, "_settings_dlg", None)
        parent = dlg.win if dlg is not None and dlg.alive() else app.root
        self.win = w = tk.Toplevel(parent)
        w.title(("계정 수정" if acct else "계정 추가") + f" - {ACCOUNT_TYPES.get(kind, kind)}")
        style_titlebar(w, app.is_dark())
        w.resizable(False, False)
        w.attributes("-topmost", True)
        kit = self.kit = UIKit(app, w)
        P, px = kit.P, kit.px
        w.configure(bg=P["bg"])
        frm = tk.Frame(w, bg=P["bg"])
        frm.pack(fill="both", expand=True, padx=px(24), pady=px(20))
        frm.columnconfigure(1, weight=1)
        a = acct or dict(preset or {})
        secret = get_secret(acct) if acct else None
        self.vars: dict[str, tk.StringVar] = {}
        self.entries: dict[str, tk.Entry] = {}

        # 머리: 서비스 아이콘 + 이름
        if kind in ("naver", "google"):
            ico = kind
        elif kind == "caldav":
            ico = "icloud" if "icloud" in (a.get("server") or "") else "caldav"
        else:
            ico = "outlook" if a.get("name") == "Outlook" else "ics"
        name = a.get("name") if kind in ("caldav", "ics") and a.get("name") else ACCOUNT_TYPES.get(kind, kind)
        head = tk.Frame(frm, bg=P["bg"])
        head.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, px(16)))
        tk.Label(head, image=kit.icon(ico, px(40)), bg=P["bg"]).pack(side="left")
        tt = tk.Frame(head, bg=P["bg"])
        tt.pack(side="left", padx=(px(12), 0))
        kit.lbl(tt, f"{name} {'계정 수정' if acct else '연결'}", 14, True).pack(anchor="w")
        kit.lbl(tt, {"naver": "네이버 캘린더 · 일정 읽기와 추가", "google": "Google 캘린더 · 일정 읽기와 추가",
                     "caldav": "CalDAV 캘린더 · 일정 읽기와 추가", "ics": "iCal 주소 구독 · 읽기 전용"}.get(kind, ""),
                9, fg=P["sub"]).pack(anchor="w")
        self.r = 1

        def hint(text):
            hold = tk.Frame(frm, bg=P["bg"])
            hold.grid(row=self.r, column=0, columnspan=2, sticky="we", pady=(0, px(16)))
            box = kit.card(hold, pady=(0, 0))
            kit.lbl(box, text, 9, fg=P["sub"], bg=P["card"], justify="left").pack(anchor="w", padx=px(16), pady=px(12))
            self.r += 1

        def field(key, label, value="", show=None):
            kit.lbl(frm, label, 10).grid(row=self.r, column=0, sticky="w", pady=px(5), padx=(0, px(16)))
            v = self.vars[key] = tk.StringVar(value=value or "")
            e = self.entries[key] = kit.entry(frm, v, 40, show or "")
            e.grid(row=self.r, column=1, sticky="we", pady=px(5), ipady=px(1))
            self.r += 1

        def show_toggle(key):
            row = tk.Frame(frm, bg=P["bg"])
            row.grid(row=self.r, column=1, sticky="w", pady=(px(2), 0))
            st = {"on": False}
            img = tk.Label(row, image=kit.check_img(False), bg=P["bg"], cursor="hand2")
            txt = kit.lbl(row, "비밀번호 보이기", 9, fg=P["sub"], cursor="hand2")

            def flip(_e=None):
                st["on"] = not st["on"]
                img.configure(image=kit.check_img(st["on"]))
                self.entries[key].configure(show="" if st["on"] else "●")
            for wd in (img, txt):
                wd.bind("<ButtonRelease-1>", flip)
            img.pack(side="left")
            txt.pack(side="left", padx=(px(6), 0))
            self.r += 1

        if kind == "naver":
            hint("네이버 아이디와 비밀번호를 입력하세요.\n"
                 "2단계 인증을 쓰고 있다면 '애플리케이션 비밀번호'를 넣어야 합니다.\n"
                 "(네이버 > 내정보 > 보안설정 > 2단계 인증 > 애플리케이션 비밀번호 관리)")
            field("user", "네이버 아이디", a.get("username", ""))
            field("pw", "비밀번호", secret or "", show="●")
            show_toggle("pw")
        elif kind == "caldav":
            hint("CalDAV 를 지원하는 캘린더(iCloud, Nextcloud, Fastmail, Synology 등)를 연결합니다.\n"
                 "iCloud: 서버 https://caldav.icloud.com/ · Apple ID · 앱 암호\n"
                 "(앱 암호는 account.apple.com > 로그인 및 보안 > 앱 암호 에서 생성)")
            field("name", "표시 이름", a.get("name", "iCloud"))
            field("server", "서버 주소", a.get("server", "https://caldav.icloud.com/") or "")
            field("user", "사용자 이름", a.get("username", ""))
            field("pw", "비밀번호", secret or "", show="●")
            show_toggle("pw")
        elif kind == "ics":
            hint("캘린더의 iCal(.ics) 주소로 일정을 읽어 옵니다. 읽기 전용이라 일정 추가는 안 됩니다.\n"
                 "Google: 캘린더 웹 > 설정 > 내 캘린더 선택 > '캘린더 통합' > 'iCal 형식의 비공개 주소'\n"
                 "Outlook, 공휴일 캘린더 등 .ics 주소면 무엇이든 됩니다. (주소는 비밀번호처럼 안전하게 저장)")
            field("name", "표시 이름", a.get("name", "Google 캘린더"))
            field("url", "iCal 주소", secret or "")
        elif kind == "google":
            hint(GOOGLE_HELP)
            kit.btn(frm, "Google Cloud 콘솔 열기 ↗", lambda: webbrowser.open(GOOGLE_CONSOLE)).grid(
                row=self.r, column=0, columnspan=2, sticky="w", pady=(0, px(12)))
            self.r += 1
            csec = ""
            if secret:
                try:
                    csec = json.loads(secret).get("client_secret", "")
                except Exception:
                    pass
            field("cid", "클라이언트 ID", a.get("client_id", ""))
            field("csec", "클라이언트 보안 비밀", csec, show="●")
            if a.get("email"):
                kit.lbl(frm, f"연결된 계정: {a['email']}", 9, fg=P["ok"]).grid(row=self.r, column=1, sticky="w")
                self.r += 1

        self.lbl = kit.lbl(frm, "", 9, fg=P["sub"], justify="left", wraplength=px(500))
        self.lbl.grid(row=self.r, column=0, columnspan=2, sticky="w", pady=(px(10), 0))
        self.r += 1
        btns = tk.Frame(frm, bg=P["bg"])
        btns.grid(row=self.r, column=0, columnspan=2, sticky="e", pady=(px(16), 0))
        self.btn_ok = kit.btn(btns, "Google 로그인" if kind == "google" else "연결하고 저장", self.ok, "primary")
        self.btn_ok.pack(side="right")
        kit.btn(btns, "취소", self.cancel).pack(side="right", padx=(0, px(8)))
        kit._lift_corners()
        w.protocol("WM_DELETE_WINDOW", self.cancel)
        w.bind("<Return>", lambda e: self.ok())
        w.bind("<Escape>", lambda e: self.cancel())
        center(w, parent)
        first = next(iter(self.entries.values()), None)
        if first is not None:
            first.focus_set()

    def val(self, key) -> str:
        return self.vars[key].get().strip() if key in self.vars else ""

    def _msg(self, text, color="#666"):
        if self.win.winfo_exists():
            P = self.kit.P
            self.lbl.configure(text=text, foreground={"#666": P["sub"], "#d33": P["danger"]}.get(color, color))

    def ok(self):
        if not self.btn_ok.enabled:
            return
        kind = self.kind
        new = dict(self.acct or {})
        new["type"] = kind
        new.setdefault("id", f"{kind}-{uuid.uuid4().hex[:8]}")
        secret = None
        if kind == "naver":
            user, pw = self.val("user"), self.val("pw")
            if user.lower().endswith("@naver.com"):
                user = user[: -len("@naver.com")]
            if not user or not pw:
                return self._msg("아이디와 비밀번호를 입력하세요.", "#d33")
            new.update(username=user, server=new.get("server") or DEFAULT_SERVER, name="네이버")
            secret = pw
        elif kind == "caldav":
            server, user, pw = self.val("server"), self.val("user"), self.val("pw")
            if not server.startswith("http") or not user or not pw:
                return self._msg("서버 주소(https://…), 사용자 이름, 비밀번호를 모두 입력하세요.", "#d33")
            new.update(server=server, username=user, name=self.val("name") or "CalDAV")
            secret = pw
        elif kind == "ics":
            url = self.val("url")
            if not url.lower().startswith(("http://", "https://", "webcal://")):
                return self._msg("http(s):// 또는 webcal:// 로 시작하는 iCal 주소를 붙여넣으세요.", "#d33")
            used = {a.get("color") for a in self.app.cfg.get("accounts") or []}
            new.update(name=self.val("name") or "iCal",
                       color=new.get("color") or next((c for c in PALETTE[1:] if c not in used), PALETTE[1]))
            secret = url
        elif kind == "google":
            cid, csec = self.val("cid"), self.val("csec")
            if not cid.endswith(".apps.googleusercontent.com") or not csec:
                return self._msg("클라이언트 ID(…apps.googleusercontent.com)와 보안 비밀을 붙여넣으세요.", "#d33")
            new.update(client_id=cid, name="Google")
        self.btn_ok.set_enabled(False)
        self._msg("브라우저에서 Google 로그인을 마치세요… (5분 안에)" if kind == "google" else "연결 중…")

        def work():
            prov = None
            sec = secret
            try:
                if kind == "google":
                    tok = google_oauth_flow(new["client_id"], self.val("csec"), should_stop=lambda: self.cancelled)
                    new["email"] = tok.get("email", "")
                    sec = json.dumps(dict(client_secret=self.val("csec"), refresh_token=tok["refresh_token"]))
                    self.app.q.put(("call", lambda: self._msg("로그인 완료 · 캘린더 불러오는 중…")))
                prov = make_provider(new, sec)
                if kind == "ics":
                    today = date.today()
                    _, cals = prov.fetch_events(today - timedelta(days=7), today + timedelta(days=30), set(), {})
                else:
                    cals = prov.calendars()
                label = account_label(new)
                info = [dict(url=c["url"], name=c["name"], color=c["color"], writable=c.get("writable", True),
                             account=new["id"], account_label=label) for c in cals]
                log_error(f"account ok [{label}] calendars={len(info)}\n  " + "\n  ".join(prov.trace))
                self.app.q.put(("call", lambda: self._done(new, sec, info)))
            except Exception as ex:
                trace = "\n  ".join(getattr(prov, "trace", []) or [])
                log_error(f"account [{kind}]: {ex}\n  {trace}\n{dav_body(ex)}{traceback.format_exc()}")
                msg = friendly_error(ex) if not isinstance(ex, RuntimeError) else str(ex)
                self.app.q.put(("call", lambda: self._fail(msg)))

        threading.Thread(target=work, daemon=True).start()

    def _done(self, new, secret, cals):
        if self.cancelled:
            return
        try:
            self.app.account_saved(new, secret, cals, self.acct)
        except Exception as ex:
            log_error("account save: " + traceback.format_exc())
            return self._fail(f"저장 실패: {ex}")
        if self.win.winfo_exists():
            self.win.destroy()

    def _fail(self, msg):
        if not self.win.winfo_exists():
            return
        self.btn_ok.set_enabled(True)
        self._msg("⚠ " + msg, "#d33")
        if self.kind == "naver" and "로그인 실패" in msg:
            messagebox.showwarning(APP_TITLE, (
                "네이버가 아이디/비밀번호를 거부했습니다 (HTTP 401).\n\n"
                "• '보이기'를 켜서 오타가 없는지 확인\n"
                "• 아이디는 @naver.com 없이 입력\n"
                "• 2단계 인증을 쓰면 '애플리케이션 비밀번호'를 입력\n"
                "• 실패가 여러 번 반복되면 네이버가 계정을 보호할 수 있습니다.\n"
                "  브라우저로 naver.com 에 한 번 로그인해 보호조치 안내가 있는지 확인하세요."), parent=self.win)

    def cancel(self):
        self.cancelled = True
        self.win.destroy()


TIME_CHOICES = [f"{h:02d}:{m:02d}" for h in range(24) for m in (0, 30)]


def parse_date_loose(s: str, ref: date) -> date:
    """'2026-12-25', '2026.12.25', '20261225', '12/25', '12.25', '12월 25일' 모두 허용."""
    import re
    s = s.strip().replace(" ", "")
    m = re.fullmatch(r"(\d{4})[-./년]?(\d{1,2})[-./월]?(\d{1,2})일?", s)
    if m:
        return date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r"(\d{1,2})[-./월](\d{1,2})일?", s)
    if m:
        return date(ref.year, int(m[1]), int(m[2]))
    raise ValueError(s)


def parse_time_loose(s: str) -> time:
    """'9', '9시', '930', '9:30', '21:00', '오후 3시' 허용."""
    import re
    s = s.strip().replace(" ", "")
    pm = s.startswith("오후")
    s = s.replace("오전", "").replace("오후", "").replace("시", ":").replace("분", "").rstrip(":")
    m = re.fullmatch(r"(\d{1,2})(?::?(\d{2}))?", s)
    if not m:
        raise ValueError(s)
    h, mi = int(m[1]), int(m[2] or 0)
    if pm and h < 12:
        h += 12
    return time(h, mi)


class AddEventDialog:
    def __init__(self, app: CalendarWidget, d: date, at: time | None = None, edit: Event | None = None):
        self.app = app
        self.edit = edit
        self.win = w = tk.Toplevel(app.root)
        w.title("일정 수정" if edit else "일정 추가")
        style_titlebar(w, app.is_dark())
        w.resizable(False, False)
        w.attributes("-topmost", True)

        now = datetime.now()
        start_h = min(23, now.hour + 1) if d == date.today() else 9
        hidden = set(app.cfg.get("hidden_calendars", []))
        writable = [c for c in app.cal_info if c.get("writable", True)]
        cals = [c for c in writable if c["url"] not in hidden] or writable
        self.cals = cals
        multi = len({c.get("account") for c in cals}) > 1
        self.cal_labels = [f"{c['name']}  ·  {c.get('account_label', '')}" if multi else c["name"] for c in cals]
        last = app.cfg.get("last_calendar")
        idx = next((i for i, c in enumerate(cals) if c["url"] == last), 0)

        self.v_title = tk.StringVar()
        self.v_date = tk.StringVar(value=d.isoformat())
        self.v_end_date = tk.StringVar(value=d.isoformat())
        self.v_timed = tk.StringVar(value="timed" if (app.cfg.get("add_timed") or at) else "allday")
        if at is not None:  # 시간 축에서 두 번 클릭한 시각
            self.v_start = tk.StringVar(value=f"{at:%H:%M}")
            self.v_end = tk.StringVar(value=f"{min(23, at.hour + 1):02d}:{at.minute:02d}")
        else:
            self.v_start = tk.StringVar(value=f"{start_h:02d}:00")
            self.v_end = tk.StringVar(value=f"{min(23, start_h + 1):02d}:00")
        self.v_loc = tk.StringVar()
        self.v_cal = tk.StringVar(value=self.cal_labels[idx] if cals else "")
        if edit is not None:  # 수정: 원래 값으로 채우고, 캘린더는 그대로
            c = next((x for x in app.cal_info if x["url"] == edit.cal_url), None) or dict(
                url=edit.cal_url, name=edit.calendar, color=edit.color, account=edit.account)
            self.cals = cals = [c]
            idx = 0
            self.cal_labels = [c["name"] + (f"  ·  {c['account_label']}" if c.get("account_label") else "")]
            self.v_cal.set(self.cal_labels[0])
            sd, ed = edit.start_dt, edit.end_dt
            self.v_title.set(edit.title)
            self.v_date.set(sd.date().isoformat())
            last_d = (ed - timedelta(days=1)).date() if edit.all_day else ed.date()
            self.v_end_date.set(max(last_d, sd.date()).isoformat())
            self.v_timed.set("allday" if edit.all_day else "timed")
            if not edit.all_day:
                self.v_start.set(f"{sd:%H:%M}")
                self.v_end.set(f"{ed:%H:%M}")
            self.v_loc.set(edit.location)

        kit = self.kit = UIKit(app, w)
        P, px = kit.P, kit.px
        w.configure(bg=P["bg"])
        frm = tk.Frame(w, bg=P["bg"])
        frm.pack(fill="both", expand=True, padx=px(24), pady=px(20))
        frm.columnconfigure(1, weight=1)
        kit.lbl(frm, "일정 수정" if edit else "일정 추가", 14, True).grid(row=0, column=0, columnspan=2, sticky="w")
        kit.lbl(frm, f"{d.month}월 {d.day}일 ({WEEKDAYS[d.weekday()]})", 9, fg=P["sub"]).grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(0, px(14)))
        r = 2

        def label(text, row):
            kit.lbl(frm, text, 10).grid(row=row, column=0, sticky="nw", pady=px(9), padx=(0, px(16)))

        label("제목", r)
        e = kit.entry(frm, self.v_title, 34)
        e.grid(row=r, column=1, sticky="we", pady=px(5), ipady=px(1))
        e.focus_set()
        r += 1
        label("날짜", r)
        row = tk.Frame(frm, bg=P["bg"])
        row.grid(row=r, column=1, sticky="w", pady=px(5))
        kit.entry(row, self.v_date, 11).pack(side="left", ipady=px(1))
        kit.lbl(row, "~", 10, fg=P["sub"]).pack(side="left", padx=px(6))
        kit.entry(row, self.v_end_date, 11).pack(side="left", ipady=px(1))
        kit.lbl(row, "여러 날이면 끝 날짜", 9, fg=P["sub"]).pack(side="left", padx=(px(8), 0))
        r += 1
        label("시간", r)
        self.chip_holder = tk.Frame(frm, bg=P["bg"])
        self.chip_holder.grid(row=r, column=1, sticky="w", pady=px(5))
        self._draw_timed_chips()
        r += 1
        row = tk.Frame(frm, bg=P["bg"])
        row.grid(row=r, column=1, sticky="w", pady=(0, px(5)))
        self.c_start = kit.entry(row, self.v_start, 7)
        self.c_start.pack(side="left", ipady=px(1))
        kit.lbl(row, "~", 10, fg=P["sub"]).pack(side="left", padx=px(6))
        self.c_end = kit.entry(row, self.v_end, 7)
        self.c_end.pack(side="left", ipady=px(1))
        kit.lbl(row, "눌러서 고르거나 직접 입력 (예: 14:15)", 9, fg=P["sub"]).pack(side="left", padx=(px(8), 0))
        for ent in (self.c_start, self.c_end):
            ent.bind("<Button-1>", lambda ev, en=ent: self._time_pop(en))
            ent.bind("<Key>", PopList.close_current)
        self.c_start.bind("<FocusOut>", lambda ev: self._fix_end())
        r += 1
        label("장소", r)
        kit.entry(frm, self.v_loc, 34).grid(row=r, column=1, sticky="we", pady=px(5), ipady=px(1))
        r += 1
        label("메모", r)
        self.t_desc = tk.Text(frm, height=3, width=34, font=kit.font(10), bg=P["card2"], fg=P["fg"],
                              insertbackground=P["fg"], highlightthickness=1, bd=px(5), relief="flat",
                              highlightbackground=P["border"], highlightcolor=P["accent"], wrap="char")
        self.t_desc.grid(row=r, column=1, sticky="we", pady=px(5))
        if edit is not None and edit.description:
            self.t_desc.insert("1.0", edit.description)
        self.t_desc.bind("<Return>", lambda ev: None)  # 메모 안의 Enter 는 줄바꿈
        r += 1
        label("캘린더", r)
        f = tkfont.Font(root=w, font=kit.font(10))
        cw = max([f.measure(x) for x in self.cal_labels] + [px(120)]) + px(64)
        self.cal_btn = RoundBtn(frm, app, (self.v_cal.get() or "캘린더 없음") + "   ▾", self._cal_pop,
                                font=kit.font(10), fg=P["fg"], fill=P["card2"], hover=P["hover"],
                                outline=P["border"], icon=kit.dot(cals[idx]["color"], px(10)) if cals else None,
                                anchor="w", pady=5, width=cw)
        self.cal_btn.grid(row=r, column=1, sticky="w", pady=px(5))
        r += 1
        self.lbl_msg = kit.lbl(frm, "", 9, fg=P["danger"])
        self.lbl_msg.grid(row=r, column=0, columnspan=2, sticky="w", pady=(px(8), 0))
        if not cals:
            self.lbl_msg.configure(text="일정을 추가할 수 있는 캘린더가 없습니다 (iCal 주소는 읽기 전용).")
        r += 1
        btns = tk.Frame(frm, bg=P["bg"])
        btns.grid(row=r, column=0, columnspan=2, sticky="e", pady=(px(14), 0))
        self.btn_ok = kit.btn(btns, "저장" if edit else "추가", self.save, "primary")
        self.btn_ok.pack(side="right")
        kit.btn(btns, "취소", w.destroy).pack(side="right", padx=(0, px(8)))
        w.bind("<Return>", lambda ev: None if ev.widget is self.t_desc else self.save())
        w.bind("<Escape>", lambda ev: w.destroy())
        self._toggle()
        center(w, app.root)

    def _draw_timed_chips(self):
        for ch in self.chip_holder.winfo_children():
            ch.destroy()
        self.kit.chips(self.chip_holder, [("allday", "시간 없음 (하루 종일)"), ("timed", "시간 지정")],
                       self.v_timed.get(), self._set_timed).pack(anchor="w")

    def _set_timed(self, v):
        self.v_timed.set(v)
        self.win.after_idle(self._draw_timed_chips)
        self._toggle()

    def _time_pop(self, en):
        if str(en.cget("state")) == "disabled":
            return
        var = self.v_start if en is self.c_start else self.v_end

        def pick(v):
            var.set(v)
            if en is self.c_start:
                self._fix_end()
        PopList(self.kit, en, [(x, x, None) for x in TIME_CHOICES], var.get(), pick,
                width=max(en.winfo_width(), self.kit.px(96)))

    def _cal_pop(self):
        if not self.cals:
            return
        items = [(lab, lab, c["color"]) for lab, c in zip(self.cal_labels, self.cals)]

        def pick(v):
            self.v_cal.set(v)
            c = self.cals[self.cal_labels.index(v)]
            self.cal_btn.set_text(v + "   ▾", self.kit.dot(c["color"], self.kit.px(10)))
        PopList(self.kit, self.cal_btn, items, self.v_cal.get(), pick, width=self.cal_btn.winfo_width())

    def _toggle(self):
        st = "normal" if self.v_timed.get() == "timed" else "disabled"
        self.c_start.configure(state=st)
        self.c_end.configure(state=st)

    def _fix_end(self):
        try:
            t1 = parse_time_loose(self.v_start.get())
            t2 = parse_time_loose(self.v_end.get())
        except ValueError:
            return
        self.v_start.set(f"{t1:%H:%M}")
        if (self.v_date.get().strip() == self.v_end_date.get().strip()) and t2 <= t1:
            self.v_end.set(f"{min(23, t1.hour + 1):02d}:{t1.minute:02d}")

    def save(self):
        title = self.v_title.get().strip()
        if not title:
            self.lbl_msg.configure(text="제목을 입력하세요.", foreground="#d33")
            return
        all_day = self.v_timed.get() != "timed"
        try:
            d1 = parse_date_loose(self.v_date.get(), date.today())
            end_txt = self.v_end_date.get().strip()
            d2 = parse_date_loose(end_txt, d1) if end_txt else d1
            if d2 < d1:
                d2 = d1
            if all_day:
                start, end = d1, d2 + timedelta(days=1)
            else:
                t1, t2 = parse_time_loose(self.v_start.get()), parse_time_loose(self.v_end.get())
                start, end = datetime.combine(d1, t1), datetime.combine(d2, t2)
                if end <= start:
                    self.lbl_msg.configure(text="끝나는 시간이 시작 시간보다 늦어야 합니다.", foreground="#d33")
                    return
        except ValueError:
            self.lbl_msg.configure(text="날짜(예: 2026-12-25, 12/25)와 시간(예: 14:30)을 확인하세요.",
                                   foreground="#d33")
            return
        if self.v_cal.get() not in self.cal_labels:
            self.lbl_msg.configure(text="캘린더를 선택하세요.", foreground="#d33")
            return
        cal = self.cals[self.cal_labels.index(self.v_cal.get())]
        loc = self.v_loc.get().strip()
        desc = self.t_desc.get("1.0", "end").strip()
        edit = self.edit
        if edit is None:
            self.app.cfg["last_calendar"] = cal["url"]
            self.app.cfg["add_timed"] = not all_day
            self.app._save_cfg()

        if self.app.demo and edit is not None:
            s = datetime.combine(start, time.min) if all_day else start
            e = datetime.combine(end, time.min) if all_day else end
            edit.title, edit.start, edit.end, edit.all_day = title, s.isoformat(), e.isoformat(), all_day
            edit.location, edit.description = loc, desc
            self.app.events.sort(key=lambda x: (x.start_dt, not x.all_day))
            self.win.destroy()
            self.app.events_changed()
            return
        if self.app.demo:
            s = datetime.combine(start, time.min) if all_day else start
            e = datetime.combine(end, time.min) if all_day else end
            self.app.events.append(Event(title, s.isoformat(), e.isoformat(), all_day, cal["name"], cal["url"],
                                         cal["color"], loc, desc, account=cal.get("account", "")))
            self.app.events.sort(key=lambda x: (x.start_dt, not x.all_day))
            self.win.destroy()
            self.app.events_changed()
            return

        acct = self.app.account_of(cal)
        if acct is None:
            self.lbl_msg.configure(text="이 캘린더의 계정을 찾을 수 없습니다. 새로고침 후 다시 시도하세요.")
            return
        self.btn_ok.set_enabled(False)
        self.lbl_msg.configure(text="저장 중…", foreground="#666")

        def work():
            prov = None
            try:
                prov = make_provider(acct)
                if prov is None:
                    raise RuntimeError("계정 로그인 정보가 없습니다. 설정에서 다시 연결하세요.")
                if edit is not None:
                    self.app._own_edits.add((edit.cal_url, edit.uid or edit.title))
                    prov.update_event(edit, title, start, end, all_day, loc,
                                      None if desc == edit.description.strip() else desc)
                else:
                    self.app._own_adds.add((cal["url"], title))
                    prov.add_event(cal["url"], title, start, end, all_day, loc, desc)
                self.app.q.put(("call", self._done))
            except Exception as ex:
                trace = "\n  ".join(getattr(prov, "trace", []) or [])
                log_error(f"add: {ex}\n  {trace}\n{dav_body(ex)}" + traceback.format_exc())
                msg = str(ex) if isinstance(ex, RuntimeError) else friendly_error(ex)
                self.app.q.put(("call", lambda: self._fail(msg)))

        threading.Thread(target=work, daemon=True).start()

    def _done(self):
        if self.win.winfo_exists():
            self.win.destroy()
        self.app.fetched_range = None
        self.app.refresh()

    def _fail(self, msg):
        if self.win.winfo_exists():
            self.btn_ok.set_enabled(True)
            self.lbl_msg.configure(text="⚠ " + msg, foreground="#d33")


class EventDialog:
    """일정 상세: 시간 · 캘린더 · 장소 · 메모 + 수정 · 삭제 · 웹에서 열기."""
    _cur = None

    def __init__(self, app: CalendarWidget, ev: Event, d: date):
        old = EventDialog._cur
        if old is not None:
            try:
                old.win.destroy()
            except tk.TclError:
                pass
        EventDialog._cur = self
        self.app, self.ev, self.d = app, ev, d
        self.win = w = tk.Toplevel(app.root)
        w.title("일정 정보")
        style_titlebar(w, app.is_dark())
        w.resizable(False, False)
        w.attributes("-topmost", True)
        kit = self.kit = UIKit(app, w)
        P, px = kit.P, kit.px
        w.configure(bg=P["bg"])
        frm = tk.Frame(w, bg=P["bg"])
        frm.pack(fill="both", expand=True, padx=px(24), pady=px(20))
        frm.columnconfigure(1, weight=1)
        self.editable, why = app.can_edit(ev)
        colr = app.col(ev)
        # 머리: 색 막대 + 제목
        head = tk.Frame(frm, bg=P["bg"])
        head.grid(row=0, column=0, columnspan=2, sticky="we", pady=(0, px(16)))
        tk.Label(head, image=app._rimg(max(3, px(5)), px(42), app.R, colr), bg=P["bg"], bd=0).pack(
            side="left", anchor="n", pady=(px(2), 0))
        tt = tk.Frame(head, bg=P["bg"])
        tt.pack(side="left", padx=(px(12), 0), fill="x")
        kit.lbl(tt, ev.title, 15, True, justify="left", wraplength=px(380)).pack(anchor="w")
        a = app.account_of(ev)
        kit.lbl(tt, ev.calendar + (f" · {account_label(a)}" if a else ""), 9, fg=P["sub"]).pack(anchor="w")
        # 내용
        sd = ev.start_dt
        when = when_text(ev)
        if len(ev.days()) == 1:  # 하루짜리는 날짜를 앞에 (여러 날 일정은 when_text 에 날짜가 있음)
            when = f"{sd.month}월 {sd.day}일 ({WEEKDAYS[sd.weekday()]})  " + ("하루 종일" if ev.all_day else when)
        rows = [("시간", when + ("  · 반복" if ev.recurring else ""))]
        if ev.location:
            rows.append(("장소", ev.location))
        if ev.description:
            desc = ev.description if len(ev.description) <= 600 else ev.description[:600] + "…"
            rows.append(("메모", desc))
        r = 1
        for name, val in rows:
            kit.lbl(frm, name, 10, fg=P["sub"]).grid(row=r, column=0, sticky="nw", pady=px(4), padx=(0, px(18)))
            kit.lbl(frm, val, 10, justify="left", wraplength=px(360)).grid(row=r, column=1, sticky="w", pady=px(4))
            r += 1
        if not self.editable:
            kit.lbl(frm, why, 9, fg=P["sub"], justify="left", wraplength=px(420)).grid(
                row=r, column=0, columnspan=2, sticky="w", pady=(px(12), 0))
            r += 1
        self.msg = kit.lbl(frm, "", 9, fg=P["danger"], justify="left", wraplength=px(420))
        self.msg.grid(row=r, column=0, columnspan=2, sticky="w", pady=(px(8), 0))
        r += 1
        btns = tk.Frame(frm, bg=P["bg"])
        btns.grid(row=r, column=0, columnspan=2, sticky="we", pady=(px(12), 0))
        self.btn_del = None
        if self.editable:
            self.btn_del = kit.btn(btns, "삭제", self.delete, "danger")
            self.btn_del.pack(side="left")
            self.btn_edit = kit.btn(btns, "수정", self.edit, "primary")
            self.btn_edit.pack(side="right")
        else:
            kit.btn(btns, "닫기", self.close).pack(side="right")
        if app.web_kind(ev) in ("google", "naver"):
            kit.btn(btns, "웹에서 열기 ↗", lambda: app.open_event_web(ev, d)).pack(side="right", padx=(0, px(8)))
        w.bind("<Escape>", lambda e: self.close())
        w.bind("<Return>", lambda e: self.edit() if self.editable else self.close())
        w.protocol("WM_DELETE_WINDOW", self.close)
        w.minsize(px(380), 0)
        center(w, app.root)
        w.focus_force()

    def close(self):
        if EventDialog._cur is self:
            EventDialog._cur = None
        try:
            self.win.destroy()
        except tk.TclError:
            pass

    def edit(self):
        self.close()
        AddEventDialog(self.app, self.ev.start_dt.date(), edit=self.ev)

    def delete(self):
        ev, app = self.ev, self.app
        if not messagebox.askyesno(APP_TITLE, f"'{ev.title}' 일정을 삭제할까요?\n\n캘린더에서도 지워지며 되돌릴 수 없습니다.",
                                   parent=self.win):
            return
        if app.demo:
            if ev in app.events:
                app.events.remove(ev)
            self.close()
            app.events_changed()
            return
        acct = app.account_of(ev)
        if acct is None:
            self.msg.configure(text="이 일정의 계정을 찾을 수 없습니다. 새로고침 후 다시 시도하세요.")
            return
        self.btn_del.set_enabled(False)
        self.btn_edit.set_enabled(False)
        self.msg.configure(text="삭제 중…", fg=self.kit.P["sub"])

        def work():
            prov = None
            try:
                prov = make_provider(acct)
                if prov is None:
                    raise RuntimeError("계정 로그인 정보가 없습니다. 설정에서 다시 연결하세요.")
                app._own_edits.add((ev.cal_url, ev.uid or ev.title))
                prov.delete_event(ev)
                app.q.put(("call", self._deleted))
            except Exception as ex:
                trace = "\n  ".join(getattr(prov, "trace", []) or [])
                log_error(f"delete: {ex}\n  {trace}\n{dav_body(ex)}" + traceback.format_exc())
                msg = str(ex) if isinstance(ex, RuntimeError) else friendly_error(ex)
                app.q.put(("call", lambda: self._failed(msg)))

        threading.Thread(target=work, daemon=True).start()

    def _deleted(self):
        if self.ev in self.app.events:
            self.app.events.remove(self.ev)
        self.close()
        self.app.events_changed()
        self.app.fetched_range = None
        self.app.refresh()

    def _failed(self, msg):
        try:
            self.btn_del.set_enabled(True)
            self.btn_edit.set_enabled(True)
            self.msg.configure(text="⚠ " + msg, fg=self.kit.P["danger"])
        except tk.TclError:
            pass


class DayWindow:
    """날짜를 누르면 뜨는 '그날 일정' 창 (하나를 재사용)."""
    _inst: "DayWindow | None" = None

    @classmethod
    def open(cls, app: CalendarWidget, d: date) -> "DayWindow":
        inst = cls._inst
        if inst is not None and inst.alive():
            inst.set_day(d)
            inst.win.deiconify()
            inst.bring_front()
        else:
            inst = cls._inst = cls(app, d)
        return inst

    @classmethod
    def redraw_open(cls, restyle=False):
        inst = cls._inst
        if inst is not None and inst.alive():
            if restyle:
                bg = inst.app.theme["bg"]
                inst.win.configure(bg=bg)
                inst.c.configure(bg=bg)
            inst.draw()

    def __init__(self, app: CalendarWidget, d: date):
        self.app, self.d, self.offset, self.total = app, d, 0, 0
        self.evs: list[Event] = []
        self.win = w = tk.Toplevel(app.root)
        w.configure(bg=app.theme["bg"])
        style_titlebar(w, app.is_dark())
        w.minsize(app.px(260), app.px(240))
        self.c = tk.Canvas(w, width=app.px(340), height=app.px(460), bg=app.theme["bg"],
                           highlightthickness=0, bd=0)
        self.c.pack(fill="both", expand=True)
        c = self.c
        c.bind("<Configure>", lambda e: self.draw())
        c.bind("<ButtonRelease-1>", self._click)
        c.bind("<Double-Button-1>", self._double)
        c.bind("<MouseWheel>", self._wheel)
        c.bind("<Motion>", self._motion)
        c.bind("<Leave>", lambda e: self.app._hl(self.c, None))
        w.bind("<Escape>", lambda e: self.close())
        w.bind("<Left>", lambda e: self.set_day(self.d - timedelta(days=1)))
        w.bind("<Right>", lambda e: self.set_day(self.d + timedelta(days=1)))
        w.protocol("WM_DELETE_WINDOW", self.close)
        self._place()
        self.set_day(d)
        self.bring_front()

    def bring_front(self):
        """다른 앱 뒤에 열리지 않도록 잠깐 맨 위로 올렸다가, 위젯 설정에 맞춰 되돌림."""
        w = self.win
        keep = bool(self.app.overlay or self.app.cfg.get("topmost"))
        w.attributes("-topmost", True)
        w.lift()
        w.focus_force()
        w.after(600, lambda: self.alive() and w.attributes("-topmost", keep))

    def alive(self) -> bool:
        try:
            return bool(self.win.winfo_exists())
        except Exception:
            return False

    def _place(self):
        a, r = self.app, self.app.root
        ww, wh = a.px(340), a.px(460)
        sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
        if a._visible():
            x = r.winfo_x() - ww - a.px(20)
            if x < 0:
                x = r.winfo_x() + r.winfo_width() + a.px(12)
            y = r.winfo_y()
        else:
            x, y = (sw - ww) // 2, (sh - wh) // 3
        x = max(0, min(x, sw - ww - 10))
        y = max(0, min(y, sh - wh - 60))
        self.win.geometry(f"{ww}x{wh}+{x}+{y}")

    def set_day(self, d: date):
        self.d, self.offset = d, 0
        self.win.title(f"{d.month}월 {d.day}일 ({WEEKDAYS[d.weekday()]}) - {APP_TITLE}")
        a = self.app
        if a.fetched_range and not (a.fetched_range[0] <= d < a.fetched_range[1]):
            a._select(d)
        self.draw()

    def draw(self):
        a, c, t = self.app, self.c, self.app.theme
        c.delete("all")
        self.evs = []
        W, H = c.winfo_width(), c.winfo_height()
        if W < 20:
            W, H = a.px(340), a.px(460)
        P, d = a.px(16), self.d
        c.create_text(P, a.px(28), anchor="w", text=f"{d.month}월 {d.day}일 {WEEKDAYS[d.weekday()]}요일",
                      font=a.f_title, fill=t["fg"])
        n = len(a.events_on(d))
        rel = "오늘" if d == date.today() else "내일" if d == date.today() + timedelta(days=1) else f"{d.year}년"
        c.create_text(P, a.px(52), anchor="w", text=f"{rel} · " + (f"일정 {n}개" if n else "일정 없음"),
                      font=a.f_small, fill=t["sub"])
        x = W - a.px(10)
        for key, txt in reversed([("prev", "‹"), ("next", "›"), ("add", "＋")]):
            bw = a.f_icon.measure(txt) + a.px(16)
            c.create_rectangle(x - bw, a.px(14), x, a.px(42), fill=t["bg"], outline="", tags=(f"btn:{key}",))
            c.create_text(x - bw / 2, a.px(28), text=txt, font=a.f_icon, fill=t["sub"], tags=(f"btn:{key}",))
            x -= bw
        c.create_line(P, a.px(68), W - P, a.px(68), fill=t["line"])

        def tag_fn(ev, _d):
            self.evs.append(ev)
            return f"wev:{len(self.evs) - 1}"
        self.total = a._draw_day_detail(c, d, P, a.px(78), W - P, H - a.px(10), self.offset, tag_fn)

    def _tags(self):
        items = self.c.find_withtag("current")
        return self.c.gettags(items[0]) if items else ()

    def _motion(self, e):
        tags = self._tags()
        key = next((t for t in tags if t.startswith("wev:")), None)
        self.app._hl(self.c, key)
        self.c.configure(cursor="hand2" if (key or any(t.startswith("btn:") for t in tags)) else "")

    def _click(self, e):
        for tg in self._tags():
            if tg == "btn:prev":
                self.set_day(self.d - timedelta(days=1))
            elif tg == "btn:next":
                self.set_day(self.d + timedelta(days=1))
            elif tg == "btn:add":
                self.app.open_add_event(self.d)
            elif tg.startswith("wev:"):
                self.app.open_event(self.evs[int(tg[4:])], self.d)
                return

    def _double(self, e):
        for tg in self._tags():
            if tg.startswith("btn:"):
                return
            if tg.startswith("wev:"):
                return
        self.app.open_add_event(self.d)

    def _wheel(self, e):
        self.offset = max(0, min(self.offset + (-1 if e.delta > 0 else 1), max(0, self.total - 1)))
        self.draw()

    def close(self):
        try:
            self.win.destroy()
        except Exception:
            pass


def center(win: tk.Toplevel, ref: tk.Misc):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    x = min(max(ref.winfo_rootx() - w - 12, 10), sw - w - 10)
    y = min(max(ref.winfo_rooty(), 10), sh - h - 50)
    win.geometry(f"+{x}+{y}")


_LOCK = None


def single_instance() -> bool:
    """중복 실행 방지 (Windows 뮤텍스 / Mac 잠금 파일)."""
    if not IS_WIN:
        global _LOCK
        try:
            import fcntl
            os.makedirs(CONFIG_DIR, exist_ok=True)
            _LOCK = open(os.path.join(CONFIG_DIR, ".lock"), "w")
            fcntl.flock(_LOCK, fcntl.LOCK_EX | fcntl.LOCK_NB)
            return True
        except BlockingIOError:
            return False
        except Exception:
            return True
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.CreateMutexW(None, False, f"Local\\{APP_NAME}Mutex")
        return kernel32.GetLastError() != 183  # ERROR_ALREADY_EXISTS
    except Exception:
        return True


def selftest(url: str, out_path: str):
    """진단용: 지정한 CalDAV 서버에 접속해 캘린더/일정 수를 파일로 기록 (exe 패키징 검증용)."""
    try:
        api = NaverCalDAV(url, os.environ.get("NCW_TEST_USER", "test"), os.environ.get("NCW_TEST_PW", "test"))
        today = date.today()
        evs, cals = api.fetch_events(today - timedelta(days=7), today + timedelta(days=21), set(), {})
        import keyring  # noqa: F401  (번들 포함 여부 확인)
        msg = f"OK calendars={len(cals)} events={len(evs)} keyring={keyring.get_keyring().__class__.__name__}"
    except Exception:
        msg = "FAIL\n" + traceback.format_exc()
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(msg)


def main():
    if "--selftest" in sys.argv:
        i = sys.argv.index("--selftest")
        selftest(sys.argv[i + 1], sys.argv[i + 2])
        return
    demo = "--demo" in sys.argv
    if not demo and not single_instance():
        return
    if not demo:
        migrate_legacy()
    enable_dpi_awareness()
    try:
        CalendarWidget(demo=demo).run()
    except Exception:
        log_error("fatal: " + traceback.format_exc())
        raise


if __name__ == "__main__":
    main()
