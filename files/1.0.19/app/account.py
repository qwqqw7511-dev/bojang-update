"""회원가입·로그인 — GMC와 같은 서버(gmc_access 표)를 쓰되, 승인은 프로그램마다 따로. (SM님 2026-12-05/06)

* 처음 한 번: GMC와 같은 아이디·실명·비밀번호로 가입 → 서버에 보장분석 '승인 대기'로 등록
  → SM님이 승인하면 사용. GMC 승인과 보장분석 승인은 따로다 (GMC에서 승인됐어도 보장분석은 다시 승인).
  서버 칸 bojang_status, RPC gmc_request_app / gmc_check_app (p_app='bojang').
  서버에 이 칸·RPC가 아직 없으면(SQL 실행 전) 예전처럼 GMC 승인(status, gmc_request_access/gmc_check_status)을 쓴다.
* 다음부터: 이 PC에 기억해 둔 아이디로 자동 로그인, 켤 때마다 서버에서 승인·차단·PC 상태 확인.
* (SM님 2026-12-07 "GMC와 같은 규칙", GMC 0.12.54~0.12.58과 같은 방식)
  - 한 아이디는 PC 1대: 처음 승인 확인을 받은 PC가 서버에 등록되고, 다른 PC에서는 막는다 (관리자가 'PC 초기화').
  - 서버에 못 닿으면(인터넷 끊김·서버 설정 파일 없음) 이 PC에서 마지막 승인 확인 뒤 7일 안일 때만 쓴다.
    그 기록은 DPAPI로 감싸 이 PC·이 윈도 사용자만 읽는다. PC 시계를 1시간 넘게 되돌리면 막는다.
  - 관리자 PC도 서버 확인을 건너뛰지 않는다 (관리자 설정 파일 하나로 확인을 건너뛰던 것을 없앰).

서버로 가는 것: 아이디 해시·아이디·실명·PC 표시값(윈도 고유번호의 해시)뿐. 고객 자료·분석 내용은 절대 보내지 않는다.
비밀번호는 이 PC에만 PBKDF2 해시로 저장한다 (원문 저장 안 함, 서버에 안 보냄).
"""
import hashlib
import hmac
import json
import os
import re
import subprocess
import threading
import time
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "server_config.json")     # url + anon_key (GMC와 같은 공개용 키)
SALT = "GMC-ROSTER-v1:"        # GMC access_server.py와 같아야 같은 아이디 = 같은 승인
USER_RE = re.compile(r"^[A-Za-z0-9_.\-]{3,32}$")       # GMC 아이디 규칙과 같음
ITERATIONS = 200_000
CURL = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "curl.exe")
VALID = ("pending", "approved", "revoked", "unknown")
WATCH_SECONDS = 600            # 쓰는 중에도 10분마다 승인 상태 다시 확인

APP_NAME = "보장분석 자동 기입"


# ---------- 이 PC에 저장 ----------
def data_dir():
    d = os.environ.get("BOJANG_ACCOUNT_DIR")       # 검사용
    if not d:
        d = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "보장분석자동기입")
    return d


def account_path():
    return os.path.join(data_dir(), "account.json")


def load_local():
    try:
        with open(account_path(), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) and d.get("username") else None
    except (OSError, ValueError):
        return None


def save_local(d):
    os.makedirs(data_dir(), exist_ok=True)
    tmp = account_path() + ".part"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, account_path())


def hash_password(pw):
    salt = os.urandom(16)
    return salt.hex() + ":" + hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, ITERATIONS).hex()


def verify_password(pw, stored):
    try:
        s, d = stored.split(":", 1)
        got = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), bytes.fromhex(s), ITERATIONS).hex()
        return hmac.compare_digest(got, d)
    except Exception:   # noqa: BLE001
        return False


# ---------- 서버 ----------
def id_hash(username):
    return hashlib.sha256((SALT + (username or "").strip().lower()).encode("utf-8")).hexdigest()


def admin_config_path():
    return os.path.join(os.environ.get("LOCALAPPDATA", ""), "GMC", "admin_config.json")


def admin_config():
    """관리자 설정 {url, service_role_key}. 관리자 PC가 아니거나 내용이 맞지 않으면 None.
    이 키는 서버 전체 권한이라 SM님 PC에만 있다 — 화면·기록에 절대 쓰지 않는다."""
    try:
        with open(admin_config_path(), encoding="utf-8-sig") as f:
            cfg = json.load(f)
        if cfg.get("url") and cfg.get("service_role_key"):
            return cfg
    except (OSError, ValueError, AttributeError):
        pass
    return None


def is_admin():
    """관리자 화면(빨간 머리띠·가입자 관리)을 보여 줄지."""
    return admin_config() is not None


def load_config(path=None):
    try:
        with open(path or CONFIG_PATH, encoding="utf-8-sig") as f:
            cfg = json.load(f)
        if cfg.get("url") and cfg.get("anon_key"):
            return cfg
    except (OSError, ValueError, AttributeError):
        pass
    return None


APP_KEY = "bojang"             # 서버에서 이 프로그램을 부르는 이름 (gmc_access.bojang_status)
MISSING = "__missing__"        # 서버에 그 RPC가 아직 없음(HTTP 404) → 예전 RPC로


def _curl(args, payload, timeout):
    """curl 실행 → (HTTP 코드, 본문 글자). 인터넷·실행 실패면 (0, '')."""
    try:
        out = subprocess.run(args + ["-w", "\n%{http_code}"],
                             input=None if payload is None else json.dumps(payload).encode("utf-8"),
                             capture_output=True, timeout=timeout,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:   # noqa: BLE001
        return 0, ""
    if out.returncode != 0:
        return 0, ""
    body, _, code = out.stdout.decode("utf-8", "replace").rpartition("\n")
    try:
        return int(code.strip()), body.strip()
    except ValueError:
        return 0, ""


def _rpc(cfg, fn, payload):
    """Supabase RPC. 성공하면 결과, 서버에 그 함수가 없으면 MISSING, 실패(인터넷·서버)면 None."""
    url = cfg["url"].rstrip("/") + "/rest/v1/rpc/" + fn
    key = cfg["anon_key"]
    code, txt = _curl([CURL, "-sS", "-X", "POST", url, "-H", "apikey: " + key, "-H", "Authorization: Bearer " + key,
                       "-H", "Content-Type: application/json", "--data-binary", "@-", "--max-time", "6"],
                      payload, 10)
    if code == 404:
        return MISSING
    if not 200 <= code < 300 or not txt:
        return None
    try:
        return json.loads(txt)
    except ValueError:
        return txt.strip('"') or None


def server_status(username, display="", register=False, cfg=None):
    """이 프로그램(보장분석)의 승인 상태 'approved'|'pending'|'revoked'|'unknown', 서버에 못 닿으면 None.
    register=True면 처음 보는 아이디를 '승인 대기'로 등록하고 실명을 함께 보낸다(가입자 관리에 이름이 뜸).
    서버에 프로그램별 RPC가 아직 없으면 예전 GMC 공통 RPC를 쓴다."""
    cfg = cfg if cfg is not None else load_config()
    if not cfg:
        return None
    h = id_hash(username)
    if register:
        r = _rpc(cfg, "gmc_request_app", {"p_id_hash": h, "p_username": username, "p_display": display or "",
                                          "p_app": APP_KEY})
        if r == MISSING:
            r = _rpc(cfg, "gmc_request_access", {"p_id_hash": h, "p_username": username, "p_display": display or ""})
    else:
        r = _rpc(cfg, "gmc_check_app", {"p_id_hash": h, "p_app": APP_KEY})
        if r == MISSING:
            r = _rpc(cfg, "gmc_check_status", {"p_id_hash": h})
    return r if r in VALID else None


_DEV_SALT = "GMC-DEVICE-v1:"   # GMC access_server.device_id와 같아야 같은 PC = 같은 값
_DEVICE = []


def device_id():
    """이 PC 표시값(64자리) = sha256('GMC-DEVICE-v1:' + 윈도 MachineGuid 소문자). 원래 번호는 보내지 않는다.
    못 읽으면 'name:' + 컴퓨터 이름."""
    if _DEVICE:
        return _DEVICE[0]
    try:
        import winreg
        k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0,
                           winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0))
        guid = str(winreg.QueryValueEx(k, "MachineGuid")[0])
    except Exception:   # noqa: BLE001
        guid = "name:" + os.environ.get("COMPUTERNAME", "")
    _DEVICE.append(hashlib.sha256((_DEV_SALT + guid.strip().lower()).encode("utf-8")).hexdigest())
    return _DEVICE[0]


VALID_DEV = ("approved", "other_device", "pending", "revoked", "unknown")


def device_status(username, cfg=None):
    """승인 + 이 PC 확인: 'approved'|'other_device'|'pending'|'revoked'|'unknown', 서버에 못 닿으면 None.
    승인됐고 서버에 PC가 아직 없으면 서버가 이 PC를 등록한다. 서버에 그 함수가 없으면(404) 예전 gmc_check_app."""
    cfg = cfg if cfg is not None else load_config()
    if not cfg:
        return None
    r = _rpc(cfg, "gmc_check_app_device", {"p_id_hash": id_hash(username), "p_app": APP_KEY, "p_device": device_id()})
    if r == MISSING:
        return server_status(username, register=False, cfg=cfg)
    return r if r in VALID_DEV else None


# ---------- 오프라인 7일 (GMC auth.server_gate와 같은 규칙) ----------
OFFLINE_DAYS = 7
CLOCK_SLACK = 3600             # PC 시계가 이 PC에서 본 가장 늦은 시각보다 1시간 넘게 이르면 되돌린 것으로 봄


def _protect(data, decrypt=False):
    """Windows DPAPI (이 윈도 사용자만 풀 수 있음). GMC core.protect와 같음."""
    import ctypes
    from ctypes import wintypes

    class Blob(ctypes.Structure):
        _fields_ = [("size", wintypes.DWORD), ("data", ctypes.POINTER(ctypes.c_ubyte))]
    raw = ctypes.create_string_buffer(data, len(data))
    src = Blob(len(data), ctypes.cast(raw, ctypes.POINTER(ctypes.c_ubyte)))
    dst = Blob()
    api = ctypes.windll.crypt32.CryptUnprotectData if decrypt else ctypes.windll.crypt32.CryptProtectData
    api.argtypes = [ctypes.POINTER(Blob), ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
                    wintypes.DWORD, ctypes.POINTER(Blob)]
    api.restype = wintypes.BOOL
    if not api(ctypes.byref(src), None, None, None, None, 1, ctypes.byref(dst)):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(dst.data, dst.size)
    finally:
        ctypes.windll.kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        ctypes.windll.kernel32.LocalFree(dst.data)


def seen_path():
    return os.path.join(data_dir(), "seen.dat")


def _seen_load():
    """{'users': {아이디: {'at', 'device'}}, 'clock': 본 가장 늦은 시각}. 없거나 고친 흔적(못 풂)이면 빈 기록."""
    try:
        with open(seen_path(), "rb") as f:
            d = json.loads(_protect(f.read(), decrypt=True).decode("utf-8"))
        return d if isinstance(d, dict) else {}
    except Exception:   # noqa: BLE001
        return {}


def _seen_save(d):
    try:
        os.makedirs(data_dir(), exist_ok=True)
        tmp = seen_path() + ".part"
        with open(tmp, "wb") as f:
            f.write(_protect(json.dumps(d).encode("utf-8")))
        os.replace(tmp, seen_path())
    except Exception:   # noqa: BLE001
        pass


def _mark_seen(username):
    d = _seen_load()
    users = d.get("users") if isinstance(d.get("users"), dict) else {}
    users[username.strip().lower()] = {"at": time.time(), "device": device_id()}
    d["users"], d["clock"] = users, time.time()
    _seen_save(d)


def _clock_back():
    """PC 시계를 되돌렸으면 True. 아니면 '본 가장 늦은 시각'을 앞으로 당겨 적는다."""
    d = _seen_load()
    try:
        last = float(d.get("clock") or 0)
    except (TypeError, ValueError):
        last = 0.0
    now = time.time()
    if now > last + 60:
        d["clock"] = now
        _seen_save(d)
    return now < last - CLOCK_SLACK


def _offline_verdict(username):
    rec = (_seen_load().get("users") or {}).get(username.strip().lower())
    if not isinstance(rec, dict) or rec.get("device") != device_id():
        return "offline_never"
    try:
        age = time.time() - float(rec.get("at") or 0)
    except (TypeError, ValueError):
        return "offline_never"
    return "ok" if -300 <= age <= OFFLINE_DAYS * 86400 else "offline_expired"


def decide(username, display="", cfg=None):
    """켤 때 판정: 'ok' | 'pending' | 'revoked' | 'other_device' | 'offline_never' | 'offline_expired' | 'offline_clock'."""
    st = device_status(username, cfg=cfg)
    if st == "unknown":           # 서버 명단에 없음(삭제됨 등) → 다시 승인 대기로 신청
        st = server_status(username, display, register=True, cfg=cfg)
        if st == "approved":      # (예전 서버) 신청하자마자 승인 → 이 PC 확인
            st = device_status(username, cfg=cfg)
    if st == "approved":
        _mark_seen(username)
        return "ok"
    if st in ("revoked", "other_device"):
        return st
    if st in ("pending", "unknown"):
        return "pending"
    if _clock_back():             # 서버에 못 닿음(끊김·설정 파일 없음·서버 오류)
        return "offline_clock"
    return _offline_verdict(username)


# ---------- 관리자: 가입자 관리 (보장분석 승인 = bojang_status, GMC 승인과 따로) ----------
STATUS_NAME = {"pending": "승인 대기", "approved": "사용 중", "revoked": "차단됨"}


class MissingColumn(RuntimeError):
    """서버 표에 bojang_status 칸이 아직 없음(SQL 실행 전) → 예전 공통 status 칸으로."""


# 마지막으로 본 서버 방식: True = 보장분석 따로 승인, False = 예전 GMC 공통, None = 아직 모름 (화면 문구용)
_admin_mode = {"separate": None}


def separate_approval():
    return _admin_mode["separate"]


def _admin_req(cfg, method, path, payload=None):
    """관리자 키로 gmc_access 표를 직접 읽고 고친다. 실패하면 RuntimeError, 칸이 없으면 MissingColumn."""
    key = cfg["service_role_key"]
    args = [CURL, "-sS", "-X", method, cfg["url"].rstrip("/") + "/rest/v1/" + path,
            "-H", "apikey: " + key, "-H", "Authorization: Bearer " + key,
            "-H", "Content-Type: application/json", "-H", "Prefer: return=representation", "--max-time", "8"]
    if payload is not None:
        args += ["--data-binary", "@-"]
    code, txt = _curl(args, payload, 12)
    if code == 0:
        raise RuntimeError("서버에 연결하지 못했습니다")
    if code >= 400:
        if code == 400 and ("42703" in txt or "PGRST204" in txt):   # 없는 칸 (읽기 / 고치기)
            raise MissingColumn("bojang_status 칸 없음")
        raise RuntimeError("서버가 거절했습니다 (번호 %d)" % code)
    return json.loads(txt) if txt else []


def _sort_rows(rows, when_key):
    rows = sorted((r for r in rows if isinstance(r, dict)), key=lambda r: r.get(when_key) or "", reverse=True)
    order = {"pending": 0, "approved": 1, "revoked": 2}
    return sorted(rows, key=lambda r: order.get(r.get("status"), 3))


def admin_list(cfg=None):
    """보장분석 가입자 [{username, display, status, id_hash, requested_at}] — 승인 대기 먼저, 최근 신청 먼저.
    status = 보장분석 승인(bojang_status). 보장분석을 신청하지 않은 GMC 팀원은 목록에 없다.
    서버에 그 칸이 없으면 예전처럼 GMC 공통 명단."""
    cfg = cfg or admin_config()
    if not cfg:
        raise RuntimeError("관리자 PC가 아닙니다")
    for cols in (",bojang_device,bojang_device_at", ""):   # PC 칸이 아직 없는 서버면 PC 표시 없이
        try:
            rows = _admin_req(cfg, "GET", "gmc_access?select=username,display,id_hash,bojang_status,bojang_requested_at"
                                          + cols + "&bojang_status=not.is.null&order=bojang_requested_at")
            _admin_mode["separate"] = True
            rows = [dict(r, status=r.get("bojang_status"), requested_at=r.get("bojang_requested_at"))
                    for r in rows if isinstance(r, dict)]
            return _sort_rows(rows, "requested_at")
        except MissingColumn:
            pass
    _admin_mode["separate"] = False
    rows = _admin_req(cfg, "GET", "gmc_access?select=username,display,status,id_hash,requested_at&order=requested_at")
    return _sort_rows(rows, "requested_at")


def admin_set_status(id_hash_val, status, cfg=None):
    if status not in STATUS_NAME:
        raise ValueError("bad status: " + str(status))
    if not re.fullmatch(r"[0-9a-f]{64}", id_hash_val or ""):
        raise ValueError("bad id_hash")
    cfg = cfg or admin_config()
    if not cfg:
        raise RuntimeError("관리자 PC가 아닙니다")
    path = "gmc_access?id_hash=eq." + id_hash_val
    try:
        r = _admin_req(cfg, "PATCH", path, {"bojang_status": status})
        _admin_mode["separate"] = True
        return r
    except MissingColumn:
        _admin_mode["separate"] = False
    return _admin_req(cfg, "PATCH", path, {"status": status})


def admin_reset_device(id_hash_val, cfg=None):
    """PC 초기화: 등록된 PC를 지운다 → 그 아이디로 처음 켜는 PC가 새로 등록된다."""
    if not re.fullmatch(r"[0-9a-f]{64}", id_hash_val or ""):
        raise ValueError("bad id_hash")
    cfg = cfg or admin_config()
    if not cfg:
        raise RuntimeError("관리자 PC가 아닙니다")
    return _admin_req(cfg, "PATCH", "gmc_access?id_hash=eq." + id_hash_val,
                      {"bojang_device": None, "bojang_device_at": None})


def admin_pending_count(cfg=None):
    """보장분석 승인 대기 인원. 서버에 못 닿으면 None."""
    cfg = cfg or admin_config()
    if not cfg:
        return None
    try:
        try:
            n = len(_admin_req(cfg, "GET", "gmc_access?bojang_status=eq.pending&select=id_hash"))
            _admin_mode["separate"] = True
            return n
        except MissingColumn:
            _admin_mode["separate"] = False
        return len(_admin_req(cfg, "GET", "gmc_access?status=eq.pending&select=id_hash"))
    except (RuntimeError, ValueError):
        return None


def admin_note():
    """가입자 관리 안내 한 줄 (서버 방식에 따라)."""
    if separate_approval() is False:
        return "GMC와 같은 명단입니다. 여기서 승인·차단하면 GMC에도 똑같이 적용됩니다."
    return "보장분석 승인은 GMC와 따로입니다. 여기서 승인·차단해도 GMC에는 영향이 없습니다."


def check_input(username, realname, pw, pw2):
    """가입 입력 확인. 문제가 있으면 쉬운 말 한 줄, 없으면 None."""
    username = (username or "").strip()
    if not USER_RE.match(username):
        return "아이디는 GMC와 같은 아이디로, 영문·숫자 3~32자로 적어 주세요."
    if len((realname or "").strip()) < 2:
        return "이름(실명)을 적어 주세요. SM님이 누구인지 알아보고 승인합니다."
    if len(pw or "") < 8:
        return "비밀번호를 8자 이상 적어 주세요."
    if pw != pw2:
        return "비밀번호 확인이 다릅니다."
    return None


def signup(username, realname, pw, cfg=None):
    """이 PC에 계정을 저장하고 서버에 신청한다. 돌려주는 값은 decide()와 같음."""
    username, realname = username.strip(), realname.strip()
    save_local({"username": username, "realname": realname, "password": hash_password(pw),
                "remember": True, "created": datetime.now().strftime("%Y-%m-%d %H:%M")})
    st = server_status(username, realname, register=True, cfg=cfg)
    if st == "revoked":
        return "revoked"
    if st in ("pending", "unknown"):
        return "pending"
    return decide(username, realname, cfg=cfg)   # 승인됐거나 서버에 못 닿음 → 이 PC 확인·오프라인 기한


# ---------- 쓰는 중 다시 확인 ----------
_state = {"result": "ok", "user": None}


GATE_MSG = {
    "revoked": "사용이 중지된 아이디입니다. SM님께 문의해 주세요.",
    "pending": "아직 SM님 승인 전입니다. 승인되면 다시 켜 주세요.",
    "other_device": "이 아이디는 다른 PC에 등록되어 있습니다. PC를 바꾸려면 SM님께 'PC 초기화'를 요청하세요.",
    "offline_never": "이 PC에서 처음 쓸 때는 인터넷에 연결되어 있어야 합니다. 인터넷 연결 후 다시 켜 주세요.",
    "offline_expired": f"인터넷 연결 없이 {OFFLINE_DAYS}일이 지났습니다. 인터넷 연결 후 다시 켜 주세요.",
    "offline_clock": "PC 시계가 뒤로 바뀐 것 같습니다. 날짜·시각을 맞추고 인터넷 연결 후 다시 켜 주세요.",
}


def blocked():
    """쓰는 중 막혔으면 안내 글, 아니면 None. (분석표 만들기 누를 때 확인)"""
    r = _state["result"]
    return None if r == "ok" else GATE_MSG.get(r, GATE_MSG["pending"])


VERSION_RE = re.compile(r"^\d+\.\d+(\.\d+)?$")


def log_version(username, version, cfg=None):
    """이 PC에서 쓰는 보장분석 버전을 서버에 남긴다 (관리자 계정 관리 화면의 '전분석 v…'·업데이트 필요 표시용).
    보내는 것: 아이디 해시·'bojang'·버전 글자뿐 (고객 자료 없음). 서버 답 'ok'|'skip'|'error', 못 닿으면 None."""
    cfg = cfg if cfg is not None else load_config()
    version = str(version or "").strip()
    if not cfg or not (username or "").strip() or not VERSION_RE.match(version) or len(version) > 20:
        return None
    r = _rpc(cfg, "gmc_log_version", {"p_id_hash": id_hash(username), "p_app": APP_KEY, "p_version": version})
    return r if r in ("ok", "skip", "error") else None


def log_version_async(acct):
    """켤 때·로그인할 때 뒤에서 한 번 버전을 남긴다. 실패·오프라인·서버 오류는 조용히 무시 (화면을 막지 않음)."""
    def run():
        try:
            import version as _v
            log_version((acct or {}).get("username", ""), getattr(_v, "VERSION", ""))
        except Exception:   # noqa: BLE001
            pass
    try:
        threading.Thread(target=run, daemon=True).start()
    except Exception:   # noqa: BLE001
        pass


def start_watch(acct):
    """켜 둔 동안 10분마다 승인 상태를 뒤에서 확인한다 (화면을 막지 않음).
    켤 때(자동 로그인)와 가입·로그인 뒤에 불리므로, 이때 버전도 한 번 남긴다."""
    _state["user"] = acct
    log_version_async(acct)

    def loop():
        while True:
            time.sleep(WATCH_SECONDS)
            try:
                _state["result"] = decide(acct["username"], acct.get("realname", ""))
            except Exception:   # noqa: BLE001
                pass
    threading.Thread(target=loop, daemon=True).start()


# ---------- 화면 ----------
def gate(ui):
    """프로그램 창을 열기 전에 부른다. 써도 되면 True, 닫아야 하면 False.
    ui = gui 모듈 (색·글꼴·RoundButton·Card를 같이 씀)."""
    acct = load_local()
    if acct and acct.get("remember", True):
        import wx
        with wx.BusyCursor():
            r = decide(acct["username"], acct.get("realname", ""))
        if r == "ok":
            _state["result"] = "ok"
            start_watch(acct)
            return True
        dlg = AccountDialog(ui, mode=r, acct=acct)
    else:
        dlg = AccountDialog(ui, mode="signup")
    ok = dlg.ShowModal() == 5100
    dlg.Destroy()
    if ok:
        start_watch(load_local() or {})
    return ok


def _dialog_class():
    import wx

    class _AccountDialog(wx.Dialog):
        OK_CODE = 5100

        def __init__(self, ui, mode, acct=None):
            super().__init__(None, title=APP_NAME, style=wx.DEFAULT_DIALOG_STYLE)
            self.ui, self.acct = ui, acct
            C, F = ui.C, ui.F
            if os.path.exists(getattr(ui, "ICON_PATH", "")):
                try:
                    self.SetIcons(wx.IconBundle(ui.ICON_PATH, wx.BITMAP_TYPE_ICO))
                except Exception:   # noqa: BLE001
                    pass
            if hasattr(ui, "tint_titlebar"):
                try:
                    ui.tint_titlebar(self)
                except Exception:   # noqa: BLE001
                    pass
            root = wx.Panel(self)
            root.SetBackgroundColour(C(ui.BG))
            D = self.FromDIP

            # 남색 머리
            hp = wx.Panel(root)
            hp.SetBackgroundColour(C(ui.NAVY))
            self.h_title = wx.StaticText(hp, label="")
            self.h_title.SetFont(F(15, heavy=True))
            self.h_title.SetForegroundColour(C(ui.WHITE))
            self.h_sub = wx.StaticText(hp, label="")
            self.h_sub.SetFont(F(10))
            self.h_sub.SetForegroundColour(C("#c9d4ea"))
            hs = wx.BoxSizer(wx.VERTICAL)
            hs.Add(self.h_title, 0)
            hs.Add(self.h_sub, 0, wx.TOP, D(4))
            hpad = wx.BoxSizer(wx.VERTICAL)
            hpad.Add(hs, 0, wx.ALL, D(20))
            hp.SetSizer(hpad)

            # 가입 카드
            self.card = ui.Card(root)
            cs = wx.BoxSizer(wx.VERTICAL)
            self.f_user = self._field(cs, "아이디", "GMC와 같은 아이디")
            self.f_name = self._field(cs, "이름 (실명)", "예: 홍길동")
            self.f_pw = self._field(cs, "비밀번호", "8자 이상", wx.TE_PASSWORD)
            self.f_pw2 = self._field(cs, "비밀번호 확인", "한 번 더", wx.TE_PASSWORD)
            self.err = wx.StaticText(self.card, label="")
            self.err.SetFont(F(10, True))
            self.err.SetForegroundColour(C(ui.RED))
            cs.Add(self.err, 0, wx.BOTTOM, D(6))
            self.go = ui.RoundButton(self.card, "가입하고 시작", "primary", height=48, font=F(12, heavy=True))
            self.go.Bind(wx.EVT_BUTTON, self.on_signup)
            cs.Add(self.go, 0, wx.EXPAND)
            cp = wx.BoxSizer(wx.VERTICAL)
            cp.Add(cs, 1, wx.EXPAND | wx.ALL, D(18))
            self.card.SetSizer(cp)
            self.f_pw2.Bind(wx.EVT_TEXT_ENTER, self.on_signup)
            for a, b in ((self.f_user, self.f_name), (self.f_name, self.f_pw), (self.f_pw, self.f_pw2)):
                a.Bind(wx.EVT_TEXT_ENTER, lambda e, b=b: b.SetFocus())

            # 승인 대기·차단 카드
            self.wait = ui.Card(root)
            ws = wx.BoxSizer(wx.VERTICAL)
            self.w_msg = wx.StaticText(self.wait, label="")
            self.w_msg.SetFont(F(11))
            self.w_msg.SetForegroundColour(C(ui.INK))
            ws.Add(self.w_msg, 0, wx.EXPAND | wx.BOTTOM, D(14))
            row = wx.BoxSizer(wx.HORIZONTAL)
            self.retry = ui.RoundButton(self.wait, "승인됐는지 다시 확인", "primary", height=44, font=F(11, True))
            self.retry.Bind(wx.EVT_BUTTON, self.on_retry)
            close = ui.RoundButton(self.wait, "닫기", "outline", height=44, font=F(11, True))
            close.Bind(wx.EVT_BUTTON, lambda e: self.EndModal(wx.ID_CANCEL))
            row.Add(self.retry, 1, wx.RIGHT, D(10))
            row.Add(close, 0)
            ws.Add(row, 0, wx.EXPAND)
            wp = wx.BoxSizer(wx.VERTICAL)
            wp.Add(ws, 1, wx.EXPAND | wx.ALL, D(18))
            self.wait.SetSizer(wp)

            body = wx.BoxSizer(wx.VERTICAL)
            body.Add(self.card, 0, wx.EXPAND)
            body.Add(self.wait, 0, wx.EXPAND)
            rs = wx.BoxSizer(wx.VERTICAL)
            rs.Add(hp, 0, wx.EXPAND)
            rs.Add(body, 0, wx.EXPAND | wx.ALL, D(20))
            rs.SetMinSize(D(wx.Size(460, -1)))     # 세 화면 모두 같은 너비
            root.SetSizer(rs)
            self.root = root
            self.Bind(wx.EVT_CHAR_HOOK, self.on_key)
            self.show(mode)

        def _field(self, sizer, label, hint, style=0):
            import wx
            ui, D = self.ui, self.FromDIP
            t = wx.StaticText(self.card, label=label)
            t.SetFont(ui.F(10, True))
            t.SetForegroundColour(ui.C(ui.INK))
            c = wx.TextCtrl(self.card, style=wx.TE_PROCESS_ENTER | style)
            c.SetFont(ui.F(11.5))
            c.SetHint(hint)
            sizer.Add(t, 0, wx.BOTTOM, D(5))
            sizer.Add(c, 0, wx.EXPAND | wx.BOTTOM, D(12))
            return c

        def on_key(self, e):
            import wx
            if e.GetKeyCode() == wx.WXK_ESCAPE:
                self.EndModal(wx.ID_CANCEL)
            else:
                e.Skip()

        def show(self, mode):
            import wx
            self.mode = mode
            signup_mode = mode == "signup"
            self.card.Show(signup_mode)
            self.wait.Show(not signup_mode)
            name = (self.acct or {}).get("realname") or (self.acct or {}).get("username", "")
            if signup_mode:
                self.h_title.SetLabel("처음 한 번 가입")
                self.h_sub.SetLabel("GMC와 같은 아이디로 가입하고, SM님이 승인하면 쓸 수 있어요")
            elif mode == "revoked":
                self.h_title.SetLabel("사용이 중지된 아이디")
                self.h_sub.SetLabel(f"{name}님")
                self.w_msg.SetLabel("이 아이디는 SM님이 사용을 중지했습니다.\n계속 쓰셔야 하면 SM님께 문의해 주세요.")
                self.w_msg.SetForegroundColour(self.ui.C(self.ui.RED))
                self.retry.Hide()
            elif mode in GATE_MSG and mode != "pending":   # 다른 PC·인터넷 필요·시계 되돌림
                self.h_title.SetLabel("다른 PC에 등록된 아이디" if mode == "other_device" else "인터넷 연결이 필요합니다")
                self.h_sub.SetLabel(f"{name}님")
                self.w_msg.SetLabel(GATE_MSG[mode])
                self.w_msg.SetForegroundColour(self.ui.C(self.ui.RED))
                self.retry.set_label("다시 확인")
                self.retry.Show()
            else:
                self.retry.set_label("승인됐는지 다시 확인")
                self.h_title.SetLabel("SM님 승인 기다리는 중")
                self.h_sub.SetLabel(f"{name}님 가입 신청이 접수되었습니다")
                self.w_msg.SetLabel("SM님이 승인하면 바로 쓸 수 있어요.\n"
                                    "승인 소식을 들으면 아래 [승인됐는지 다시 확인]을 누르거나 프로그램을 다시 켜 주세요.")
                self.w_msg.SetForegroundColour(self.ui.C(self.ui.INK))
                self.retry.Show()
            self.w_msg.Wrap(self.FromDIP(400))
            self.root.Layout()
            self.root.GetSizer().Fit(self)
            self.CentreOnScreen()
            if signup_mode:
                wx.CallAfter(self.f_user.SetFocus)

        def on_signup(self, _):
            import wx
            vals = (self.f_user.GetValue(), self.f_name.GetValue(), self.f_pw.GetValue(), self.f_pw2.GetValue())
            msg = check_input(*vals)
            if msg:
                self.err.SetLabel(msg)
                self.err.Wrap(self.FromDIP(400))
                self.root.Layout()
                self.root.GetSizer().Fit(self)
                return
            self.err.SetLabel("")
            self.go.set_label("서버에 신청하는 중…")
            self.go.set_on(False)
            self.go.Update()
            with wx.BusyCursor():
                r = signup(vals[0], vals[1], vals[2])
            self.go.set_label("가입하고 시작")
            self.go.set_on(True)
            self.acct = load_local()
            if r == "ok":
                return self.EndModal(self.OK_CODE)
            self.show(r)

        def on_retry(self, _):
            import wx
            self.retry.set_label("확인하는 중…")
            self.retry.set_on(False)
            self.retry.Update()
            with wx.BusyCursor():
                r = decide(self.acct["username"], self.acct.get("realname", ""))
            self.retry.set_on(True)
            if r == "ok":
                return self.EndModal(self.OK_CODE)
            self.show(r)

    return _AccountDialog


def AccountDialog(ui, mode, acct=None):
    return _dialog_class()(ui, mode, acct)


def _admin_dialog_class():
    import wx
    import wx.lib.scrolledpanel as scrolled

    class _AdminDialog(wx.Dialog):
        """관리자 전용: 보장분석 가입 신청 승인·차단 (bojang_status, GMC 승인과 따로).
        서버에 그 칸이 없으면 예전처럼 GMC와 같은 명단."""

        def __init__(self, ui, parent=None):
            super().__init__(parent, title="가입자 관리 · " + APP_NAME,
                             style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
            self.ui = ui
            C, F, D = ui.C, ui.F, self.FromDIP
            self.changed = False
            if os.path.exists(getattr(ui, "ICON_PATH", "")):
                try:
                    self.SetIcons(wx.IconBundle(ui.ICON_PATH, wx.BITMAP_TYPE_ICO))
                except Exception:   # noqa: BLE001
                    pass
            try:
                ui.tint_titlebar(self, ui.ADMIN_DARK)
            except Exception:   # noqa: BLE001
                pass
            root = wx.Panel(self)
            root.SetBackgroundColour(C(ui.BG))

            hp = wx.Panel(root)
            hp.SetBackgroundColour(C(ui.ADMIN_RED))
            t = wx.StaticText(hp, label="가입자 관리")
            t.SetFont(F(15, heavy=True))
            t.SetForegroundColour(C(ui.WHITE))
            self.h_sub = wx.StaticText(hp, label="불러오는 중…")
            self.h_sub.SetFont(F(10))
            self.h_sub.SetForegroundColour(C("#f3d9de"))
            self.reload_btn = ui.RoundButton(hp, "새로고침", "ghost", height=36, font=F(10, True), padx=14)
            self.reload_btn.Bind(wx.EVT_BUTTON, lambda e: self.load())
            col = wx.BoxSizer(wx.VERTICAL)
            col.Add(t, 0)
            col.Add(self.h_sub, 0, wx.TOP, D(4))
            hrow = wx.BoxSizer(wx.HORIZONTAL)
            hrow.Add(col, 1, wx.ALIGN_CENTER_VERTICAL)
            hrow.Add(self.reload_btn, 0, wx.ALIGN_CENTER_VERTICAL)
            hpad = wx.BoxSizer(wx.VERTICAL)
            hpad.Add(hrow, 0, wx.EXPAND | wx.ALL, D(20))
            hp.SetSizer(hpad)

            note = wx.StaticText(root, label=admin_note())
            self.note = note
            note.SetFont(F(10))
            note.SetForegroundColour(C(ui.SUB))

            self.list = scrolled.ScrolledPanel(root, style=wx.TAB_TRAVERSAL)
            self.list.SetBackgroundColour(C(ui.BG))
            self.ls = wx.BoxSizer(wx.VERTICAL)
            self.list.SetSizer(self.ls)

            close = ui.RoundButton(root, "닫기", "outline", height=42, font=F(11, True))
            close.Bind(wx.EVT_BUTTON, lambda e: self.EndModal(wx.ID_OK))

            rs = wx.BoxSizer(wx.VERTICAL)
            rs.Add(hp, 0, wx.EXPAND)
            rs.Add(note, 0, wx.LEFT | wx.RIGHT | wx.TOP, D(20))
            rs.Add(self.list, 1, wx.EXPAND | wx.LEFT | wx.RIGHT | wx.TOP, D(12))
            rs.Add(close, 0, wx.ALIGN_RIGHT | wx.ALL, D(16))
            root.SetSizer(rs)
            self.root = root
            self.SetSize(D(wx.Size(600, 640)))
            self.SetMinSize(D(wx.Size(520, 420)))
            self.CentreOnParent() if parent else self.CentreOnScreen()
            self.Bind(wx.EVT_CHAR_HOOK, lambda e: self.EndModal(wx.ID_OK)
                      if e.GetKeyCode() == wx.WXK_ESCAPE else e.Skip())
            wx.CallAfter(self.load)
            wx.CallAfter(self.list.SetFocus)

        def load(self):
            import wx
            with wx.BusyCursor():
                try:
                    rows, err = admin_list(), None
                except Exception as e:   # noqa: BLE001
                    rows, err = [], str(e) or "서버에 연결하지 못했습니다"
            self.note.SetLabel(admin_note())
            self.show_rows(rows, err)

        def show_rows(self, rows, err=None):
            import wx
            ui, C, F, D = self.ui, self.ui.C, self.ui.F, self.FromDIP
            self.list.Freeze()
            self.ls.Clear(delete_windows=True)
            if err:
                self.h_sub.SetLabel("명단을 불러오지 못했습니다")
                m = wx.StaticText(self.list, label=f"{err}\n인터넷 연결을 확인하고 [새로고침]을 눌러 주세요.")
                m.SetFont(F(11))
                m.SetForegroundColour(C(ui.RED))
                self.ls.Add(m, 0, wx.ALL, D(8))
            else:
                n_wait = sum(1 for r in rows if r.get("status") == "pending")
                self.h_sub.SetLabel(f"전체 {len(rows)}명 · 승인 대기 {n_wait}명")
                if not rows:
                    m = wx.StaticText(self.list, label="아직 보장분석을 신청한 사람이 없습니다.\n"
                                                       "팀원이 보장분석을 켜고 로그인하면 여기에 '승인 대기'로 나옵니다.")
                    m.SetFont(F(11))
                    m.SetForegroundColour(C(ui.SUB))
                    self.ls.Add(m, 0, wx.ALL, D(8))
                for r in rows:
                    self.ls.Add(self._row(r), 0, wx.EXPAND | wx.BOTTOM | wx.RIGHT, D(8))   # 오른쪽 = 스크롤 막대 자리
            self.list.SetupScrolling(scroll_x=False, scrollToTop=False)
            self.list.Layout()
            self.list.Thaw()
            self.root.Layout()

        def _row(self, r):
            import wx
            ui, C, F, D = self.ui, self.ui.C, self.ui.F, self.FromDIP
            st = r.get("status")
            card = ui.Card(self.list, fill=("#fffaf0" if st == "pending" else ui.WHITE),
                           border=("#f0d9a8" if st == "pending" else ui.LINE))
            name = wx.StaticText(card, label=(r.get("display") or "(이름 없음)"))
            name.SetFont(F(12, True))
            name.SetForegroundColour(C(ui.INK))
            when = (r.get("requested_at") or "")[:10]
            pc = ""
            if "bojang_device" in r:   # 서버에 PC 칸이 있을 때만
                pc = (" · PC 등록 " + ((r.get("bojang_device_at") or "")[:10] or "됨")) if r.get("bojang_device") \
                    else " · PC 미등록"
            sub = wx.StaticText(card, label=f"아이디 {r.get('username') or '-'}" + (f" · 신청 {when}" if when else "") + pc)
            sub.SetFont(F(10))
            sub.SetForegroundColour(C(ui.SUB))
            col = wx.BoxSizer(wx.VERTICAL)
            col.Add(name, 0)
            col.Add(sub, 0, wx.TOP, D(3))
            bg, fg = {"pending": (ui.AMBER_BG, ui.AMBER), "approved": (ui.OK_BG, ui.OK),
                      "revoked": (ui.RED_BG, ui.RED)}.get(st, (ui.BG, ui.SUB))
            chip = ui.RoundButton(card, "", "pill", height=30, font=F(10, True), padx=12)
            chip.set_pill(STATUS_NAME.get(st, st or "?"), bg, fg, None)
            chip.Enable(False)
            chip.SetCursor(wx.Cursor(wx.CURSOR_ARROW))
            row = wx.BoxSizer(wx.HORIZONTAL)
            row.Add(col, 1, wx.ALIGN_CENTER_VERTICAL)
            row.Add(chip, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, D(10))
            if r.get("bojang_device"):
                b = ui.RoundButton(card, "PC 초기화", "outline", height=36, font=F(10.5, True), padx=14)
                b.Bind(wx.EVT_BUTTON, lambda e, r=r: self.reset_device(r))
                row.Add(b, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, D(6))
            if st != "approved":
                b = ui.RoundButton(card, "다시 승인" if st == "revoked" else "승인", "primary",
                                   height=36, font=F(10.5, True), padx=14)
                b.Bind(wx.EVT_BUTTON, lambda e, r=r: self.set_status(r, "approved"))
                row.Add(b, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, D(6))
            if st != "revoked":
                b = ui.RoundButton(card, "차단", "outline", height=36, font=F(10.5, True), padx=14)
                b.Bind(wx.EVT_BUTTON, lambda e, r=r: self.set_status(r, "revoked"))
                row.Add(b, 0, wx.ALIGN_CENTER_VERTICAL)
            pad = wx.BoxSizer(wx.VERTICAL)
            pad.Add(row, 0, wx.EXPAND | wx.ALL, D(14))
            card.SetSizer(pad)
            return card

        def set_status(self, r, status):
            import wx
            who = r.get("display") or r.get("username") or ""
            scope = ("GMC와 보장분석 둘 다 막힙니다" if separate_approval() is False
                     else "보장분석만 막힙니다. GMC는 그대로입니다")
            if status == "revoked" and wx.MessageBox(
                    f"{who}님 보장분석 사용을 중지할까요?\n{scope}(켜 둔 프로그램은 10분 안에).",
                    "차단", wx.YES_NO | wx.NO_DEFAULT | wx.ICON_QUESTION, self) != wx.YES:
                return
            try:
                with wx.BusyCursor():
                    admin_set_status(r.get("id_hash", ""), status)
                self.changed = True
            except Exception as e:   # noqa: BLE001
                wx.MessageBox(f"바꾸지 못했습니다: {e}\n잠시 뒤 다시 해 주세요.", "가입자 관리",
                              wx.OK | wx.ICON_WARNING, self)
            self.load()

        def reset_device(self, r):
            import wx
            who = r.get("display") or r.get("username") or ""
            if wx.MessageBox(f"{who}님 등록 PC를 초기화할까요?\n이 아이디로 다음에 처음 켜는 PC가 새로 등록됩니다.",
                             "PC 초기화", wx.YES_NO | wx.NO_DEFAULT | wx.ICON_QUESTION, self) != wx.YES:
                return
            try:
                with wx.BusyCursor():
                    admin_reset_device(r.get("id_hash", ""))
                self.changed = True
            except Exception as e:   # noqa: BLE001
                wx.MessageBox(f"초기화하지 못했습니다: {e}\n잠시 뒤 다시 해 주세요.", "가입자 관리",
                              wx.OK | wx.ICON_WARNING, self)
            self.load()

    return _AdminDialog


def AdminDialog(ui, parent=None):
    return _admin_dialog_class()(ui, parent)
