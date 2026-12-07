"""자동 업데이트.

프로그램이 켜질 때 업데이트 사이트의 latest.json을 확인한다. 새 버전이 있으면
바뀐 파일(파이썬 코드, 매핑사전, 기본양식)만 받아 SHA-256을 확인한 뒤 교체한다.
교체 전 파일은 '보관\\<이전버전>' 폴더에 남긴다. 인터넷이 안 되면 프로그램은 그대로 쓰고,
창 아래쪽에 '업데이트 확인 실패(이유)'를 보여 준다.

latest.json 모양:
{"version": "1.0.1", "notes": "바뀐 점",
 "files": [{"path": "app/autofill.py", "url": "files/1.0.1/app/autofill.py", "sha256": "...", "size": 123}]}
"""
import hashlib
import json
import os
import shutil
import socket
import ssl
import tempfile
import urllib.error
import urllib.parse
import urllib.request

from version import VERSION

UPDATE_BASE = "https://qwqqw7511-dev.github.io/bojang-update/"
MANIFEST = UPDATE_BASE + "latest.json"
TIMEOUT = 15

# 업데이트로 바꿀 수 있는 파일. 이 밖의 경로는 latest.json에 있어도 받지 않는다.
ALLOWED = {"app/gui.py", "app/autofill.py", "app/xlsx_cells.py", "app/updater.py", "app/version.py",
           "매핑사전.xlsx", "기본양식.xlsx"}

# 글꼴(Pretendard, SIL OFL 1.1). latest.json의 "files"가 아니라 따로 "fonts" 칸에 둔다:
# 1.0.6 이하 updater는 ALLOWED 밖 파일이 "files"에 있으면 업데이트 전체를 거부하므로.
FONT_FILES = ("Pretendard-Regular.otf", "Pretendard-SemiBold.otf", "Pretendard-Bold.otf",
              "Pretendard-ExtraBold.otf", "OFL.txt")
FONT_PATHS = {"app/fonts/" + n for n in FONT_FILES}
# 프로그램 아이콘도 같은 이유로 latest.json "assets" 칸에 따로 둔다.
ASSET_PATHS = FONT_PATHS | {"app/icon.ico"}

# 1.0.9부터 새로 생긴 파일(회원가입). 옛 updater는 "files"에 모르는 파일이 있으면 업데이트 전체를
# 거부하므로 latest.json "modules" 칸에 따로 둔다 — 새 updater(이 파일)만 읽는다.
MODULE_PATHS = {"app/account.py", "app/server_config.json"}

last_manifest = None   # 마지막으로 읽은 latest.json (글꼴 확인에 다시 씀)


def vtuple(v):
    return tuple(int(x) for x in str(v).split("."))


def _get(url):
    ctx = ssl.create_default_context()
    url = urllib.parse.quote(url, safe=":/?=&%")   # 한글 파일 이름(매핑사전.xlsx 등)
    req = urllib.request.Request(url, headers={"User-Agent": "bojang-autofill", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=TIMEOUT, context=ctx) as r:
        return r.read()


def _reason(e):
    """확인 실패 이유를 쉬운 말로."""
    if isinstance(e, urllib.error.HTTPError):
        return f"업데이트 사이트가 응답하지 않습니다 (번호 {e.code})"
    if isinstance(e, (socket.timeout, TimeoutError)) or "timed out" in str(e):
        return "업데이트 사이트 응답이 너무 늦습니다"
    if isinstance(e, urllib.error.URLError):
        return "인터넷 연결이 안 되거나 업데이트 사이트에 접속할 수 없습니다"
    if isinstance(e, (ValueError, KeyError, TypeError)):
        return "업데이트 정보가 올바르지 않습니다"
    return f"알 수 없는 문제 ({type(e).__name__})"


def check_status(manifest_url=MANIFEST):
    """업데이트 확인 결과를 (상태, 값)으로 돌려준다. 예외를 밖으로 내보내지 않는다.
    ("new", latest.json 내용) / ("latest", 사이트 버전) / ("fail", 이유)"""
    global last_manifest
    try:
        m = json.loads(_get(manifest_url).decode("utf-8"))
        site = m["version"]
        last_manifest = m
        if vtuple(site) > vtuple(VERSION):
            return "new", m
        return "latest", site
    except Exception as e:  # noqa: BLE001 - 어떤 실패든 프로그램은 계속 써야 함
        return "fail", _reason(e)


def check(manifest_url=MANIFEST):
    """새 버전이 있으면 latest.json 내용을, 없거나 확인 못 하면 None. (이전 방식, 호환용)"""
    status, value = check_status(manifest_url)
    return value if status == "new" else None


def _same(path, size, sha):
    if not os.path.exists(path) or os.path.getsize(path) != size:
        return False
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest() == sha


def ensure_fonts(manifest, root, base_url=UPDATE_BASE):
    """latest.json의 "fonts"·"assets"(아이콘) 목록 중 없거나 다른 것만 받는다. 받은 파일 수를 돌려준다.
    root = 프로그램 폴더(보장분석자동기입). 하나라도 잘못되면 예외(받은 것도 안 씀)."""
    todo = []
    m = manifest or {}
    for f in m.get("fonts", []) + m.get("assets", []):
        if f["path"] not in ASSET_PATHS:
            raise ValueError(f"허용되지 않은 글꼴·아이콘 파일: {f['path']}")
        if not _same(os.path.join(root, f["path"]), f["size"], f["sha256"]):
            todo.append(f)
    got = []
    for f in todo:
        data = _get(base_url + f["url"])
        if len(data) != f["size"] or hashlib.sha256(data).hexdigest() != f["sha256"]:
            raise ValueError(f"받은 글꼴이 손상되었습니다: {f['path']}")
        got.append((f, data))
    for f, data in got:
        dst = os.path.join(root, f["path"])
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        with open(dst + ".part", "wb") as fh:
            fh.write(data)
        os.replace(dst + ".part", dst)
    return len(got)


def ensure_modules(manifest, root, base_url=UPDATE_BASE):
    """latest.json "modules"(회원가입 등 새 파일) 중 없거나 다른 것만 받는다. 받은 파일 수.
    옛 버전에서 업데이트된 직후처럼 파일이 아직 없을 때 프로그램 시작 시 부른다."""
    todo = []
    for f in (manifest or {}).get("modules", []):
        if f["path"] not in MODULE_PATHS:
            raise ValueError(f"허용되지 않은 파일: {f['path']}")
        if not _same(os.path.join(root, f["path"]), f["size"], f["sha256"]):
            todo.append(f)
    got = []
    for f in todo:
        data = _get(base_url + f["url"])
        if len(data) != f["size"] or hashlib.sha256(data).hexdigest() != f["sha256"]:
            raise ValueError(f"받은 파일이 손상되었습니다: {f['path']}")
        got.append((f, data))
    for f, data in got:
        dst = os.path.join(root, f["path"])
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        with open(dst + ".part", "wb") as fh:
            fh.write(data)
        os.replace(dst + ".part", dst)
    return len(got)


def apply(manifest, root, base_url=UPDATE_BASE):
    """root = 프로그램 폴더(보장분석자동기입). 모두 받아 확인한 뒤에만 교체한다. 실패하면 예외."""
    files = manifest["files"] + list(manifest.get("modules", []))
    for f in files:
        if f["path"] not in ALLOWED | MODULE_PATHS:
            raise ValueError(f"허용되지 않은 파일: {f['path']}")
    tmp = tempfile.mkdtemp(prefix="bojang_update_")
    try:
        for f in files:
            data = _get(base_url + f["url"])
            if len(data) != f["size"] or hashlib.sha256(data).hexdigest() != f["sha256"]:
                raise ValueError(f"받은 파일이 손상되었습니다: {f['path']}")
            dst = os.path.join(tmp, f["path"])
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with open(dst, "wb") as fh:
                fh.write(data)
        backup = os.path.join(root, "보관", VERSION)
        for f in files:
            cur = os.path.join(root, f["path"])
            if os.path.exists(cur):
                b = os.path.join(backup, f["path"])
                os.makedirs(os.path.dirname(b), exist_ok=True)
                shutil.copy2(cur, b)
        for f in files:
            cur = os.path.join(root, f["path"])
            os.makedirs(os.path.dirname(cur), exist_ok=True)
            os.replace(os.path.join(tmp, f["path"]), cur)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
