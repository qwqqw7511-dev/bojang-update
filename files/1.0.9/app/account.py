"""회원가입·로그인 — GMC와 같은 승인 명단(중앙 서버)을 쓴다. (SM님 2026-12-05)

* 처음 한 번: GMC와 같은 아이디·실명·비밀번호로 가입 → 서버에 '승인 대기'로 등록
  → SM님이 GMC 관리 화면(가입자 관리)에서 승인하면 사용. GMC에서 이미 승인된 아이디면 바로 사용.
* 다음부터: 이 PC에 기억해 둔 아이디로 자동 로그인, 켤 때마다 서버에서 승인·차단 상태 확인.
* 서버에 못 닿으면(인터넷 끊김 등) 막지 않는다 (GMC와 같은 원칙).
* SM님 PC(GMC 관리자 설정 파일이 있는 PC)는 서버 확인 없이 사용 (자기 잠금 방지).

서버로 가는 것: 아이디 해시·아이디·실명뿐. 고객 자료·분석 내용은 절대 보내지 않는다.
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


def is_admin_pc():
    """SM님 PC: GMC 관리자 설정 파일이 있으면 관리자 → 서버 확인 없이 사용."""
    return os.path.isfile(os.path.join(os.environ.get("LOCALAPPDATA", ""), "GMC", "admin_config.json"))


def load_config(path=None):
    try:
        with open(path or CONFIG_PATH, encoding="utf-8-sig") as f:
            cfg = json.load(f)
        if cfg.get("url") and cfg.get("anon_key"):
            return cfg
    except (OSError, ValueError, AttributeError):
        pass
    return None


def _rpc(cfg, fn, payload):
    """Supabase RPC. 성공하면 결과, 실패(인터넷·서버)면 None."""
    url = cfg["url"].rstrip("/") + "/rest/v1/rpc/" + fn
    key = cfg["anon_key"]
    try:
        out = subprocess.run(
            [CURL, "-fsS", "-X", "POST", url, "-H", "apikey: " + key, "-H", "Authorization: Bearer " + key,
             "-H", "Content-Type: application/json", "--data-binary", "@-", "--max-time", "6"],
            input=json.dumps(payload).encode("utf-8"), capture_output=True, timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:   # noqa: BLE001
        return None
    if out.returncode != 0:
        return None
    txt = out.stdout.decode("utf-8", "replace").strip()
    if not txt:
        return None
    try:
        return json.loads(txt)
    except ValueError:
        return txt.strip('"') or None


def server_status(username, display="", register=False, cfg=None):
    """'approved'|'pending'|'revoked'|'unknown', 서버에 못 닿으면 None.
    register=True면 처음 보는 아이디를 '승인 대기'로 등록하고 실명을 함께 보낸다(GMC 가입자 관리에 이름이 뜸)."""
    cfg = cfg if cfg is not None else load_config()
    if not cfg:
        return None
    if register:
        r = _rpc(cfg, "gmc_request_access", {"p_id_hash": id_hash(username), "p_username": username,
                                             "p_display": display or ""})
    else:
        r = _rpc(cfg, "gmc_check_status", {"p_id_hash": id_hash(username)})
    return r if r in VALID else None


def decide(username, display="", cfg=None):
    """켤 때 판정: 'ok' | 'pending' | 'revoked'. 서버 없음·끊김·관리자 PC = 'ok'."""
    if is_admin_pc():
        return "ok"
    st = server_status(username, display, register=False, cfg=cfg)
    if st == "unknown":           # 서버 명단에 없음(삭제됨 등) → 다시 승인 대기로 신청
        st = server_status(username, display, register=True, cfg=cfg)
    if st == "revoked":
        return "revoked"
    if st in ("pending", "unknown"):
        return "pending"
    return "ok"                   # approved 또는 서버에 못 닿음


def check_input(username, realname, pw, pw2):
    """가입 입력 확인. 문제가 있으면 쉬운 말 한 줄, 없으면 None."""
    username = (username or "").strip()
    if not USER_RE.match(username):
        return "아이디는 GMC와 같은 아이디로, 영문·숫자 3~32자로 적어 주세요."
    if len((realname or "").strip()) < 2:
        return "이름(실명)을 적어 주세요. SM님이 누구인지 알아보고 승인합니다."
    if len(pw or "") < 4:
        return "비밀번호를 4자 이상 적어 주세요."
    if pw != pw2:
        return "비밀번호 확인이 다릅니다."
    return None


def signup(username, realname, pw, cfg=None):
    """이 PC에 계정을 저장하고 서버에 신청한다. 돌려주는 값은 decide()와 같음."""
    username, realname = username.strip(), realname.strip()
    save_local({"username": username, "realname": realname, "password": hash_password(pw),
                "remember": True, "created": datetime.now().strftime("%Y-%m-%d %H:%M")})
    if is_admin_pc():
        return "ok"
    st = server_status(username, realname, register=True, cfg=cfg)
    if st == "revoked":
        return "revoked"
    if st in ("pending", "unknown"):
        return "pending"
    return "ok"


# ---------- 쓰는 중 다시 확인 ----------
_state = {"result": "ok", "user": None}


def blocked():
    """쓰는 중 차단되었으면 안내 글, 아니면 None. (분석표 만들기 누를 때 확인)"""
    r = _state["result"]
    if r == "revoked":
        return "사용이 중지된 아이디입니다. SM님께 문의해 주세요."
    if r == "pending":
        return "아직 SM님 승인 전입니다. 승인되면 다시 켜 주세요."
    return None


def start_watch(acct):
    """켜 둔 동안 10분마다 승인 상태를 뒤에서 확인한다 (화면을 막지 않음)."""
    _state["user"] = acct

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
            self.f_pw = self._field(cs, "비밀번호", "4자 이상", wx.TE_PASSWORD)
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
                self.h_sub.SetLabel("GMC와 같은 아이디로 가입하면 SM님 승인 후 바로 쓸 수 있어요")
            elif mode == "revoked":
                self.h_title.SetLabel("사용이 중지된 아이디")
                self.h_sub.SetLabel(f"{name}님")
                self.w_msg.SetLabel("이 아이디는 SM님이 사용을 중지했습니다.\n계속 쓰셔야 하면 SM님께 문의해 주세요.")
                self.w_msg.SetForegroundColour(self.ui.C(self.ui.RED))
                self.retry.Hide()
            else:
                self.h_title.SetLabel("SM님 승인 기다리는 중")
                self.h_sub.SetLabel(f"{name}님 가입 신청이 접수되었습니다")
                self.w_msg.SetLabel("SM님이 GMC 관리 화면에서 승인하면 바로 쓸 수 있어요.\n"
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
            self.retry.set_label("승인됐는지 다시 확인")
            self.retry.set_on(True)
            if r == "ok":
                return self.EndModal(self.OK_CODE)
            self.show(r)

    return _AccountDialog


def AccountDialog(ui, mode, acct=None):
    return _dialog_class()(ui, mode, acct)
