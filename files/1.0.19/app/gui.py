"""보장분석 자동 기입 - 프로그램 창 (윈도우용)

더블클릭하면 창이 뜬다. 한화 엑셀을 넣고 고객 이름·생년월일을 넣은 뒤 [분석표 만들기]를 누르면
같은 폴더에 '<원본이름>_분석표.xlsx'와 '<원본이름>_분석표_검토리포트.xlsx'가 생긴다.

화면 = 남색 헤더 + 카드 3단계(① 엑셀 넣기 → ② 이름·생년월일 → ③ 분석표 만들기) + 결과 카드.
(2026-12-05 SM님이 고른 A안. 둥근 카드·버튼은 wx 기본 위젯이 아니라 직접 그린다.)

프로그램과 같은 폴더에 있어야 하는 파일:
  매핑사전.xlsx  - 담보를 분석표 칸에 넣는 기준 (직접 고쳐서 쓸 수 있음)
  기본양식.xlsx  - 빈 분석표 양식
"""
import importlib
import os
import subprocess
import sys
import threading
import traceback

import wx
import wx.lib.scrolledpanel as scrolled

import autofill
import updater
import version
import xlsx_cells

APP_TITLE = "보장분석 자동 기입"


def VER():
    """지금 버전. 업데이트하면 그 자리에서 바뀌므로 매번 version 모듈에서 읽는다."""
    return version.VERSION


def reload_engine():
    """업데이트로 바뀐 계산 코드를 창을 다시 켜지 않고 바로 불러온다 (순서: 아래 → 위)."""
    for m in (xlsx_cells, autofill, version, updater):
        importlib.reload(m)

# ---------- 색 (A안) ----------
NAVY_DARK = "#101e38"   # 제목표시줄
NAVY = "#172f62"        # 헤더·번호 동그라미
INK = "#15243c"         # 기본 글자
SUB = "#536177"         # 보조 글자
BG = "#f3f5f8"          # 창 바탕
LINE = "#dfe5ed"        # 카드 테두리
FIELD = "#c3cdda"       # 입력칸·보조 버튼 테두리
BLUE = "#285be0"        # 주 버튼
BLUE_DARK = "#1949be"
WHITE = "#ffffff"
AMBER_BG, AMBER = "#faeeda", "#8f5a10"   # 검토 필요
OK_BG, OK = "#e1f5ee", "#085041"         # 문제 없음
RED_BG, RED = "#fcebeb", "#a32d2d"       # 문제 있음
GREEN = "#0f6e56"
FIREBRICK = "#a8341f"
# 관리자(SM님 PC) 화면: GMC 관리자와 같은 빨강 계열
ADMIN_DARK = "#2a0e16"   # 제목표시줄
ADMIN_RED = "#8c1c33"    # 헤더
ADMIN_TEXT = "#a3172f"   # '관리자' 표시 글자
ADMIN_SOFT = "#fbeef0"   # 관리자 줄 바탕


GUI_DIR = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(GUI_DIR, "fonts")     # 설치본: C:\보장분석자동기입\app\fonts
ICON_PATH = os.path.join(GUI_DIR, "icon.ico")  # 프로그램 그림 (SM님 2026-12-05)
FACE = "Malgun Gothic"                         # register_fonts()가 Pretendard로 바꿈
HEAVY = None                                   # 아주 굵은 글꼴 이름 (Pretendard ExtraBold)


def register_fonts():
    """GMC와 같은 글꼴 Pretendard를 이 프로그램 안에서만 등록한다 (윈도우에 설치하지 않음).
    wx.App을 만든 뒤, 창을 만들기 전에 부른다. 글꼴 파일이 없으면 맑은 고딕 그대로."""
    global FACE, HEAVY
    for fn in ("Pretendard-Regular.otf", "Pretendard-SemiBold.otf", "Pretendard-Bold.otf", "Pretendard-ExtraBold.otf"):
        p = os.path.join(FONT_DIR, fn)
        if os.path.exists(p):
            try:
                wx.Font.AddPrivateFont(p)
            except Exception:   # noqa: BLE001 - 글꼴이 안 되면 맑은 고딕으로 쓴다
                pass
    names = set(wx.FontEnumerator.GetFacenames())
    if "Pretendard" in names:
        FACE = "Pretendard"
        HEAVY = "Pretendard ExtraBold" if "Pretendard ExtraBold" in names else None


def fonts_ready():
    return all(os.path.exists(os.path.join(FONT_DIR, n)) for n in
               ("Pretendard-Regular.otf", "Pretendard-Bold.otf", "Pretendard-ExtraBold.otf"))


def F(pt, bold=False, heavy=False):
    """화면 글꼴. 10pt ≈ 13px (최소 크기). heavy = 제목·큰 숫자용 아주 굵게.
    Pretendard는 굵기 숫자(800)를 주면 보통 굵기로 나오므로 'Pretendard ExtraBold' 이름으로 고른다."""
    if FACE == "Pretendard":
        pt += 0.5          # 같은 pt에서 맑은 고딕보다 작게 보여서 조금 키움
    if heavy and HEAVY:
        return wx.Font(wx.FontInfo(pt).FaceName(HEAVY))
    f = wx.Font(wx.FontInfo(pt).FaceName(FACE))
    if bold or heavy:
        f.MakeBold()
    return f


def C(hexs):
    return wx.Colour(hexs)


def base_dir():
    """매핑사전.xlsx·기본양식.xlsx가 있는 폴더. exe 옆, 스크립트 옆, 또는 그 위 폴더(배포용 app 폴더 구조)."""
    if getattr(sys, "frozen", False):          # exe로 실행할 때
        here = os.path.dirname(sys.executable)
    else:
        here = os.path.dirname(os.path.abspath(__file__))
    for d in (here, os.path.dirname(here)):
        if os.path.exists(os.path.join(d, "매핑사전.xlsx")):
            return d
    return here


def error_log_path():
    """오류기록.txt 위치. 프로그램 폴더가 OneDrive 안이면 OneDrive 밖 결과 폴더에 쓴다."""
    here = base_dir()
    if autofill.in_onedrive(here):
        try:
            here = autofill.safe_dir()
        except OSError:
            pass
    return os.path.join(here, "오류기록.txt")


def free_name(path):
    """같은 이름 파일이 있으면 (2), (3)… 을 붙인다. 열려 있는 결과 파일을 덮어쓰지 않기 위함."""
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(f"{stem}({n}){ext}"):
        n += 1
    return f"{stem}({n}){ext}"


def open_path(path):
    if hasattr(os, "startfile"):
        os.startfile(path)


def tint_titlebar(frame, color=NAVY_DARK):
    """윈도우 11 제목표시줄을 남색(관리자는 빨강)으로. 안 되는 윈도우에서는 그냥 기본색."""
    try:
        import ctypes
        hwnd = frame.GetHandle()
        for attr, col in ((35, color), (36, WHITE), (34, color)):   # 제목줄·글자·테두리
            c = C(col)
            ref = ctypes.c_int(c.Red() | (c.Green() << 8) | (c.Blue() << 16))
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(ref), ctypes.sizeof(ref))
    except Exception:
        pass


class FileDrop(wx.FileDropTarget):
    """파일을 끌어다 놓으면 cb(파일 목록)를 부른다."""

    def __init__(self, cb):
        super().__init__()
        self.cb = cb

    def OnDropFiles(self, x, y, filenames):
        return self.cb(list(filenames))


# ---------- 직접 그리는 부품 ----------
class Painted(wx.Control):
    """직접 그리는 부품의 공통 틀: 깜빡임 없이 그리고, 모서리는 부모 바탕색으로 채운다."""

    def __init__(self, parent):
        super().__init__(parent, style=wx.BORDER_NONE)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_SIZE, lambda e: (self.Refresh(), e.Skip()))

    def _on_paint(self, _):
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        gc = wx.GraphicsContext.Create(dc)
        w, h = self.GetClientSize()
        self.draw(gc, dc, w, h)

    def draw(self, gc, dc, w, h):
        pass

    def D(self, n):
        return self.FromDIP(n)


class RoundButton(Painted):
    """둥근 버튼. kind = primary(파랑) / navy(남색 테두리) / outline(회색 테두리) / link(글자만) / pill(상태 표시)
    / ghost(색 머리띠 위 흰 테두리) / admin(관리자 빨강)."""

    def __init__(self, parent, label, kind="outline", height=44, font=None, padx=18, radius=10, badge=None):
        super().__init__(parent)
        self.kind, self.label, self.badge = kind, label, badge
        self.padx, self.h, self.radius = padx, height, radius
        self.hover = self.down = False
        self.pill = (BG, INK, None)          # pill: (바탕, 글자, 점 색)
        self.SetFont(font or F(10.5, True))
        self.SetCursor(wx.Cursor(wx.CURSOR_HAND))
        self.Bind(wx.EVT_ENTER_WINDOW, lambda e: self._hover(True))
        self.Bind(wx.EVT_LEAVE_WINDOW, lambda e: self._hover(False))
        self.Bind(wx.EVT_LEFT_DOWN, self._on_down)
        self.Bind(wx.EVT_LEFT_UP, self._on_up)
        self.Bind(wx.EVT_KEY_DOWN, self._on_key)
        self.Bind(wx.EVT_SET_FOCUS, lambda e: (self.Refresh(), e.Skip()))
        self.Bind(wx.EVT_KILL_FOCUS, lambda e: (self.Refresh(), e.Skip()))
        self._fit()

    def _fit(self):
        # 그릴 때와 같은 방식(GraphicsContext)으로 재야 글자가 잘리지 않는다
        gc = wx.GraphicsRenderer.GetDefaultRenderer().CreateMeasuringContext()
        gc.SetFont(self.GetFont(), C(INK))
        tw = int(gc.GetTextExtent(self.label)[0]) + self.D(4)
        extra = self.D(36) if self.badge else 0
        if self.kind == "pill" and self.pill[2]:
            extra += self.D(16)
        self.SetMinSize((tw + 2 * self.D(self.padx) + extra, self.D(self.h)))

    def set_label(self, label):
        self.label = label
        self._fit()
        self.Refresh()
        if self.GetParent():
            self.GetParent().Layout()

    def set_pill(self, label, bg, fg, dot):
        self.pill = (bg, fg, dot)
        self.set_label(label)

    def set_on(self, on):
        self.Enable(on)
        self.SetCursor(wx.Cursor(wx.CURSOR_HAND if on else wx.CURSOR_ARROW))
        self.Refresh()

    def _hover(self, v):
        self.hover = v
        if not v:
            self.down = False
        self.Refresh()

    def _on_down(self, e):
        self.down = True
        self.Refresh()

    def _on_up(self, e):
        fire = self.down and self.hover
        self.down = False
        self.Refresh()
        if fire:
            self._fire()

    def _on_key(self, e):
        if e.GetKeyCode() in (wx.WXK_SPACE, wx.WXK_RETURN, wx.WXK_NUMPAD_ENTER):
            self._fire()
        else:
            e.Skip()

    def _fire(self):
        if not self.IsEnabled():
            return
        evt = wx.CommandEvent(wx.wxEVT_BUTTON, self.GetId())
        evt.SetEventObject(self)
        self.GetEventHandler().ProcessEvent(evt)

    def _colors(self):
        on, hv = self.IsEnabled(), self.hover
        if self.kind == "primary":
            if not on:
                return "#c9d2df", SUB, None, 0
            return (BLUE_DARK if hv else BLUE), WHITE, None, 0
        if self.kind == "navy":
            return ("#eef3fd" if hv else WHITE), NAVY, NAVY, 2
        if self.kind == "outline":
            return ("#eef1f5" if hv else WHITE), INK, FIELD, 1
        if self.kind == "link":
            return None, (BLUE_DARK if hv else BLUE), None, 0
        if self.kind == "ghost":
            if not on:
                return None, wx.Colour(255, 255, 255, 140), wx.Colour(255, 255, 255, 90), 1
            return (wx.Colour(255, 255, 255, 36) if hv else None), WHITE, wx.Colour(255, 255, 255, 170), 1
        if self.kind == "admin":
            if not on:
                return "#c9d2df", SUB, None, 0
            return ("#6f1527" if hv else ADMIN_RED), WHITE, None, 0
        bg, fg, _ = self.pill
        return bg, fg, None, 0

    def draw(self, gc, dc, w, h):
        fill, fg, border, bw = self._colors()
        fill, fg, border = (x if x is None or isinstance(x, wx.Colour) else C(x) for x in (fill, fg, border))
        r = h / 2 if self.kind in ("pill", "ghost") else self.D(self.radius)
        inset = bw / 2 if bw else 0
        gc.SetBrush(wx.Brush(fill) if fill else wx.TRANSPARENT_BRUSH)
        gc.SetPen(wx.Pen(border, self.D(bw)) if border else wx.TRANSPARENT_PEN)
        if fill or border:
            gc.DrawRoundedRectangle(inset, inset, w - 2 * inset - 1, h - 2 * inset - 1, r)
        if self.HasFocus():                                  # 키보드로 왔을 때 보이는 테두리
            gc.SetBrush(wx.TRANSPARENT_BRUSH)
            gc.SetPen(wx.Pen(C(WHITE if self.kind in ("primary", "admin", "ghost") else NAVY), 2, wx.PENSTYLE_DOT))
            gc.DrawRoundedRectangle(3, 3, w - 7, h - 7, max(r - 3, 2))
        gc.SetFont(self.GetFont(), fg)
        tw, th = gc.GetTextExtent(self.label)
        lead = 0
        if self.badge:
            lead = self.D(36)
        if self.kind == "pill" and self.pill[2]:
            lead = self.D(16)
        x = (w - tw - lead) / 2 + lead
        if self.badge:                                       # 버튼 안 번호 동그라미
            d = self.D(26)
            gc.SetPen(wx.TRANSPARENT_PEN)
            gc.SetBrush(wx.Brush(wx.Colour(255, 255, 255, 56)))
            gc.DrawEllipse(x - lead, (h - d) / 2, d, d)
            bf = F(10.5, True)
            gc.SetFont(bf, fg)
            bw_, bh_ = gc.GetTextExtent(self.badge)
            gc.DrawText(self.badge, x - lead + (d - bw_) / 2, (h - bh_) / 2)
            gc.SetFont(self.GetFont(), fg)
        if self.kind == "pill" and self.pill[2]:
            d = self.D(8)
            gc.SetPen(wx.TRANSPARENT_PEN)
            gc.SetBrush(wx.Brush(C(self.pill[2])))
            gc.DrawEllipse(x - self.D(16), (h - d) / 2, d, d)
        gc.DrawText(self.label, x, (h - th) / 2)


class Card(wx.Panel):
    """흰 둥근 카드. dashed=True면 점선 빈 칸(결과 자리)."""

    def __init__(self, parent, fill=WHITE, border=LINE, dashed=False, radius=14):
        super().__init__(parent)
        self.fill, self.border, self.dashed, self.radius = fill, border, dashed, radius
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.SetBackgroundColour(C(fill))        # 안에 넣는 글자가 이 바탕을 물려받음
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_SIZE, lambda e: (self.Refresh(), e.Skip()))

    def _on_paint(self, _):
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        gc = wx.GraphicsContext.Create(dc)
        w, h = self.GetClientSize()
        gc.SetBrush(wx.Brush(C(self.fill)))
        gc.SetPen(wx.Pen(C(self.border), 1, wx.PENSTYLE_SHORT_DASH if self.dashed else wx.PENSTYLE_SOLID))
        gc.DrawRoundedRectangle(0.5, 0.5, w - 2, h - 2, self.FromDIP(self.radius))


class Badge(Painted):
    """단계 번호 동그라미 (남색 바탕 흰 숫자)."""

    def __init__(self, parent, text):
        super().__init__(parent)
        self.text = text
        self.SetMinSize((self.D(26), self.D(26)))

    def draw(self, gc, dc, w, h):
        gc.SetPen(wx.TRANSPARENT_PEN)
        gc.SetBrush(wx.Brush(C(NAVY)))
        gc.DrawEllipse(0, 0, w - 1, h - 1)
        gc.SetFont(F(10.5, True), C(WHITE))
        tw, th = gc.GetTextExtent(self.text)
        gc.DrawText(self.text, (w - tw) / 2, (h - th) / 2)


class StatusIcon(Painted):
    """결과 제목 앞 동그라미: ok = 초록 체크, err = 빨간 느낌표."""

    def __init__(self, parent):
        super().__init__(parent)
        self.ok = True
        self.SetMinSize((self.D(26), self.D(26)))

    def set_ok(self, ok):
        self.ok = ok
        self.Refresh()

    def draw(self, gc, dc, w, h):
        col = C(GREEN if self.ok else RED)
        gc.SetPen(wx.Pen(col, self.D(2)))
        gc.SetBrush(wx.TRANSPARENT_BRUSH)
        gc.DrawEllipse(1.5, 1.5, w - 4, h - 4)
        p = gc.CreatePath()
        if self.ok:
            p.MoveToPoint(w * 0.30, h * 0.52)
            p.AddLineToPoint(w * 0.44, h * 0.66)
            p.AddLineToPoint(w * 0.70, h * 0.38)
        else:
            p.MoveToPoint(w / 2, h * 0.28)
            p.AddLineToPoint(w / 2, h * 0.58)
            p.MoveToPoint(w / 2, h * 0.70)
            p.AddLineToPoint(w / 2, h * 0.72)
        gc.StrokePath(p)


class Tile(Painted):
    """결과 숫자 칸: 위에 이름, 아래 큰 숫자."""

    def __init__(self, parent):
        super().__init__(parent)
        self.label, self.value, self.bg, self.fg = "", "", OK_BG, OK
        self.SetMinSize((self.D(120), self.D(80)))

    def set(self, label, value, bad_bg, bad_fg, bad):
        self.label, self.value = label, value
        self.bg, self.fg = (bad_bg, bad_fg) if bad else (OK_BG, OK)
        self.Refresh()

    def draw(self, gc, dc, w, h):
        gc.SetPen(wx.TRANSPARENT_PEN)
        gc.SetBrush(wx.Brush(C(self.bg)))
        gc.DrawRoundedRectangle(0, 0, w - 1, h - 1, self.D(10))
        gc.SetFont(F(10, True), C(self.fg))
        gc.DrawText(self.label, self.D(14), self.D(10))
        gc.SetFont(F(19.5, heavy=True), C(self.fg))
        gc.DrawText(self.value, self.D(14), self.D(32))


class DropZone(Painted):
    """① 엑셀 넣는 곳. 비었을 때 = 점선 끌어다 놓기 칸, 넣은 뒤 = 초록 파일 줄. 누르면 파일 고르기."""

    def __init__(self, parent, on_click):
        super().__init__(parent)
        self.path, self.hover, self.on_click = "", False, on_click
        self.SetCursor(wx.Cursor(wx.CURSOR_HAND))
        self.Bind(wx.EVT_ENTER_WINDOW, lambda e: self._hover(True))
        self.Bind(wx.EVT_LEAVE_WINDOW, lambda e: self._hover(False))
        self.Bind(wx.EVT_LEFT_UP, lambda e: self.on_click())
        self.Bind(wx.EVT_KEY_DOWN, self._on_key)
        self.Bind(wx.EVT_SET_FOCUS, lambda e: (self.Refresh(), e.Skip()))
        self.Bind(wx.EVT_KILL_FOCUS, lambda e: (self.Refresh(), e.Skip()))
        self.set_path("")

    def _hover(self, v):
        self.hover = v
        self.Refresh()

    def _on_key(self, e):
        if e.GetKeyCode() in (wx.WXK_SPACE, wx.WXK_RETURN, wx.WXK_NUMPAD_ENTER):
            self.on_click()
        else:
            e.Skip()

    def set_path(self, path):
        self.path = path
        self.SetMinSize((-1, self.D(76 if path else 132)))
        self.SetToolTip(path or "한화 보장 엑셀 파일을 끌어다 놓거나 눌러서 고르세요")
        self.Refresh()

    def _icon_upload(self, gc, cx, top, s, col):
        gc.SetPen(wx.Pen(C(col), self.D(2)))
        p = gc.CreatePath()
        p.MoveToPoint(cx, top + s * 0.62)
        p.AddLineToPoint(cx, top + s * 0.12)
        p.MoveToPoint(cx - s * 0.22, top + s * 0.34)
        p.AddLineToPoint(cx, top + s * 0.12)
        p.AddLineToPoint(cx + s * 0.22, top + s * 0.34)
        p.MoveToPoint(cx - s * 0.36, top + s * 0.62)
        p.AddLineToPoint(cx - s * 0.36, top + s * 0.84)
        p.AddLineToPoint(cx + s * 0.36, top + s * 0.84)
        p.AddLineToPoint(cx + s * 0.36, top + s * 0.62)
        gc.StrokePath(p)

    def _icon_file(self, gc, x, top, s, col):
        gc.SetPen(wx.Pen(C(col), self.D(2)))
        p = gc.CreatePath()
        p.MoveToPoint(x + s * 0.58, top + s * 0.08)
        p.AddLineToPoint(x + s * 0.18, top + s * 0.08)
        p.AddLineToPoint(x + s * 0.18, top + s * 0.92)
        p.AddLineToPoint(x + s * 0.82, top + s * 0.92)
        p.AddLineToPoint(x + s * 0.82, top + s * 0.32)
        p.AddLineToPoint(x + s * 0.58, top + s * 0.08)
        p.AddLineToPoint(x + s * 0.58, top + s * 0.32)
        p.AddLineToPoint(x + s * 0.82, top + s * 0.32)
        p.MoveToPoint(x + s * 0.34, top + s * 0.60)
        p.AddLineToPoint(x + s * 0.46, top + s * 0.72)
        p.AddLineToPoint(x + s * 0.68, top + s * 0.50)
        gc.StrokePath(p)

    def draw(self, gc, dc, w, h):
        focus = self.HasFocus()
        if not self.path:
            gc.SetBrush(wx.Brush(C("#eef3fd" if self.hover else "#f7f9fd")))
            gc.SetPen(wx.Pen(C(BLUE if (self.hover or focus) else "#9fb0cf"), self.D(2), wx.PENSTYLE_SHORT_DASH))
            gc.DrawRoundedRectangle(1, 1, w - 3, h - 3, self.D(12))
            self._icon_upload(gc, w / 2, self.D(16), self.D(34), BLUE)
            gc.SetFont(F(11.5, True), C(INK))
            t = "한화 보장 엑셀을 여기로 끌어다 놓으세요"
            tw, th = gc.GetTextExtent(t)
            gc.DrawText(t, (w - tw) / 2, self.D(58))
            gc.SetFont(F(10), C(SUB))
            t = "또는 여기를 눌러 파일 고르기  ·  .xls / .xlsx"
            tw, _ = gc.GetTextExtent(t)
            gc.DrawText(t, (w - tw) / 2, self.D(58) + th + self.D(8))
            return
        gc.SetBrush(wx.Brush(C("#e3f3ea" if self.hover else "#eef8f3")))
        gc.SetPen(wx.Pen(C(GREEN if focus else "#b9d9c9"), self.D(2) if focus else 1))
        gc.DrawRoundedRectangle(1, 1, w - 3, h - 3, self.D(12))
        s = self.D(30)
        self._icon_file(gc, self.D(14), (h - s) / 2, s, GREEN)
        left = self.D(56)
        name_font, sub_font = F(11.5, True), F(10)
        dc.SetFont(name_font)
        name = wx.Control.Ellipsize(os.path.basename(self.path), dc, wx.ELLIPSIZE_MIDDLE, w - left - self.D(16))
        gc.SetFont(name_font, C(INK))
        _, nh = gc.GetTextExtent(name)
        sub = f"{os.path.basename(os.path.dirname(self.path)) or self.path} 폴더  ·  넣었습니다 (눌러서 다른 파일로 바꾸기)"
        dc.SetFont(sub_font)
        sub = wx.Control.Ellipsize(sub, dc, wx.ELLIPSIZE_END, w - left - self.D(16))
        gc.SetFont(sub_font, C("#3c5a4f"))
        _, sh = gc.GetTextExtent(sub)
        top = (h - nh - sh - self.D(4)) / 2
        gc.SetFont(name_font, C(INK))
        gc.DrawText(name, left, top)
        gc.SetFont(sub_font, C("#3c5a4f"))
        gc.DrawText(sub, left, top + nh + self.D(4))


# ---------- 창 ----------
class MainFrame(wx.Frame):
    def __init__(self, account=None):
        super().__init__(None, title=f"{APP_TITLE}  v{VER()}")
        # 관리자/팀원: 관리자 설정 파일(서버 관리 키)이 있는 SM님 PC = 관리자. 가입 모듈이 없으면 표시 없음.
        self.account = account
        self.admin = False
        self.user_name = ""
        if account is not None:
            try:
                self.admin = account.is_admin()
                me = account.load_local() or {}
                self.user_name = me.get("realname") or me.get("username") or ""
            except Exception:   # noqa: BLE001 - 표시만 못 할 뿐 프로그램은 쓴다
                pass
        self.hdr = ADMIN_RED if self.admin else NAVY
        area = wx.GetClientDisplayRect()
        size = self.FromDIP(wx.Size(760, 860))
        self.SetSize((min(size.width, area.width), min(size.height, area.height - 20)))
        self.SetMinSize(self.FromDIP(wx.Size(620, 520)))
        self.CentreOnScreen()
        tint_titlebar(self, ADMIN_DARK if self.admin else NAVY_DARK)
        if os.path.exists(ICON_PATH):            # 제목표시줄·작업 표시줄 아이콘
            try:
                self.SetIcons(wx.IconBundle(ICON_PATH, wx.BITMAP_TYPE_ICO))
            except Exception:   # noqa: BLE001 - 아이콘이 안 돼도 프로그램은 쓴다
                pass

        here = base_dir()
        self.src_path = ""
        self.tpl_path = os.path.join(here, "기본양식.xlsx")
        self.out_path = None
        self.manifest = None
        self.updating = False                   # 새 버전 받는 중
        self.pending_restart = False            # 화면 업데이트를 받아 두고 다시 열기를 기다리는 중
        self.wraps = []                         # 창 너비에 맞춰 줄바꿈할 글자들
        self.rules_ok = os.path.exists(os.path.join(here, "매핑사전.xlsx"))

        root = wx.Panel(self)
        root.SetBackgroundColour(C(BG))
        self.root = root
        header = self._build_header(root)

        body = scrolled.ScrolledPanel(root, style=wx.TAB_TRAVERSAL)
        body.SetBackgroundColour(C(BG))
        self.body = body
        bs = wx.BoxSizer(wx.VERTICAL)

        self.notice = wx.StaticText(body, label="")
        self.notice.SetFont(F(10, True))
        self.notice.Hide()
        bs.Add(self.notice, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(12))

        if self.admin:
            bs.Add(self._build_admin_bar(body), 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))

        bs.Add(self._build_card1(body), 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))
        bs.Add(self._build_card2(body), 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))

        self.go = RoundButton(body, "분석표 만들기", "primary", height=54, font=F(13, heavy=True), radius=12, badge="3")
        self.go.Bind(wx.EVT_BUTTON, self.on_go)
        bs.Add(self.go, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))

        self.wait = Card(body, fill=BG, border=FIELD, dashed=True)
        self.wait_text = wx.StaticText(self.wait, label="", style=wx.ALIGN_CENTRE_HORIZONTAL)
        self.wait_text.SetFont(F(10))
        self.wait_text.SetForegroundColour(C(SUB))
        ws = wx.BoxSizer(wx.VERTICAL)
        ws.Add(self.wait_text, 0, wx.EXPAND | wx.ALL, self.FromDIP(22))
        self.wait.SetSizer(ws)
        bs.Add(self.wait, 0, wx.EXPAND)

        self.res = self._build_result(body)
        self.res.Hide()
        bs.Add(self.res, 0, wx.EXPAND)

        outer = wx.BoxSizer(wx.VERTICAL)
        outer.Add(bs, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, self.FromDIP(24))
        pad = wx.BoxSizer(wx.VERTICAL)
        pad.Add(outer, 1, wx.EXPAND | wx.TOP | wx.BOTTOM, self.FromDIP(20))
        body.SetSizer(pad)
        body.SetupScrolling(scroll_x=False)

        rs = wx.BoxSizer(wx.VERTICAL)
        rs.Add(header, 0, wx.EXPAND)
        rs.Add(body, 1, wx.EXPAND)
        root.SetSizer(rs)

        # 끌어다 놓기: '양식' 줄에 놓으면 양식, 그 밖 어디에 놓아도 ① 한화 엑셀
        self._set_drops(root, self.on_drop_input)
        for w in self.tpl_row_windows:
            w.SetDropTarget(FileDrop(self.on_drop_template))

        self.Bind(wx.EVT_SIZE, self.on_size)
        self.update_tpl_label()
        self.refresh_ready()
        if autofill.in_onedrive(here):
            self.show_notice("[안내] 이 프로그램 폴더가 OneDrive(바탕화면 등) 안에 있습니다. "
                             "C:\\보장분석자동기입 으로 옮겨 쓰는 것을 권장합니다 (사용법.txt 참고).", FIREBRICK)
        if not self.rules_ok:
            self.show_notice(f"[오류] 프로그램 폴더에 매핑사전.xlsx가 없습니다: {here}", RED)

    # ----- 화면 만들기 -----
    def _build_header(self, parent):
        hp = wx.Panel(parent)
        hp.SetBackgroundColour(C(self.hdr))
        title = wx.StaticText(hp, label=APP_TITLE)
        title.SetFont(F(16.5, heavy=True))
        title.SetForegroundColour(C(WHITE))
        trow = wx.BoxSizer(wx.HORIZONTAL)
        trow.Add(title, 0, wx.ALIGN_CENTER_VERTICAL)
        if self.account is not None:             # 관리자 / 팀원 표시
            role = RoundButton(hp, "", "pill", height=24, font=F(9.5, True), padx=10)
            if self.admin:
                role.set_pill("관리자", WHITE, ADMIN_TEXT, None)
            else:
                role.set_pill("팀원", "#2a4377", "#dfe6f3", None)
            role.Enable(False)
            role.SetCursor(wx.Cursor(wx.CURSOR_ARROW))
            trow.Add(role, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(10))
        who = f" · {self.user_name}님" if self.user_name else ""
        sub = wx.StaticText(hp, label="한화 보장 엑셀 → 지점 비교분석표" + who)
        sub.SetFont(F(10))
        sub.SetForegroundColour(C("#f3d9de" if self.admin else "#c9d4ea"))
        col = wx.BoxSizer(wx.VERTICAL)
        col.Add(trow, 0)
        col.Add(sub, 0, wx.TOP, self.FromDIP(4))

        self.pill_wait = ("#a5354b", "#fbe9ec", "#e8a9b5") if self.admin else ("#2a4377", "#dfe6f3", "#9fb0cf")
        self.upd = RoundButton(hp, "", "pill", height=36, font=F(10, True), padx=14)
        self.upd.set_pill("업데이트 확인 중…", *self.pill_wait)
        self.upd.Bind(wx.EVT_BUTTON, self.on_upd_click)
        self.upd_btn = RoundButton(hp, "업데이트 확인", "ghost", height=36, font=F(10, True), padx=14)
        self.upd_btn.SetToolTip("업데이트 사이트에서 새 버전이 있는지 지금 확인합니다")
        self.upd_btn.Bind(wx.EVT_BUTTON, self.on_check_click)
        self.manual_check = False

        row = wx.BoxSizer(wx.HORIZONTAL)
        row.Add(col, 1, wx.ALIGN_CENTER_VERTICAL)
        row.Add(self.upd, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(16))
        row.Add(self.upd_btn, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(8))
        s = wx.BoxSizer(wx.VERTICAL)
        s.Add(row, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, self.FromDIP(24))
        pad = wx.BoxSizer(wx.VERTICAL)
        pad.Add(s, 1, wx.EXPAND | wx.TOP | wx.BOTTOM, self.FromDIP(18))
        hp.SetSizer(pad)
        return hp

    # ----- 관리자 줄: 승인 대기 인원 + [가입자 관리] -----
    def _build_admin_bar(self, parent):
        bar = Card(parent, fill=ADMIN_SOFT, border="#efc6cd")
        self.adm_text = wx.StaticText(bar, label="가입 승인 대기 확인 중…")
        self.adm_text.SetFont(F(11, True))
        self.adm_text.SetForegroundColour(C(INK))
        hint = wx.StaticText(bar, label="보장분석 가입 신청 · GMC 승인과 따로 관리해요")
        self.adm_hint = hint
        hint.SetFont(F(10))
        hint.SetForegroundColour(C(SUB))
        col = wx.BoxSizer(wx.VERTICAL)
        col.Add(self.adm_text, 0)
        col.Add(hint, 0, wx.TOP, self.FromDIP(3))
        btn = RoundButton(bar, "가입자 관리", "admin", height=40, font=F(10.5, True), padx=16)
        btn.Bind(wx.EVT_BUTTON, self.on_admin)
        row = wx.BoxSizer(wx.HORIZONTAL)
        row.Add(col, 1, wx.ALIGN_CENTER_VERTICAL)
        row.Add(btn, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(12))
        pad = wx.BoxSizer(wx.VERTICAL)
        pad.Add(row, 0, wx.EXPAND | wx.ALL, self.FromDIP(14))
        bar.SetSizer(pad)
        self.adm_timer = wx.Timer(self)
        self.Bind(wx.EVT_TIMER, lambda e: self.refresh_pending(), self.adm_timer)
        self.adm_timer.Start(60_000)            # 1분마다 새 가입 신청 확인
        wx.CallAfter(self.refresh_pending)
        return bar

    def refresh_pending(self):
        def work():
            try:
                n = self.account.admin_pending_count()
            except Exception:   # noqa: BLE001
                n = None
            wx.CallAfter(self.show_pending, n)
        threading.Thread(target=work, daemon=True).start()

    def show_pending(self, n):
        if not self or not hasattr(self, "adm_text"):
            return
        if n is None:
            self.adm_text.SetLabel("가입 신청을 확인하지 못했습니다 (인터넷 확인)")
            self.adm_text.SetForegroundColour(C(SUB))
        elif n:
            self.adm_text.SetLabel(f"가입 승인 대기 {n}명")
            self.adm_text.SetForegroundColour(C(ADMIN_TEXT))
        else:
            self.adm_text.SetLabel("가입 승인 대기 없음")
            self.adm_text.SetForegroundColour(C(INK))
        sep = getattr(self.account, "separate_approval", lambda: None)()
        if sep is False:                        # 서버에 보장분석 칸이 아직 없음 = 예전 GMC 공통 명단
            self.adm_hint.SetLabel("GMC와 같은 명단 · 여기서 승인하면 두 프로그램 모두 쓸 수 있어요")
        elif sep:
            self.adm_hint.SetLabel("보장분석 가입 신청 · GMC 승인과 따로 관리해요")
        self.adm_text.GetParent().Layout()

    def on_admin(self, _):
        dlg = self.account.AdminDialog(sys.modules[__name__], self)
        dlg.ShowModal()
        dlg.Destroy()
        self.refresh_pending()

    def _step_title(self, parent, num, text, hint=None):
        row = wx.BoxSizer(wx.HORIZONTAL)
        row.Add(Badge(parent, num), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, self.FromDIP(10))
        t = wx.StaticText(parent, label=text)
        t.SetFont(F(12, True))
        t.SetForegroundColour(C(INK))
        row.Add(t, 0, wx.ALIGN_CENTER_VERTICAL)
        if hint:
            h = wx.StaticText(parent, label=hint)
            h.SetFont(F(10))
            h.SetForegroundColour(C(SUB))
            row.Add(h, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(10))
        return row

    def _card_sizer(self, card, inner):
        s = wx.BoxSizer(wx.VERTICAL)
        s.Add(inner, 1, wx.EXPAND | wx.ALL, self.FromDIP(18))
        card.SetSizer(s)

    def _build_card1(self, parent):
        c = Card(parent)
        s = wx.BoxSizer(wx.VERTICAL)
        s.Add(self._step_title(c, "1", "한화 보장 엑셀 넣기"), 0, wx.BOTTOM, self.FromDIP(12))
        self.drop = DropZone(c, self.pick_input)
        s.Add(self.drop, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(10))
        row = wx.BoxSizer(wx.HORIZONTAL)
        self.tpl_lbl = wx.StaticText(c, label="")
        self.tpl_lbl.SetFont(F(10))
        self.tpl_lbl.SetForegroundColour(C(SUB))
        self.tpl_btn = RoundButton(c, "양식 바꾸기 ›", "link", height=30, font=F(10, True), padx=6)
        self.tpl_btn.Bind(wx.EVT_BUTTON, lambda e: self.pick_template())
        row.Add(self.tpl_lbl, 0, wx.ALIGN_CENTER_VERTICAL)
        row.Add(self.tpl_btn, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(4))
        s.Add(row, 0)
        self.tpl_row_windows = (self.tpl_lbl, self.tpl_btn)
        self._card_sizer(c, s)
        return c

    def _field(self, parent, label, hint, width):
        col = wx.BoxSizer(wx.VERTICAL)
        t = wx.StaticText(parent, label=label)
        t.SetFont(F(10, True))
        t.SetForegroundColour(C(INK))
        ctrl = wx.TextCtrl(parent, style=wx.TE_PROCESS_ENTER, size=(self.FromDIP(width), -1))
        ctrl.SetFont(F(11.5))
        ctrl.SetHint(hint)
        col.Add(t, 0, wx.BOTTOM, self.FromDIP(6))
        col.Add(ctrl, 0, wx.EXPAND)
        return col, ctrl

    def _build_card2(self, parent):
        c = Card(parent)
        s = wx.BoxSizer(wx.VERTICAL)
        s.Add(self._step_title(c, "2", "고객 이름·생년월일", "분석표 제목에 들어갑니다"), 0, wx.BOTTOM, self.FromDIP(12))
        row = wx.BoxSizer(wx.HORIZONTAL)
        c1, self.name = self._field(c, "고객 이름", "예: 홍길동", 160)
        c2, self.birth = self._field(c, "생년월일 (6자리)", "예: 720315", 160)
        row.Add(c1, 1, wx.RIGHT, self.FromDIP(12))
        row.Add(c2, 1)
        s.Add(row, 0, wx.EXPAND)
        self.name.Bind(wx.EVT_TEXT_ENTER, lambda e: self.birth.SetFocus())
        self.birth.Bind(wx.EVT_TEXT_ENTER, lambda e: self.go.IsEnabled() and self.on_go(None))
        self._card_sizer(c, s)
        return c

    def _build_result(self, parent):
        c = Card(parent)
        s = wx.BoxSizer(wx.VERTICAL)

        top = wx.BoxSizer(wx.HORIZONTAL)
        self.res_icon = StatusIcon(c)
        top.Add(self.res_icon, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, self.FromDIP(10))
        self.res_title = wx.StaticText(c, label="")
        self.res_title.SetFont(F(13, heavy=True))
        self.res_title.SetForegroundColour(C(INK))
        top.Add(self.res_title, 0, wx.ALIGN_CENTER_VERTICAL)
        self.res_file = wx.StaticText(c, label="", style=wx.ST_ELLIPSIZE_MIDDLE | wx.ALIGN_RIGHT)
        self.res_file.SetFont(F(10))
        self.res_file.SetForegroundColour(C(SUB))
        self.res_file.SetMinSize((self.FromDIP(60), -1))   # 좁으면 가운데를 …로 줄임
        top.Add(self.res_file, 1, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(10))
        s.Add(top, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))

        tiles = wx.GridSizer(1, 3, 0, self.FromDIP(10))
        self.t_review, self.t_miss, self.t_mism = Tile(c), Tile(c), Tile(c)
        for t in (self.t_review, self.t_miss, self.t_mism):
            tiles.Add(t, 0, wx.EXPAND)
        s.Add(tiles, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(14))

        self.res_msg = wx.StaticText(c, label="")
        self.res_msg.SetFont(F(10.5))
        s.Add(self.res_msg, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(8))
        self.res_warn = wx.StaticText(c, label="")
        self.res_warn.SetFont(F(10))
        self.res_warn.SetForegroundColour(C(FIREBRICK))
        s.Add(self.res_warn, 0, wx.EXPAND | wx.BOTTOM, self.FromDIP(8))

        btns = wx.WrapSizer(wx.HORIZONTAL)
        self.open_btn = RoundButton(c, "분석표 열기", "primary", font=F(11, True), padx=20)
        self.report_btn = RoundButton(c, "검토 리포트 열기", "navy", font=F(11, True))
        self.folder_btn = RoundButton(c, "폴더 열기", "outline", font=F(10.5, True), padx=16)
        for b in (self.open_btn, self.report_btn, self.folder_btn):
            btns.Add(b, 0, wx.RIGHT | wx.TOP, self.FromDIP(8))
        self.open_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(self.out_path))
        self.report_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(self.report_path()))
        self.folder_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(os.path.dirname(self.out_path)))
        self.log_btn = RoundButton(c, "자세한 기록 보기 ▾", "link", font=F(10, True), padx=8)
        self.log_btn.Bind(wx.EVT_BUTTON, lambda e: self.show_log(not self.log.IsShown()))
        btns.Add(self.log_btn, 0, wx.TOP, self.FromDIP(8))
        s.Add(btns, 0, wx.EXPAND)

        self.log = wx.TextCtrl(c, style=wx.TE_MULTILINE | wx.TE_READONLY | wx.TE_RICH2 | wx.BORDER_NONE,
                               size=(-1, self.FromDIP(170)))
        self.log.SetFont(F(10))
        self.log.SetBackgroundColour(C(BG))
        self.log.Hide()
        s.Add(self.log, 0, wx.EXPAND | wx.TOP, self.FromDIP(12))
        self._card_sizer(c, s)
        return c

    def _set_drops(self, win, cb):
        if not isinstance(win, wx.TextCtrl) or win is self.log or win in (self.name, self.birth):
            win.SetDropTarget(FileDrop(cb))
        for ch in win.GetChildren():
            self._set_drops(ch, cb)

    # ----- 화면 상태 -----
    def relayout(self):
        for w in (self.res, self.wait):
            w.Layout()
        self.body.Layout()
        self.body.SetupScrolling(scroll_x=False, scrollToTop=False, scrollIntoView=False)

    def set_wrapped(self, lbl, text, color=None):
        lbl.raw = text
        if color:
            lbl.SetForegroundColour(C(color))
        lbl.SetLabel(text)
        if lbl not in self.wraps:
            self.wraps.append(lbl)
        self.rewrap()

    def rewrap(self):
        width = self.body.GetClientSize().width - self.FromDIP(2 * 24 + 2 * 18 + 4)
        for lbl in self.wraps:
            lbl.SetLabel(getattr(lbl, "raw", lbl.GetLabel()))
            lbl.Wrap(max(200, width))
            # 긴 경로처럼 못 끊는 줄이 있어도 창 너비를 밀어내지 않게 (넘치는 부분만 잘림)
            lbl.SetMinSize((self.FromDIP(50), lbl.GetBestSize().height))
        self.relayout()

    def on_size(self, e):
        e.Skip()
        wx.CallAfter(self._after_size)

    def _after_size(self):
        if self:
            self.rewrap()

    def show_notice(self, text, color):
        old = getattr(self.notice, "raw", "")
        self.notice.Show()
        self.set_wrapped(self.notice, (old + "\n" + text) if old else text, color)

    def update_tpl_label(self):
        name = os.path.basename(self.tpl_path) if self.tpl_path else "(없음)"
        if not os.path.exists(self.tpl_path or ""):
            name += " (파일 없음)"
        self.tpl_lbl.SetLabel(f"분석표 양식: {name}")
        self.tpl_lbl.SetToolTip(self.tpl_path or "")
        self.tpl_lbl.GetParent().Layout()

    def refresh_ready(self):
        ready = self.rules_ok and bool(self.src_path) and not self.updating
        self.go.set_label("업데이트 적용 중… 잠시만요" if self.updating else "분석표 만들기")
        self.go.set_on(ready)
        if not self.res.IsShown():
            self.set_wrapped(self.wait_text,
                             "[분석표 만들기]를 누르면 결과가 여기에 나옵니다" if self.src_path
                             else "① 엑셀을 넣으면 [분석표 만들기]를 누를 수 있습니다")

    def show_log(self, on):
        self.log.Show(on)
        self.log_btn.set_label("자세한 기록 접기 ▴" if on else "자세한 기록 보기 ▾")
        self.relayout()

    def reset_result(self):
        self.res.Hide()
        self.wait.Show()
        self.log.Clear()
        self.refresh_ready()

    # ----- 파일 넣기 -----
    def _pick_dropped(self, names, exts, what):
        """끌어다 놓은 파일 중 맞는 엑셀 하나를 고른다. 없으면 안내하고 None."""
        files = [n for n in names if os.path.isfile(n) and os.path.splitext(n)[1].lower() in exts]
        if not files:
            wx.MessageBox(f"{what}에는 엑셀 파일({', '.join(exts)})만 넣을 수 있습니다.", APP_TITLE, wx.ICON_WARNING)
            return None
        if len(names) > 1:
            wx.MessageBox(f"파일을 {len(names)}개 놓았습니다. 한 번에 하나만 쓰므로 첫 번째 엑셀 파일을 넣었습니다.",
                          APP_TITLE, wx.ICON_INFORMATION)
        return files[0]

    def set_input(self, path):
        self.src_path = path
        self.drop.set_path(path)
        self.reset_result()
        self.relayout()
        self.name.SetFocus()           # 다음 할 일: 이름·생년월일

    def on_drop_input(self, names):
        path = self._pick_dropped(names, (".xls", ".xlsx"), "① 한화 보장 엑셀")
        if not path:
            return False
        self.set_input(path)
        return True

    def on_drop_template(self, names):
        path = self._pick_dropped(names, (".xlsx",), "분석표 양식")
        if not path:
            return False
        self.tpl_path = path
        self.update_tpl_label()
        return True

    def pick_input(self):
        start = os.path.dirname(self.src_path) if self.src_path else ""
        with wx.FileDialog(self, "한화 보장 엑셀 파일을 고르세요", defaultDir=start,
                           wildcard="엑셀 파일 (*.xls;*.xlsx)|*.xls;*.xlsx",
                           style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST) as dlg:
            if dlg.ShowModal() == wx.ID_OK:
                self.set_input(dlg.GetPath())

    def pick_template(self):
        with wx.FileDialog(self, "빈 분석표 양식을 고르세요", defaultDir=os.path.dirname(self.tpl_path or ""),
                           wildcard="엑셀 파일 (*.xlsx)|*.xlsx",
                           style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST) as dlg:
            if dlg.ShowModal() == wx.ID_OK:
                self.tpl_path = dlg.GetPath()
                self.update_tpl_label()

    def report_path(self):
        return os.path.splitext(self.out_path)[0] + "_검토리포트.xlsx"

    def write(self, text, color=None):
        if color:
            self.log.SetDefaultStyle(wx.TextAttr(wx.Colour(color)))
        self.log.AppendText(text)
        self.log.SetDefaultStyle(wx.TextAttr(wx.BLACK))

    # ----- 분석표 만들기 -----
    def on_go(self, _):
        acc = self.account or sys.modules.get("account")
        stop = acc.blocked() if acc is not None else None
        if stop:                                # 쓰는 중 SM님이 차단·승인 취소한 경우: 무엇보다 먼저 막는다
            return wx.MessageBox(stop, APP_TITLE, wx.ICON_WARNING)
        src, tpl = self.src_path.strip(), (self.tpl_path or "").strip()
        if not src or not os.path.exists(src):
            return wx.MessageBox("① 한화 보장 엑셀 파일을 넣어 주세요.", APP_TITLE, wx.ICON_WARNING)
        if not tpl or not os.path.exists(tpl):
            return wx.MessageBox("분석표 양식 파일이 없습니다. [양식 바꾸기]로 골라 주세요.", APP_TITLE, wx.ICON_WARNING)
        try:
            birth = autofill.parse_birth(self.birth.GetValue().strip())
        except ValueError as e:
            return wx.MessageBox(str(e), APP_TITLE, wx.ICON_WARNING)
        if birth is None and wx.MessageBox(
                "생년월일이 없으면 만기를 '세' 대신 '년'으로 적고 검토 목록에 올립니다. 그대로 진행할까요?",
                APP_TITLE, wx.YES_NO | wx.ICON_QUESTION) != wx.YES:
            return
        name = self.name.GetValue().strip()
        if not name and wx.MessageBox(
                "고객 이름이 비어 있으면 분석표 제목에 '~님'이 그대로 남습니다. 그대로 진행할까요?",
                APP_TITLE, wx.YES_NO | wx.ICON_QUESTION) != wx.YES:
            return

        try:
            folder, moved = autofill.result_dir(src)
        except OSError as e:
            return wx.MessageBox(f"결과를 저장할 폴더를 만들지 못했습니다.\n{e}", APP_TITLE, wx.ICON_ERROR)
        out = free_name(os.path.join(folder, os.path.splitext(os.path.basename(src))[0] + "_분석표.xlsx"))

        self.reset_result()
        self.go.set_label("만드는 중…")
        self.go.set_on(False)
        self.go.Update()
        wx.BeginBusyCursor()
        try:
            checks, review = autofill.run(src, tpl, os.path.join(base_dir(), "매핑사전.xlsx"), out, birth, name)
        except getattr(autofill, "InputError", ()) as e:   # 다른 엑셀을 넣은 경우: 고장이 아니라 안내
            self.write(f"[확인] {e}\n", "red")
            self.show_error(e, None)
            return
        except Exception as e:
            log = error_log_path()
            with open(log, "a", encoding="utf-8") as f:
                f.write(f"\n--- {os.path.basename(src)}\n{traceback.format_exc()}")
            self.write(f"[오류] {e}\n자세한 내용: {log}\n", "red")
            self.show_error(e, log)
            return
        finally:
            wx.EndBusyCursor()
            self.go.set_label("분석표 만들기")
            self.refresh_ready()

        self.out_path = out
        self.show_done(out, folder, moved, checks, review, name)

    def show_error(self, e, log):
        self.res_icon.set_ok(False)
        self.res_title.SetLabel("넣은 엑셀을 확인해 주세요" if log is None else "분석표를 만들지 못했습니다")
        self.res_file.SetLabel("")
        for w in (self.t_review, self.t_miss, self.t_mism, self.open_btn, self.report_btn, self.folder_btn):
            w.Hide()
        if log is None:                         # 넣은 파일 문제 = 안내문만 (오류 기록 안 남김)
            self.set_wrapped(self.res_msg, str(e), RED)
            self.res_warn.Hide()
        else:
            self.set_wrapped(self.res_msg, f"오류: {e}", RED)
            self.set_wrapped(self.res_warn, f"자세한 내용은 {os.path.basename(log)} 에 적어 두었습니다 "
                                            "(위치는 아래 자세한 기록에 있습니다).", FIREBRICK)
            self.res_warn.Show()
        self.wait.Hide()
        self.res.Show()
        self.show_log(log is not None)
        wx.CallAfter(self.body.ScrollChildIntoView, self.res)

    def show_done(self, out, folder, moved, checks, review, name):
        # 자세한 기록 (예전 기록 칸 내용 그대로)
        self.write(f"만든 파일: {out}\n\n")
        problems = dict(checks)
        for k, v in checks:
            bad = (k in ("누락된 행", "칸별 합계 불일치", "검토 필요 항목")) and v
            self.write(f"  {k}: {v}\n", "red" if bad else None)
        if review:
            self.write(f"\n검토가 필요한 항목 {len(review)}개 (분석표에 자동으로 넣지 않음):\n", "red")
            for r in review:
                self.write("  · " + " | ".join(str(x) for x in r if x) + "\n")
        else:
            self.write("\n검토가 필요한 항목이 없습니다.\n", "dark green")
        self.log.ShowPosition(0)

        miss = problems.get("누락된 행") or 0
        mism = problems.get("칸별 합계 불일치") or 0
        self.t_review.set("검토 필요", f"{len(review)}건", AMBER_BG, AMBER, bool(review))
        self.t_miss.set("누락된 행", f"{miss}", RED_BG, RED, bool(miss))
        self.t_mism.set("칸별 합계 불일치", f"{mism}", RED_BG, RED, bool(mism))
        for w in (self.t_review, self.t_miss, self.t_mism, self.open_btn, self.report_btn, self.folder_btn):
            w.Show()

        trouble = bool(miss or mism)
        self.res_icon.set_ok(not trouble)
        self.res_title.SetLabel((f"{name}님 " if name else "") + "분석표를 만들었습니다")
        self.res_file.SetLabel(os.path.basename(out))
        self.res_file.SetToolTip(out)
        if trouble:
            self.set_wrapped(self.res_msg, "[주의] 원문과 맞지 않는 부분이 있습니다. 검토 리포트를 먼저 확인하세요.", RED)
        elif review:
            self.set_wrapped(self.res_msg, review_message(review), INK)
        else:
            self.set_wrapped(self.res_msg, "검토가 필요한 항목이 없습니다.", GREEN)
        if moved:
            self.set_wrapped(self.res_warn,
                             "[주의] 고른 한화 엑셀이 OneDrive 폴더(바탕화면 등)에 있습니다. OneDrive 폴더의 파일은 인터넷에 "
                             f"올라가므로 결과는 OneDrive 밖인 {folder} 에 저장했습니다. [폴더 열기]로 열 수 있습니다. "
                             "한화 엑셀도 다운로드 폴더처럼 OneDrive 밖에 두고, 다 쓴 원본은 지워 주세요.", FIREBRICK)
            self.res_warn.Show()
        else:
            self.res_warn.Hide()
        self.wait.Hide()
        self.res.Show()
        self.show_log(trouble)
        wx.CallAfter(self.body.ScrollChildIntoView, self.res)

    # ---------- 자동 업데이트 ----------
    def check_update(self):
        self.manifest = None
        self.upd.set_pill("업데이트 확인 중…", *self.pill_wait)
        self.upd.SetToolTip("")
        self.upd_btn.set_on(False)

        def work():
            status, value = updater.check_status()
            wx.CallAfter(self.offer_update, status, value)
        threading.Thread(target=work, daemon=True).start()

    def on_check_click(self, _):
        """[업데이트 확인] 버튼: 지금 바로 새 버전 확인 (받는 중이거나 다시 열기 대기 중이면 그대로)."""
        if self.updating:
            return
        if self.pending_restart:                # 이미 받아 둠 → 다시 열기 안내를 그대로 보여 준다
            self.upd.SetFocus()
            return
        self.manual_check = True
        self.check_update()

    def on_upd_click(self, _):
        if self.pending_restart:                # 화면 업데이트 받아 둠 → 지금 다시 열기
            self.relaunch()
        elif self.upd.label.startswith("업데이트") and "실패" in self.upd.label:
            self.check_update()                 # 실패 → 다시 확인

    def offer_update(self, status, value):
        """새 버전이 있으면 묻지 않고 바로 받아서 적용한다."""
        if not self:
            return
        manual, self.manual_check = self.manual_check, False
        if status != "new":
            self.upd_btn.set_on(True)
        if status == "latest":
            self.upd.SetToolTip(f"지금 버전 v{VER()}")
            self.fetch_fonts(updater.last_manifest)
            return self.upd.set_pill(("방금 확인 · " if manual else "") + f"최신 버전 v{VER()}", OK_BG, OK, GREEN)
        if status == "fail":
            self.upd.SetToolTip(f"업데이트 확인 실패: {value}\n지금 버전 v{VER()} 그대로 쓰면 됩니다. 누르면 다시 확인합니다.")
            return self.upd.set_pill("업데이트 확인 실패 · 지금 버전으로 사용", RED_BG, RED, "#c8302c")
        self.manifest = value
        self.updating = True                    # 받는 동안 [분석표 만들기]를 잠가 둔다 (파일 교체와 겹치지 않게)
        self.refresh_ready()
        self.upd.SetToolTip(value.get("notes", ""))
        self.upd.set_pill(f"새 버전 {value['version']} 적용 중…", "#fff4dc", "#6b4208", "#c47f12")

        def work():
            try:
                updater.apply(value, base_dir())
                err = None
            except Exception as e:   # noqa: BLE001 - 실패해도 지금 버전으로 계속 쓴다
                err = e
            wx.CallAfter(self.after_update, value, err)
        threading.Thread(target=work, daemon=True).start()

    def after_update(self, manifest, err):
        if not self:
            return
        self.updating = False
        self.upd_btn.set_on(True)
        if err is not None:
            self.refresh_ready()
            self.upd.SetToolTip(f"업데이트 실패: {err}\n지금 버전 v{VER()}으로 계속 쓸 수 있습니다. 누르면 다시 확인합니다.")
            return self.upd.set_pill("업데이트 실패 · 지금 버전으로 사용", RED_BG, RED, "#c8302c")
        changed = {f["path"] for f in manifest["files"]}
        try:
            reload_engine()                     # 계산 코드·매핑사전·양식은 지금 바로 새 것으로
        except Exception:   # noqa: BLE001 - 불러오기 실패 = 다시 열어야 적용
            changed.add("app/gui.py")
        self.refresh_ready()
        self.SetTitle(f"{APP_TITLE}  v{VER()}")
        note = manifest.get("notes", "")
        if "app/gui.py" not in changed:
            self.upd.SetToolTip(note)
            self.fetch_fonts(manifest)
            return self.upd.set_pill(f"v{VER()}으로 업데이트됨", OK_BG, OK, GREEN)
        # 화면(gui.py)이 바뀐 업데이트: 아직 아무것도 안 넣었으면 창을 바로 새로 연다
        if not (self.src_path or self.name.GetValue().strip() or self.birth.GetValue().strip()):
            return self.relaunch()
        self.pending_restart = True
        self.upd.SetToolTip(f"{note}\n\n바뀐 화면은 창을 다시 열면 보입니다. 누르면 지금 다시 엽니다(넣은 내용은 지워짐).")
        self.upd.set_pill(f"v{VER()} 업데이트됨 · 눌러서 화면 새로 열기", OK_BG, OK, GREEN)

    def fetch_fonts(self, manifest):
        """GMC 글꼴(Pretendard)이 없거나 바뀌었으면 뒤에서 받는다. 받으면 창을 새로 열어 적용한다.
        설치본(…\\app\\gui.py)에서만 받는다 — 원본 폴더에서 시험 실행할 때는 받지 않음."""
        if os.path.basename(GUI_DIR).lower() != "app" or not manifest or \
                not (manifest.get("fonts") or manifest.get("assets")):
            return
        root = os.path.dirname(GUI_DIR)

        def work():
            try:
                n = updater.ensure_fonts(manifest, root)
            except Exception:   # noqa: BLE001 - 글꼴을 못 받아도 맑은 고딕으로 계속 쓴다
                n = 0
            if n:
                wx.CallAfter(self.after_fonts)
        threading.Thread(target=work, daemon=True).start()

    def after_fonts(self):
        if not self or self.updating:
            return
        if not (self.src_path or self.name.GetValue().strip() or self.birth.GetValue().strip()):
            return self.relaunch()               # 아무것도 안 넣었으면 바로 새 글꼴로 다시 열기
        self.pending_restart = True
        self.upd.SetToolTip("새 글꼴·아이콘을 받았습니다. 누르면 창을 다시 열어 적용합니다(넣은 내용은 지워짐).")
        self.upd.set_pill("새 글꼴·아이콘 받음 · 눌러서 화면 새로 열기", OK_BG, OK, GREEN)

    def relaunch(self):
        subprocess.Popen([sys.executable, os.path.abspath(__file__)], cwd=base_dir())
        self.Close()


_SHORTCUT_PS = r"""
$root = $env:BOJANG_ROOT.TrimEnd('\').ToLower()
$ico = Join-Path $env:BOJANG_ROOT 'app\icon.ico'
$sh = New-Object -ComObject WScript.Shell
$n = 0
$dirs = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('CommonDesktopDirectory'),
          [Environment]::GetFolderPath('Programs'))
if ($env:BOJANG_SHORTCUT_DIRS) { $dirs = $env:BOJANG_SHORTCUT_DIRS -split '\|' }   # 검사용
foreach ($d in $dirs) {
  if (-not $d -or -not (Test-Path -LiteralPath $d)) { continue }
  foreach ($f in Get-ChildItem -LiteralPath $d -Filter *.lnk -ErrorAction SilentlyContinue) {
    try {
      $l = $sh.CreateShortcut($f.FullName)
      $t = ($l.TargetPath + ' ' + $l.Arguments).ToLower()
      $ours = $t.Contains($root) -and ($t.Contains('gui.py') -or $t.EndsWith('.bat') -or $t.Contains('.bat '))
      if ($ours -and -not $l.IconLocation.ToLower().Contains('icon.ico')) {
        $l.IconLocation = "$ico,0"; $l.Save(); $n++
      }
    } catch { }
  }
}
Write-Output $n
"""


def fix_shortcut_icons():
    """바탕화면·시작 메뉴의 이 프로그램 바로가기 그림을 파이썬 그림 대신 프로그램 아이콘으로 바꾼다.
    설치본(…\\app\\gui.py)에서 아이콘 파일이 있을 때만, 뒤에서 조용히. 이미 바뀐 바로가기는 건드리지 않는다.
    바꾼 바로가기 수를 돌려준다 (못 하면 0)."""
    if os.path.basename(GUI_DIR).lower() != "app" or not os.path.exists(ICON_PATH):
        return 0
    try:
        import base64
        env = dict(os.environ, BOJANG_ROOT=os.path.dirname(GUI_DIR))
        enc = base64.b64encode(_SHORTCUT_PS.encode("utf-16-le")).decode("ascii")
        out = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                              "-EncodedCommand", enc], env=env, capture_output=True, timeout=30,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        # 숫자만 있는 마지막 줄을 읽는다 (47회차: 보안 프로그램 등이 출력 끝에 다른 줄을 붙이면 0으로 읽히던 것)
        nums = [s.strip() for s in out.stdout.decode("ascii", "ignore").splitlines() if s.strip().isdigit()]
        n = int(nums[-1]) if nums else 0
    except Exception:   # noqa: BLE001 - 그림만 못 바꿀 뿐 프로그램은 쓴다
        return 0
    if n:
        try:
            import ctypes
            ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)   # 탐색기 그림 새로 고침
        except Exception:   # noqa: BLE001
            pass
    return n


def review_message(review):
    """결과 칸 안내 글. 검토 항목을 '안 넣음 / 넣었지만 확인 / 참고'로 나눠 말한다 (2026-12-05 SM님:
    값을 넣은 칸에도 '넣지 않았습니다'가 떠서 헷갈림)."""
    counter = getattr(autofill, "review_counts", None)
    if counter is None:                         # 옛 계산 코드와 섞인 경우
        return f"검토 필요 {len(review)}건이 있습니다. 검토 리포트에서 확인해 주세요."
    c = counter(review)
    s, f, n = c["skipped"], c["filled"], c["note"]
    parts = []
    if s:
        parts.append(f"{s}건은 분석표에 넣지 않았으니 직접 넣어 주세요")
    if f:
        parts.append(f"{f}건은 넣었지만 맞는지 확인해 주세요")
    if n:
        parts.append(f"{n}건은 참고 안내입니다(끝난 계약 등)")
    if len(parts) == 1:
        one = parts[0].split("건은 ", 1)[1]
        return f"검토 필요 {len(review)}건은 {one}. 자세한 내용은 검토 리포트에 있습니다."
    return f"검토 필요 {len(review)}건 중 " + ", ".join(parts) + ". 자세한 내용은 검토 리포트에 있습니다."


def load_account():
    """회원가입 모듈(account.py). 옛 버전에서 막 업데이트되어 아직 없으면 업데이트 사이트에서 받아 온다.
    끝내 못 불러오면(인터넷 끊김 등) None — 서버 확인과 같은 원칙으로 막지 않는다."""
    try:
        import account
        return account
    except ImportError:
        pass
    try:
        if updater.check_status()[0] in ("new", "latest") and updater.last_manifest:
            updater.ensure_modules(updater.last_manifest, base_dir())
        import account
        return account
    except Exception:   # noqa: BLE001
        return None


def main():
    try:   # 작업 표시줄에서 파이썬 아이콘 대신 이 프로그램 아이콘으로 묶이게
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("qwqqw7511.bojang-autofill")
    except Exception:   # noqa: BLE001
        pass
    app = wx.App()
    register_fonts()
    account = load_account()
    if account is not None and not account.gate(sys.modules[__name__]):   # 회원가입·승인 (GMC와 같은 명단)
        return
    f = MainFrame(account)
    f.Show()
    f.drop.SetFocus()                  # 처음 할 일: ① 엑셀 넣기
    f.check_update()
    threading.Thread(target=fix_shortcut_icons, daemon=True).start()   # 바로가기 그림 = 프로그램 아이콘
    app.MainLoop()


if __name__ == "__main__":
    main()
