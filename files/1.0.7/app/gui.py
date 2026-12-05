"""보장분석 자동 기입 - 프로그램 창 (윈도우용)

더블클릭하면 창이 뜬다. 한화 엑셀을 고르고 고객 이름·생년월일을 넣은 뒤 [분석표 만들기]를 누르면
같은 폴더에 '<원본이름>_분석표.xlsx'와 '<원본이름>_분석표_검토리포트.xlsx'가 생긴다.

프로그램과 같은 폴더에 있어야 하는 파일:
  매핑사전.xlsx  - 담보를 분석표 칸에 넣는 기준 (직접 고쳐서 쓸 수 있음)
  기본양식.xlsx  - 빈 분석표 양식
"""
import os
import subprocess
import sys
import threading
import traceback

import wx

import updater
from autofill import run, parse_birth, result_dir, in_onedrive, safe_dir
from version import VERSION

APP_TITLE = "보장분석 자동 기입"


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
    if in_onedrive(here):
        try:
            here = safe_dir()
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


class FileDrop(wx.FileDropTarget):
    """파일을 끌어다 놓으면 cb(파일 목록)를 부른다."""

    def __init__(self, cb):
        super().__init__()
        self.cb = cb

    def OnDropFiles(self, x, y, filenames):
        return self.cb(list(filenames))


class MainFrame(wx.Frame):
    def __init__(self):
        super().__init__(None, title=f"{APP_TITLE}  v{VERSION}", size=(720, 620))
        self.out_path = None
        here = base_dir()
        p = wx.Panel(self)
        font = p.GetFont()
        font.SetPointSize(font.GetPointSize() + 1)
        p.SetFont(font)

        grid = wx.FlexGridSizer(cols=2, vgap=10, hgap=10)
        grid.AddGrowableCol(1)

        grid.Add(wx.StaticText(p, label="① 한화 보장 엑셀"), 0, wx.ALIGN_CENTER_VERTICAL)
        self.input = wx.FilePickerCtrl(p, message="한화 보장 엑셀 파일을 고르세요",
                                       wildcard="엑셀 파일 (*.xls;*.xlsx)|*.xls;*.xlsx",
                                       style=wx.FLP_OPEN | wx.FLP_FILE_MUST_EXIST | wx.FLP_USE_TEXTCTRL)
        grid.Add(self.input, 1, wx.EXPAND)

        grid.Add(wx.StaticText(p, label="② 고객 이름·생년월일"), 0, wx.ALIGN_CENTER_VERTICAL)
        row = wx.BoxSizer(wx.HORIZONTAL)
        self.name = wx.TextCtrl(p, size=(110, -1))
        self.name.SetHint("이름 예: 홍길동")
        row.Add(self.name, 0, wx.RIGHT, 6)
        self.birth = wx.TextCtrl(p, size=(120, -1))
        self.birth.SetHint("예: 720315")
        row.Add(self.birth, 0)
        row.Add(wx.StaticText(p, label="  분석표 제목에 들어감"), 0, wx.ALIGN_CENTER_VERTICAL)
        grid.Add(row, 1, wx.EXPAND)

        grid.Add(wx.StaticText(p, label="③ 분석표 양식"), 0, wx.ALIGN_CENTER_VERTICAL)
        self.template = wx.FilePickerCtrl(p, path=os.path.join(here, "기본양식.xlsx"),
                                          message="빈 분석표 양식을 고르세요",
                                          wildcard="엑셀 파일 (*.xlsx)|*.xlsx",
                                          style=wx.FLP_OPEN | wx.FLP_FILE_MUST_EXIST | wx.FLP_USE_TEXTCTRL)
        grid.Add(self.template, 1, wx.EXPAND)

        self.go = wx.Button(p, label="분석표 만들기", size=(-1, 44))
        self.go.Bind(wx.EVT_BUTTON, self.on_go)

        self.log = wx.TextCtrl(p, style=wx.TE_MULTILINE | wx.TE_READONLY | wx.TE_RICH2)

        btns = wx.BoxSizer(wx.HORIZONTAL)
        self.open_btn = wx.Button(p, label="결과 분석표 열기")
        self.report_btn = wx.Button(p, label="검토 리포트 열기")
        self.folder_btn = wx.Button(p, label="폴더 열기")
        for b in (self.open_btn, self.report_btn, self.folder_btn):
            b.Disable()
            btns.Add(b, 0, wx.RIGHT, 8)
        self.open_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(self.out_path))
        self.report_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(self.report_path()))
        self.folder_btn.Bind(wx.EVT_BUTTON, lambda e: open_path(os.path.dirname(self.out_path)))

        # 업데이트 확인 결과 (기록 칸은 [분석표 만들기]마다 지워지므로 따로 둔다)
        self.upd = wx.StaticText(p, label="업데이트 확인 중…")
        self.upd.SetForegroundColour(wx.Colour("gray"))

        box = wx.BoxSizer(wx.VERTICAL)
        box.Add(grid, 0, wx.EXPAND | wx.ALL, 16)
        box.Add(self.go, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 16)
        box.Add(self.log, 1, wx.EXPAND | wx.ALL, 16)
        box.Add(btns, 0, wx.LEFT | wx.BOTTOM, 16)
        box.Add(self.upd, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 16)
        p.SetSizer(box)
        self.panel = p

        # 끌어다 놓기: ③ 양식 칸에 놓으면 양식, 그 밖 어디에 놓아도 ① 한화 엑셀
        # (파일 고르기 칸은 자기 글자 칸으로 넘겨 주므로 칸 자체에만 걸면 된다)
        for w in (p, self.log, self.go, self.input):
            w.SetDropTarget(FileDrop(self.on_drop_input))
        self.template.SetDropTarget(FileDrop(self.on_drop_template))
        self.input.GetTextCtrl().SetHint("엑셀 파일을 여기에 끌어다 놓거나 오른쪽 버튼으로 고르세요")
        self.write("한화 보장 엑셀 파일을 이 창에 끌어다 놓으면 ①에 들어갑니다.\n", "gray")
        if in_onedrive(here):
            self.write("[안내] 이 프로그램 폴더가 OneDrive(바탕화면 등) 안에 있습니다. "
                       "C:\\보장분석자동기입 으로 옮겨 쓰는 것을 권장합니다 (사용법.txt 참고).\n", "firebrick")

        rules = os.path.join(here, "매핑사전.xlsx")
        if not os.path.exists(rules):
            self.write(f"[오류] 프로그램 폴더에 매핑사전.xlsx가 없습니다: {here}\n", "red")
            self.go.Disable()

    def _pick_dropped(self, names, exts, what):
        """끌어다 놓은 파일 중 맞는 엑셀 하나를 고른다. 없으면 안내하고 None."""
        files = [n for n in names if os.path.isfile(n) and os.path.splitext(n)[1].lower() in exts]
        if not files:
            wx.MessageBox(f"{what}에는 엑셀 파일({', '.join(exts)})만 넣을 수 있습니다.", APP_TITLE, wx.ICON_WARNING)
            return None
        if len(names) > 1:
            self.write(f"파일을 {len(names)}개 놓았습니다. 한 번에 하나만 쓰므로 첫 번째 엑셀 파일을 넣었습니다.\n", "firebrick")
        return files[0]

    def on_drop_input(self, names):
        path = self._pick_dropped(names, (".xls", ".xlsx"), "① 한화 보장 엑셀")
        if not path:
            return False
        self.input.SetPath(path)
        self.write(f"① 한화 엑셀을 넣었습니다: {os.path.basename(path)}\n")
        self.name.SetFocus()           # 다음 할 일: 이름·생년월일
        return True

    def on_drop_template(self, names):
        path = self._pick_dropped(names, (".xlsx",), "③ 분석표 양식")
        if not path:
            return False
        self.template.SetPath(path)
        self.write(f"③ 분석표 양식을 바꿨습니다: {os.path.basename(path)}\n")
        return True

    def report_path(self):
        return os.path.splitext(self.out_path)[0] + "_검토리포트.xlsx"

    def write(self, text, color=None):
        if color:
            self.log.SetDefaultStyle(wx.TextAttr(wx.Colour(color)))
        self.log.AppendText(text)
        self.log.SetDefaultStyle(wx.TextAttr(wx.BLACK))

    def on_go(self, _):
        self.log.Clear()
        for b in (self.open_btn, self.report_btn, self.folder_btn):
            b.Disable()
        src, tpl = self.input.GetPath().strip(), self.template.GetPath().strip()
        if not src or not os.path.exists(src):
            return wx.MessageBox("① 한화 보장 엑셀 파일을 골라 주세요.", APP_TITLE, wx.ICON_WARNING)
        if not tpl or not os.path.exists(tpl):
            return wx.MessageBox("③ 분석표 양식 파일을 골라 주세요.", APP_TITLE, wx.ICON_WARNING)
        try:
            birth = parse_birth(self.birth.GetValue().strip())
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
            folder, moved = result_dir(src)
        except OSError as e:
            return wx.MessageBox(f"결과를 저장할 폴더를 만들지 못했습니다.\n{e}", APP_TITLE, wx.ICON_ERROR)
        out = free_name(os.path.join(folder, os.path.splitext(os.path.basename(src))[0] + "_분석표.xlsx"))
        wx.BeginBusyCursor()
        try:
            checks, review = run(src, tpl, os.path.join(base_dir(), "매핑사전.xlsx"), out, birth, name)
        except Exception as e:
            log = error_log_path()
            with open(log, "a", encoding="utf-8") as f:
                f.write(f"\n--- {os.path.basename(src)}\n{traceback.format_exc()}")
            self.write(f"[오류] 분석표를 만들지 못했습니다: {e}\n자세한 내용: {log}\n", "red")
            return
        finally:
            wx.EndBusyCursor()

        self.out_path = out
        self.write(f"만든 파일: {out}\n\n")
        problems = dict(checks)
        for k, v in checks:
            bad = (k in ("누락된 행", "칸별 합계 불일치", "검토 필요 항목")) and v
            self.write(f"  {k}: {v}\n", "red" if bad else None)
        if problems.get("누락된 행") or problems.get("칸별 합계 불일치"):
            self.write("\n[주의] 원문과 맞지 않는 부분이 있습니다. 검토 리포트를 먼저 확인하세요.\n", "red")
        if review:
            self.write(f"\n검토가 필요한 항목 {len(review)}개 (분석표에 자동으로 넣지 않음):\n", "red")
            for r in review:
                self.write("  · " + " | ".join(str(x) for x in r if x) + "\n")
        else:
            self.write("\n검토가 필요한 항목이 없습니다.\n", "dark green")
        if moved:   # 맨 끝에 적어야 검토 목록이 길어도 눈에 띈다
            self.write("\n[주의] 고른 한화 엑셀이 OneDrive 폴더(바탕화면 등)에 있습니다. OneDrive 폴더의 파일은 인터넷에 올라가므로 "
                       f"결과는 OneDrive 밖인 {folder} 에 저장했습니다. [폴더 열기]로 열 수 있습니다.\n"
                       "한화 엑셀도 다운로드 폴더처럼 OneDrive 밖에 두고, 다 쓴 원본은 지워 주세요.\n", "firebrick")
        for b in (self.open_btn, self.report_btn, self.folder_btn):
            b.Enable()


    # ---------- 자동 업데이트 ----------
    def check_update(self):
        def work():
            status, value = updater.check_status()
            wx.CallAfter(self.offer_update, status, value)
        threading.Thread(target=work, daemon=True).start()

    def set_update_status(self, text, color):
        if not self:          # 창이 이미 닫혔으면 아무것도 안 함
            return
        self.upd.SetLabel(text)
        self.upd.Wrap(max(200, self.panel.GetClientSize().width - 32))   # 길면 다음 줄로
        self.upd.SetForegroundColour(wx.Colour(color))
        self.upd.InvalidateBestSize()                                     # 줄 수가 바뀌면 높이도 다시 계산
        self.upd.SetMinSize(self.upd.GetBestSize())
        self.upd.Refresh()
        self.panel.Layout()

    def offer_update(self, status, value):
        if not self:
            return
        if status == "latest":
            return self.set_update_status(f"업데이트 확인: 최신 버전입니다 (v{VERSION})", "dark green")
        if status == "fail":
            return self.set_update_status(f"업데이트 확인 실패: {value}. (지금 버전 v{VERSION} 그대로 쓰면 됩니다)",
                                          "firebrick")
        manifest = value
        self.set_update_status(f"새 버전 {manifest['version']}이 있습니다 (지금 v{VERSION})", "blue")
        msg = (f"새 버전 {manifest['version']}이 있습니다. (지금 {VERSION})\n\n"
               f"{manifest.get('notes', '')}\n\n지금 업데이트할까요? 몇 초면 끝나고 프로그램이 다시 켜집니다.")
        if wx.MessageBox(msg, APP_TITLE, wx.YES_NO | wx.ICON_INFORMATION) != wx.YES:
            return self.set_update_status(
                f"새 버전 {manifest['version']}이 있습니다. 다음에 프로그램을 켤 때 다시 물어봅니다.", "blue")
        wx.BeginBusyCursor()
        try:
            updater.apply(manifest, base_dir())
        except Exception as e:
            wx.EndBusyCursor()
            self.set_update_status(f"업데이트 실패: {e}. 지금 버전(v{VERSION})으로 계속 쓸 수 있습니다.", "firebrick")
            wx.MessageBox(f"업데이트하지 못했습니다. 지금 버전으로 계속 쓸 수 있습니다.\n({e})", APP_TITLE, wx.ICON_WARNING)
            return
        wx.EndBusyCursor()
        wx.MessageBox(f"{manifest['version']}으로 업데이트했습니다. 프로그램을 다시 켭니다.", APP_TITLE)
        subprocess.Popen([sys.executable, os.path.abspath(__file__)], cwd=base_dir())
        self.Close()


def main():
    app = wx.App()
    f = MainFrame()
    f.Show()
    f.check_update()
    app.MainLoop()


if __name__ == "__main__":
    main()
