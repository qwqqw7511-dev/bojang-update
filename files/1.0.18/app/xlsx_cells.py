"""xlsx 파일의 시트 XML을 직접 읽고 쓰는 최소 도구.

openpyxl은 한셀로 저장한 파일을 열지 못하고, 열더라도 저장할 때 이미지 등을 잃는다.
그래서 원본 압축 파일 안에서 지정한 셀의 값만 바꾸고 나머지는 바이트 그대로 둔다.
"""
import copy
import re
import zipfile
from lxml import etree

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = {"m": NS_MAIN}


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    return m.group(1), int(m.group(2))


class Workbook:
    def __init__(self, path):
        self.path = path
        self.zip = zipfile.ZipFile(path)
        self.files = {n: self.zip.read(n) for n in self.zip.namelist()}
        self.shared = self._read_shared()
        self.sheet_paths = self._sheet_paths()
        self.trees = {}

    def _read_shared(self):
        data = self.files.get("xl/sharedStrings.xml")
        if not data:
            return []
        root = etree.fromstring(data)
        out = []
        for si in root.findall("m:si", NS):
            out.append("".join(t.text or "" for t in si.iter("{%s}t" % NS_MAIN)))
        return out

    def _sheet_paths(self):
        wb = etree.fromstring(self.files["xl/workbook.xml"])
        rels = etree.fromstring(self.files["xl/_rels/workbook.xml.rels"])
        rid_to_target = {r.get("Id"): r.get("Target") for r in rels}
        out = {}
        for s in wb.find("m:sheets", NS):
            target = rid_to_target[s.get("{%s}id" % NS_REL)]
            target = target.lstrip("/")
            out[s.get("name")] = target if target.startswith("xl/") else "xl/" + target
        return out

    def sheet(self, name):
        if name not in self.trees:
            self.trees[name] = etree.fromstring(self.files[self.sheet_paths[name]])
        return self.trees[name]

    # ---------- 읽기 ----------
    def read_cells(self, name):
        """{셀주소: 값} (수식 셀은 '=수식')"""
        root = self.sheet(name)
        out = {}
        for c in root.iter("{%s}c" % NS_MAIN):
            ref = c.get("r")
            f = c.find("m:f", NS)
            if f is not None and f.text:
                out[ref] = "=" + f.text
                continue
            t = c.get("t")
            v = c.find("m:v", NS)
            if t == "s" and v is not None:
                out[ref] = self.shared[int(v.text)]
            elif t == "inlineStr":
                out[ref] = "".join(x.text or "" for x in c.iter("{%s}t" % NS_MAIN))
            elif t == "str" and v is not None:
                out[ref] = v.text
            elif v is not None and v.text is not None:
                try:
                    num = float(v.text)
                    out[ref] = int(num) if num.is_integer() else num
                except ValueError:
                    out[ref] = v.text
        return {k: v for k, v in out.items() if v not in (None, "")}

    # ---------- 쓰기 ----------
    def _cell(self, name, ref):
        root = self.sheet(name)
        data = root.find("m:sheetData", NS)
        col, row = split_ref(ref)
        row_el = None
        for r in data.findall("m:row", NS):
            rn = int(r.get("r"))
            if rn == row:
                row_el = r
                break
            if rn > row:
                row_el = etree.Element("{%s}row" % NS_MAIN, r=str(row))
                r.addprevious(row_el)
                break
        if row_el is None:
            row_el = etree.SubElement(data, "{%s}row" % NS_MAIN, r=str(row))
        for c in row_el.findall("m:c", NS):
            cr = c.get("r")
            if cr == ref:
                return c
            if col_to_num(split_ref(cr)[0]) > col_to_num(col):
                new = etree.Element("{%s}c" % NS_MAIN, r=ref)
                c.addprevious(new)
                return new
        return etree.SubElement(row_el, "{%s}c" % NS_MAIN, r=ref)

    def set_value(self, name, ref, value):
        c = self._cell(name, ref)
        for child in list(c):
            c.remove(child)
        if "t" in c.attrib:
            del c.attrib["t"]
        if value is None or value == "":
            return
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            v = etree.SubElement(c, "{%s}v" % NS_MAIN)
            v.text = str(int(value)) if float(value).is_integer() else repr(float(value))
        else:
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, "{%s}is" % NS_MAIN)
            t = etree.SubElement(is_, "{%s}t" % NS_MAIN)
            t.text = str(value)
            if t.text != t.text.strip() or "\n" in t.text:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def hidden_by_merge(self, name, ref):
        """ref가 병합된 칸의 왼쪽 위가 아니라서 화면에 안 보이면 그 병합 범위를, 아니면 None."""
        col, row = split_ref(ref)
        cn = col_to_num(col)
        for m in self.sheet(name).iter("{%s}mergeCell" % NS_MAIN):
            a, b = m.get("ref").split(":")
            (ac, ar), (bc, br) = split_ref(a), split_ref(b)
            if col_to_num(ac) <= cn <= col_to_num(bc) and ar <= row <= br and (cn, row) != (col_to_num(ac), ar):
                return m.get("ref")
        return None

    # ---------- 글자색 ----------
    def _styles(self):
        """styles.xml 트리와 (글꼴 목록, 칸 서식 목록). 한셀 파일은 일부 항목을
        mc:AlternateContent로 감싸므로 감싼 것도 한 항목으로 센다."""
        if not hasattr(self, "_st"):
            self._st = etree.fromstring(self.files["xl/styles.xml"])
        st = self._st

        def items(parent, tag):
            out = []
            for ch in parent:
                if ch.tag == "{%s}%s" % (NS_MAIN, tag):
                    out.append(ch)
                elif ch.tag == "{%s}AlternateContent" % NS_MC:
                    fb = ch.find("{%s}Fallback" % NS_MC)
                    src = fb if fb is not None else ch.find("{%s}Choice" % NS_MC)
                    out.append(src.find("m:" + tag, NS) if src is not None else None)
            return out
        fonts = st.find("m:fonts", NS)
        xfs = st.find("m:cellXfs", NS)
        return st, fonts, xfs, items(fonts, "font"), items(xfs, "xf")

    def cell_index(self, name):
        """{셀주소: 셀 요소} (이미 있는 칸만)"""
        return {x.get("r"): x for x in self.sheet(name).iter("{%s}c" % NS_MAIN)}

    def set_font_color(self, name, ref, rgb, index=None):
        """ref 칸의 글자색만 rgb(예: 'FF000000')로 바꾼다. 굵기·크기·테두리·배경은 그대로.
        같은 (원래 서식, 색) 조합은 새 서식 하나를 같이 쓴다. 여러 칸이면 cell_index()를 넘기면 빠르다."""
        c = (index if index is not None else self.cell_index(name)).get(ref)
        if c is None:
            return          # 양식에 없는 칸은 만들지 않음 (기본 서식 = 검정)
        s = int(c.get("s", 0))
        cache =self.__dict__.setdefault("_color_cache", {})
        key = (s, rgb.upper())
        if key not in cache:
            st, fonts_el, xfs_el, fonts, xfs = self._styles()
            xf = xfs[s] if s < len(xfs) else None
            font = fonts[int(xf.get("fontId", 0))] if xf is not None else None
            if xf is None or font is None:
                cache[key] = s
            else:
                col = font.find("m:color", NS)
                if col is not None and (col.get("rgb") or "").upper() == rgb.upper() and len(col.attrib) == 1:
                    cache[key] = s          # 이미 그 색
                else:
                    nf = copy.deepcopy(font)
                    old = nf.find("m:color", NS)
                    new = etree.Element("{%s}color" % NS_MAIN, rgb=rgb.upper())
                    if old is not None:
                        old.addprevious(new)
                        nf.remove(old)
                    else:
                        # 스키마 순서: b i strike ... sz color name ... → sz 뒤, 없으면 맨 앞
                        sz = nf.find("m:sz", NS)
                        if sz is not None:
                            sz.addnext(new)
                        else:
                            nf.insert(0, new)
                    fonts_el.append(nf)
                    fonts_el.set("count", str(len(fonts) + 1))
                    nx = copy.deepcopy(xf)
                    nx.set("fontId", str(len(fonts)))
                    nx.set("applyFont", "1")
                    xfs_el.append(nx)
                    xfs_el.set("count", str(len(xfs) + 1))
                    cache[key] = len(xfs)
                    self._styles_dirty = True
        if cache[key] != s:
            c.set("s", str(cache[key]))

    def set_number_suffix(self, name, ref, suffix, index=None):
        """ref 칸(숫자)의 표시만 '1000(25%체증형)'처럼 뒤에 설명을 붙인다. 값은 숫자 그대로라
        합계(SUM)·칸별 대조가 그대로 맞는다. 표시 형식 General"(설명)"을 새로 만들어 같은 (원래 서식, 설명)은 함께 쓴다."""
        c = (index if index is not None else self.cell_index(name)).get(ref)
        if c is None:
            return
        s = int(c.get("s", 0))
        cache = self.__dict__.setdefault("_numfmt_cache", {})
        key = (s, suffix)
        if key not in cache:
            st, fonts_el, xfs_el, fonts, xfs = self._styles()
            xf = xfs[s] if s < len(xfs) else None
            if xf is None:
                cache[key] = s
            else:
                nfs = st.find("m:numFmts", NS)
                # 원래 칸의 숫자 모양(예: 양식의 '#,##0_ ' → 5,000)을 살리고 뒤에 설명만 붙인다
                old_id = xf.get("numFmtId", "0")
                base = {"0": "General", "1": "0", "2": "0.00", "3": "#,##0", "4": "#,##0.00"}.get(old_id)
                if base is None and nfs is not None:
                    for nf in nfs.findall("m:numFmt", NS):
                        if nf.get("numFmtId") == old_id:
                            base = nf.get("formatCode")
                base = re.sub(r'(_.|\s)+$', "", (base or "General").split(";")[0])
                if not base or '"' in base or "@" in base:
                    base = "General"
                code = '%s"(%s)"' % (base, suffix.replace('"', ""))
                if nfs is None:
                    nfs = etree.Element("{%s}numFmts" % NS_MAIN)
                    st.insert(0, nfs)    # 스키마 순서: numFmts 가 맨 앞
                fid = None
                for nf in nfs.findall("m:numFmt", NS):
                    if nf.get("formatCode") == code:
                        fid = int(nf.get("numFmtId"))
                if fid is None:
                    used = [int(nf.get("numFmtId")) for nf in nfs.iter("{%s}numFmt" % NS_MAIN)]
                    fid = max([163] + used) + 1
                    etree.SubElement(nfs, "{%s}numFmt" % NS_MAIN, numFmtId=str(fid), formatCode=code)
                    nfs.set("count", str(len(list(nfs.iter("{%s}numFmt" % NS_MAIN)))))
                nx = copy.deepcopy(xf)
                nx.set("numFmtId", str(fid))
                nx.set("applyNumberFormat", "1")
                # 설명이 붙어 칸보다 길어지면 엑셀이 '#####'로 보인다 → 이 칸만 '셀에 맞춤'(글자 줄여 맞추기)
                al = nx.find("m:alignment", NS)
                if al is None:
                    al = etree.Element("{%s}alignment" % NS_MAIN)
                    nx.insert(0, al)        # 스키마 순서: alignment 가 xf 의 첫 자식
                if "wrapText" in al.attrib:
                    del al.attrib["wrapText"]   # 줄바꿈이 켜져 있으면 맞춤이 안 먹음
                al.set("shrinkToFit", "1")
                nx.set("applyAlignment", "1")
                xfs_el.append(nx)
                xfs_el.set("count", str(len(xfs) + 1))
                cache[key] = len(xfs)
                self._styles_dirty = True
        if cache[key] != s:
            c.set("s", str(cache[key]))

    # ---------- 열 삽입 ----------
    def insert_cols(self, name, at, n, style_from):
        """name 시트의 at 열(예: 'J') 앞에 n개 열을 넣는다. 엑셀의 '열 삽입'과 같은 규칙으로
        셀·병합·수식·열 너비·인쇄 영역·다른 시트의 참조를 옮기고, 새 열은 style_from 열의 서식을 복사한다."""
        at_n, src_n = col_to_num(at), col_to_num(style_from)
        root = self.sheet(name)
        q = lambda tag: "{%s}%s" % (NS_MAIN, tag)

        # 1) 셀 이동 + 새 셀
        for row in root.iter(q("row")):
            row.attrib.pop("spans", None)
            src_cell = None
            for c in list(row.findall(q("c"))):
                col, r = split_ref(c.get("r"))
                cn = col_to_num(col)
                if cn == src_n:
                    src_cell = c
                if cn >= at_n:
                    c.set("r", f"{num_to_col(cn + n)}{r}")
            if src_cell is not None and src_cell.get("s"):
                rn = row.get("r")
                anchor = src_cell
                # 원본 열 바로 뒤가 아니면 at 앞의 마지막 셀 뒤에 넣는다
                for c in row.findall(q("c")):
                    if col_to_num(split_ref(c.get("r"))[0]) < at_n:
                        anchor = c
                for k in range(n):
                    new = etree.Element(q("c"), r=f"{num_to_col(at_n + k)}{rn}", s=src_cell.get("s"))
                    anchor.addnext(new)
                    anchor = new

        # 2) 수식 (이 시트)
        for f in root.iter(q("f")):
            if f.text:
                f.text = shift_formula(f.text, n, at_n, target=name, here=name)
            if f.get("ref"):
                f.set("ref", shift_area(f.get("ref"), n, at_n))
        # 3) 병합·범위·선택
        for m in root.iter(q("mergeCell")):
            m.set("ref", shift_area(m.get("ref"), n, at_n))
        for tag, attr in (("dimension", "ref"), ("selection", "activeCell"), ("selection", "sqref"),
                          ("pane", "topLeftCell"), ("sheetView", "topLeftCell")):
            for e in root.iter(q(tag)):
                if e.get(attr):
                    e.set(attr, " ".join(shift_area(x, n, at_n) for x in e.get(attr).split()))
        # 4) 열 너비: at 앞에서 끝나는 원본 열 범위를 늘리고, 뒤쪽은 민다
        cols = root.find(q("cols"))
        if cols is not None:
            for c in cols.findall(q("col")):
                lo, hi = int(c.get("min")), int(c.get("max"))
                if lo >= at_n:
                    c.set("min", str(lo + n)); c.set("max", str(min(hi + n, 16384)))
                elif hi >= at_n - 1 and lo <= src_n <= hi:
                    c.set("max", str(min(hi + n, 16384)))
                elif hi >= at_n:
                    c.set("max", str(min(hi + n, 16384)))
        # 5) 다른 시트의 수식이 이 시트를 가리키면 옮김
        for other in self.sheet_paths:
            if other == name:
                continue
            for f in self.sheet(other).iter(q("f")):
                if f.text:
                    f.text = shift_formula(f.text, n, at_n, target=name, here=other)
        # 6) 이름 정의(인쇄 영역 등)
        wb = etree.fromstring(self.files["xl/workbook.xml"])
        for d in wb.iter(q("definedName")):
            if d.text:
                d.text = shift_formula(d.text, n, at_n, target=name, here=None)
        self.files["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)


    # ---------- 열 숨기기 ----------
    def hide_cols(self, name, letters):
        """name 시트의 열들을 숨긴다 (지우지 않으므로 수식·병합·인쇄 영역은 그대로).
        <col> 범위가 여러 열을 묶고 있으면 숨길 열만 떼어 낸다."""
        q = lambda tag: "{%s}%s" % (NS_MAIN, tag)
        root = self.sheet(name)
        cols = root.find(q("cols"))
        if cols is None:
            cols = etree.Element(q("cols"))
            data = root.find(q("sheetData"))
            data.addprevious(cols)   # 스키마 순서: cols 는 sheetData 바로 앞
        for n in sorted({col_to_num(x) for x in letters}):
            hit = None
            for c in list(cols.findall(q("col"))):
                lo, hi = int(c.get("min")), int(c.get("max"))
                if not lo <= n <= hi:
                    continue
                pieces = [(lo, n - 1), (n, n), (n + 1, hi)]
                prev = c
                for a, b in pieces:
                    if a > b:
                        continue
                    e = copy.deepcopy(c)
                    e.set("min", str(a)); e.set("max", str(b))
                    prev.addnext(e)
                    prev = e
                    if a == n:
                        hit = e
                cols.remove(c)
                break
            if hit is None:
                hit = etree.Element(q("col"), min=str(n), max=str(n), width="9", customWidth="1")
                after = [c for c in cols.findall(q("col")) if int(c.get("max")) < n]
                (after[-1].addnext(hit) if after else cols.insert(0, hit))
            hit.set("hidden", "1")

    # ---------- 수식 결과 미리 계산 ----------
    def recalc(self):
        """SUM·더하기빼기·셀 참조로 된 수식의 결과를 직접 계산해 파일에 저장한다.
        한셀처럼 열 때 다시 계산하지 않는 프로그램에서도 합계가 바로 보이게 하기 위함.
        계산할 수 없는 수식(외부 파일 참조 등)은 건드리지 않는다. 계산한 수식 개수를 돌려준다."""
        q = lambda tag: "{%s}%s" % (NS_MAIN, tag)
        cells, formulas, shared = {}, {}, {}
        for name in self.sheet_paths:
            for c in self.sheet(name).iter(q("c")):
                key = (name, c.get("r"))
                f = c.find(q("f"))
                if f is not None:
                    if f.get("t") == "shared" and f.text:
                        shared[(name, f.get("si"))] = (c.get("r"), f.text)
                    formulas[key] = (c, f)
                    continue
                v = c.find(q("v"))
                if v is not None and c.get("t") in (None, "n") and v.text:
                    try:
                        cells[key] = float(v.text)
                    except ValueError:
                        pass
        texts = {}
        for key, (c, f) in formulas.items():
            if f.text:
                texts[key] = f.text
            elif f.get("t") == "shared" and (key[0], f.get("si")) in shared:
                mref, mtext = shared[(key[0], f.get("si"))]
                (mc, mr), (cc, cr) = split_ref(mref), split_ref(key[1])
                texts[key] = _translate(mtext, col_to_num(cc) - col_to_num(mc), cr - mr)

        memo, busy = {}, set()

        def val(sheet, ref):
            ref = ref.replace("$", "")
            key = (sheet, ref)
            if key in memo:
                return memo[key]
            if key in texts:
                if key in busy:
                    raise ValueError("순환 참조")
                busy.add(key)
                memo[key] = ev(texts[key], sheet)
                busy.discard(key)
                return memo[key]
            return cells.get(key, 0.0)

        def ref_vals(tok, sheet):
            if "!" in tok:
                sname, tok = tok.rsplit("!", 1)
                sname = sname.strip("'").replace("''", "'")
                if "[" in sname or sname not in self.sheet_paths:
                    raise ValueError("외부 참조")
                sheet = sname
            if ":" in tok:
                a, b = tok.replace("$", "").split(":")
                (ac, ar), (bc, br) = split_ref(a), split_ref(b)
                return [val(sheet, f"{num_to_col(x)}{y}") for x in range(col_to_num(ac), col_to_num(bc) + 1)
                        for y in range(ar, br + 1)]
            return [val(sheet, tok)]

        def term(t, sheet):
            t = t.strip()
            sign = 1
            while t[:1] in "+-":
                sign = -sign if t[0] == "-" else sign
                t = t[1:].strip()
            if re.fullmatch(r"\d+(\.\d+)?", t):
                return sign * float(t)
            return sign * sum(ref_vals(t, sheet))

        def ev(text, sheet):
            text = text.strip()
            if "#REF!" in text:
                raise ValueError("깨진 참조")
            m = re.fullmatch(r"SUM\((.*)\)", text, re.I)
            if m:
                return sum(term(a, sheet) for a in m.group(1).split(","))
            parts = re.findall(r"[+-]?[^+-]+", text)
            if not parts or "".join(parts).replace(" ", "") != text.replace(" ", ""):
                raise ValueError("지원하지 않는 수식")
            return sum(term(p_, sheet) for p_ in parts)

        done = 0
        for key, (c, f) in formulas.items():
            if key not in texts:
                continue
            try:
                x = val(*key)
            except (ValueError, KeyError, AttributeError):
                continue
            v = c.find(q("v"))
            if v is None:
                v = etree.SubElement(c, q("v"))
            c.attrib.pop("t", None)
            v.text = str(int(x)) if float(x).is_integer() else repr(float(x))
            done += 1
        return done

    def save(self, out_path):
        # 열 때 수식을 다시 계산하도록 표시
        wb = etree.fromstring(self.files["xl/workbook.xml"])
        calc = wb.find("m:calcPr", NS)
        if calc is None:
            calc = etree.SubElement(wb, "{%s}calcPr" % NS_MAIN)
        calc.set("fullCalcOnLoad", "1")
        self.files["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)
        if getattr(self, "_styles_dirty", False):
            self.files["xl/styles.xml"] = etree.tostring(
                self._st, xml_declaration=True, encoding="UTF-8", standalone=True)
        for name, root in self.trees.items():
            self.files[self.sheet_paths[name]] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self.zip.infolist():
                if info.filename in self.files:
                    z.writestr(info, self.files[info.filename])


def _shift_ref(col_abs, col, row_abs, row, n, at_n):
    cn = col_to_num(col)
    if cn >= at_n:
        col = num_to_col(cn + n)
    return f"{col_abs}{col}{row_abs}{row}"


_CELL = r"(\$?)([A-Z]{1,3})(\$?)(\d+)"


def shift_area(text, n, at_n):
    return re.sub(_CELL, lambda m: _shift_ref(m.group(1), m.group(2), m.group(3), m.group(4), n, at_n), text)


_REF_IN_FORMULA = re.compile(
    r"""(?P<str>"[^"]*")"""                                   # 문자열은 건너뜀
    r"""|(?P<sheet>'(?:[^']|'')+'!|[^\s!(),'"+\-*/=<>&^:;{}]+!)?"""  # 시트 이름(선택)
    r"""(?<![A-Za-z0-9_.])(?P<cell>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![A-Za-z0-9_(])""")


def shift_formula(text, n, at_n, target, here):
    """수식 안의 셀 참조 중 target 시트를 가리키는 것만 옮긴다.
    here: 수식이 들어 있는 시트 이름 (시트 이름 없는 참조는 here 시트를 뜻함). None이면 이름 정의."""
    def sheet_name(prefix):
        s = prefix[:-1]
        if s.startswith("'"):
            s = s[1:-1].replace("''", "'")
        return s

    def repl(m):
        if m.group("str"):
            return m.group(0)
        prefix = m.group("sheet") or ""
        sheet = sheet_name(prefix) if prefix else here
        if sheet != target or "[" in prefix:
            return m.group(0)
        return prefix + shift_area(m.group("cell"), n, at_n)
    return _REF_IN_FORMULA.sub(repl, text)


def _translate(text, dc, dr):
    """공유 수식: 원본 수식의 상대 참조를 (열 dc, 행 dr)만큼 옮긴다."""
    def one(m):
        ca, col, ra, row = m.group(1), m.group(2), m.group(3), int(m.group(4))
        if not ca:
            col = num_to_col(col_to_num(col) + dc)
        if not ra:
            row += dr
        return f"{ca}{col}{ra}{row}"
    return re.sub(r"(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])", one, text)
