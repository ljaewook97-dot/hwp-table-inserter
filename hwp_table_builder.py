# 한글 표 생성기 (표준 라이브러리만 사용)
# 디자인 견본(.hwpx, 표가 들어 있는 파일)을 읽어, 원하는 줄·칸 수의 같은 디자인 표가 든 .hwpx를 만든다.
#
# 견본 파일 조건
#   - 표가 하나 이상 있고 첫 번째 표를 견본으로 씀
#   - 줄 3개 이상(머리 / 첫 본문 / 마지막), 칸 3개 이상(왼쪽 / 가운데 / 오른쪽)
#     줄이 4개 이상이면 3번째 줄을 "중간 본문 줄" 모양으로 씀
#   - 머리는 항상 맨 윗줄
import random
import re
import zipfile

MIN_TEMPLATE_ROWS = 3
MIN_TEMPLATE_COLS = 2


class TemplateError(Exception):
    pass


_SIDE_TAGS = ("leftBorder", "rightBorder", "topBorder", "bottomBorder")


def _side(xml, tag):
    m = re.search(r"<hh:%s [^>]*/>" % tag, xml)
    if not m:
        raise TemplateError(f"테두리 정보({tag})를 읽지 못했습니다")
    return m.group(0)


def _set_side(xml, tag, new_elem):
    return re.sub(r"<hh:%s [^>]*/>" % tag, lambda m: new_elem, xml, count=1)


def _parse_template(section):
    m = re.search(r"<hp:tbl .*?</hp:tbl>", section, re.S)
    if not m:
        raise TemplateError("견본 파일에서 표를 찾지 못했습니다")
    tbl = m.group(0)
    first_tr = tbl.find("<hp:tr>")
    if first_tr < 0:
        raise TemplateError("견본 표에 줄이 없습니다")
    tbl_open = tbl[:first_tr]
    grid = []
    for tr in re.findall(r"<hp:tr>(.*?)</hp:tr>", tbl, re.S):
        row = []
        for tc in re.findall(r"<hp:tc .*?</hp:tc>", tr, re.S):
            span = re.search(r'<hp:cellSpan colSpan="(\d+)" rowSpan="(\d+)"/>', tc)
            if span and (span.group(1) != "1" or span.group(2) != "1"):
                raise TemplateError("견본 표에 병합된 칸이 있습니다. 병합 없는 표를 견본으로 써 주세요")
            bf = int(re.search(r'<hp:tc [^>]*borderFillIDRef="(\d+)"', tc).group(1))
            h = int(re.search(r'<hp:cellSz width="\d+" height="(\d+)"/>', tc).group(1))
            row.append({"raw": tc, "bf": bf, "h": h})
        grid.append(row)
    if len(grid) < MIN_TEMPLATE_ROWS:
        raise TemplateError(f"견본 표의 줄이 {len(grid)}개입니다. 3줄 이상(머리·본문·마지막)이어야 합니다")
    if any(len(r) < MIN_TEMPLATE_COLS for r in grid):
        raise TemplateError("견본 표의 칸이 2개 미만입니다. 2칸 이상이어야 합니다")
    total_w = int(re.search(r'<hp:sz width="(\d+)"', tbl_open).group(1))
    return m, tbl_open, grid, total_w


def _clean_cell(raw):
    # 칸 안의 글자를 지우고 빈 칸으로 만든다
    return re.sub(r'<hp:run charPrIDRef="(\d+)"><hp:t>.*?</hp:t></hp:run>', r'<hp:run charPrIDRef="\1"/>', raw, flags=re.S)


def build_table_hwpx(template_path, rows, cols, out_path, total_width=None):
    """rows: 머리 포함 전체 줄 수(2 이상), cols: 칸 수(1 이상)"""
    if rows < 2:
        raise ValueError("줄 수는 머리 포함 2 이상이어야 합니다")
    if cols < 1:
        raise ValueError("칸 수는 1 이상이어야 합니다")

    with zipfile.ZipFile(template_path) as zin:
        names = zin.namelist()
        files = {n: zin.read(n) for n in names}
    section = files["Contents/section0.xml"].decode("utf-8")
    header = files["Contents/header.xml"].decode("utf-8")

    tbl_match, tbl_open, grid, tpl_total_w = _parse_template(section)
    TR = len(grid)
    TC = min(len(r) for r in grid)
    # 견본의 줄 종류 / 칸 종류 위치
    T_ROW = {"H": 0, "F": 1, "M": 2 if TR >= 4 else 1, "L": TR - 1}
    T_COL = {"L": 0, "M": min(1, TC - 1), "R": TC - 1}

    # --- borderFill 읽기/만들기 ---
    bf_xml = {}
    for m in re.finditer(r'<hh:borderFill id="(\d+)".*?</hh:borderFill>', header, re.S):
        bf_xml[int(m.group(1))] = m.group(0)

    def norm(x):
        return re.sub(r'^<hh:borderFill id="\d+"', "<hh:borderFill", x)

    known = {norm(x): i for i, x in bf_xml.items()}
    next_id = max(bf_xml) + 1
    new_bf = []

    def get_bf_id(xml):
        nonlocal next_id
        key = norm(xml)
        if key in known:
            return known[key]
        i = next_id
        next_id += 1
        full = re.sub(r'^<hh:borderFill id="\d+"', f'<hh:borderFill id="{i}"', xml)
        known[key] = i
        bf_xml[i] = full
        new_bf.append(full)
        return i

    def tpl_bf(rc, cc):
        return bf_xml[grid[T_ROW[rc]][T_COL[cc]]["bf"]]

    # --- 새 표 만들기 ---
    total = total_width or tpl_total_w
    # 기본은 칸 너비 균등 분할. 첫 칸이 전체의 20% 미만이거나 견본 파일 이름에 '첫칸고정'이 있으면 첫 칸은 견본 너비 비율을 유지하고 나머지를 균등 분할
    tpl_ws = [int(x) for x in re.findall(r'<hp:cellSz width="(\d+)"', "".join(c["raw"] for c in grid[0]))]
    keep_first = "첫칸고정" in str(getattr(template_path, 'name', template_path))
    narrow_first = len(tpl_ws) > 1 and tpl_ws[0] < 0.2 * sum(tpl_ws)  # 첫 칸이 좁은 '구분' 칸이면 자동으로 유지
    if (keep_first or narrow_first) and cols > 1 and len(set(tpl_ws)) > 1:
        first_w = round(total * tpl_ws[0] / sum(tpl_ws))
        rest = total - first_w
        base_w = rest // (cols - 1)
        widths = [first_w] + [base_w] * (cols - 1)
        widths[-1] = total - first_w - base_w * (cols - 2)
    else:
        base_w = total // cols
        widths = [base_w] * cols
        widths[-1] = total - base_w * (cols - 1)

    rows_xml = []
    total_h = 0
    for r in range(rows):
        top_c = "H" if r == 0 else ("F" if r == 1 else "M")
        bot_c = "H" if r == 0 else ("L" if r == rows - 1 else ("F" if r == 1 else "M"))
        skel_cell = grid[T_ROW[top_c]][T_COL["M"]]
        row_h = skel_cell["h"]
        total_h += row_h
        cells = []
        for c in range(cols):
            left_c = "L" if c == 0 else ("R" if c == cols - 1 else "M")
            right_c = "R" if c == cols - 1 else ("L" if c == 0 else "M")
            base = tpl_bf(top_c, "M")  # 바탕(채움색 등)은 같은 줄 종류의 가운데 칸 기준
            xml = base
            if r >= 2:  # 머리·첫 본문 아래 줄부터는 윗선을 '본문 줄의 아랫선'과 같게(견본이 3줄이어도 겹선이 반복되지 않게)
                xml = _set_side(xml, "topBorder", _side(tpl_bf("M", "M"), "bottomBorder").replace("bottomBorder", "topBorder"))
            else:
                xml = _set_side(xml, "topBorder", _side(tpl_bf(top_c, "M"), "topBorder"))
            xml = _set_side(xml, "bottomBorder", _side(tpl_bf(bot_c, "M"), "bottomBorder"))
            xml = _set_side(xml, "leftBorder", _side(tpl_bf(top_c, left_c), "leftBorder"))
            xml = _set_side(xml, "rightBorder", _side(tpl_bf(top_c, right_c), "rightBorder"))
            bf_id = get_bf_id(xml)

            raw = _clean_cell(skel_cell["raw"])
            if r == 0 and cols == TC:  # 견본과 칸 수가 같으면 머리 글('구분', '관련내용' 등)을 그대로 둔다(글꼴 안내 문구는 제외)
                keep = re.search(r'<hp:run charPrIDRef="(\d+)"><hp:t>([^<]+)</hp:t></hp:run>', grid[0][c]["raw"])
                if keep and not re.search(r"\d+(?:\.\d+)?\s*pt", keep.group(2)):
                    raw = re.sub(r'<hp:run charPrIDRef="\d+"/>', lambda m: f'<hp:run charPrIDRef="{keep.group(1)}"><hp:t>{keep.group(2)}</hp:t></hp:run>', raw, count=1)
            raw = re.sub(r'(<hp:tc [^>]*borderFillIDRef=")\d+(")', rf"\g<1>{bf_id}\2", raw, count=1)
            raw = re.sub(r'<hp:cellAddr colAddr="\d+" rowAddr="\d+"/>', f'<hp:cellAddr colAddr="{c}" rowAddr="{r}"/>', raw)
            raw = re.sub(r'<hp:cellSz width="\d+" height="(\d+)"/>', rf'<hp:cellSz width="{widths[c]}" height="\1"/>', raw)
            raw = re.sub(r'horzsize="\d+"', f'horzsize="{max(widths[c] - 284, 0)}"', raw)
            cells.append(raw)
        rows_xml.append("<hp:tr>" + "".join(cells) + "</hp:tr>")

    new_open = tbl_open
    new_open = re.sub(r'(<hp:tbl [^>]*?\bid=")\d+(")', rf"\g<1>{random.randint(10**8, 2 * 10**9)}\2", new_open, count=1)
    new_open = re.sub(r'rowCnt="\d+"', f'rowCnt="{rows}"', new_open)
    new_open = re.sub(r'colCnt="\d+"', f'colCnt="{cols}"', new_open)
    new_open = re.sub(r'<hp:sz width="\d+" widthRelTo="ABSOLUTE" height="\d+"', f'<hp:sz width="{total}" widthRelTo="ABSOLUTE" height="{total_h}"', new_open)
    new_tbl = new_open + "".join(rows_xml) + "</hp:tbl>"

    # --- section0.xml 다시 짜기: (비운 첫 문단) + (표 문단) ---
    first_p_start = section.find("<hp:p ")
    head = section[:first_p_start]
    paras = re.findall(r"<hp:p [^>]*>.*?</hp:p>", section, re.S)
    # 중첩된 문단(칸 안)이 섞이지 않도록, 최상위 문단은 표 앞/뒤 위치로 구한다
    tbl_start = section.find(tbl_match.group(0))
    tbl_end = tbl_start + len(tbl_match.group(0))
    first_p_end = section.find("</hp:p>", first_p_start) + len("</hp:p>")
    first_p = section[first_p_start:first_p_end]
    first_p = re.sub(r'<hp:run charPrIDRef="(\d+)"><hp:t>.*?</hp:t></hp:run>', r'<hp:run charPrIDRef="\1"/>', first_p, flags=re.S)

    tp_start = section.rfind("<hp:p ", 0, tbl_start)
    tp_end = section.find("</hp:p>", tbl_end) + len("</hp:p>")
    tbl_p = section[tp_start:tp_end]
    pre, post = tbl_p.split(tbl_match.group(0), 1)
    vs = total_h + 566
    # 표를 담은 문단 자신의 줄 높이만 고친다(표 뒤쪽에 있는 linesegarray)
    post = re.sub(
        r'(<hp:linesegarray><hp:lineseg textpos="0" vertpos="\d+" )vertsize="\d+" textheight="\d+" baseline="\d+"',
        rf'\g<1>vertsize="{vs}" textheight="{vs}" baseline="{int(vs * 0.85)}"',
        post,
        count=1,
    )
    tbl_p = pre + new_tbl + post
    if tp_start == first_p_start:
        # 견본의 표가 첫 문단(구역 설정이 들어 있는 문단) 안에 있는 경우: 표 문단 하나만 쓴다(중복되면 파일이 손상됨)
        new_section = head + tbl_p + "</hs:sec>"
    else:
        new_section = head + first_p + tbl_p + "</hs:sec>"

    # --- header.xml: 새 borderFill 추가 ---
    if new_bf:
        cnt = len(bf_xml)
        header = header.replace("</hh:borderFills>", "".join(new_bf) + "</hh:borderFills>", 1)
        header = re.sub(r'<hh:borderFills itemCnt="\d+">', f'<hh:borderFills itemCnt="{cnt}">', header, count=1)

    files["Contents/section0.xml"] = new_section.encode("utf-8")
    files["Contents/header.xml"] = header.encode("utf-8")

    # --- 저장 (mimetype은 맨 앞, 압축하지 않음) ---
    with zipfile.ZipFile(out_path, "w") as zout:
        for n in names:
            if n == "mimetype":
                zout.writestr(zipfile.ZipInfo("mimetype"), files[n], compress_type=zipfile.ZIP_STORED)
        for n in names:
            if n != "mimetype":
                zout.writestr(n, files[n], compress_type=zipfile.ZIP_DEFLATED)
    return out_path


# ======================================================================
# 미리보기용: 표를 그릴 수 있게 읽어 내는 함수
# ======================================================================
import html as _html


def _parse_borderfills(header):
    out = {}
    for m in re.finditer(r'<hh:borderFill id="(\d+)".*?</hh:borderFill>', header, re.S):
        xml = m.group(0)
        sides, scol = {}, {}
        for s in ("left", "right", "top", "bottom"):
            mm = re.search(r'<hh:%sBorder type="(\w+)" width="([\d.]+) mm"(?: color="(#[0-9A-Fa-f]{6})")?' % s, xml)
            sides[s] = (mm.group(1), float(mm.group(2))) if mm else ("NONE", 0.0)
            scol[s] = (mm.group(3) if mm and mm.group(3) else "#000000")
        fm = re.search(r'<hc:winBrush faceColor="(#[0-9A-Fa-f]{6})"', xml)
        fill, fill2, gtype = (fm.group(1) if fm else None), None, None
        if not fill:  # 그라데이션(두 색): 처음·끝 색을 쓴다
            gm = re.findall(r'<hc:color value="(#[0-9A-Fa-f]{6})"', xml)
            if gm:
                fill, fill2 = gm[0], gm[-1]
                gt = re.search(r'<hc:gradation type="(\w+)" angle="(-?\d+)"', xml)
                gtype = (gt.group(1), int(gt.group(2))) if gt else ("LINEAR", 0)
        out[int(m.group(1))] = {"fill": fill, "fill2": fill2, "gtype": gtype, "sides": sides, "scol": scol}
    return out


def _cell_text(tc):
    parts = []
    for m in re.finditer(r"<hp:t>(.*?)</hp:t>|</hp:p>", tc, re.S):
        if m.group(0) == "</hp:p>":
            parts.append("\n")
            continue
        t = m.group(1).replace("<hp:lineBreak/>", "\n")
        t = re.sub(r"<[^>]+>", "", t)
        parts.append(_html.unescape(t))
    return "".join(parts).strip("\n")


def describe_table(src):
    """src: .hwpx 경로 또는 파일 객체. 첫 번째 표를 그리기 좋은 형태로 돌려준다.
    {'w','h','cells':[{x,y,w,h,fill,sides,text,font}]}  (단위: 한글 내부 단위)"""
    with zipfile.ZipFile(src) as z:
        section = z.read("Contents/section0.xml").decode("utf-8")
        header = z.read("Contents/header.xml").decode("utf-8")
    m = re.search(r"<hp:tbl .*?</hp:tbl>", section, re.S)
    if not m:
        raise TemplateError("표를 찾지 못했습니다")
    tbl = m.group(0)
    bfs = _parse_borderfills(header)
    heights = {int(i): int(h) for i, h in re.findall(r'<hh:charPr id="(\d+)" height="(\d+)"', header)}
    chars = {}
    for cm in re.finditer(r'<hh:charPr id="(\d+)"[^>]*?textColor="(#[0-9A-Fa-f]{6})".*?</hh:charPr>', header, re.S):
        chars[int(cm.group(1))] = {"color": cm.group(2), "bold": "<hh:bold" in cm.group(0)}
    aligns = {int(i): a for i, a in re.findall(r'<hh:paraPr id="(\d+)".*?<hh:align horizontal="(\w+)"', header, re.S)}

    raw = []
    for tc in re.findall(r"<hp:tc .*?</hp:tc>", tbl, re.S):
        addr = re.search(r'<hp:cellAddr colAddr="(\d+)" rowAddr="(\d+)"/>', tc)
        span = re.search(r'<hp:cellSpan colSpan="(\d+)" rowSpan="(\d+)"/>', tc)
        sz = re.search(r'<hp:cellSz width="(\d+)" height="(\d+)"/>', tc)
        bf = re.search(r'<hp:tc [^>]*borderFillIDRef="(\d+)"', tc)
        cp = re.search(r'<hp:run charPrIDRef="(\d+)"', tc)
        runs = re.findall(r'<hp:run charPrIDRef="(\d+)"[^>]*>(?:(?!</hp:run>).)*?<hp:t>[^<]', tc, re.S)  # 글자가 들어 있는 첫 run
        if runs:
            cp = re.search(r'(\d+)', runs[0])
        pp = re.search(r'<hp:p [^>]*paraPrIDRef="(\d+)"', tc)
        if not (addr and span and sz):
            continue
        raw.append(
            dict(
                c=int(addr.group(1)), r=int(addr.group(2)), cs=int(span.group(1)), rs=int(span.group(2)),
                w=int(sz.group(1)), h=int(sz.group(2)),
                bf=bfs.get(int(bf.group(1)), {"fill": None, "sides": {s: ("NONE", 0.0) for s in ("left", "right", "top", "bottom")}}) if bf else None,
                text=_cell_text(tc), font=heights.get(int(cp.group(1)), 1000) if cp else 1000,
                color=chars.get(int(cp.group(1)), {}).get("color", "#000000") if cp else "#000000",
                bold=chars.get(int(cp.group(1)), {}).get("bold", False) if cp else False,
                align=aligns.get(int(pp.group(1)), "JUSTIFY") if pp else "JUSTIFY",
            )
        )
    if not raw:
        raise TemplateError("표 안에 칸이 없습니다")
    ncol = max(x["c"] + x["cs"] for x in raw)
    nrow = max(x["r"] + x["rs"] for x in raw)
    colw, rowh = {}, {}
    for x in raw:
        if x["cs"] == 1:
            colw[x["c"]] = max(colw.get(x["c"], 0), x["w"])
        if x["rs"] == 1:
            rowh[x["r"]] = max(rowh.get(x["r"], 0), x["h"])
    avg_w = sum(colw.values()) / len(colw) if colw else 1000
    avg_h = sum(rowh.values()) / len(rowh) if rowh else 1000
    cw = [colw.get(i, avg_w) for i in range(ncol)]
    rh = [rowh.get(i, avg_h) for i in range(nrow)]
    xs = [0]
    for v in cw:
        xs.append(xs[-1] + v)
    ys = [0]
    for v in rh:
        ys.append(ys[-1] + v)
    cells = []
    for x in raw:
        b = x["bf"] or {"fill": None, "sides": {}}
        cells.append(
            dict(
                x=xs[x["c"]], y=ys[x["r"]], w=xs[min(x["c"] + x["cs"], ncol)] - xs[x["c"]],
                h=ys[min(x["r"] + x["rs"], nrow)] - ys[x["r"]], fill=b["fill"], fill2=b.get("fill2"), gtype=b.get("gtype"), sides=b["sides"],
                scol=b.get("scol", {}), text=x["text"], font=x["font"], color=x["color"], bold=x["bold"], align=x["align"],
            )
        )
    return {"w": xs[-1], "h": ys[-1], "rows": nrow, "cols": ncol, "cells": cells}


def parametrize_problem(template_path):
    """줄·칸 조절이 되는 견본이면 None, 아니면 안 되는 까닭(문장)"""
    try:
        with zipfile.ZipFile(template_path) as z:
            section = z.read("Contents/section0.xml").decode("utf-8")
        _parse_template(section)
        return None
    except TemplateError as e:
        return str(e)
    except Exception as e:  # noqa
        return f"파일을 읽지 못했습니다 ({type(e).__name__})"


def can_parametrize(template_path):
    """이 견본을 줄·칸 수로 늘려 만들 수 있는지(3줄·2칸 이상, 병합 없음)"""
    return parametrize_problem(template_path) is None
