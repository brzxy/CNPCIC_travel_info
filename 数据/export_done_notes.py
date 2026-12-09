# -*- coding: utf-8 -*-
"""导出已完成的任务：读取同目录的「便签内容.json」，按用户输入的时间段过滤，
重复任务按内容聚合成一行（只输出内容 + 完成次数），生成纯标准库的 .xlsx。

零第三方依赖，任何装了 Python 3 的电脑双击「导出已完成任务.bat」即可运行。
"""
import os
import re
import sys
import json
import zipfile
import datetime as dt
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
NOTES_JSON = os.path.join(HERE, "便签内容.json")


# ---------------------------------------------------------------- 日期解析
def parse_date(value):
    """把 2026-12-01 / 2026年12月1日 / 2026/12/1 / 20261201 统一成 date。"""
    s = str(value or "").strip()
    if not s:
        return None
    s = s.replace("年", "-").replace("月", "-").replace("日", "")
    s = re.sub(r"[^\d\-]", "-", s)
    s = re.sub(r"-+", "-", s).strip("-")
    if re.fullmatch(r"\d{8}", s):
        try:
            return dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
        except ValueError:
            return None
    parts = [p for p in s.split("-") if p]
    if len(parts) >= 3:
        try:
            return dt.date(int(parts[0]), int(parts[1]), int(parts[2]))
        except ValueError:
            return None
    return None


def fmt(d):
    return d.strftime("%Y-%m-%d")


_DATE_TOKEN = r"(\d{8}|\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?)"


def parse_range(value):
    """一次输入整个时间段，拆成 (起, 止)。

    支持 20261201-20261205 / 2026-12-01-2026-12-05 /
    2026年12月1日到2026年12月5日 / 20261201~20261205 / 20261201,20261205。
    单个日期返回 None（交给调用方按「只输起始」处理）。
    """
    s = str(value or "").strip()
    if not s:
        return None
    pat = _DATE_TOKEN + r"\s*(?:到|至|~|～|,|，|\s+)\s*" + _DATE_TOKEN + r"\s*$"
    m = re.match(pat, s) or re.match(_DATE_TOKEN + r"\s*-\s*" + _DATE_TOKEN + r"\s*$", s)
    if not m:
        return None
    return parse_date(m.group(1)), parse_date(m.group(2))


# ---------------------------------------------------------------- 收集数据
def collect_rows(notes, start, end):
    """返回 (rows, undated)。

    rows: [{text, repeat, count, days}, ...]，重复任务按内容合并、count 为区间内完成次数。
    undated: 已完成但没有可用完成日期的任务文本（时间段无法判断，单独提示）。
    """
    agg = {}
    undated = []
    for n in notes or []:
        if not isinstance(n, dict) or not n.get("done"):
            continue
        text = str(n.get("text") or "").strip()
        if not text:
            continue
        days = []
        log = n.get("done_log") or []
        if isinstance(log, list):
            for raw in log:
                d = parse_date(raw)
                if d and start <= d <= end:
                    days.append(d)
        if not days:
            # 旧数据没有 done_log：退回便签的提醒日期做完成日期
            d = parse_date(n.get("date"))
            if d and start <= d <= end:
                days = [d]
            else:
                undated.append(text)
                continue
        rep = bool(n.get("repeat"))
        key = (text, rep)
        if key not in agg:
            agg[key] = {"text": text, "repeat": rep, "count": 0, "days": []}
        agg[key]["count"] += len(days)
        agg[key]["days"].extend(days)

    rows = list(agg.values())
    # 一次性任务在前，重复任务在后；组内按任务内容排序
    rows.sort(key=lambda r: (r["repeat"], r["text"]))
    for r in rows:
        r["days"].sort()
    return rows, undated


# ---------------------------------------------------------------- 写 xlsx
def _ct():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '</Types>')


def _root_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>')


def _workbook():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="已完成任务" sheetId="1" r:id="rId1"/></sheets></workbook>')


def _workbook_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '</Relationships>')


def _cstr(ref, val):
    return '<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (
        ref, escape(str(val)))


def _cnum(ref, val):
    return '<c r="%s"><v>%d</v></c>' % (ref, int(val))


def _sheet(title, rows):
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
           '<sheetViews><sheetView workbookViewId="0">'
           '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>'
           '</sheetView></sheetViews>',
           '<cols><col min="1" max="1" width="46" customWidth="1"/>'
           '<col min="2" max="2" width="12" customWidth="1"/>'
           '<col min="3" max="3" width="22" customWidth="1"/></cols>',
           '<sheetData>',
           '<row r="1">%s</row>' % _cstr("A1", title),
           '<row r="2">%s%s%s</row>' % (_cstr("A2", "任务内容"),
                                        _cstr("B2", "完成次数"),
                                        _cstr("C2", "完成日期")),
           ]
    r = 3
    for item in rows:
        cells = [_cstr("A%d" % r, item["text"]), _cnum("B%d" % r, item["count"])]
        # 重复任务只输出「内容 + 次数」，不逐次列出日期
        date_txt = "" if item["repeat"] else ", ".join(fmt(d) for d in item["days"])
        cells.append(_cstr("C%d" % r, date_txt))
        out.append('<row r="%d">%s</row>' % (r, "".join(cells)))
        r += 1
    out.append('</sheetData></worksheet>')
    return "".join(out)


def write_xlsx(path, title, rows):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _ct())
        z.writestr("_rels/.rels", _root_rels())
        z.writestr("xl/workbook.xml", _workbook())
        z.writestr("xl/_rels/workbook.xml.rels", _workbook_rels())
        z.writestr("xl/worksheets/sheet1.xml", _sheet(title, rows))


# ---------------------------------------------------------------- 交互入口
def _ask(prompt, default):
    try:
        val = input(prompt).strip()
    except EOFError:
        val = ""
    return val or default


def main():
    print("=== 导出已完成的任务 ===")
    print("时间段格式：20261201-20261205（也认 到 / ~ / 逗号 分隔与中文日期）")
    today = dt.date.today()
    first = today.replace(day=1)
    if len(sys.argv) >= 3:
        raw_s, raw_e = sys.argv[1], sys.argv[2]
    elif len(sys.argv) == 2:
        rng = parse_range(sys.argv[1])
        if rng:
            raw_s, raw_e = rng
        else:
            raw_s, raw_e = sys.argv[1], fmt(today)
    else:
        typed = _ask("时间段（如 20261201-20261205，回车=本月1日-今天）：", "")
        rng = parse_range(typed)
        if rng:
            raw_s, raw_e = rng
        else:
            raw_s = typed or fmt(first)
            raw_e = _ask("结束日期（直接回车=%s）：" % fmt(today), fmt(today))
    start, end = parse_date(raw_s), parse_date(raw_e)
    if not start or not end:
        print("日期格式无法识别，已退出。")
        return 1
    if start > end:
        start, end = end, start
        print("起始晚于结束，已自动对调。")

    try:
        with open(NOTES_JSON, encoding="utf-8") as f:
            data = json.load(f)
        notes = data.get("notes") if isinstance(data, dict) else data
    except Exception as exc:
        print("读取便签失败：%s" % exc)
        return 1

    rows, undated = collect_rows(notes, start, end)
    out = os.path.join(HERE, "已完成任务_%s_%s.xlsx" % (
        start.strftime("%Y%m%d"), end.strftime("%Y%m%d")))
    try:
        write_xlsx(out, "已完成任务（%s 至 %s）" % (fmt(start), fmt(end)), rows)
    except Exception as exc:
        print("写出 Excel 失败：%s" % exc)
        return 1

    times = sum(r["count"] for r in rows)
    print("导出完成：%s" % out)
    print("%s 至 %s：共 %d 项任务、%d 次完成。" % (fmt(start), fmt(end), len(rows), times))
    if undated:
        print("另有 %d 条已完成便签没有完成日期，未纳入本时间段：%s" % (
            len(undated), "、".join(undated[:5])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
