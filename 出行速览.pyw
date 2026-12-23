# -*- coding: utf-8 -*-
"""
CNPCIC 休假助手 · 出行速览（桌面悬浮窗）

核心功能双击即可运行、零第三方依赖（自带标准库 xlsx 解析器和汉字拼音表）；
出行查询完全本地、无需联网。自动更新 / Outlook 取表等辅助功能需要网络。

能做什么：
  · 自动找到所在目录（或上级目录）里最新的《TRAVELLING INFORMATION ... .xlsx》
  · 常驻桌面小窗口，显示今天 / 明天 / 后天谁到达、谁离开；点卡片展开全天完整名单
  · 把出行表 Excel 直接拖到窗口上即可更新，或点「刷新」重新读取
  · 搜索框查人：中文、拼音、部分匹配都行；粘贴整段名单可批量查「谁在谁不在」
  · 查到的人会自动记住中文名，之后名单里就显示中文
  · 点「—」收成一个悬浮小胶囊，点一下再展开

命令行调试：
  --cli    只打印结果不开窗口
  --smoke  开窗口 1 秒后自动关闭

模块地图（单文件内的逻辑分层；用编辑器搜索类名即可跳转）：
  系统层 ── _log / atomic_json_dump / _find_pythonw / _enable_dpi / px / fpx /
            find_base_dir / bootstrap_data / 各种路径与常量
  数据层 ── Xlsx（自绘 Excel 解析）/ parse_date_val / NameBook / TravelData /
            load_extra_pinyin / save_extra_pinyin / cn_to_pinyin 系列
  业务逻辑层 ── merge_typo_names / score_match / search_people /
            split_chinese_names / batch_query / known_names / prune_old_travel
  服务接口层 ── _gh_file / _http_get / _urlopen_cert_fallback / _badge_probe /
            outlook_fetch / apply_update（更新与 Outlook，统一在此处理网络异常）
  界面基础组件 ── round_polygon / animate_value / RoundCard / FlatButton /
            Tooltip / ScrollBody / RoundWin / Popup / ThemeSpin
  界面业务窗口 ── SettingsWin（设置）/ Pet（主窗，最大）/ MiniBar（胶囊）/
            ReminderBubble（提醒气泡）

改动定位提示：
  · 改出行状态/名单 → TravelData.status_on / events_on / load
  · 改姓名识别 → NameBook / cn_to_pinyin / merge_typo_names
  · 改数据保存 → atomic_json_dump / Pet.save_cfg / NameBook.save
  · 改更新逻辑 → SettingsWin._check_update / _apply_update / _urlopen_cert_fallback
  · 改滚动 → ScrollBody / Pet._wheel_global / Pet._fit
  · 改便签倒计时 → Pet 里 _note_* / _countdown_* 方法
本文件刻意保持单文件：升级只需替换一个 pyw，拷贝到别的电脑也只需一个文件。
"""

import os
import io
import re
import sys
import json
import glob
import shutil
import math
import time
import zipfile
import threading
import colorsys
import hashlib
import calendar
import urllib.parse
import datetime as dt
from xml.etree import ElementTree as ET

RELAUNCH_FLAG = "TRAVEL_PET_RELAUNCHED"
DEBUG = bool(os.environ.get("PET_DEBUG"))


def _log(msg):
    if DEBUG:
        sys.stderr.write("[pet] %s\n" % msg)


def atomic_json_dump(path, obj, keep_bak=True):
    """原子写 JSON：临时文件写完整并 fsync 后 os.replace，避免写一半损坏原文件。

    成功时可选把旧文件留一份 .bak（首次写入或旧文件不存在则不留）。
    任何异常都向上抛出，由调用方决定静默还是提示用户。
    """
    d = os.path.dirname(path)
    if d:
        os.makedirs(d, exist_ok=True)
    tmp = path + ".tmp"
    try:
        with io.open(tmp, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=1)
            f.flush()
            try:
                os.fsync(f.fileno())
            except Exception:
                pass
        if keep_bak and os.path.exists(path):
            try:
                with io.open(path, "rb") as src, io.open(path + ".bak", "wb") as dst:
                    dst.write(src.read())
            except Exception:
                pass
        os.replace(tmp, path)
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass
        raise


# ============================================================ 解释器自愈
def _find_pythonw():
    cands = []
    env = os.environ.get("PYTHONW_EXE")
    if env and os.path.exists(env):
        return env
    cands.append(os.path.join(os.path.dirname(sys.executable), "pythonw.exe"))
    local = os.environ.get("LOCALAPPDATA", "")
    root = os.path.join(local, "Programs", "Python")
    if os.path.isdir(root):
        try:
            for d in sorted(os.listdir(root), reverse=True):
                cands.append(os.path.join(root, d, "pythonw.exe"))
        except OSError:
            pass
    for d in ("314", "313", "312", "311"):
        cands.append("C:\\Python%s\\pythonw.exe" % d)
    for c in cands:
        if os.path.exists(c):
            return c
    return None


try:
    import ctypes
    import ctypes.wintypes as wt
except ImportError:
    ctypes = None

try:
    import tkinter as tk
    import tkinter.font as tkfont
except ImportError:
    if not os.environ.get(RELAUNCH_FLAG):
        _pw = _find_pythonw()
        if _pw:
            import subprocess
            os.environ[RELAUNCH_FLAG] = "1"
            try:
                subprocess.Popen([_pw, os.path.abspath(__file__)],
                                 cwd=os.path.dirname(os.path.abspath(__file__)))
            except Exception:
                pass
    sys.exit(0)


# ============================================================ 高 DPI（避免界面被系统拉伸变模糊）
def _enable_dpi():
    if not ctypes:
        return 1.0
    try:                                          # Win10 1703+：逐显示器感知
        ctypes.windll.shcore.SetProcessDpiAwarenessContext(-4)
    except Exception:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)
        ctypes.windll.user32.ReleaseDC(0, hdc)
        return max(1.0, (dpi or 96) / 96.0)
    except Exception:
        return 1.0


S = _enable_dpi()          # 缩放系数
_log("dpi scale = %s" % S)

def px(v):
    """按 DPI 缩放像素尺寸。"""
    return int(round(v * S))

def fpx(v):
    """图标尺寸：DPI × 字号倍率 × 图标倍率，两个滑块都能调且始终同步字体。"""
    return int(round(v * S * FONT_SCALE * ICON_SCALE))


# ============================================================ 路径
CODE_DIR = os.path.dirname(os.path.abspath(__file__))
TRAVEL_GLOB = "TRAVELLING INFORMATION*.xlsx"
PLAN_GLOB = "计划部*休假安排计划表*.xlsx"


def _dir_has_travel(d):
    try:
        return bool([f for f in os.listdir(d)
                     if f.startswith("TRAVELLING INFORMATION") and f.endswith(".xlsx")
                     and not f.startswith("~$")])
    except OSError:
        return False


def find_base_dir():
    """数据目录：从脚本所在位置向上最多找 4 级，哪级有出行表就用哪级。"""
    d = CODE_DIR
    for _ in range(4):
        if _dir_has_travel(d):
            return d
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return CODE_DIR


BASE_DIR = find_base_dir()
# 数据文件（姓名库、配置）单独放在「数据」子目录，跟脚本本身分开
DATA_DIR = os.path.join(CODE_DIR, "数据")
NAMES_JSON = os.path.join(DATA_DIR, "姓名对照表.json")
CFG_JSON = os.path.join(DATA_DIR, "速览配置.json")

def note_json_path():
    """便签内容单独存一份，便于备份/直接查看；路径跟随配置所在目录。"""
    return os.path.join(os.path.dirname(CFG_JSON) or DATA_DIR, "便签内容.json")

def countdown_json_path():
    """倒计时单独存一份，逻辑同便签；路径跟随配置所在目录。"""
    return os.path.join(os.path.dirname(CFG_JSON) or DATA_DIR, "倒计时内容.json")

EXTRA_PY_JSON = os.path.join(DATA_DIR, "补充拼音表.json")
_log("base=%s data=%s" % (BASE_DIR, DATA_DIR))

def bootstrap_data():
    """只拷 pyw 覆盖旧版时自举：在脚本旁「数据」目录补齐所需文件。

    脚本本身零第三方依赖，不用装包；这里补的是数据文件：
      · 速览配置.json / 姓名对照表.json / 补充拼音表.json  缺了建空壳
      · 便签内容.json  缺了就从旧版速览配置.json 的 notes 迁过来
      · 倒计时内容.json 缺了就从旧版速览配置.json 的 countdowns 迁过来
    已有文件一律不覆盖，用户数据优先；返回本次新建的文件名列表。
    """
    made = []
    data_dir = os.path.dirname(CFG_JSON) or DATA_DIR
    try:
        os.makedirs(data_dir, exist_ok=True)
    except Exception:
        pass
    # 便签要先迁：旧版便签还留在速览配置.json 的 notes 里
    nj = note_json_path()
    if not os.path.exists(nj):
        notes = []
        try:
            with open(CFG_JSON, encoding="utf-8") as f:
                old = json.load(f)
            if isinstance(old, dict) and isinstance(old.get("notes"), list):
                notes = old["notes"]
        except Exception:
            pass
        try:
            with open(nj, "w", encoding="utf-8") as f:
                json.dump({"notes": notes}, f, ensure_ascii=False, indent=1)
            made.append("便签内容.json")
        except Exception:
            pass
    # 倒计时同样要先迁：旧版倒计时还留在速览配置.json 的 countdowns 里
    cj = countdown_json_path()
    if not os.path.exists(cj):
        cds = []
        try:
            with open(CFG_JSON, encoding="utf-8") as f:
                old = json.load(f)
            if isinstance(old, dict) and isinstance(old.get("countdowns"), list):
                cds = old["countdowns"]
        except Exception:
            pass
        try:
            with open(cj, "w", encoding="utf-8") as f:
                json.dump({"countdowns": cds}, f, ensure_ascii=False, indent=1)
            made.append("倒计时内容.json")
        except Exception:
            pass
    for path, name in ((CFG_JSON, "速览配置.json"),
                       (NAMES_JSON, "姓名对照表.json"),
                       (EXTRA_PY_JSON, "补充拼音表.json")):
        if os.path.exists(path):
            continue
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump({}, f, ensure_ascii=False)
            made.append(name)
        except Exception:
            pass
    if made:
        _log("数据文件自举：" + "、".join(made))
    return made


# ============================================================ 极简 xlsx 读取（纯标准库）
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
BUILTIN_DATE_FMT = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))


def _col_index(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n


def serial_to_date(n):
    try:
        n = float(n)
    except (TypeError, ValueError):
        return None
    if n <= 0 or n > 80000:
        return None
    if n >= 61:
        n -= 1
    return dt.date(1899, 12, 31) + dt.timedelta(days=int(n))


def _iter_xml(zf, member, tag):
    """流式解析。只能 clear 目标元素，clear 子元素会把文本一起抹掉。"""
    with zf.open(member) as fp:
        for _ev, el in ET.iterparse(fp, events=("end",)):
            if el.tag == tag:
                yield el
                el.clear()


# ============================ 数据层 · Excel 解析 ============================
class Xlsx(object):
    """只读 xlsx：共享字符串、样式、逐行的 {列号: 值}。"""

    def __init__(self, path):
        self.zf = zipfile.ZipFile(path)
        self.shared = self._shared()
        self.date_styles = self._date_styles()
        self.sheets = self._sheets()

    def _shared(self):
        out = []
        if "xl/sharedStrings.xml" not in self.zf.namelist():
            return out
        for el in _iter_xml(self.zf, "xl/sharedStrings.xml", NS + "si"):
            out.append("".join(t.text or "" for t in el.iter(NS + "t")))
        return out

    def _date_styles(self):
        is_date = []
        try:
            root = ET.fromstring(self.zf.read("xl/styles.xml"))
            custom = {}
            for nf in root.iter(NS + "numFmt"):
                fid = int(nf.get("numFmtId", "0"))
                code = (nf.get("formatCode") or "").lower()
                custom[fid] = any(ch in code for ch in "ymd") and '"' not in code
            xfs = root.find(NS + "cellXfs")
            for xf in (xfs if xfs is not None else []):
                fid = int(xf.get("numFmtId", "0"))
                is_date.append(fid in BUILTIN_DATE_FMT or custom.get(fid, False))
        except Exception:
            pass
        return is_date

    def _sheets(self):
        out = {}
        try:
            rels = {}
            for rel in ET.fromstring(self.zf.read("xl/_rels/workbook.xml.rels")):
                rels[rel.get("Id")] = rel.get("Target")
            wb = ET.fromstring(self.zf.read("xl/workbook.xml"))
            for sh in wb.iter(NS + "sheet"):
                tgt = rels.get(sh.get(RNS + "id"), "")
                if tgt.startswith("/"):
                    tgt = tgt[1:]
                elif not tgt.startswith("xl/"):
                    tgt = "xl/" + tgt
                out[sh.get("name")] = tgt
        except Exception:
            pass
        if not out:
            for n in self.zf.namelist():
                if re.match(r"xl/worksheets/sheet\d+\.xml$", n):
                    out["Sheet%d" % len(out)] = n
        return out

    def sheet_name(self, prefer=None):
        if prefer and prefer in self.sheets:
            return prefer
        for n in self.sheets:
            if "TRAVELLING" in n.upper():
                return n
        return sorted(self.sheets)[0] if self.sheets else None

    def iter_rows(self, sheet=None):
        name = self.sheet_name(sheet)
        if name is None:
            return
        for row_el in _iter_xml(self.zf, self.sheets[name], NS + "row"):
            try:
                rno = int(row_el.get("r") or 0)
            except ValueError:
                rno = 0
            cells = {}
            for c in row_el:
                if c.tag != NS + "c":
                    continue
                ci = _col_index(c.get("r") or "") or (len(cells) + 1)
                t = c.get("t")
                if t == "inlineStr":
                    is_el = c.find(NS + "is")
                    val = "".join(x.text or "" for x in is_el.iter(NS + "t")) if is_el is not None else None
                else:
                    v = c.find(NS + "v")
                    if v is None or v.text is None:
                        val = None
                    elif t == "s":
                        try:
                            val = self.shared[int(v.text)]
                        except (ValueError, IndexError):
                            val = None
                    elif t in ("str", "e"):
                        val = v.text
                    elif t == "b":
                        val = (v.text == "1")
                    else:
                        try:
                            st = int(c.get("s") or "-1")
                        except ValueError:
                            st = -1
                        if 0 <= st < len(self.date_styles) and self.date_styles[st]:
                            val = serial_to_date(v.text)
                        else:
                            try:
                                f = float(v.text)
                                val = int(f) if f == int(f) else f
                            except ValueError:
                                val = v.text
                if val is not None and val != "":
                    cells[ci] = val
            yield rno, cells

    def close(self):
        try:
            self.zf.close()
        except Exception:
            pass


# ============================================================ 日期 / 姓名工具
MONTHS_EN = {m: i for i, m in enumerate(
    ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"], start=1)}
MONTHS_EN.update({m: i for i, m in enumerate(
    ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY",
     "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"], start=1)})
WEEK_CN = "一二三四五六日"


def parse_date_val(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        s = v.strip()
        m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$", s)
        if m:
            try:
                return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
        m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$", s)
        if m:
            try:
                return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                return None
        m = re.match(r"^(\d{1,2})[-/ ]?([A-Za-z]{3,9})[-/ ]?(\d{2,4})$", s)
        if m:
            mon = MONTHS_EN.get(m.group(2).upper()[:3]) or MONTHS_EN.get(m.group(2).upper())
            if mon:
                yr = int(m.group(3))
                if yr < 100:
                    yr += 2000
                try:
                    return dt.date(yr, mon, int(m.group(1)))
                except ValueError:
                    return None
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        f = float(v)
        if 0 < f < 80000 and f == int(f):
            return serial_to_date(f)
    return None


# ============================================================ 搜索栏日期解析
def _mk_search_date(year, month, day):
    """组日期；year 缺省用今年。返回 (date, 年份是否为补的)。

    第二个返回值用于判断「用户没写年份」：只有只输入月日（如 0919、9月19日）时
    才是 True，此时若当年查不到记录会自动回退到上一年再试一次。
    """
    if year is None:
        try:
            return dt.date(dt.date.today().year, month, day), True
        except ValueError:
            return None, False
    try:
        return dt.date(year, month, day), False
    except ValueError:
        return None, False


def parse_search_date(q):
    """把搜索栏里的日期串解析成 date。

    支持的写法（大小写不敏感）：
      0919 / 919        -> 今年 9 月 19 日（4 位 MMDD；3 位 M+DD）
      20260919          -> 年月日（8 位）
      260919            -> 年(2 位)月日（6 位）
      9月19日 / 9月19    -> 今年 9 月 19 日
      9-19 / 9.19 / 9/19 -> 今年 9 月 19 日
      2026-09-19 / 2026年9月19日 -> 指定年月日
      sep19 / 19sep / 19 SEP 2026 -> 英文月
    返回 (date, year_unspecified:bool)；解析不出返回 (None, False)。
    """
    q = (q or "").strip()
    if not q:
        return None, False
    # 完整 年-月-日（含中文 年月日）
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$", q)
    if m:
        return _mk_search_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    # 8 位 YYYYMMDD
    if re.fullmatch(r"\d{8}", q):
        try:
            return dt.datetime.strptime(q, "%Y%m%d").date(), False
        except ValueError:
            return None, False
    # 6 位 YYMMDD（年份已写明，不算缺省）
    if re.fullmatch(r"\d{6}", q):
        try:
            return dt.datetime.strptime(q, "%y%m%d").date(), False
        except ValueError:
            return None, False
    # 4 位 MMDD
    if re.fullmatch(r"\d{4}", q):
        mo, da = int(q[:2]), int(q[2:])
        if 1 <= mo <= 12 and 1 <= da <= 31:
            return _mk_search_date(None, mo, da)
        return None, False
    # 3 位 M+DD
    if re.fullmatch(r"\d{3}", q):
        mo, da = int(q[0]), int(q[1:])
        if 1 <= mo <= 12 and 1 <= da <= 31:
            return _mk_search_date(None, mo, da)
        return None, False
    # 中文 月日
    m = re.match(r"^(\d{1,2})月(\d{1,2})日?$", q)
    if m:
        return _mk_search_date(None, int(m.group(1)), int(m.group(2)))
    # 数字 月-日（分隔符 - . /）
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})$", q)
    if m:
        return _mk_search_date(None, int(m.group(1)), int(m.group(2)))
    # 英文月：sep19 / 19sep / 19 SEP 2026 / sep 19 2026
    m = re.match(r"^([A-Za-z]{3,9})[-/. ]?(\d{1,2})(?:[-/. ]?(\d{2,4}))?$", q)
    if m:
        mo = MONTHS_EN.get(m.group(1).upper()[:3])
        if mo:
            yr = int(m.group(3)) if m.group(3) else None
            if yr and yr < 100:
                yr += 2000
            return _mk_search_date(yr, mo, int(m.group(2)))
    m = re.match(r"^(\d{1,2})[-/. ]?([A-Za-z]{3,9})[-/. ]?(\d{2,4})?$", q)
    if m:
        mo = MONTHS_EN.get(m.group(2).upper()[:3])
        if mo:
            yr = int(m.group(3)) if m.group(3) else None
            if yr and yr < 100:
                yr += 2000
            return _mk_search_date(yr, mo, int(m.group(1)))
    return None, False


SEARCH_DATE_HINT = "可输入日期查某天到/离的人：0919、9月19日、9-19、2026-09-19"


def looks_like_date_query(q):
    """没有字母、但含数字或『月』——大概率是正在输入日期。"""
    return bool(q) and not bool(re.search(r"[A-Za-z]", q)) and bool(re.search(r"[\d月]", q))


def norm_name(s):
    """归一化姓名：只留字母，去空格标点括号；LV/LYU 视为同一拼写。"""
    s = str(s).upper().replace("（", "(").replace("）", ")")
    s = re.sub(r"\(.*?\)", "", s)
    s = re.sub(r"(?<![A-Z])LV(?![A-Z])", "LYU", s)   # 吕：LV / LYU 两种拼法等价
    return re.sub(r"[^A-Z]", "", s)


def _merge_key(s):
    """录入变体合并用的键：保留括号里的性别等区分词，修正常见拼写错误。"""
    s = str(s).upper().replace("（", "(").replace("）", ")")
    s = re.sub(r"(?<![A-Z])LV(?![A-Z])", "LYU", s)
    s = s.replace("FAMELE", "FEMALE")
    return re.sub(r"[^A-Z]", "", s)


def _within_one_edit(a, b):
    """只允许 1 次增删/替换/相邻换位；短名字不参与，避免误合并。"""
    if a == b:
        return True
    if len(a) < 9 or len(b) < 9 or abs(len(a) - len(b)) > 1:
        return False
    la, lb = len(a), len(b)
    prev2 = None
    prev = list(range(lb + 1))
    for i in range(1, la + 1):
        cur = [i] + [0] * lb
        for j in range(1, lb + 1):
            cost = 0 if a[i - 1] == b[j - 1] else 1
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost)
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                cur[j] = min(cur[j], prev2[j - 2] + 1)
        prev2, prev = prev, cur
    return prev[lb] <= 1


def merge_typo_names(people, book=None):
    """合并出行表里明显是同一人的录入变体，避免搜索出现两个结果。

    保守规则：拼写只差 1 个字符（或仅 LV/LYU、FAMELE/FEMALE 差异），
    且没有两个不同的正式中文名冲突；主名优先「有正确中文绑定 > 出行记录多」。
    只记录一次往返的低频变体自然会被合并进记录更全的主名。
    """
    if len(people) < 2:
        return {}
    keys = sorted(people)
    parent = {k: k for k in keys}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[max(ra, rb)] = min(ra, rb)

    for i, a in enumerate(keys):
        ka = _merge_key(a)
        for b in keys[i + 1:]:
            if _within_one_edit(ka, _merge_key(b)):
                union(a, b)

    groups = {}
    for k in keys:
        groups.setdefault(find(k), []).append(k)

    variants = {}
    for members in groups.values():
        if len(members) < 2:
            continue
        cns = set()
        for m in members:
            cn = book.get(m) if book else ""
            if cn:
                cns.add(cn)
        if len(cns) > 1:          # 例：WANG JUN (MALE) / (FEMALE) 是两个人
            continue

        def rank(m):
            rec = book.data.get(m, {}) if book else {}
            return (1 if rec.get("pinned") else 0,
                    1 if (book and book.get(m)) else 0,
                    len(people[m]), -keys.index(m))

        canon = max(members, key=rank)
        merged = list(people[canon])
        for m in members:
            if m == canon:
                continue
            merged.extend(people[m])
            variants[m] = canon
            if book:
                old_rec = book.data.pop(m, {})   # 撤掉旧键，但保留成主名的检索别名
                main_rec = book.data.get(canon)
                if main_rec:
                    for extra in [m, old_rec.get("cn", "")] + list(old_rec.get("alias") or []):
                        if extra and extra != main_rec.get("cn") and extra not in main_rec["alias"]:
                            main_rec["alias"].append(extra)
        people[canon] = sorted(set(merged))
        for m in members:
            if m != canon and m in people:
                del people[m]
        if book and cns:
            book.save()
    return variants


# ------------------------------------------------------------ 汉字 -> 拼音
# 常见姓氏（逗号后为多音备选）+ 人名高频用字。多音字第一个为主读音。
PY_SRC = """
王:wang 李:li 张:zhang 刘:liu 陈:chen 杨:yang 黄:huang 赵:zhao 吴:wu 周:zhou
徐:xu 孙:sun 马:ma 朱:zhu 胡:hu 郭:guo 何:he 高:gao 林:lin 罗:luo
郑:zheng 梁:liang 谢:xie 宋:song 唐:tang 许:xu 韩:han 冯:feng 邓:deng 曹:cao
彭:peng 曾:zeng 肖:xiao 田:tian 董:dong 袁:yuan 潘:pan 蒋:jiang 蔡:cai 余:yu
杜:du 叶:ye 程:cheng 苏:su 魏:wei 吕:lv 丁:ding 任:ren 沈:shen 姚:yao
卢:lu 傅:fu 姜:jiang 崔:cui 钟:zhong 谭:tan 陆:lu 汪:wang 范:fan 金:jin
石:shi 廖:liao 贾:jia 夏:xia 韦:wei 付:fu 方:fang 白:bai 邹:zou 孟:meng
熊:xiong 秦:qin 邱:qiu 江:jiang 尹:yin 薛:xue 闫:yan 阎:yan 段:duan 雷:lei
侯:hou 龙:long 史:shi 陶:tao 黎:li 贺:he 顾:gu 毛:mao 郝:hao 龚:gong
邵:shao 万:wan 钱:qian 严:yan 覃:qin,tan 武:wu 戴:dai 莫:mo 孔:kong 向:xiang
汤:tang 温:wen 施:shi 章:zhang 鲁:lu 葛:ge 翟:zhai 甘:gan 苗:miao 俞:yu
费:fei 童:tong 甄:zhen 阮:ruan 游:you 靳:jin 安:an 常:chang 康:kang 乔:qiao
赖:lai 文:wen 庞:pang 樊:fan 兰:lan 殷:yin 颜:yan 倪:ni 牛:niu 申:shen
祝:zhu 谷:gu 车:che 项:xiang 柴:chai 华:hua 修:xiu 单:shan,chan 查:zha,cha 解:xie,jie
区:ou,qu 仇:qiu,chou 朴:piao,pu 盖:ge,gai 尉:wei,yu 种:chong,zhong 折:she,zhe 乐:yue,le
佟:tong 滕:teng 边:bian 关:guan 焦:jiao 卫:wei 霍:huo 柯:ke 卓:zhuo 池:chi
冼:xian 支:zhi 穆:mu 燕:yan 古:gu 荆:jing 苑:yuan 娄:lou 耿:geng 聂:nie
丛:cong 屈:qu 邢:xing 滑:hua 岳:yue 商:shang 牟:mou 阳:yang 路:lu 时:shi
连:lian 应:ying 宗:zong 宁:ning 蓝:lan 窦:dou 桂:gui 郎:lang 桑:sang 蒲:pu
成:cheng 廉:lian 岑:cen 齐:qi 于:yu 伍:wu 元:yuan 卜:bu 尤:you 尚:shang
农:nong 包:bao 左:zuo 吉:ji 钮:niu 嵇:ji 舒:shu 季:ji 盛:sheng 戚:qi
辛:xin 迟:chi 弓:gong 巩:gong 晏:yan 冀:ji 郄:qie 阚:kan 邝:kuang 訾:zi
伟:wei 军:jun 强:qiang 平:ping 刚:gang 勇:yong 辉:hui 明:ming 亮:liang 涛:tao
鹏:peng 飞:fei 波:bo 斌:bin 宇:yu 浩:hao 洋:yang 杰:jie 峰:feng
超:chao 建:jian 国:guo 忠:zhong 志:zhi 磊:lei 晨:chen 光:guang 天:tian 海:hai
山:shan 川:chuan 东:dong 南:nan 中:zhong 正:zheng 大:da 新:xin 立:li 世:shi
家:jia 福:fu 富:fu 贵:gui 荣:rong 昌:chang 兴:xing 旺:wang 发:fa
财:cai 宝:bao 玉:yu 银:yin 珍:zhen 梅:mei 菊:ju 莲:lian 芳:fang
香:xiang 花:hua 英:ying 俊:jun 美:mei 丽:li 秀:xiu 娟:juan 艳:yan 敏:min
静:jing 霞:xia 玲:ling 桂:gui 萍:ping 红:hong 婷:ting 雪:xue 慧:hui
颖:ying 琳:lin 珊:shan 洁:jie 媛:yuan 薇:wei 露:lu 娜:na 佳:jia 欣:xin
怡:yi 悦:yue 娴:xian 淑:shu 惠:hui 雅:ya 纯:chun 倩:qian 萱:xuan 蕾:lei
菲:fei 芮:rui 蕊:rui 航:hang 翔:xiang 星:xing 云:yun 雨:yu 风:feng 博:bo
学:xue 才:cai 智:zhi 聪:cong 睿:rui 哲:zhe 思:si 念:nian 德:de 春:chun
秋:qiu 冬:dong 年:nian 月:yue 日:ri 子:zi 心:xin 若:ruo 之:zhi 亦:yi
初:chu 冠:guan 凯:kai 君:jun 群:qun 众:zhong 义:yi 礼:li 信:xin 孝:xiao
仁:ren 和:he 全:quan 满:man 堂:tang 木:mu 水:shui 火:huo 土:tu 力:li
士:shi 生:sheng 长:chang 远:yuan 深:shen 广:guang 阔:kuo 宏:hong 雄:xiong
豪:hao 清:qing 泉:quan 溪:xi 河:he 湖:hu 泊:bo 浪:lang 潮:chao 涌:yong
松:song 柏:bai 杉:shan 桐:tong 榕:rong 桦:hua 楠:nan 榆:yu 柳:liu 桃:tao
杏:xing 梨:li 枣:zao 橘:ju 橙:cheng 荔:li 芝:zhi 晓:xiao 宸:chen 昊:hao
昱:yu 晟:cheng 昕:xin 昭:zhao 晔:ye 晖:hui 曦:xi 曙:shu 昆:kun 昂:ang
继:ji 承:cheng 绍:shao 祖:zu 代:dai 传:chuan 训:xun 书:shu 诗:shi 琴:qin
棋:qi 画:hua 墨:mo 威:wei 猛:meng 毅:yi 坚:jian 韧:ren 壮:zhuang 健:jian
泰:tai 顺:shun 畅:chang 通:tong 达:da 功:gong 名:ming 利:li 禄:lu 寿:shou
喜:xi 庆:qing 祥:xiang 瑞:rui 吉:ji 一:yi 二:er 三:san 四:si 五:wu 六:liu
七:qi 八:ba 九:jiu 十:shi 百:bai 千:qian 小:xiao 老:lao 阿:a
鸣:ming 旭:xu 亚:ya 芃:peng 榛:zhen 嘉:jia 雯:wen 璐:lu 琪:qi
瑶:yao 瑾:jin 瑜:yu 璇:xuan 婧:jing 姗:shan 鑫:xin 淼:miao 森:sen 焱:yan
垚:yao 诚:cheng 城:cheng 振:zhen 莉:li 芸:yun 茜:qian 莹:ying 晶:jing
蔚:wei 婕:jie 姝:shu 娅:ya 嫒:ai 玥:yue 然:ran
泽:ze 润:run 涵:han 汀:ting 沁:qin 汐:xi 淳:chun 澈:che 澜:lan 漪:yi
峰:feng 岭:ling 峻:jun 崇:chong 岚:lan 嵩:song 峄:yi 岐:qi 岷:min 岩:yan
昶:chang 晗:han 昀:yun 曜:yao 煦:xu 晋:jin 曦:xi
勤:qin 瀛:ying 潇:xiao 化:hua 锋:feng 虎:hu 永:yong 兆:zhao 隆:long 丰:feng
茂:mao 鹤:he 麟:lin 麒:qi 飚:biao 帅:shuai 奇:qi 轩:xuan 瀚:han 炎:yan
硕:shuo 韬:tao 荷:he 蔓:man 萌:meng 菁:jing 蓉:rong 莎:sha 妍:yan 嫣:yan
婉:wan 果:guo 禾:he 荷:he 蕾:lei 薇:wei 婧:jing 潇:xiao 楠:nan 松:song
庆:qing 福:fu 康:kang 川:chuan 华:hua 亚:ya 玉:yu 浩:hao 安:an 磊:lei
虎:hu 化:hua 昌:chang 辉:hui 晖:hui 绍:shao 瀛:ying 岚:lan 贾:jia 肖:xiao
有:you 衡:heng 亨:heng 坤:kun 乾:qian 彪:biao 彦:yan 素:su 澄:cheng 煌:huang
炜:wei 烨:ye 煊:xuan 熠:yi 炫:xuan 烽:feng 儒:ru 芷:zhi 芊:qian 茉:mo
蕴:yun 薪:xin 蕙:hui 铜:tong 铁:tie 钢:gang 钊:zhao 钧:jun 钰:yu 铭:ming
铄:shuo 锦:jin 钦:qin 锴:kai 泓:hong 淇:qi 淞:song 崖:ya 巍:wei 峨:e
琦:qi 玮:wei 璋:zhang 璞:pu 璧:bi 玺:xi 玛:ma 瑙:nao 晋:jin 暄:xuan
暖:nuan 晴:qing 妙:miao 姿:zi 娥:e 妤:yu 娓:wei 轶:yi 辕:yuan 悟:wu
觉:jue 醒:xing 忆:yi 怀:huai 慕:mu 梓:zi 沐:mu 翊:yi 珩:heng 璟:jing
"""

PY_MAP = {}
for _tok in PY_SRC.split():
    if ":" in _tok:
        _ch, _pys = _tok.split(":", 1)
        PY_MAP[_ch] = tuple(p.strip() for p in _pys.split(",") if p.strip())


# ------------------------------------------------------------ 生字自学习
# 内置表没覆盖的字，靠「用户绑定的中文名 ↔ 英文名拼音」反推读音，永久记住。
EXTRA_PY = {}


def load_extra_pinyin():
    """载入用出来的读音。学到的排在最前（多音字按用户实际写法优先），
    内置表只当冷启动种子。"""
    try:
        with open(EXTRA_PY_JSON, encoding="utf-8") as f:
            extra = json.load(f)
        n = 0
        for ch, pys in (extra or {}).items():
            if not ch or not pys:
                continue
            new = tuple(str(pys).split(","))
            old = tuple(p for p in PY_MAP.get(ch, ()) if p not in new)
            PY_MAP[ch] = new + old
            n += 1
        if n:
            _log("补充拼音表：载入 %d 个用出来的读音（优先）" % n)
    except Exception:
        pass


def save_extra_pinyin():
    try:
        os.makedirs(os.path.dirname(EXTRA_PY_JSON), exist_ok=True)
        with open(EXTRA_PY_JSON, "w", encoding="utf-8") as f:
            json.dump(EXTRA_PY, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def infer_pinyin(chs, pinyin):
    """给定中文名和英文全名的拼音串，反推未收录字的读音。

    切分时用「已知读音集合」当合法性校验（比如 YOU、HENG 都是常见音节，
    而 Y、OUHENG 这种切法直接排除），歧义因此大幅减少。
    多解时只采纳所有解里读音一致的字；全不一致就不学，宁缺毋滥。
    """
    pinyin = norm_name(pinyin)
    if not chs or not pinyin:
        return None
    # 字典里出现过的所有读音 = 合法音节集合
    syl = set()
    for _ch, _pys in PY_MAP.items():
        for _p in _pys:
            syl.add(_p.upper())

    sols = []

    def rec(i, j, acc):
        if len(sols) > 6:
            return
        if i == len(chs) and j == len(pinyin):
            sols.append(list(acc))
            return
        if i >= len(chs) or j >= len(pinyin):
            return
        ch = chs[i]
        if ch in PY_MAP:
            for p in PY_MAP[ch]:
                if pinyin.startswith(p.upper(), j):
                    acc.append((ch, p.lower()))
                    rec(i + 1, j + len(p), acc)
                    acc.pop()
        else:                                   # 生字：只接受合法音节切分
            for L in range(1, min(6, len(pinyin) - j) + 1):
                piece = pinyin[j:j + L]
                if piece not in syl:
                    continue
                acc.append((ch, piece.lower()))
                rec(i + 1, j + L, acc)
                acc.pop()

    rec(0, 0, [])
    if not sols:
        return None
    if len(sols) == 1:
        final = sols[0]
    else:
        # 多解：只保留各解里完全一致的那些字
        final = []
        for idx in range(len(sols[0])):
            item = sols[0][idx]
            if all(len(s) > idx and s[idx] == item for s in sols):
                final.append(item)
        if not final:
            return None
    return [(ch, py) for ch, py in final if ch not in PY_MAP]


def learn_chars(cn, en):
    """尝试从 (中文名, 英文名) 学到生字读音。返回学到的列表。"""
    got = infer_pinyin(list(cn), en)
    if not got:
        return []
    for ch, py in got:
        PY_MAP[ch] = (py,)
        EXTRA_PY[ch] = py
    save_extra_pinyin()
    _log("学到生字读音：%s" % got)
    return got


def cn_to_pinyin(name, max_candidates=8):
    """中文名 -> (拼音候选列表, 未收录的字)。有字不认识时返回 (None, 该字)。"""
    name = re.sub(r"\s+", "", str(name or ""))
    if not name:
        return None, None
    per = []
    for ch in name:
        if ch in PY_MAP:
            per.append(PY_MAP[ch])
        elif "\u4e00" <= ch <= "\u9fff":
            return None, ch
        else:
            per.append((re.sub(r"[^a-z]", "", ch.lower()),))
    combos = [""]
    for opts in per:
        nxt = []
        for pre in combos:
            for o in opts:
                nxt.append(pre + o)
        combos = nxt
        if len(combos) > max_candidates:
            combos = combos[:max_candidates]
            break
    return [c.upper() for c in combos], None


def cn_partial_pinyin(name):
    """忽略不认识的字，拼出已识别部分的拼音（用于降级搜索）。"""
    name = re.sub(r"\s+", "", str(name or ""))
    out = ""
    for ch in name:
        if ch in PY_MAP:
            out += PY_MAP[ch][0]
    return out.upper()


# ============================================================ 姓名对照表
# ============================ 数据层 · 姓名库 ============================
class NameBook(object):
    """英文全名 <-> 中文名。

    分两层存，避免把残缺/输错的名字当成正式姓名显示出来：
      · cn    正式中文名，拼音必须与英文名完全对应，用于界面显示
      · alias 检索线索：用户敲过的残缺名（如「陈绍」）、旧记录等，
              只用于搜索命中，永不显示。等拿到完整名字（计划表或用户补全）
              再自动升级成 cn。
    """

    def __init__(self, path):
        self.path = path
        self.data = {}          # 英文全名 -> {"cn": str, "alias": [str], "src": str}
        self.load()

    # ------------------------------------------------ 读写
    def load(self):
        try:
            with open(self.path, encoding="utf-8") as f:
                raw = json.load(f)
        except Exception:
            return
        # 根节点必须是 dict：合法 JSON 但结构是 list/str 时，下面 .items() 会直接崩掉启动。
        if not isinstance(raw, dict):
            _log("姓名库格式异常（根节点非对象），已忽略")
            return
        fixed = 0
        for k, v in raw.items():
            if isinstance(v, dict):
                cn = v.get("cn") or ""
                alias = list(v.get("alias") or [])
                src = v.get("src", "auto")
                pinned = bool(v.get("pinned"))
            else:                       # 旧格式兼容
                cn, alias, src, pinned = str(v), [], "user", False
            cn = re.sub(r"\s+", "", str(cn))
            key = str(k).upper()
            # 用户亲手绑定的（pinned / src=user）无条件信任：哪怕有生字暂时拼不出拼音，
            # 也不能把它降级或丢掉，否则「绑定后再搜又提示没学过」。
            if cn and not pinned and src != "user" and not self._consistent(key, cn):
                if cn not in alias:
                    alias.insert(0, cn)
                cn = ""
                fixed += 1
            self.data[key] = {"cn": cn, "alias": alias, "src": src, "pinned": pinned}
        if fixed:
            _log("姓名库：%d 条不完整记录转为检索线索（不再当姓名显示）" % fixed)

    def save(self):
        try:
            out = {}
            for k in sorted(self.data):
                rec = self.data[k]
                if not rec.get("cn") and not rec.get("alias"):
                    continue
                out[k] = {"cn": rec.get("cn", ""), "alias": rec.get("alias", []),
                          "src": rec.get("src", "auto"),
                          "pinned": bool(rec.get("pinned"))}
            atomic_json_dump(self.path, out)
        except Exception as e:
            _log("姓名库保存失败: %s" % e)

    # ------------------------------------------------ 查询
    @staticmethod
    def _consistent(en, cn):
        """中文名的拼音必须能完整对应英文名，才配当正式姓名。"""
        cands, bad = cn_to_pinyin(cn)
        if cands is None:
            return False
        return norm_name(en) in [norm_name(c) for c in cands]

    def get(self, en):
        return self.data.get(str(en).upper(), {}).get("cn", "")

    def get_alias(self, en):
        return self.data.get(str(en).upper(), {}).get("alias", [])

    def all_names(self, en):
        """正式名 + 所有检索线索。"""
        rec = self.data.get(str(en).upper(), {})
        out = [rec["cn"]] if rec.get("cn") else []
        out += list(rec.get("alias") or [])
        return [n for n in out if n]

    def _rec(self, en):
        return self.data.setdefault(str(en).upper(),
                                    {"cn": "", "alias": [], "src": "auto", "pinned": False})

    # ------------------------------------------------ 学习
    def learn(self, en, cn, src="user"):
        """拼音对得上就升为正式名；对不上先尝试反推生字读音，仍不行就留作检索线索。
        用户手动绑定过的（pinned）永不被自动覆盖。"""
        en = str(en).upper()
        cn = re.sub(r"\s+", "", str(cn or ""))
        if not en or not cn:
            return False
        rec = self._rec(en)
        if rec.get("pinned") and rec.get("cn") != cn:
            # 以用户绑定为准，新写法只当检索线索（比如绑定「于佳禾」后又搜「于佳和」）
            if cn not in rec["alias"]:
                rec["alias"].append(cn)
                self.save()
                return True
            return False
        if not self._consistent(en, cn):
            missing = any(("\u4e00" <= ch <= "\u9fff") and ch not in PY_MAP for ch in cn)
            if missing:
                learn_chars(cn, en)             # 生字读音反推 + 永久记住
        if self._consistent(en, cn):
            if rec["cn"] == cn:
                return False
            # 同音不同字（比如之前记成「许辉」，现在输入「许晖」）以最新为准
            rec["cn"] = cn
            rec["src"] = src
            self.save()
            return True
        if cn not in rec["alias"]:
            rec["alias"].append(cn)
            self.save()
            return True
        return False

    def set_manual(self, en, cn):
        """用户手动绑定：优先级最高（pinned），不做拼音校验，也不会被自动学习覆盖。"""
        en = str(en).upper()
        cn = re.sub(r"\s+", "", str(cn or ""))
        if not en or not cn:
            return False
        if not self._consistent(en, cn):
            learn_chars(cn, en)                 # 顺手把生字读音学下来
        rec = self._rec(en)
        rec["cn"] = cn
        rec["src"] = "user"
        rec["pinned"] = True
        if cn in rec["alias"]:
            rec["alias"].remove(cn)
        self.save()
        return True


# ============================================================ 出行表数据
# ============================ 数据层 · 出行数据 ============================
class TravelData(object):
    def __init__(self):
        self.path = None
        self.file_name = None
        self.people = {}
        self.name_variants = {}   # 录入变体 -> 合并后的主名
        self.mtime = 0
        self.error = None

    @staticmethod
    def _date_from_filename(name):
        n = os.path.basename(name).upper()
        m = re.search(r"(\d{1,2})(?:ST|ND|RD|TH)?\s*[-/ ]?\s*([A-Z]{3,9})\s*[-/ ]?\s*(\d{4})", n)
        if m:
            mon = MONTHS_EN.get(m.group(2)[:3]) or MONTHS_EN.get(m.group(2))
            if mon:
                try:
                    return dt.date(int(m.group(3)), mon, int(m.group(1)))
                except ValueError:
                    pass
        m = re.search(r"(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})", n)
        if m:
            try:
                return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                pass
        m = re.search(r"(?<!\d)(\d{8})(?!\d)", n)
        if m:
            try:
                return dt.datetime.strptime(m.group(1), "%Y%m%d").date()
            except ValueError:
                pass
        return None

    @classmethod
    def find_file(cls, folder):
        """在目录里挑出最该用的那份出行表。

        文件名格式不固定（有的带 TRAVELLING、有的中文、有的纯日期），
        所以：先认关键字，再认文件名里的日期，都没有就按修改时间。
        """
        other = re.compile(r"(休假安排|健康观察|计划表|名单)", re.I)
        cands = []
        for p in glob.glob(os.path.join(folder, "*.xls*")):
            nm = os.path.basename(p)
            if nm.startswith("~$") or other.search(nm):
                continue
            kw = 1 if re.search(r"travel|出行|information", nm, re.I) else 0
            d = cls._date_from_filename(nm)
            try:
                mt = os.path.getmtime(p)
            except OSError:
                mt = 0
            cands.append((kw, d or dt.date(1970, 1, 1), mt, p))
        if not cands:
            return None
        cands.sort()
        return cands[-1][3]

    def load(self, path, book=None):
        self.error = None
        self.name_variants = {}
        self.raw_events = []
        self.invalid_cells = []
        self.source_meta = {}
        self.calendar = CalendarIndex()
        try:
            self.mtime = os.path.getmtime(path)
        except OSError:
            self.mtime = 0
        try:
            xls = Xlsx(path)
            try:
                rows = list(xls.iter_rows())
            finally:
                xls.close()
        except Exception as e:
            self.error = "无法读取文件：%s" % e
            return False

        cols = self.detect(rows)
        if not cols or cols[0] is None:
            self.error = "没能在表里识别出姓名列"
            return False
        name_col, dep_col, arr_col, first_row = cols
        _log("cols name=%s depart=%s arrive=%s first=%s" % (name_col, dep_col, arr_col, first_row))

        people = {}
        raw_events, invalid_cells = [], []
        for rno, cells in rows:
            if rno < first_row:
                continue
            nm = cells.get(name_col)
            if not isinstance(nm, str) or not nm.strip():
                continue
            raw_name = nm.strip()
            nm = re.sub(r"\s+", " ", raw_name).upper()
            rec = people.setdefault(nm, [])
            for col, kind in ((dep_col, "depart"), (arr_col, "arrive")):
                if not col:
                    continue
                raw = cells.get(col)
                d = parse_date_val(raw)
                if d:
                    rec.append((d, kind))
                    # v6：保留原始行，供重复/冲突/日期问题定位到 Excel 行
                    raw_events.append({"row_no": rno, "raw_name": raw_name,
                                       "person_key": nm, "event_type": kind,
                                       "event_date": d.isoformat(), "source_column": col})
                elif raw is not None and str(raw).strip():
                    invalid_cells.append({"row_no": rno, "raw_name": raw_name,
                                          "column": col, "raw_value": str(raw),
                                          "expected_type": "date", "event_type": kind})
        self.name_variants = merge_typo_names(people, book)
        for e in raw_events:                      # 合并变体后，事件主键统一指向主名
            e["person_key"] = self.name_variants.get(e["person_key"], e["person_key"])
        # 同一人同一天若既到达又出发，归并为一条「到达」（在岗优先，与业务口径一致）。
        # 归并让 status_on（遍历覆盖）与 events_on（双名单）看到的是同一份标准事件，
        # 避免同一人同时出现在到达名单和休假名单、或状态判断被后到的 depart 覆盖。
        for k in people:
            by_day = {}
            for d, kind in people[k]:
                if d not in by_day or (kind == "arrive" and by_day[d] == "depart"):
                    by_day[d] = kind
            people[k] = sorted(by_day.items(), key=lambda x: x[0])

        # 没解析出任何出发/到达日期 —— 多半拖错表了（比如计划表、随机表格）。
        # 直接拒绝，避免用空数据覆盖掉真正的数据源。
        if sum(len(v) for v in people.values()) == 0:
            self.error = "这份文件不是出行表（没找到任何出发/到达日期，请拖入《TRAVELLING INFORMATION …》Excel）"
            return False

        self.path = path
        self.file_name = os.path.basename(path)
        self.people = people
        self.raw_events = raw_events
        self.invalid_cells = invalid_cells
        self.calendar = CalendarIndex(people)
        fdate = parse_filename_date(path)
        mtime = getattr(self, "mtime", 0) or 0
        basis = "filename_date" if fdate else ("file_mtime" if mtime else "")
        try:
            mdate = dt.datetime.fromtimestamp(mtime).date() if mtime else None
        except (OSError, ValueError, OverflowError):
            mdate = None
        self.source_meta = {
            "source_path": path, "file_name": self.file_name,
            "file_mtime": mdate.isoformat() if mdate else "",
            "filename_date": fdate.isoformat() if fdate else "",
            "stale_basis": basis,
            "loaded_at": time.time(),
            "semantic_hash": event_semantic_hash(people),
            "name_variants": dict(self.name_variants or {}),
        }
        return True

    @staticmethod
    def detect(rows, scan_rows=15, scan_cols=20):
        name_col = header_row = None
        for rno, cells in rows:
            if rno > scan_rows:
                break
            for c in range(1, scan_cols + 1):
                v = cells.get(c)
                if isinstance(v, str) and v.strip().upper() == "NAME":
                    name_col, header_row = c, rno
                    break
            if name_col:
                break
        if name_col is None:
            best, best_score = None, 0.0
            for c in range(1, scan_cols + 1):
                vals = [cells.get(c) for _, cells in rows if isinstance(cells.get(c), str)]
                if len(vals) < 10:
                    continue
                score = len(vals) / max(1.0, float(len(set(vals))) ** 0.35)
                if score > best_score:
                    best, best_score = c, score
            name_col, header_row = best, (rows[0][0] if rows else 1)
        if name_col is None:
            return None

        first_row = None
        for rno, cells in rows:
            v = cells.get(name_col)
            if isinstance(v, str) and v.strip() and v.strip().upper() not in ("NAME", "NO"):
                first_row = rno
                break
        if first_row is None:
            first_row = (header_row or 1) + 1

        counter = {}
        for rno, cells in rows:
            if rno < first_row:
                continue
            for c, v in cells.items():
                if c == name_col:
                    continue
                d = parse_date_val(v)
                if d and 2010 <= d.year <= 2040:
                    counter[c] = counter.get(c, 0) + 1
        ranked = sorted([(c, n) for c, n in counter.items() if n >= 3], key=lambda x: -x[1])
        two = sorted(c for c, _n in ranked[:3])[:2]
        dep_col = two[0] if len(two) >= 1 else None
        arr_col = two[1] if len(two) >= 2 else (dep_col + 1 if dep_col else None)
        return name_col, dep_col, arr_col, first_row

    def events_on(self, day):
        dep, arr = [], []
        for nm, evs in self.people.items():
            for d, k in evs:
                if d == day:
                    (dep if k == "depart" else arr).append(nm)
        dep.sort()
        arr.sort()
        return dep, arr

    def status_on(self, nm, day):
        """('leave'|'onduty', 起始日, 持续天数)"""
        st, start = "onduty", None
        for d, k in self.people.get(nm, []):
            if d <= day:
                st = "leave" if k == "depart" else "onduty"
                start = d
            else:
                break
        return st, start, ((day - start).days + 1 if start else 0)

    def plan_of(self, nm, today, past=2, future=2):
        evs = self.people.get(nm, [])
        return ([(d, k) for d, k in evs if d <= today][-past:],
                [(d, k) for d, k in evs if d > today][:future])

    def count_status(self, day, abnormal_days=60):
        """(在岗, 休假中, 已离开)。

        口径：以出行表里最后一条记录推算。最后一条是「到达」= 在岗；
        最后一条是「离开」且离开天数未超过 abnormal_days = 休假中；
        离开已超过 abnormal_days（远超正常轮休，多半已结束派遣）单列「已离开」。
        被隐藏名单过滤掉的人不计入（见 Pet._apply_ignored）。
        """
        on = off = gone = 0
        for nm in self.people:
            st, start, _ = self.status_on(nm, day)
            if st == "onduty":
                on += 1
            elif start and (day - start).days > abnormal_days:
                gone += 1
            else:
                off += 1
        return on, off, gone


# ============================================================ v6 数据层
# 数据诊断 / 版本快照与差异 / 日期索引：均为纯逻辑，不依赖 Tk，可单独测试。
# 业务澄清：「只定离开票、不定返岗票」属正常情况，连续同类型事件不算可疑。
DIAG_LEVELS = ("high", "medium", "low", "info")
DIAG_LEVEL_CN = {"high": "高", "medium": "中", "low": "低", "info": "提示"}
_MONTHS_EN = {"JANUARY": 1, "FEBRUARY": 2, "MARCH": 3, "APRIL": 4, "MAY": 5,
              "JUNE": 6, "JULY": 7, "AUGUST": 8, "SEPTEMBER": 9, "OCTOBER": 10,
              "NOVEMBER": 11, "DECEMBER": 12,
              "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "JUN": 6, "JUL": 7,
              "AUG": 8, "SEP": 9, "SEPT": 9, "OCT": 10, "NOV": 11, "DEC": 12}


def parse_filename_date(path):
    """从 TRAVELLING INFORMATION 14th DECEMBER 2026.xlsx 取日期；失败返回 None。"""
    base = os.path.basename(path or "")
    m = re.search(r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]+)\s+(\d{4})", base)
    if not m:
        return None
    mon = _MONTHS_EN.get(m.group(2).upper())
    if not mon:
        return None
    try:
        return dt.date(int(m.group(3)), mon, int(m.group(1)))
    except ValueError:
        return None


def event_semantic_hash(people):
    """规范化事件集合摘要；文件名/修改时间变化但事件相同 → 摘要不变。"""
    parts = []
    for nm in sorted((people or {}).keys()):
        for d, k in people[nm]:
            parts.append("%s|%s|%s" % (nm, d.isoformat(), k))
    return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()


class TravelValidator:
    """按当前导入表做轻量校验，只产出诊断，不改 people、不改源文件。

    用户口径（2026-12-14 定稿）：只报真正要人核对的硬问题——
      日期非法(高)：完全无法识别的日期；OPEN 是业务状态码，不算异常。
      重复记录(中)：同一人按表格行顺序「连续同类型」（连续离开/连续到达）。
      同日冲突(中)：同一天既有到达又有离开。
    久离/久来人员是业务关注项、不做提示；数据日期过旧也不再进检查清单。
    """

    def __init__(self, stale_days=7, abnormal_days=60):
        self.stale_days = int(stale_days or 7)
        self.abnormal_days = int(abnormal_days or 60)

    def validate(self, data, today=None):
        out = []
        today = today or dt.date.today()

        def add(code, level, category, desc, action, person="", date="", row=""):
            out.append({"code": code, "level": level, "category": category,
                        "person": person, "date": str(date or ""), "row": row,
                        "desc": desc, "action": action})

        for c in getattr(data, "invalid_cells", []) or []:
            raw = str(c.get("raw_value", "") or "").strip()
            # OPEN 是「尚未确定返岗日」的业务状态码，不是录入错误，不算异常
            if not raw or raw.upper() == "OPEN":
                continue
            add("V01", "high", "日期异常",
                "日期无法识别：第%s行，%s，%s字段（原值：%s）。" % (
                    c.get("row_no", "?"), c.get("raw_name", "?"),
                    "出发" if c.get("event_type") == "depart" else "到达", raw),
                "核对原表该单元格；程序不会自动清空或猜测日期。",
                c.get("raw_name", ""), "", c.get("row_no", ""))

        # 重复记录：同一人按表格行顺序，连续两条以上同为离开/同为到达才算。
        # 同一天同类型重复也算（它们必然相邻）；隔了一条相反类型就重置。
        by_person = {}
        for e in getattr(data, "raw_events", []) or []:
            k = e.get("person_key") or e.get("raw_name") or ""
            if k:
                by_person.setdefault(k, []).append(e)
        for person in sorted(by_person):
            evs = sorted(by_person[person], key=lambda x: (x.get("row_no") or 0))
            seg = [evs[0]]
            for e in evs[1:]:
                if e.get("event_type") == seg[-1].get("event_type"):
                    seg.append(e)
                    continue
                if len(seg) >= 2:
                    typ = "离开" if seg[-1].get("event_type") == "depart" else "到达"
                    rows = "、".join(str(x.get("row_no", "?")) for x in seg)
                    add("V02", "medium", "重复记录",
                        "连续%s：%s，第%s行（请核对是否重复录入）。" % (typ, person, rows),
                        "相邻两行同为%s，通常是同一行程重复录入；仅供核对，不改动名单。" % typ,
                        person, seg[-1].get("event_date", ""), rows)
                seg = [e]
            if len(seg) >= 2:
                typ = "离开" if seg[-1].get("event_type") == "depart" else "到达"
                rows = "、".join(str(x.get("row_no", "?")) for x in seg)
                add("V02", "medium", "重复记录",
                    "连续%s：%s，第%s行（请核对是否重复录入）。" % (typ, person, rows),
                    "相邻两行同为%s，通常是同一行程重复录入；仅供核对，不改动名单。" % typ,
                    person, seg[-1].get("event_date", ""), rows)

        by_day = {}
        for e in getattr(data, "raw_events", []) or []:
            k = (e.get("person_key") or e.get("raw_name") or "", e.get("event_date"))
            by_day.setdefault(k, set()).add(e.get("event_type"))
        for (person, day), kinds in sorted(by_day.items()):
            if "depart" in kinds and "arrive" in kinds:
                add("V03", "medium", "同日冲突",
                    "同日存在到达及离开记录：%s，%s（请核实）。" % (person, day),
                    "状态沿用 v5 既有计算口径（同日归为到达），不由检查器改写。",
                    person, day)

        meta = getattr(data, "source_meta", {}) or {}
        basis = meta.get("stale_basis") or ""
        when = meta.get("filename_date") if basis == "filename_date" else meta.get("file_mtime")
        if isinstance(when, str) and when.strip():
            try:
                when = dt.date.fromisoformat(when.strip()[:10])
            except ValueError:
                when = None
        elif isinstance(when, (int, float)) and when > 0:
            try:
                when = dt.datetime.fromtimestamp(when).date()
            except (OSError, ValueError, OverflowError):
                when = None
        elif isinstance(when, dt.datetime):
            when = when.date()
        if isinstance(when, dt.date):
            age = (today - when).days
            if age > self.stale_days:
                add("V04", "info", "数据日期",
                    "计划表已超过%d天未更新：%s（%s，%s）。" % (
                        self.stale_days, when.isoformat(),
                        "表格日期" if basis == "filename_date" else "文件修改时间",
                        "距今%d天" % age),
                    "确认是否有更新的出行表；阈值可在设置里调整或关闭本项提醒。")
            elif age < 0:
                add("V04", "info", "数据日期",
                    "计划表日期晚于今天：%s（%s）。" % (
                        when.isoformat(), "表格日期" if basis == "filename_date" else "文件修改时间"),
                    "核对表格日期是否录入有误。")

        # V05「久离/久来人员」按用户口径不再提示（业务关注项，非格式错误，量大且常态化）
        rank = {lv: i for i, lv in enumerate(DIAG_LEVELS)}
        out.sort(key=lambda x: (rank.get(x["level"], 9), x["category"], x["person"], x["row"]))
        return out


class TravelSnapshotStore:
    """本地保存规范化版本快照、差异摘要和已查看状态；失败不阻断主流程。"""

    def __init__(self, root=None, retention=30):
        self.root = root or os.path.join(DATA_DIR, "出行历史")
        self.snap_dir = os.path.join(self.root, "snapshots")
        self.diff_dir = os.path.join(self.root, "diffs")
        self.excel_dir = os.path.join(self.root, "Excel存档")
        self.review_path = os.path.join(self.root, "review_state.json")
        self.retention = max(1, int(retention or 30))

    def _ensure(self):
        os.makedirs(self.snap_dir, exist_ok=True)
        os.makedirs(self.diff_dir, exist_ok=True)

    def archive_excel(self, src_path, sid):
        """把当前 Excel 原件复制一份归档，返回归档绝对路径。
        用户是同名覆盖式更新，不归档就再也调不出上一版原件。
        文件名带快照时间戳，避免同名覆盖；按 retention 清理最旧的。
        """
        if not src_path or not os.path.isfile(src_path):
            return ""
        try:
            os.makedirs(self.excel_dir, exist_ok=True)
            base = os.path.basename(src_path)
            stem, ext = os.path.splitext(base)
            safe = re.sub(r"[^\w\u4e00-\u9fff.-]", "_", stem)[:60]
            name = "%s_%s%s" % (str(sid)[:20], safe, ext or ".xlsx")
            out = os.path.join(self.excel_dir, name)
            if not os.path.exists(out):
                shutil.copy2(src_path, out)
            files = sorted(glob.glob(os.path.join(self.excel_dir, "*" + (ext or ".xlsx"))))
            for old in files[:-self.retention]:
                try:
                    os.remove(old)
                except OSError:
                    pass
            return out
        except Exception as e:
            _log("archive excel failed: %s" % e)
            return ""

    @staticmethod
    def _read(path):
        try:
            with io.open(path, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None

    def latest(self):
        try:
            files = sorted(glob.glob(os.path.join(self.snap_dir, "*.json")))
            return self._read(files[-1]) if files else None
        except Exception:
            return None

    def list_recent(self, n=None):
        try:
            files = sorted(glob.glob(os.path.join(self.snap_dir, "*.json")), reverse=True)[:n or self.retention]
            return [x for x in (self._read(f) for f in files) if x]
        except Exception:
            return []

    def append(self, snapshot):
        self._ensure()
        sid = snapshot.get("snapshot_id") or time.strftime("%Y%m%d%H%M%S")
        path = os.path.join(self.snap_dir, sid + ".json")
        snapshot = dict(snapshot)
        snapshot["snapshot_id"] = sid
        atomic_json_dump(path, snapshot, keep_bak=False)
        files = sorted(glob.glob(os.path.join(self.snap_dir, "*.json")))
        for old in files[:-self.retention]:
            try:
                os.remove(old)
            except OSError:
                pass
        return snapshot

    def save_diff(self, diff):
        self._ensure()
        atomic_json_dump(os.path.join(self.diff_dir, "latest.json"), diff, keep_bak=False)

    def latest_diff(self):
        return self._read(os.path.join(self.diff_dir, "latest.json"))

    def reviewed_hash(self):
        rec = self._read(self.review_path)
        return (rec or {}).get("hash") or ""

    def mark_reviewed(self, h):
        os.makedirs(self.root, exist_ok=True)
        atomic_json_dump(self.review_path, {"hash": h or "", "at": time.time()}, keep_bak=False)


class TravelDiffEngine:
    """对比两个规范化版本；只对唯一一对一变化合并为调整，其余分别列出。"""

    @staticmethod
    def _events(snapshot):
        out = set()
        for e in (snapshot or {}).get("events") or []:
            try:
                out.add((e["person_key"], e["event_date"], e["event_type"]))
            except (KeyError, TypeError):
                continue
        return out

    @staticmethod
    def _combined_variants(prev, cur):
        m = dict((prev or {}).get("name_variants") or {})
        m.update((cur or {}).get("name_variants") or {})
        return m

    @staticmethod
    def merge_plan_events(items):
        """同一人的离开/到达算一条计划；已合并过的条目原样保留（幂等，兼容旧 diff）。"""
        out, grouped = [], {}
        for it in items or []:
            if not isinstance(it, dict):
                continue
            if it.get("plan_dates"):
                out.append(it)
                continue
            k = it.get("person", "")
            if k:
                grouped.setdefault(k, []).append(it)
        for k in sorted(grouped):
            evs = sorted(grouped[k], key=lambda e: (str(e.get("date", "")),
                                                    str(e.get("event_type", ""))))
            out.append({"person": k, "date": evs[0].get("date", ""),
                        "event_type": evs[0].get("event_type", ""),
                        "plan_dates": [(e.get("date", ""), e.get("event_type", ""))
                                       for e in evs]})
        return sorted(out, key=lambda x: str(x.get("person", "")))

    @staticmethod
    def compare(previous, current):
        var = TravelDiffEngine._combined_variants(previous, current)

        def canon(k):
            seen = set()
            while k in var and var[k] != k and k not in seen:
                seen.add(k)
                k = var[k]
            return k

        pe = {(canon(k), d, t) for k, d, t in TravelDiffEngine._events(previous)}
        ce = {(canon(k), d, t) for k, d, t in TravelDiffEngine._events(current)}
        added, removed = sorted(ce - pe), sorted(pe - ce)

        date_changed, type_changed = [], []
        used_add, used_rem = set(), set()

        by_pt_add, by_pt_rem = {}, {}
        for k, d, t in added:
            by_pt_add.setdefault((k, t), []).append(d)
        for k, d, t in removed:
            by_pt_rem.setdefault((k, t), []).append(d)
        for pt, ds in sorted(by_pt_add.items()):
            rs = by_pt_rem.get(pt) or []
            if len(ds) == 1 and len(rs) == 1 and ds[0] != rs[0]:
                date_changed.append({"person": pt[0], "event_type": pt[1],
                                     "old_date": rs[0], "new_date": ds[0]})
                used_add.add((pt[0], ds[0], pt[1]))
                used_rem.add((pt[0], rs[0], pt[1]))

        by_pd_add, by_pd_rem = {}, {}
        for k, d, t in added:
            if (k, d, t) not in used_add:
                by_pd_add.setdefault((k, d), []).append(t)
        for k, d, t in removed:
            if (k, d, t) not in used_rem:
                by_pd_rem.setdefault((k, d), []).append(t)
        for pd, ts in sorted(by_pd_add.items()):
            rs = by_pd_rem.get(pd) or []
            if len(ts) == 1 and len(rs) == 1 and ts[0] != rs[0]:
                type_changed.append({"person": pd[0], "date": pd[1],
                                     "old_type": rs[0], "new_type": ts[0]})
                used_add.add((pd[0], pd[1], ts[0]))
                used_rem.add((pd[0], pd[1], rs[0]))

        added = [{"person": k, "date": d, "event_type": t}
                 for k, d, t in added if (k, d, t) not in used_add]
        removed = [{"person": k, "date": d, "event_type": t}
                   for k, d, t in removed if (k, d, t) not in used_rem]
        # 同一人的离开/到达是同一次出行计划，合并成一条再计数、再展示
        added = TravelDiffEngine.merge_plan_events(added)
        removed = TravelDiffEngine.merge_plan_events(removed)
        same = not (added or removed or date_changed or type_changed)
        parts = []
        if added:
            parts.append("新增%d个计划" % len(added))
        if removed:
            parts.append("未再出现%d个计划" % len(removed))
        if date_changed:
            parts.append("日期调整%d项" % len(date_changed))
        if type_changed:
            parts.append("类型变化%d项" % len(type_changed))
        return {"added": added, "removed": removed, "date_changed": date_changed,
                "type_changed": type_changed, "same": same,
                "summary": "与上一版计划内容一致" if same else "、".join(parts), "at": time.time()}


class CalendarIndex:
    """date -> (离开名单, 到达名单)；一次构建，月历与名单复用。"""

    def __init__(self, people=None):
        self.by_date = {}
        if people:
            self.build(people)

    def build(self, people):
        self.by_date = {}
        for nm, evs in (people or {}).items():
            for d, k in evs:
                slot = self.by_date.setdefault(d, [[], []])
                slot[0 if k == "depart" else 1].append(nm)
        for dep, arr in self.by_date.values():
            dep.sort()
            arr.sort()
        return self

    def events_on(self, day):
        dep, arr = self.by_date.get(day, ([], []))
        return list(dep), list(arr)

    def month_counts(self, year, month):
        return {day: (len(v[0]), len(v[1]))
                for day, v in self.by_date.items()
                if day.year == year and day.month == month}


# ============================================================ 搜索 / 批量
# ==================== 业务逻辑层 · 查询与匹配 ====================
def score_match(q, t):
    if not q or not t:
        return None
    if q == t:
        return 1000
    if t.startswith(q):
        return 800 - (len(t) - len(q))
    if q in t:
        return 600 - (len(t) - len(q))
    return None


def search_people(data, book, query, limit=8):
    """返回 ([(英文全名, 分数)], 未收录的字)。中文缺字时自动降级成前缀搜索。"""
    q = (query or "").strip()
    if not q:
        return [], None
    keys, bad = [], None
    if re.search(r"[\u4e00-\u9fff]", q):
        cands, bad = cn_to_pinyin(q)
        if cands is not None:
            keys = cands
        else:
            keys = [cn_partial_pinyin(q)]
            if not keys[0]:
                return [], bad
    else:
        keys = [norm_name(q)]
    keys = [norm_name(k) for k in keys if norm_name(k)]
    if not keys or not keys[0]:
        return [], None

    out = []
    for nm in data.people:
        tn = norm_name(nm)
        names = book.all_names(nm)          # 正式名 + 检索线索都参与匹配
        cands = [tn]
        direct = False
        for n in names:
            if q and q in n:
                direct = True
            c, _ = cn_to_pinyin(n)
            if c:
                cands.append(norm_name(c[0]))
            if re.search(r"[A-Za-z]", n):   # 合并进来的英文录入变体仍可搜到
                cands.append(norm_name(n))
        best = None
        for k in keys:
            for cand in cands:
                if cand:
                    s = score_match(k, cand)
                    if s is not None:
                        best = max(best or 0, s)
        # 中文查询且中文名里就含这几个字（比如搜「旭」找赵旭阳）——优先级要高于
        # 拼音碰上的同音姓氏，否则单字搜索会被一堆姓徐/姓许的淹没。
        if direct:
            best = max(best or 0, 880)
        if best is not None:
            if book.get(nm):                # 已有正式中文名的（多半是本部门）优先
                best += 60
            out.append((nm, best))
    out.sort(key=lambda x: (-x[1], x[0]))
    out = out[:limit]
    # 明显有一个最佳匹配时，只留它，避免同音字干扰
    if len(out) >= 2 and out[0][1] >= 800 and out[0][1] - out[1][1] >= 150:
        out = out[:1]
    return out, bad


# 常见姓氏（用于把连写的人名切断）与复姓
SURNAMES = set(
    "王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘蒋蔡余杜"
    "叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶"
    "黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤温施章鲁葛翟甘苗俞费童甄阮游靳安常康乔赖文庞樊兰"
    "殷颜倪牛申祝谷车项柴华修单查解区仇朴盖尉种折乐佟滕边关焦卫霍柯卓池冼支穆燕古荆苑娄"
    "耿聂丛屈邢滑岳商牟路时连应宗宁窦桂郎桑蒲成廉岑齐于伍元卜尤尚农包吉钮嵇舒季盛戚辛迟"
    "弓巩晏冀郄阚邝訾"
)
COMPOUND_SURNAMES = {"欧阳", "司马", "上官", "诸葛", "东方", "独孤", "慕容", "令狐",
                     "皇甫", "尉迟", "公孙", "宇文", "长孙", "司徒", "司空", "端木",
                     "百里", "呼延", "南宫", "西门"}


def split_chinese_names(s, known=()):
    """把连写的中文串切成若干人名，如「赵旭阳雷一鸣」-> [赵旭阳, 雷一鸣]。

    优先按已知人名匹配，其次按姓氏（姓 + 1~2 字名），复姓单独照顾。
    """
    s = re.sub(r"\s+", "", str(s or ""))
    n = len(s)
    if n < 2:
        return [s] if s else []
    if n <= 3:
        return [s]
    known = set(known or ())
    best = [None] * (n + 1)
    best[n] = []
    for i in range(n - 1, -1, -1):
        # 复姓优先，避免「欧阳明月」被切成「欧阳明」+「月」
        if i + 2 <= n and s[i:i + 2] in COMPOUND_SURNAMES:
            for L in (4, 3):
                if i + L <= n and best[i + L] is not None:
                    best[i] = [s[i:i + L]] + best[i + L]
                    break
            if best[i] is not None:
                continue
        for L in (4, 3, 2):
            if i + L > n or best[i + L] is None:
                continue
            sub = s[i:i + L]
            ok = (sub in known) or (L in (2, 3) and sub[0] in SURNAMES)
            if ok:
                best[i] = [sub] + best[i + L]
                break
    return best[0] or [s]


def split_query_names(text, known=()):
    """把粘贴的一段文本切成人名：忽略换行与多余空格，
    连写的（「赵旭阳雷一鸣」）自动断字，
    被空格拆开的（「肖 岚」「王 强」）自动合并。"""
    out = []
    for line in re.split(r"[\r\n，,、;；|/]+", str(text or "")):
        line = line.strip()
        if not line:
            continue
        toks = [t for t in re.split(r"\s+", line) if t]
        i = 0
        while i < len(toks):
            t = toks[i]
            if re.fullmatch(r"[A-Za-z.'\-]+", t):
                if i + 1 < len(toks) and re.fullmatch(r"[A-Za-z.'\-]+", toks[i + 1]):
                    out.append((t + " " + toks[i + 1]).upper())
                    i += 2
                else:
                    out.append(t.upper())
                    i += 1
                continue
            if re.fullmatch(r"[\u4e00-\u9fff]+", t):
                if len(t) >= 4:                       # 连写了好几个人名
                    out.extend(split_chinese_names(t, known))
                    i += 1
                    continue
                if (len(t) == 1 and i + 1 < len(toks)
                        and re.fullmatch(r"[\u4e00-\u9fff]{1,2}", toks[i + 1])):
                    out.append(t + toks[i + 1])        # 「肖 岚」合并
                    i += 2
                    continue
            out.append(t)
            i += 1
    seen, uniq = set(), []
    for n in out:
        if n and n not in seen:
            seen.add(n)
            uniq.append(n)
    return uniq


def known_names(book):
    """姓名库里已有的中文名（正式名 + 线索），供断字和检索使用。"""
    out = set()
    try:
        for _k, rec in book.data.items():
            for n in ([rec.get("cn")] + list(rec.get("alias") or [])):
                if n and len(n) >= 2:
                    out.add(n)
    except Exception:
        pass
    return out


def batch_query(data, book, text, today):
    """(在岗, 休假, 未找到)，元素为 (输入名, 英文全名|None)。"""
    on, off, miss = [], [], []
    for q in split_query_names(text, known_names(book)):
        hits, _bad = search_people(data, book, q, limit=3)
        if not hits:
            miss.append((q, None))
            continue
        nm = hits[0][0]
        st, _s, _d = data.status_on(nm, today)
        (on if st == "onduty" else off).append((q, nm))
    return on, off, miss


# ============================================================ 界面基础
BG = "#FFFFFF"
CARD = "#F5F7FA"
BORDER = "#E3E7ED"
TEXT = "#1B1F24"
SUB = "#767E88"
ACCENT = "#2F6FED"
ACCENT_D = "#1E50B5"
GREEN = "#0E9F6E"
ORANGE = "#E07B39"
RED = "#E0484B"
MASK = "#010203"
HEADER_A = "#2F6FED"
HEADER_B = "#4E8BF7"
HEAD_BTN = "#0B57D0"        # 标题栏按钮：深交互蓝，与标题栏的浅蓝渐变明显区分
HEAD_BTN_HOVER = "#2A6FE0"  # 悬停时稍亮
HEAD_BTN_BASE = "#3E7DF2"   # 标题栏渐变在按钮高度处的近似色；
                            # 用它当按钮底色（圆角外那圈），圆角外才不会露出一整块方形色块
SOFT_BLUE = "#EDF3FF"       # 底部状态栏的浅蓝底
SOFT_BLUE_BD = "#D7E3FB"

SHADOW = px(0)               # 投影改用系统 DWM（CS_DROPSHADOW），不再占内部边距
FONT_SCALE = 1.0             # 用户可调字号倍率（设置里改，范围 0.7~1.6）
ICON_SCALE = 1.0             # 用户可调图标倍率（设置里改，范围 0.6~1.6）
# 主题色当前生效值（主题色可在设置里换；绘制统一读这些全局变量）
ACCENT_C = ACCENT
HEADER_A_C = HEADER_A
HEADER_B_C = HEADER_B
HEAD_BTN_C = HEAD_BTN
HEAD_BTN_HOVER_C = HEAD_BTN_HOVER
HEAD_BTN_BASE_C = HEAD_BTN_BASE
# 下面几个由 apply_theme() 按当前主题色实时计算，这里只给占位初值
#（_mix 定义在文件后面，模块级不能直接调用它）。
HEADER_MID_C = HEADER_B        # 标题栏渐变在按钮高度处的颜色（按钮四角底色）
TINT_PAGER = ACCENT            # 翻页按钮（最浅一档）
TINT_PAGER_HOVER = ACCENT
TINT_FOOT = SOFT_BLUE          # 底部数据源卡（极浅底）
TINT_FOOT_BD = SOFT_BLUE_BD    # 底部卡描边
APP_VERSION = "v6"             # 显示在「关于」里，方便确认版本
APP_BUILD = 2026122301         # 构建号：YYYYMMDD+当日两位序号，数值单调递增（每次发新版必须调大）
UPDATE_OWNER = "brzxy"
UPDATE_REPO = "CNPCIC_travel_info"
UPDATE_BRANCH = "main"
UPDATE_RAW = "https://raw.githubusercontent.com/%s/%s/%s" % (UPDATE_OWNER, UPDATE_REPO, UPDATE_BRANCH)
UPDATE_SCRIPT_NAME = "出行速览.pyw"
# 多层灰，模拟柔和投影（透明窗上显示为淡灰光晕，纯 canvas 绘制，零内存开销）
SHADOW_COLS = ("#EDEFF3", "#E2E6EC", "#D6DBE3", "#C9CFD9")
# 正文区到底部留的空白：必须**大于圆角半径**(px(15))。
# 小于它的话，正文区这个白色方块的左右下角会伸进圆角里，把圆角填成白色小三角。
BOTTOM_PAD = px(19)
# 可选主题色（系统蓝 / 绿 / 橙 / 红 / 紫），设置页用
ACCENTS = {
    "蓝": "#2F6FED",
    "绿": "#0E9F6E",
    "橙": "#E07B39",
    "红": "#E0484B",
    "紫": "#7B5BE6",
}

# 状态灯三态：在岗 / 休假（正常轮休内）/ 已离开（离开远超正常轮休）
KIND_COLOR = {"onduty": GREEN, "leave": ORANGE, "gone": RED}
KIND_LABEL = {"onduty": "在岗", "leave": "休假", "gone": "已离开"}
ABNORMAL_LEAVE_DAYS_DEFAULT = 60   # 离开超过这么多天视为「已离开」（远超正常轮休）

HEAD_H = 54                  # 标题栏高度（未缩放）
FS = {"title": 13, "head": 11, "body": 10, "small": 9, "tiny": 8}


def _pick_family():
    """挑一个系统里存在的中文字体，换电脑也不会变成方框。"""
    try:
        fams = set(tkfont.families())
    except Exception:
        return "Microsoft YaHei UI"
    for f in ("Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "PingFang SC",
              "Noto Sans CJK SC", "Source Han Sans SC", "Segoe UI", "Tahoma", "Arial"):
        if f in fams:
            return f
    return "TkDefaultFont"


FAMILY = _pick_family()


def _font(size, weight="normal"):
    return (FAMILY, max(7, int(round(size * S * FONT_SCALE))), weight)


def round_polygon(x1, y1, x2, y2, r, steps=28, r2=None, r3=None, r4=None):
    """圆角矩形顶点表。steps=每段圆弧细分段数。色键透明是二值的、无法真正抗锯齿，
    只能靠提高细分度把台阶做细，steps 越大边缘越细腻。"""
    r1 = r
    r2 = r if r2 is None else r2
    r3 = r if r3 is None else r3
    r4 = r if r4 is None else r4
    pts = []

    def arc(cx, cy, a0, a1, rad):
        for i in range(steps + 1):
            a = math.radians(a0 + (a1 - a0) * i / float(steps))
            pts.extend([cx + rad * math.cos(a), cy + rad * math.sin(a)])

    arc(x1 + r1, y1 + r1, 180, 270, r1)
    arc(x2 - r2, y1 + r2, 270, 360, r2)
    arc(x2 - r3, y2 - r3, 0, 90, r3)
    arc(x1 + r4, y2 - r4, 90, 180, r4)
    return pts


def clamp(v, lo, hi):
    """把数值限制在 [lo, hi] 之间，用于窗口/弹窗位置防越界。"""
    if hi < lo:
        hi = lo
    return max(lo, min(hi, v))


def _safe_cfg(widget, **kw):
    """给控件设属性，窗口已销毁时静默忽略（动画回调常撞上这个）。"""
    try:
        widget.config(**kw)
    except Exception:
        pass


def smoothstep(t):
    """两头慢中间快的缓动（0..1 -> 0..1）。"""
    t = clamp(t, 0.0, 1.0)
    return t * t * (3 - 2 * t)


def animate_value(master, start, end, duration, on_frame, on_done=None,
                  interval=16, ease=None, alive=None):
    """数值动画：按「真实经过的时间」推进，全自终止，在任何电脑上都保持同样时长。

    不用「固定步数 × 固定间隔」那种写法——机器一卡就会被拉成慢动作，
    不同电脑上观感差别很大（这正是之前动画时有时无的原因之一）。
    这里每帧都按 elapsed/duration 算进度，掉帧只是少画几帧，结束时刻不变。
    """
    t0 = time.time()
    dur = max(1.0, float(duration)) / 1000.0   # 入参 duration 是毫秒，time.time() 是秒

    def step():
        try:
            if alive is not None and not alive():
                return
            p = clamp((time.time() - t0) / dur, 0.0, 1.0)
            v = end if p >= 1.0 else start + (end - start) * ((ease(p) if ease else p))
        except Exception:
            return
        try:
            on_frame(v)
        except Exception:
            return
        if p >= 1.0:
            if on_done:
                try:
                    on_done()
                except Exception:
                    pass
            return
        try:
            master.after(interval, step)
        except Exception:
            return
    step()


def bind_repaint_on_resize(cv, painter):
    """绑定 Configure 重绘，但只在尺寸真的变化时才画。
    Tk 在窗口移动时也会发 Configure，而重绘要画标题栏渐变（逐行 create_line）
    加圆角多边形，成本不低——拖动时每个移动事件都整窗重绘就会明显卡顿。
    这里只认尺寸变化，纯移动直接跳过，拖动因此跟手。"""
    state = {"size": None}

    def on_cfg(event):
        key = (event.width, event.height)
        if state["size"] == key:
            return
        state["size"] = key
        # 拖拽缩放期间只改窗口几何，画布重绘留到松手后一次做完。
        # Qt/WPF 的做法一致：拖动中挂起布局，避免每帧 delete('all')+逐行重画。
        try:
            if getattr(cv.winfo_toplevel(), "_resizing", False):
                return
        except Exception:
            pass
        painter()
    cv.bind("<Configure>", on_cfg)
    return on_cfg


def _hsv_to_hex(h, s, v):
    r, g, b = colorsys.hsv_to_rgb((h % 360) / 360.0, s, v)
    return "#%02X%02X%02X" % (int(r * 255 + 0.5), int(g * 255 + 0.5), int(b * 255 + 0.5))


def _hex_hue(hexcol):
    """从 #RRGGBB 反推色相（度）；无效值回退到系统蓝。"""
    try:
        if not isinstance(hexcol, str) or len(hexcol) != 7 or not hexcol.startswith("#"):
            return 219.0
        r, g, b = (int(hexcol[i:i + 2], 16) / 255.0 for i in (1, 3, 5))
        return colorsys.rgb_to_hsv(r, g, b)[0] * 360.0
    except Exception:
        return 219.0


def _white_ratio(hexcol):
    """白字与该色的 WCAG 对比度：(L白+0.05)/(L色+0.05)。"""
    try:
        c = [int(hexcol[i:i + 2], 16) / 255.0 for i in (1, 3, 5)]
        c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
        lum = 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]
        return 1.05 / (lum + 0.05)
    except Exception:
        return 1.0


def _hue_color(h):
    """色相 -> 主题色：固定饱和度，明度从亮到暗挑到白字对比度 >= 3.2:1。
    这样整条色环任意位置都能当标题栏/按钮底色，不会出现白字看不清。"""
    col = _hsv_to_hex(h, 0.72, 0.92)
    for v in (0.92, 0.88, 0.84, 0.80, 0.75, 0.70, 0.64, 0.58):
        col = _hsv_to_hex(h, 0.72, v)
        if _white_ratio(col) >= 3.2:
            break
    return col


# ============ 服务接口层 · GitHub 更新 / Outlook（网络与异常统一在此） ============
def _gh_file(path):
    """从 GitHub API 读仓库文件（带 token，无 raw CDN 缓存）。"""
    import base64
    url = "https://api.github.com/repos/%s/%s/contents/%s" % (
        UPDATE_OWNER, UPDATE_REPO, urllib.parse.quote(path))
    data = json.loads(_http_get(url))
    return base64.b64decode(data["content"])


def _urlopen_cert_fallback(req, timeout):
    """先按系统证书校验；仅证书类错误才降级为不校验重试。

    有些电脑系统证书库不全，或公司网络对 HTTPS 做拦截（自签名证书），
    默认校验会报 certificate verify failed。只有这类错误才降级，普通网络
    错误（超时、DNS、404）照常抛出，不会被掩盖。
    """
    import urllib.request
    import ssl
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except Exception as e:
        msg = str(e).lower()
        cert_issue = isinstance(e, ssl.SSLError) or any(
            k in msg for k in ("certificate", "ssl", "verify", "cert"))
        if not cert_issue:
            raise
        ctx = ssl._create_unverified_context()
        return urllib.request.urlopen(req, timeout=timeout, context=ctx)


def _http_get(url, timeout=12):
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "CNPCIC-Travel-Viewer/%s" % APP_VERSION})
    token_path = os.path.join(DATA_DIR, "update_token.txt")
    if os.path.exists(token_path):
        try:
            token = io.open(token_path, encoding="utf-8").read().strip()
            if token:
                req.add_header("Authorization", "Bearer " + token)
        except Exception:
            pass
    with _urlopen_cert_fallback(req, timeout) as resp:
        return resp.read()


def _badge_probe(pet):
    """后台静默探测 GitHub 版本：结果写回 pet，并同步主界面与设置页两处红点。"""
    import time as _time

    def work():
        # 三态：available(有新版) / latest(已最新) / unknown(网络异常)。
        # 失败时不再误判成"已最新"，也不刷新有效缓存时间，避免缓存期内一直显示错误结论。
        state = "unknown"
        has = False
        try:
            info = json.loads(_gh_file("version.json").decode("utf-8-sig"))
            remote_build = int(info.get("build", 0))
            state = "available" if remote_build > APP_BUILD else "latest"
            has = (state == "available")
        except Exception:
            state = "unknown"
        pet._badge_state = state
        if state != "unknown":
            # 只有成功拿到版本清单才更新缓存；失败时保留上次成功的时间戳与状态。
            pet._badge_ts = _time.time()
            pet._badge_has = has
            try:
                pet._safe_after(0, lambda h=has: pet._set_badge(h))
            except Exception:
                pass
        # unknown 时保留原红点，不做任何刷新（静默探测本就不该打扰用户）。

    threading.Thread(target=work, daemon=True).start()


def _mix(c1, c2, t):
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02X%02X%02X" % tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def apply_theme(cfg):
    """根据配置刷新主题色与字号倍率（设置页改色/字号时实时调用）。"""
    global FONT_SCALE, ICON_SCALE, ACCENT_C, HEADER_A_C, HEADER_B_C
    global HEAD_BTN_C, HEAD_BTN_HOVER_C, HEAD_BTN_BASE_C
    global HEADER_MID_C, TINT_PAGER, TINT_PAGER_HOVER, TINT_FOOT, TINT_FOOT_BD
    try:
        FONT_SCALE = float(cfg.get("font_scale", 1.0))
    except Exception:
        FONT_SCALE = 1.0
    FONT_SCALE = clamp(FONT_SCALE, 0.7, 1.6)
    try:
        ICON_SCALE = float(cfg.get("icon_scale", 1.0))
    except Exception:
        ICON_SCALE = 1.0
    ICON_SCALE = clamp(ICON_SCALE, 0.6, 1.6)
    acc = cfg.get("accent") or ACCENT
    if not isinstance(acc, str) or not re.fullmatch(r"#[0-9A-Fa-f]{6}", acc):
        acc = ACCENT
    ACCENT_C = acc
    HEADER_A_C = acc
    HEADER_B_C = _mix(acc, "#FFFFFF", 0.32)
    HEAD_BTN_C = _mix(acc, "#000000", 0.10)
    HEAD_BTN_HOVER_C = acc
    HEAD_BTN_BASE_C = _mix(acc, "#FFFFFF", 0.28)
    HEADER_MID_C = _mix(HEADER_A_C, HEADER_B_C, 0.5)
    TINT_PAGER = _mix(acc, BG, 0.80)
    TINT_PAGER_HOVER = _mix(acc, BG, 0.66)
    TINT_FOOT = _mix(acc, BG, 0.92)
    TINT_FOOT_BD = _mix(acc, BG, 0.76)


def _safe_alpha(win, v):
    try:
        win.attributes("-alpha", v)
    except Exception:
        pass


def fade_in(win, level=1.0, steps=8, interval=16):
    """淡入动画；level 是最终不透明度。走 Win32 以保住圆角颜色键。

    统一走时间驱动的 animate_value：机器掉帧只是少画几帧，不会把动画拖慢，
    也不会出现固定步数在慢机上「一格一格跳」的观感。
    """
    animate_value(win, 0.0, float(level), steps * interval,
                  lambda v: set_win_alpha(win, v), ease=smoothstep,
                  interval=interval)


def _pop_step(win, x, y, dy, t, level):
    try:
        # 用「尺寸+位置」完整 geometry：只给位置时 Tk 会忽略，导致开场动画不动/被拖回原位
        # 尺寸必须用 RoundWin 维护的「意图尺寸」win.W/win.H，而不是 winfo_width/height：
        # 后者是当前实际渲染值、有延迟——show_day_list 等在动画期间把窗口改高时，
        # 动画帧会把还没刷新的旧高度整条 geometry 重新设置，把新尺寸覆盖回旧值
        # （弹窗被截断的真实元凶，探针实测：w.H=365 但 winfo_height 一直 320）。
        # 位置也读当前意图坐标：fit_to 在 pop_in 之后可能已把窗口挪位/改宽，
        # 若用动画开始时固定的 x/y，会把窗口甩回旧位置导致出屏。
        cx = getattr(win, "_x", x)
        cy = getattr(win, "_y", y)
        win.geometry("%dx%d+%d+%d" % (getattr(win, "W", win.winfo_width()),
                                      getattr(win, "H", win.winfo_height()),
                                      cx, int(cy + dy * (1 - t))))
        # 必须在 geometry 之后再设分层属性：Tk 每次改几何都会重置分层窗口的颜色键，
        # 圆角透明一丢，那圈 MASK 遮罩色就在别的电脑上露成一圈黑边（本机驱动容忍才没显现）。
        set_win_alpha(win, t, level)
    except Exception:
        pass


def pop_in(win, level=1.0, dy=12, steps=7, interval=16):
    """打开动效：轻微上滑 + 淡入（完全自终止，不挂常驻定时器）。
    位置优先用窗口记录的意图坐标 self._x/_y（避免窗口未映射时 winfo_x()=0 把窗口甩到左上角）。"""
    try:
        x = getattr(win, "_x", None)
        y = getattr(win, "_y", None)
        if x is None or y is None:
            try:
                x, y = win.winfo_x(), win.winfo_y()
            except Exception:
                x, y = 0, 0
        set_win_alpha(win, 0.0, level)
        # 用时间驱动的单条动画替代固定步数 after 链：掉帧不会把开场拖成慢动作，
        # 也避免多个 after 帧叠在一起互相抢 geometry。
        animate_value(win, 0.0, 1.0, steps * interval,
                      lambda t: _pop_step(win, x, y, dy, t, level),
                      ease=smoothstep, interval=interval)
    except Exception:
        try:
            set_win_alpha(win, level, level)
        except Exception:
            pass


LWA_COLORKEY, LWA_ALPHA = 0x0001, 0x0002
MASK_COLORREF = 0x030201          # MASK #010203 的 COLORREF（BGR）


def _top_hwnd(win):
    if not ctypes:
        return None
    try:
        h = wt.HWND(win.winfo_id())
        root = ctypes.windll.user32.GetAncestor(h, 2)      # GA_ROOT
        return int(root) if root else int(h.value or 0)
    except Exception:
        return None


def set_win_alpha(win, a, level=1.0):
    """整体不透明度 = a * level。同时保留颜色键（圆角）。
    不用 Tk 的 -alpha，因为它会清掉颜色键。"""
    target = clamp(a * level, 0.0, 1.0)
    if ctypes:
        try:
            hwnd = _top_hwnd(win)
            if hwnd:
                u32 = ctypes.windll.user32
                u32.SetLayeredWindowAttributes.argtypes = [wt.HWND, ctypes.c_uint, ctypes.c_ubyte, ctypes.c_uint]
                u32.SetLayeredWindowAttributes.restype = ctypes.c_bool
                key = MASK_COLORREF if getattr(win, "trans_ok", False) else 0
                flags = (LWA_COLORKEY if getattr(win, "trans_ok", False) else 0) | LWA_ALPHA
                u32.SetLayeredWindowAttributes(wt.HWND(hwnd), key, int(round(target * 255)), flags)
                return
        except Exception:
            pass
    try:
        win.attributes("-alpha", target)
    except Exception:
        pass


def alpha_level(pet):
    """主窗口的透明度设定：半透明 0.94 / 不透明 1.0。"""
    return 0.94 if (pet and pet.cfg.get("translucent", True)) else 1.0


def enable_shadow(hwnd):
    """给无边框分层窗口加系统级柔和投影（CS_DROPSHADOW），呈现 macOS 那种浮窗质感。
    严格容错：任何异常都静默返回，绝不影响主流程。"""
    if not ctypes or not hwnd:
        return
    try:
        u32 = ctypes.windll.user32
        CS_DROPSHADOW = 0x00020000
        GCL_STYLE = -26
        for sfn, gfn, c_t in (("SetClassLongPtrW", "GetClassLongPtrW", ctypes.c_longlong),
                              ("SetClassLongW", "GetClassLongW", ctypes.c_long)):
            sf = getattr(u32, sfn, None)
            gf = getattr(u32, gfn, None)
            if sf is None or gf is None:
                continue
            try:
                sf.argtypes = [wt.HWND, ctypes.c_int, c_t]
                sf.restype = c_t
                gf.argtypes = [wt.HWND, ctypes.c_int]
                gf.restype = c_t
                cur = gf(wt.HWND(hwnd), GCL_STYLE)
                if cur & CS_DROPSHADOW:
                    return
                sf(wt.HWND(hwnd), GCL_STYLE, cur | CS_DROPSHADOW)
                return
            except Exception:
                continue
    except Exception:
        pass


def round_window(hwnd, w, h, r):
    """用 Win32 区域把窗口裁成圆角矩形：毛玻璃开启时这样裁，四角就不会再出现
    「色键透明 + Acrylic」错位产生的小三角，Acrylic 也跟着圆角走。严格容错。

    注意：CreateRoundRectRgn 返回 HRGN（64 位句柄），必须声明 restype 为
    c_void_p，否则默认按 c_int 截断成 32 位，SetWindowRgn 拿到的句柄非法、静默失败，
    圆角区域永远设不上（之前就是这个问题）。

    尺寸说明：本进程已声明 DPI 感知，tk 的 geometry 坐标就是物理像素，px() 已按
    缩放换算好，w/h/r 直接可用，不要再读 GetWindowRect 二次换算——窗口一旦被
    SetWindowRgn 裁成圆角，GetWindowRect 的返回值会跟着变，反复重绘时半径算错、
    CreateRoundRectRgn 返回空区域，整窗被裁没变成一团黑（build 1004 的教训）。"""
    if not ctypes or not hwnd:
        return
    try:
        gdi32 = ctypes.windll.gdi32
        u32 = ctypes.windll.user32
        gdi32.CreateRoundRectRgn.restype = ctypes.c_void_p
        gdi32.CreateRoundRectRgn.argtypes = [ctypes.c_int] * 6
        u32.SetWindowRgn.argtypes = [wt.HWND, ctypes.c_void_p, ctypes.c_int]
        u32.SetWindowRgn.restype = ctypes.c_int
        pw, ph = int(w), int(h)
        pr = int(r)
        # 半径不得超过短边一半，否则 Windows 返回空区域把整个窗口裁没
        pr = max(0, min(pr, min(pw, ph) // 2))
        rgn = gdi32.CreateRoundRectRgn(0, 0, pw, ph, pr * 2, pr * 2)
        u32.SetWindowRgn(wt.HWND(hwnd), rgn, True)
    except Exception:
        pass


# ============================================================ 文件拖放（现代 OLE，跨 32/64 位）
# 老方案 DragAcceptFiles + WM_DROPFILES 不能跨 32/64 位进程投递：
# 若本程序是 32 位、资源管理器是 64 位（或反之），系统直接拒绝，光标变“禁止”。
# 改用 OLE IDropTarget + RegisterDragDrop（走 OLE 封送），不再有此限制，分层窗口也稳。
if ctypes:
    class _GUID(ctypes.Structure):
        _fields_ = [("Data1", ctypes.c_ulong), ("Data2", ctypes.c_ushort),
                    ("Data3", ctypes.c_ushort), ("Data4", ctypes.c_ubyte * 8)]

    _IID_IUnknown = _GUID(0, 0, 0, (ctypes.c_ubyte * 8)(0xC0, 0, 0, 0, 0, 0, 0, 0x46))
    _IID_IDropTarget = _GUID(0x122, 0, 0, (ctypes.c_ubyte * 8)(0xC0, 0, 0, 0, 0, 0, 0, 0x46))

    class _POINTL(ctypes.Structure):
        _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

    class _FORMATETC(ctypes.Structure):
        _fields_ = [("cfFormat", ctypes.c_ushort), ("ptd", ctypes.c_void_p),
                    ("dwAspect", ctypes.c_ulong), ("lindex", ctypes.c_long),
                    ("tymed", ctypes.c_ulong)]

    class _STGMEDIUM(ctypes.Structure):
        _fields_ = [("tymed", ctypes.c_ulong), ("hGlobal", ctypes.c_void_p),
                    ("pUnkForRelease", ctypes.c_void_p)]

    _HRESULT = ctypes.c_long
    _ULONG = ctypes.c_ulong
    _PVOID = ctypes.c_void_p
    _GUIDP = ctypes.POINTER(_GUID)
    _PPVOID = ctypes.POINTER(_PVOID)
    _FMTp = ctypes.POINTER(_FORMATETC)
    _MEDp = ctypes.POINTER(_STGMEDIUM)
    _ULONGp = ctypes.POINTER(_ULONG)

    _QI = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _GUIDP, _PPVOID)
    _AR = ctypes.WINFUNCTYPE(_ULONG, _PVOID)
    _RS = ctypes.WINFUNCTYPE(_ULONG, _PVOID)
    _GD = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp, _MEDp)
    _GDH = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp, _MEDp)
    _QGD = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp)
    _GCF = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp, _FMTp)
    _SD = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp, _MEDp, ctypes.c_int)
    _EF = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _ULONG, _PPVOID)
    _ADV = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _FMTp, _ULONG, _PVOID, ctypes.POINTER(_ULONG))
    _UADV = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _ULONG)
    _EADV = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _PPVOID)

    class _IDataObjectVtbl(ctypes.Structure):
        _fields_ = [
            ("QueryInterface", _QI), ("AddRef", _AR), ("Release", _RS),
            ("GetData", _GD), ("GetDataHere", _GDH), ("QueryGetData", _QGD),
            ("GetCanonicalFormatEtc", _GCF), ("SetData", _SD),
            ("EnumFormatEtc", _EF), ("DAdvise", _ADV), ("DUnadvise", _UADV),
            ("EnumDAdvise", _EADV),
        ]

    class _IDataObject(ctypes.Structure):
        _fields_ = [("lpVtbl", ctypes.POINTER(_IDataObjectVtbl))]

    _DE = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _PVOID, _ULONG, _POINTL, _ULONGp)
    _DO = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _ULONG, _POINTL, _ULONGp)
    _DL = ctypes.WINFUNCTYPE(_HRESULT, _PVOID)
    _DP = ctypes.WINFUNCTYPE(_HRESULT, _PVOID, _PVOID, _ULONG, _POINTL, _ULONGp)

    class _IDT_VTBL(ctypes.Structure):
        _fields_ = [
            ("QueryInterface", _QI), ("AddRef", _AR), ("Release", _RS),
            ("DragEnter", _DE), ("DragOver", _DO), ("DragLeave", _DL), ("Drop", _DP),
        ]

    class _DropTarget(ctypes.Structure):
        _fields_ = [("lpVtbl", ctypes.POINTER(_IDT_VTBL)),
                    ("pyref", ctypes.py_object), ("refcount", ctypes.c_long)]

    def _guid_eq(riid, g):
        r = riid.contents
        d = g.Data4
        return (r.Data1 == g.Data1 and r.Data2 == g.Data2 and r.Data3 == g.Data3 and
                r.Data4[0] == d[0] and r.Data4[1] == d[1] and r.Data4[2] == d[2] and
                r.Data4[3] == d[3] and r.Data4[4] == d[4] and r.Data4[5] == d[5] and
                r.Data4[6] == d[6] and r.Data4[7] == d[7])

    def _dt_qi(This, riid, ppv):
        obj = ctypes.cast(This, ctypes.POINTER(_DropTarget)).contents
        if _guid_eq(riid, _IID_IDropTarget) or _guid_eq(riid, _IID_IUnknown):
            ppv[0] = ctypes.cast(This, _PVOID)
            obj.refcount = obj.refcount + 1
            return 0
        ppv[0] = _PVOID(0)
        return 0x80004002

    def _dt_addref(This):
        obj = ctypes.cast(This, ctypes.POINTER(_DropTarget)).contents
        obj.refcount = obj.refcount + 1
        return obj.refcount

    def _dt_release(This):
        obj = ctypes.cast(This, ctypes.POINTER(_DropTarget)).contents
        obj.refcount = obj.refcount - 1
        return obj.refcount

    def _dt_has_hdrop(pDataObj):
        try:
            fmt = _FORMATETC()
            fmt.cfFormat = 15   # CF_HDROP
            fmt.dwAspect = 1    # DVASPECT_CONTENT
            fmt.lindex = -1
            fmt.tymed = 1       # TYMED_HGLOBAL
            pdo = ctypes.cast(pDataObj, ctypes.POINTER(_IDataObject))
            vt = pdo.contents.lpVtbl.contents
            return vt.QueryGetData(pDataObj, ctypes.byref(fmt)) == 0
        except Exception:
            return False

    def _dt_get_files(pDataObj):
        files = []
        try:
            sh = ctypes.windll.shell32
            sh.DragQueryFileW.argtypes = [wt.HANDLE, ctypes.c_uint, ctypes.c_wchar_p, ctypes.c_uint]
            sh.DragQueryFileW.restype = ctypes.c_uint
            fmt = _FORMATETC()
            fmt.cfFormat = 15
            fmt.dwAspect = 1
            fmt.lindex = -1
            fmt.tymed = 1
            med = _STGMEDIUM()
            pdo = ctypes.cast(pDataObj, ctypes.POINTER(_IDataObject))
            vt = pdo.contents.lpVtbl.contents
            if vt.GetData(pDataObj, ctypes.byref(fmt), ctypes.byref(med)) != 0:
                return files
            hdrop = med.hGlobal
            n = sh.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
            for i in range(n):
                buf = ctypes.create_unicode_buffer(300)
                sh.DragQueryFileW(hdrop, i, buf, 300)
                if buf.value:
                    files.append(buf.value)
            try:
                ole = ctypes.windll.ole32
                ole.ReleaseStgMedium.argtypes = [ctypes.POINTER(_STGMEDIUM)]
                ole.ReleaseStgMedium.restype = None
                ole.ReleaseStgMedium(ctypes.byref(med))
            except Exception:
                pass
        except Exception as e:
            _log("ole get files error: %s" % e)
        return files

    def _dt_dragenter(This, pDataObj, grfKeyState, pt, pdwEffect):
        pdwEffect[0] = 1 if _dt_has_hdrop(pDataObj) else 0
        return 0

    def _dt_dragover(This, grfKeyState, pt, pdwEffect):
        pdwEffect[0] = 1
        return 0

    def _dt_dragleave(This):
        return 0

    def _dt_drop(This, pDataObj, grfKeyState, pt, pdwEffect):
        files = _dt_get_files(pDataObj)
        try:
            obj = ctypes.cast(This, ctypes.POINTER(_DropTarget)).contents
            app = obj.pyref
            if files:
                app._ole_files.extend(files)
        except Exception:
            pass
        pdwEffect[0] = 1 if files else 0
        return 0

    def _register_ole_drop(hwnd, app):
        try:
            ole32 = ctypes.windll.ole32
            ole32.OleInitialize.argtypes = [ctypes.c_void_p]
            ole32.OleInitialize.restype = ctypes.c_long
            try:
                ole32.OleInitialize(None)
            except Exception:
                pass
            obj = _DropTarget()
            obj.pyref = app
            obj.refcount = 1
            vt = _IDT_VTBL()
            vt.QueryInterface = _QI(_dt_qi)
            vt.AddRef = _AR(_dt_addref)
            vt.Release = _RS(_dt_release)
            vt.DragEnter = _DE(_dt_dragenter)
            vt.DragOver = _DO(_dt_dragover)
            vt.DragLeave = _DL(_dt_dragleave)
            vt.Drop = _DP(_dt_drop)
            obj.lpVtbl = ctypes.pointer(vt)
            app._dt_vt = vt
            app._dt_obj = obj
            ole32.RegisterDragDrop.argtypes = [wt.HWND, ctypes.c_void_p]
            ole32.RegisterDragDrop.restype = ctypes.c_long
            hr = ole32.RegisterDragDrop(wt.HWND(hwnd), ctypes.byref(obj))
            _log("dnd OLE RegisterDragDrop hr=0x%X" % (hr & 0xFFFFFFFF))
            return hr == 0
        except Exception as e:
            _log("dnd OLE setup error: %s" % e)
            return False


# ====================== 界面基础组件 · 自绘控件 ======================
class RoundCard(tk.Canvas):
    """圆角卡片，可带悬停描边和点击动作。"""

    def __init__(self, master, radius=10, fill=CARD, outline=BORDER,
                 hover_outline=None, command=None, **kw):
        tk.Canvas.__init__(self, master, highlightthickness=0, bd=0, **kw)
        self.radius = px(radius)
        self.fill = fill
        self.outline = outline
        self._outline = outline
        self.hover_outline = hover_outline
        self.command = command
        self.bind("<Configure>", self._redraw)
        if hover_outline:
            self.bind("<Enter>", lambda e: self._set_outline(self.hover_outline))
            self.bind("<Leave>", lambda e: self._set_outline(self.outline))
        if command:
            self.config(cursor="hand2")
            self.bind("<Button-1>", lambda e: self.command())

    def _set_outline(self, color):
        self._outline = color
        self._redraw()

    def _redraw(self, event=None):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 2 or h < 2:
            return
        # 半径不能超过半高：翻转把卡片压扁成几像素时，圆角多边形会退化成交叉的怪形状，
        # 露出画布底色（白），看着就像卡片闪了一下白
        r = int(min(self.radius, max(0, (h - 2) // 2), max(0, (w - 2) // 2)))
        self.delete("all")
        self.create_polygon(round_polygon(1, 1, w - 1, h - 1, r),
                            fill=self.fill, outline=self._outline, width=1, smooth=1)


def header_gradient_at(y_off):
    """标题栏自上而下的渐变，在距标题栏顶端 y_off 像素处的颜色。"""
    hh = px(HEAD_H)
    t = clamp(y_off / float(hh - 1), 0.0, 1.0) if hh > 1 else 0.0
    return _mix(HEADER_A_C, HEADER_B_C, t)


def _header_surface(h):
    """标题栏按钮的四角底色：按按钮自身高度取「顶端 / 底端」两个渐变色。

    标题栏是渐变背景，而按钮圆角外露出的四个小角只能填纯色——之前整块用同一个
    纯色（哪怕是渐变的中段色），上下两端就会和背景对不上，看起来就是方块的四个角。
    这里让 FlatButton 把四角也画成同样方向的渐变，与背后严丝合缝。
    写成函数（而不是固定颜色）是为了主题色/字号变化时能自动重算。
    """
    hh = px(HEAD_H)
    top_off = max(0, hh // 2 - h // 2)
    bot_off = min(max(0, hh - 1), top_off + max(0, h - 1))
    return (header_gradient_at(top_off), header_gradient_at(bot_off))


class FlatButton(tk.Canvas):
    """无边框圆角按钮。surface = 按钮所在背景色：圆角外露出的四角用该色填充，与背景融为一体（避免方块感）。"""

    def __init__(self, master, text="", command=None, width=64, height=28,
                 bg=ACCENT, fg="#FFFFFF", hover=None, radius=8, font=None,
                 surface=BG, badge=False, icon=None):
        # surface = 按钮所在背景色：圆角外露出的四角用 surface 填充，和背景融为一体
        # （之前用按钮自身色当底色，结果四角也是按钮色 -> 看起来是方块）。
        # surface 可以是「按按钮高度取渐变色」的函数（标题栏按钮用），
        # 构造时必须先解出一个具体颜色——直接把函数交给 bg 会被 Tk 当颜色名解析而报错。
        # 真正的四角底色在 _draw 里按渐变逐行画。
        try:
            sc = surface(height) if callable(surface) else surface
        except Exception:
            sc = BG
        if isinstance(sc, (tuple, list)) and sc:
            sc = sc[0]
        tk.Canvas.__init__(self, master, width=width, height=height,
                           highlightthickness=0, bd=0, bg=sc)
        self.is_button = True
        self.command = command
        self.base = bg
        self.hover = hover or bg
        self.fg = fg
        self.radius = radius
        self.text = text
        self.badge = bool(badge)
        self.font = font or _font(FS["small"])
        self.surface = surface
        self._cur = bg
        # 矢量图标：gear（齿轮）/ min（最小化）/ close（关闭）。悬停走轻量动画。
        self.icon = icon
        self._icon_t = 0.0              # 0=常态 1=悬停末态，动画只推进这一个数
        self._icon_gen = 0              # 动画代次，快速进出时不叠帧
        self.bind("<Configure>", lambda e=None: self._draw())
        self.bind("<Enter>", lambda e=None: self._set(self.hover, True))
        self.bind("<Leave>", lambda e=None: self._set(self.base, False))
        self.bind("<ButtonRelease-1>", self._click)

    def set_colors(self, base, hover=None):
        """实时换底色/悬停色（设置里改主题色时调用）。过渡目标必须是「新色」而非旧色。"""
        self.base = base
        self.hover = hover or base
        self._tween_to(base)

    def set_surface(self, color):
        """改按钮背后背景色（可以是单色，也可以是「按高度取渐变色」的函数）。"""
        self.surface = color
        try:
            self._draw()
        except Exception:
            pass

    def set_text(self, text):
        self.text = text
        try:
            self._draw()
        except Exception:
            pass

    def set_fg(self, color):
        """改文字色（选中标记等）。Canvas.config(fg=) 对这个自绘按钮无效，必须走这里。"""
        self.fg = color
        try:
            self._draw()
        except Exception:
            pass

    def set_badge(self, on):
        """右上角小红点：有新版时点亮，无新版时熄灭。"""
        self.badge = bool(on)
        try:
            self._draw()
        except Exception:
            pass

    def _set(self, color, hovering=None):
        """悬停/离开：颜色过渡 + 图标动画合并为一条时间动画，只推进一个进度值。"""
        target_t = 1.0 if hovering else 0.0
        gen = getattr(self, "_tween_gen", 0) + 1
        self._tween_gen = gen
        start_color = self._cur or color
        start_t = getattr(self, "_icon_t", 0.0)
        def frame(t):
            if getattr(self, "_tween_gen", 0) != gen:
                return
            self._icon_t = start_t + (target_t - start_t) * t
            self._set_color(_mix(start_color, color, t))
        def done():
            if getattr(self, "_tween_gen", 0) == gen:
                self._icon_t = target_t
                self._set_color(color)
        animate_value(self, 0.0, 1.0, 56, frame, on_done=done,
                      ease=smoothstep, interval=14)

    def _tween_to(self, target, steps=4, interval=14):
        """主题色过渡：同一控件只保留最新一条动画，快速划进划出不叠帧。

        animate_value 推进的是数值进度（0→1），颜色字符串必须在帧回调里
        再用 _mix 插值；直接把 "#RRGGBB" 当 start/end 传进去会在数值运算时
        抛异常，导致换主题色后按钮颜色完全不更新。
        """
        gen = getattr(self, "_tween_gen", 0) + 1
        self._tween_gen = gen
        start = self._cur or target
        def frame(t):
            if getattr(self, "_tween_gen", 0) == gen:
                self._set_color(_mix(start, target, t))
        def done():
            if getattr(self, "_tween_gen", 0) == gen:
                self._set_color(target)
        animate_value(self, 0.0, 1.0, steps * interval, frame,
                      on_done=done, ease=smoothstep, interval=interval)

    def _set_color(self, c):
        self._cur = c
        try:
            self._draw()
        except Exception:
            pass

    def _draw_icon(self, w, h):
        """矢量图标：齿轮 / 最小化 / 关闭。t=_icon_t 只做旋转与缩放，每帧轻量重画。"""
        t = getattr(self, "_icon_t", 0.0)
        cx, cy = w // 2.0, h // 2.0
        fg = self.fg
        if self.icon == "gear":
            # 齿轮：外圈 8 齿 + 中心圆孔。悬停顺时针转 30°（旋转动画）。
            r = min(w, h) * 0.30
            rin = r * 0.62
            teeth, step = 8, 2 * math.pi / 8
            ang = t * math.pi / 6
            pts = []
            for i in range(teeth):
                a = ang + i * step
                for da, rr in ((-0.30, rin), (-0.16, r), (0.16, r), (0.30, rin)):
                    pts += [cx + rr * math.cos(a + da), cy + rr * math.sin(a + da)]
            self.create_polygon(pts, fill=fg, outline="")
            hr = r * 0.26
            self.create_oval(cx - hr, cy - hr, cx + hr, cy + hr,
                             fill=self._cur, outline="")
        elif self.icon == "min":
            # 最小化：一条横线；悬停时略微加长（纯几何，不碰布局）。
            half = min(w, h) * (0.20 + 0.05 * t)
            lw = 2
            self.create_line(cx - half, cy, cx + half, cy, fill=fg, width=lw)
        elif self.icon == "close":
            # 关闭：两条线固定相差 90°，整体随悬停进度转满 90°（✕ → ＋ → ✕）。
            # 关键是把两笔当作一个刚体一起旋转，不能各自绕中心改斜率：
            # 原来的写法在末态把两笔转成同一条竖线，中途还会变成 70° 的扁 ✕。
            # 旋转的同时轻微放大（19%→23% 半长），缩放只改两笔长度，不改夹角。
            half = min(w, h) * (0.19 + 0.04 * t)
            ang = math.pi / 4 + t * math.pi / 2
            for a in (ang, ang + math.pi / 2):
                self.create_line(cx - half * math.cos(a), cy - half * math.sin(a),
                                 cx + half * math.cos(a), cy + half * math.sin(a),
                                 fill=fg, width=2)

    def _click(self, event):
        self._set(self.base, False)
        if self.command:
            self.command()

    def _draw(self):
        # 窗口销毁时仍可能收到排队的 Configure 事件，直接取尺寸会抛异常，
        # 所以整体包一层（参数也设成可选，避免无参调用 TypeError）。
        try:
            w, h = self.winfo_width(), self.winfo_height()
            if w < 2 or h < 2:
                return
            # 四角底色：可以是纯色，也可以是「按高度取渐变色」的函数/二元组。
            # 标题栏是渐变背景，四角必须同样按渐变画，否则上下两端对不上会露出方块角。
            sc = self.surface(h) if callable(self.surface) else self.surface
            self.delete("all")
            if isinstance(sc, (tuple, list)) and len(sc) == 2:
                top, bot = sc[0], sc[1]
                try:
                    self.configure(bg=top)
                except Exception:
                    pass
                for y in range(h):
                    self.create_line(0, y, w, y,
                                     fill=_mix(top, bot, y / float(max(1, h - 1))))
            else:
                try:
                    self.configure(bg=sc)
                except Exception:
                    pass
            self.create_polygon(round_polygon(1, 1, w - 1, h - 1, self.radius),
                                fill=self._cur, outline="", smooth=1)
            if self.icon:
                self._draw_icon(w, h)
            else:
                self.create_text(w // 2, h // 2, text=self.text, fill=self.fg, font=self.font)
            if self.badge:
                r = px(5)
                bx, by = w - r - px(3), r + px(2)
                self.create_oval(bx - r, by - r, bx + r, by + r,
                                 fill="#FF4D4F", outline="#FFFFFF", width=1)
        except Exception:
            pass


class Tooltip(object):
    """悬停提示气泡。

    关键：卡片上的 Label 会盖住 canvas 并截获鼠标事件，canvas 自己收不到 Enter，
    所以要把提示共享给 also 里的那些子控件，否则悬停时有时无。
    """

    def __init__(self, widget, text, delay=420, also=()):
        self.widget = widget
        self.text = text
        self.delay = delay
        self._show_id = None
        self._hide_id = None
        self._win = None
        for w in [widget] + list(also):
            try:
                w.bind("<Enter>", self._enter, add="+")
                w.bind("<Leave>", self._leave, add="+")
                w.bind("<ButtonPress>", self._hide_now, add="+")
            except Exception:
                pass

    def _enter(self, event=None):
        self._cancel_hide()
        self._cancel_show()
        if not self.text:
            return
        try:                       # 记住鼠标位置，气泡就跟着鼠标出，不固定在控件下方
            if event is not None:
                self._mx, self._my = event.x_root, event.y_root
        except Exception:
            pass
        self._show_id = self.widget.after(self.delay, self._show)

    def _leave(self, _e=None):
        self._cancel_show()
        self._cancel_hide()
        # 延迟一点再收：在卡片和它上面的文字之间移动时不该闪
        self._hide_id = self.widget.after(260, self._hide)

    def _hide(self):
        self._hide_id = None
        self._hide_win()

    def _hide_now(self, _e=None):
        self._cancel_show()
        self._cancel_hide()
        self._hide_win()

    def _hide_win(self):
        if self._win:
            try:
                self._win.destroy()
            except Exception:
                pass
            self._win = None

    def _cancel_show(self):
        if self._show_id:
            try:
                self.widget.after_cancel(self._show_id)
            except Exception:
                pass
            self._show_id = None

    def _cancel_hide(self):
        if self._hide_id:
            try:
                self.widget.after_cancel(self._hide_id)
            except Exception:
                pass
            self._hide_id = None

    def _show(self):
        self._show_id = None
        if self._win or not self.text:
            return
        w = tk.Toplevel(self.widget)
        self._win = w
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        try:
            w.attributes("-transparentcolor", MASK)
        except Exception:
            pass
        lbl = tk.Label(w, text=self.text, bg="#2A2F36", fg="#F2F4F7",
                       padx=px(10), pady=px(7), font=_font(FS["small"]), justify="left")
        lbl.pack()
        w.update_idletasks()
        mx, my = getattr(self, "_mx", None), getattr(self, "_my", None)
        if mx is None:             # 拿不到鼠标位置时退回控件正下方
            x = self.widget.winfo_rootx() + self.widget.winfo_width() // 2 - w.winfo_width() // 2
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + px(6)
        else:
            x, y = mx + px(14), my + px(18)
        # 别出屏：贴边时往回收
        sw, sh = self.widget.winfo_screenwidth(), self.widget.winfo_screenheight()
        x = clamp(x, px(4), max(px(4), sw - w.winfo_width() - px(8)))
        y = clamp(y, px(4), max(px(4), sh - w.winfo_height() - px(8)))
        w.geometry("+%d+%d" % (x, y))
        # pop_in 优先用 win._x/_y；Toplevel 刚建时 winfo_x() 还是 0，
        # 不写 _x/_y 就会被开场动画甩到屏幕左上角（这正是之前的现象）。
        w._x, w._y = x, y
        pop_in(w, level=1.0, dy=10, steps=5, interval=14)


class ScrollBody(tk.Frame):
    """固定高度、内部可滚动的区域。"""

    def __init__(self, master, width, height, bg=BG, overlay=False):
        tk.Frame.__init__(self, master, width=width, height=height, bg=bg)
        self._sw = width          # 注意：不能叫 _w，那会覆盖 tkinter 的控件路径属性
        self._overlay = overlay   # 覆盖式滚动条：浮在右侧留白上，不挤占内容宽度
        self._pad_bottom = 0      # 滚动域底部额外留白：整体页面用它补偿 BOTTOM_PAD，
                                  # 所有刷新 scrollregion 的地方都必须带上，否则滚轮
                                  # 每次滚动都会把它冲掉，最后一张便签又够不着。
        # 不显示滚动条：滚动仍由全局滚轮分发 / 拖动 / 触屏驱动，滚动条只是视觉
        # 指示，留着没用还占地方。_bar_w 置 0 让内容占满全宽；保留属性与
        # _overlay 语义，兼容按它算宽度/滚动域的旧代码。
        self._bar_w = 0
        iw = width
        cv = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        cv.place(x=0, y=0, width=iw, height=height)
        inner = tk.Frame(cv, bg=bg)
        # inner 必须撑满可视宽度：否则里面的行按内容收缩，长名字会被截断
        self._win_item = cv.create_window(0, 0, anchor="nw", window=inner, width=iw)
        cv.configure(yscrollcommand=lambda *a: None)   # 无滚动条，空回调占位
        # 每"格"滚一行的高度，滚轮才跟手（默认 1 像素/格，滚起来像没动）
        cv.configure(yscrollincrement=px(24))
        def _on_inner_cfg(_e=None):
            # 窗口销毁时仍可能有 Configure 事件在排队，直接 configure 会报错，
            # 所以先判断还在不在，并吞掉异常（改用可选参数，避免无参调用 TypeError）。
            try:
                if cv.winfo_exists():
                    bb = cv.bbox("all")
                    if bb:
                        cv.configure(scrollregion=(bb[0], bb[1], bb[2],
                                                   bb[3] + self._pad_bottom))
            except Exception:
                pass
        inner.bind("<Configure>", _on_inner_cfg)
        self.inner = inner
        self.cv = cv

    def bind_wheel(self, widget=None):
        """兼容旧调用点：滚轮改由 Pet._wheel_global 统一分发。

        以前这里递归给每个后代单独绑 <MouseWheel>，但鼠标停在没绑到的区域
        （模块标题、卡片间隙、Toplevel 上的空白）就没反应；改成全局分发后，
        不管鼠标停在哪个控件上，都沿父链找到所属滚动区，从内到外滚。
        """
        return

    def measure_content(self):
        """遍历内部控件累加真实高度（含 pack pady）。

        inner 是 Canvas 的 window item，直接用 inner.winfo_reqheight() 经常偏小
        （Canvas 还没把 window item 高度同步过来），人多时尤其明显，导致列表被截断、
        滚轮滚不到底。改为逐子控件累加：每个子控件的 winfo_reqheight() 是可靠的，
        pack 的 pady 也一并计入。
        """
        h = 0
        # 先强制完成挂起的 geometry 计算，否则刚 pack 的子控件 winfo_reqheight 可能是默认值
        try:
            self.cv.update_idletasks()
        except Exception:
            pass
        for c in self.inner.winfo_children():
            try:
                h += c.winfo_reqheight()
                p = c.pack_info()
                pad = p.get("pady", 0)
                if isinstance(pad, int):
                    h += pad * 2
                elif isinstance(pad, (list, tuple)):
                    h += pad[0] + pad[1]
            except Exception:
                pass
        if h <= 0:
            try:
                h = self.inner.winfo_reqheight()
            except Exception:
                h = 0
        return h

    def set_width(self, w):
        """窗口宽度变化后同步视口宽度（无滚动条，内容占满全宽）。"""
        self._sw = w
        iw = w
        self.cv.place(x=0, y=0, width=iw, height=self.cv.winfo_height())
        self.cv.itemconfig(self._win_item, width=iw)

    def set_height(self, h):
        """内容变多/变少后重新设定可视高度。"""
        iw = self._sw
        self.config(height=h)
        self.cv.place(x=0, y=0, width=iw, height=h)
        # Canvas 里的 window item（inner）大小更新有延迟，<Configure> 事件里取 bbox
        # 经常还是旧的值，导致 scrollregion 偏小、滚动条出不来。这里强制先完成布局、
        # 再用 bbox("all") 把滚动域撑到真实内容高度。
        try:
            self.cv.update_idletasks()
            bbox = self.cv.bbox("all")
            if bbox:
                self.cv.configure(scrollregion=(bbox[0], bbox[1], bbox[2],
                                                bbox[3] + self._pad_bottom))
        except Exception:
            pass

    def _wheel(self, event):
        try:
            d = getattr(event, "delta", 0) or 0
            if not d:
                return
            notches = d / 120.0            # Windows 一格通常 120，快滚时是 240/360
            if -1 < notches < 1:           # 有些设备 delta 很小，至少滚一格
                notches = 1.0 if d > 0 else -1.0
            self.cv.yview_scroll(int(-notches), "units")
        except Exception:
            pass

    @staticmethod
    def _scroll_one(sc, n):
        """让单个滚动区滚动一格；已到头返回 False。滚前刷新 scrollregion。"""
        cv = sc.cv
        try:
            try:
                bb = cv.bbox("all")
                if bb:
                    cv.configure(scrollregion=(bb[0], bb[1], bb[2],
                                               bb[3] + sc._pad_bottom))
            except Exception:
                pass
            top, bot = cv.yview()
            if n > 0 and bot >= 0.9995:     # 已到底
                return False
            if n < 0 and top <= 0.0005:     # 已到顶
                return False
            cv.yview_scroll(n, "units")
            return True
        except Exception:
            return False

    @staticmethod
    def dispatch_wheel(widget, delta, fallback=None):
        """从鼠标所在的控件往上找滚动区，从内到外滚，返回是否滚动过。

        - 鼠标停在便签/倒计时的小列表里 -> 滚小列表；小列表到底后接着滚整页。
        - 鼠标停在页面别处 -> 滚整页。
        - fallback（整体页面 body_view）保证无盲区：标题栏、搜索框、卡片固定区
          这些不在滚动视口里的控件 master 链上没有 ScrollBody，找不到链时回退滚
          整页；链条上的滚动区都到头了也交给它接住，不会"滚不动/滚不到底"。
        """
        try:
            d = delta or 0
            if not d:
                return False
            notches = d / 120.0
            if -1 < notches < 1:
                notches = 1.0 if d > 0 else -1.0
            n = int(-notches) or (-1 if d < 0 else 1)
            # 只认还在主窗口控件树里的祖先，避免误滚别的 Toplevel/弹窗
            chain = []
            w = widget
            while w is not None:
                if isinstance(w, ScrollBody) and w not in chain:
                    chain.append(w)
                try:
                    w = w.master
                except Exception:
                    break
            # 整体页面作为链条最后一环：内容区控件的 master 链本来就含 body_view，
            # 这里追加会被去重；标题栏/搜索框/装饰 Canvas 等固定区控件 master 链里
            # 没有任何滚动区（chain 空），靠它兜底——这就是之前「滚不动」的盲区。
            if fallback is not None and fallback not in chain:
                chain.append(fallback)
            if not chain:
                return False
            # 列表优先：只滚最内层还能滚的那一层，滚到头才把这一次滚轮传给外层，
            # 最后传给整体页面，保证能滚到底。不把多层一起滚，避免列表没看完页面
            # 就跑掉。scrollregion 滞后、到底浮点误判都在 _scroll_one 里处理。
            for sc in chain:
                if ScrollBody._scroll_one(sc, n):
                    return True
            return False
        except Exception:
            return False


class RoundWin(object):
    """圆角窗口通用绘制：白色圆角底 + 渐变标题栏 + 标题 + 关闭按钮 + 白色内容区。

    注意：Toplevel 上全覆盖的透明 Frame 会把 colorkey 区域直接透到桌面，
    所以内容区一律用真实白底，圆角只由 canvas 绘制。
    """

    def _init_win(self, w, h, title, pos=None, close_cmd=None):
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.trans_ok = False
        try:
            self.attributes("-transparentcolor", MASK)
            self.trans_ok = True
        except Exception:
            pass
        self.bgt = MASK if self.trans_ok else BG
        self.configure(bg=self.bgt)
        self.resizable(False, False)
        self.W, self.H = w, h
        self.M = SHADOW              # 四周留白（投影用）
        self.title_text = title
        self.close_cmd = close_cmd or self.destroy
        if pos is None:
            # 首次运行没有记忆位置时，默认落在屏幕右上角（不挡主工作区），而不是左上角
            pos = (max(0, self.winfo_screenwidth() - w - px(40)), px(40))
        self._x, self._y = pos     # 意图坐标：拖动/重绘/动画都以此为准，避免被 winfo_x()=0 误导
        self.geometry("%dx%d+%d+%d" % (w, h, pos[0], pos[1]))

        self.cv = tk.Canvas(self, bg=self.bgt, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)
        self._close_btn = FlatButton(self.cv, "✕", command=self.close_cmd,
                                     width=px(28), height=px(26), bg=HEAD_BTN_C,
                                     hover=RED, radius=px(13), surface=_header_surface,
                                     font=_font(FS["body"]))
        self._init_extra()          # 子类在这里建标题栏上的其它按钮（此时 cv 已就绪）
        self._paint()
        bind_repaint_on_resize(self.cv, self._paint)   # 只在尺寸变化时重绘（拖动不卡）
        # 不再加系统投影（CS_DROPSHADOW）：它按窗口的**方形**边界绘制，
        # 圆角处对不上，而且窗口高度一变（翻页/搜索）投影大小就跟着变，很不一致。
        # 要做跟随圆角的柔边投影必须用逐像素 alpha（分层窗口重绘），代价太大，先不做。

        top = px(HEAD_H) - 1
        self.body = tk.Frame(self, bg=BG)
        self.body.place(x=self.M, y=top + self.M, width=w - 2 * self.M,
                        height=h - top - 2 * self.M - BOTTOM_PAD)

    def _init_extra(self):
        """子类创建标题栏额外控件的钩子（只在初始化时调用一次）。"""
        pass

    def _paint_extra(self):
        """子类在标题栏上补充按钮等（每次重绘都会调用）。"""
        pass

    def _apply_alpha(self):
        """把分层属性补回来：Tk 在窗口映射/几何变化时会用自己记录的值
        覆盖 SetLayeredWindowAttributes，颜色键（圆角透明）一旦丢失四角就发黑。"""
        set_win_alpha(self, 1.0, alpha_level(getattr(self, "pet", self)))

    def _paint(self):
        w, h = self.W, self.H
        M = self.M
        self.cv.delete("all")
        r = px(15)
        # 面板底色。
        # 注意：这里**不能用 smooth=1**——样条会把整条边往里收约 1px，左右两侧就露出
        # 没画到的透明边，看着像两条白线。改成画到窗口外 1px、半径 +1，保证铺满整个窗口。
        # （也试过用 SetWindowRgn 把窗口裁成圆角来兜底，但"分层窗口 + 颜色键 + 区域"
        #  三者叠加时底部会渲染出黑框，所以放弃区域方案，改为让内容不越界。）
        self.cv.create_polygon(round_polygon(M - 1, M - 1, w - M + 1, h - M + 1, r + 1),
                               fill=BG, outline="")

        hh = px(HEAD_H)
        # 面板实际边界（画到窗口外 1px、半径 +1），标题栏要按同一套参数来
        R = r + 1
        x0, x1, y0 = M - 1, w - M + 1, M - 1
        # ① 渐变整条铺满（左右不再内缩，否则露出底下的白色面板 = 那圈白边）
        for y in range(hh):
            col = _mix(HEADER_A_C, HEADER_B_C, y / float(max(1, hh - 1)))
            self.cv.create_line(x0, M + y, x1, M + y, fill=col)
        # ② 再把两个上角"圆角之外"的那一块填回透明色。
        #    光靠逐行算弧线内缩做不到严丝合缝——圆弧处每一行都要跳一大截，
        #    行与行之间会漏出一条条白色月牙（就是角上残留的那点白边）。
        #    改成先铺满、再用透明色把角外的部分整块抠掉，边界就是精确的圆弧。
        steps = 28
        for sx, cx in ((1, x0 + R), (-1, x1 - R)):
            edge = x0 if sx > 0 else x1
            pts = [edge, y0, cx, y0]
            a0, a1 = (270, 180) if sx > 0 else (270, 360)
            for i in range(steps + 1):
                a = math.radians(a0 + (a1 - a0) * i / float(steps))
                pts.extend([cx + R * math.cos(a), y0 + R + R * math.sin(a)])
            # 不用 smooth=1：样条会把边往里收，反而留下一条渐变色的毛边
            self.cv.create_polygon(pts, fill=MASK, outline="")
        self.cv.create_text(M + px(16), M + hh // 2, text=self.title_text, anchor="w",
                            fill="#FFFFFF", font=_font(FS["title"], "bold"))
        self.cv.create_window(w - M - px(24), M + hh // 2, window=self._close_btn)
        self._paint_extra()
        self._apply_alpha()


_ALL_SPINS = []          # 所有 ThemeSpin 实例，供主题色变化统一重绘


class ThemeSpin(tk.Frame):
    """自绘数字微调框：数值 Entry + 主题色上下箭头按钮。

    原生 tk.Spinbox 的箭头是系统色、无法改成主题色，这里自己画。
    对外保留 Spinbox 常用接口：get / delete / insert / config(command=) / bind / pack。
    """

    def __init__(self, master, from_=0, to=99, increment=1, width=3,
                 format=None, font=None, bg=None, fg=None, command=None):
        tk.Frame.__init__(self, master, bg=bg or BG, bd=0)
        self._lo, self._hi, self._inc = from_, to, increment
        self._fmt = format
        self._cmd = command
        self._font = font or _font(FS["head"])
        bg = bg or BG
        fg = fg or TEXT
        self.var = tk.StringVar()
        self.ent = tk.Entry(self, textvariable=self.var, width=width, font=self._font,
                            bg=bg, fg=fg, bd=1, relief="flat", justify="center",
                            highlightthickness=0, insertbackground=ACCENT_C)
        self.ent.pack(side="left", fill="y")
        self.ent._no_drag = True
        self.arrows = tk.Canvas(self, width=px(14), height=px(24), bg=bg,
                                highlightthickness=0, bd=0)
        # 固定高度、不随 Entry 拉伸：否则两个微调框实际渲染高度不同，
        # 上下三角画出来一大一小，看起来不对称
        self.arrows.pack(side="left", padx=(px(2), 0))
        self.arrows._no_drag = True
        self.arrows.bind("<Button-1>", self._on_click)
        # 字号调大后 Entry 会变高，箭头要跟着重新居中；Configure 只在尺寸变化时触发
        bind_repaint_on_resize(self.arrows, self._draw)
        self.ent.bind("<Up>", lambda e: self._step(1))
        self.ent.bind("<Down>", lambda e: self._step(-1))
        _ALL_SPINS.append(self)
        self.bind("<Destroy>", lambda e: _ALL_SPINS.remove(self) if self in _ALL_SPINS else None)
        self._draw()

    def _arrow_h(self):
        """箭头区高度用固定设计值，不用渲染态 winfo_height：
        两个微调框若字体/宽度不同会渲染出不同高度，导致三角一大一小不对称。"""
        return px(24)

    def _draw(self):
        c = self.arrows
        c.delete("all")
        h = self._arrow_h()
        cy = h / 2.0         # 浮点中线：整数除法在缩放系数非整数时会让上半区少 0.5px
        cx = px(7)
        halfw = px(4)        # 三角半宽（上下共用，保证一样大）
        tri_h = px(5)        # 三角高（上下共用）
        gap = px(1)          # 两三角之间的空隙
        col = ACCENT_C
        # 同一个函数按 ±1 镜像生成，尺寸参数完全相同，上/下三角严格等大对称
        def poly(sign):
            base = cy + sign * gap
            tip = cy + sign * (gap + tri_h)
            return (cx - halfw, base, cx + halfw, base, cx, tip)
        c.create_polygon(poly(-1), fill=col, outline="")
        c.create_polygon(poly(1), fill=col, outline="")

    def _on_click(self, ev):
        mid = self._arrow_h() // 2
        self._step(1 if ev.y < mid else -1)
        return "break"

    def _step(self, d):
        try:
            v = int(float(self.var.get())) + d * self._inc
            v = max(self._lo, min(self._hi, v))
        except Exception:
            v = self._lo
        self.var.set(("%02.0f" % v) if self._fmt else str(v))
        if self._cmd:
            try:
                self._cmd()
            except Exception:
                pass

    def get(self):
        return self.var.get()

    def delete(self, start, end):
        self.var.set("")

    def insert(self, index, value):
        self.var.set(str(value))

    def config(self, **kw):
        if "command" in kw:
            self._cmd = kw.pop("command")
        if kw:
            self.ent.config(**kw)

    def bind(self, seq, func, add=None):
        if add:
            self.ent.bind(seq, func, add=add)
        else:
            self.ent.bind(seq, func)


class Popup(tk.Toplevel, RoundWin):
    _is_popup = True      # 标记：主窗口的拖拽逻辑会移动带这个标记的窗口

    def __init__(self, master, title, w, h, on_close=None):
        tk.Toplevel.__init__(self, master)
        self.pet = master
        self.on_close = on_close
        # 尺寸记忆必须按窗口标题分开：所有二级窗都是 Popup 类，
        # 旧版统一用类名当 key，导致拖过一次「人员详情」后，功能菜单、提醒窗
        # 全都继承同一个尺寸，才出现大片空白。旧的类名 key 不再读取。
        self.size_key = "Popup:" + str(title)
        sz = (master.cfg.get("popup_sizes") or {}).get(self.size_key)
        if sz and len(sz) == 2:
            w, h = int(sz[0]), int(sz[1])
        self._init_win(w, h, title, pos=self._popup_pos(master, w, h), close_cmd=self.close)
        self.bind("<Escape>", lambda e: self.close())
        pop_in(self, level=alpha_level(self.pet))

    @staticmethod
    def _popup_pos(master, w, h):
        """默认贴在主窗口旁边（先左后右），两侧都放不下时选遮挡更少的一侧。"""
        sw, sh = master.winfo_screenwidth(), master.winfo_screenheight()
        mx, my = master.winfo_x(), master.winfo_y()
        mw = getattr(master, "W", master.winfo_width())
        mh = getattr(master, "H", master.winfo_height())
        gap = px(10)
        left = mx - w - gap
        right = mx + mw + gap
        y = clamp(my + (mh - h) // 2, px(18), max(px(18), sh - h - px(18)))
        if left >= 4:
            x = left
        elif right + w <= sw - 4:
            x = right
        else:
            # 两侧都不够：夹紧后比较与主窗口的重叠面积，选遮挡小的一边。
            xl = clamp(left, 4, max(4, sw - w - 4))
            xr = clamp(right, 4, max(4, sw - w - 4))
            def overlap(x0):
                ow = max(0, min(x0 + w, mx + mw) - max(x0, mx))
                oh = max(0, min(y + h, my + mh) - max(y, my))
                return ow * oh
            x = xl if overlap(xl) <= overlap(xr) else xr
        return x, clamp(y, 0, max(0, sh - h - 8))

    def fit_to(self, body_h=None, max_ratio=0.82, min_h=None, fit_w=False, pad=None,
               shrink=False, bottom_pad=None):
        """按正文实际尺寸调整弹窗，让内容尽量不用滚动、也不会挤到一块。

        body_h 省略时在 update 之后再测正文真实高度：窗口刚创建时
        winfo_reqheight() 往往还是 0，提前求值会把按钮挤出可视区。
        fit_w=True 时同时按正文宽度撑开窗口（字号调大后尤其重要），
        并限制在屏幕范围内；位置也重新 clamp，避免撑大后跑出屏幕。
        pad 控制正文下方留白（默认 52px），内容少的小窗可传更小值收紧。
        bottom_pad 控制 body 本身底部预留（默认 BOTTOM_PAD）：pad 收得很小时
        同步减小它，避免把最后一行按钮裁掉。
        shrink=True 时宽度随内容一起收回去（默认只撑大不缩小）。
        """
        self.update_idletasks()
        if body_h is None:
            body_h = self.body.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        max_h = int(sh * max_ratio)
        lo = px(220) if min_h is None else min_h
        tail = px(52) if pad is None else pad
        h = int(clamp(px(HEAD_H) + body_h + tail + 2 * self.M, lo, max_h))
        w = self.W
        if fit_w:
            need_w = self.body.winfo_reqwidth() + 2 * self.M + px(16)
            want_w = need_w if shrink else max(self.W, need_w)
            w = int(clamp(want_w, px(200), sw - px(16)))
        # 用户手动拖大过的尺寸作为下限保留：内容再多也放得下，又不会被自动收回
        h = int(clamp(max(h, int(getattr(self, "_user_h", 0) or 0)), lo, max_h))
        w = int(clamp(max(w, int(getattr(self, "_user_w", 0) or 0)), px(200), sw - px(16)))
        # 用意图坐标，不用 winfo_x/y：弹窗还没映射时 winfo_x() 可能是 0，
        # 一调 fit_to 就会被夹到屏幕左上角，丢掉「贴在主窗旁边」的初始位置。
        x = getattr(self, "_x", None)
        y = getattr(self, "_y", None)
        if x is None:
            x = self.winfo_x()
        if y is None:
            y = self.winfo_y()
        x = clamp(int(x), 4, max(4, sw - w - 4))
        y = clamp(int(y), 0, max(0, sh - h - 8))
        self.geometry("%dx%d+%d+%d" % (w, h, x, y))
        self.W, self.H = w, h
        self._x, self._y = x, y      # 同步意图坐标：pop_in 动画帧按它定位，否则会把窗口挪回旧位置
        top = px(HEAD_H) - 1
        bp = BOTTOM_PAD if bottom_pad is None else bottom_pad
        self.body.place(x=self.M, y=top + self.M, width=w - 2 * self.M,
                        height=h - top - 2 * self.M - bp)
        self._paint()

    def close(self):
        if self.on_close:
            self.on_close()
        self.destroy()


# ============================================================ 主窗口
# ======================== 界面业务窗口 · 设置 ========================
class SettingsWin(tk.Toplevel, RoundWin):
    """从齿轮菜单「更多设置」打开的二级窗口（所有可调项集中在这里）。"""

    def __init__(self, pet):
        tk.Toplevel.__init__(self, pet)
        self.pet = pet
        self._is_popup = True          # 纳入主窗口拖拽体系，使其可被拖动/缩放
        w, h = px(330), px(478)
        sz = (pet.cfg.get("popup_sizes") or {}).get(self.__class__.__name__)
        if sz and len(sz) == 2:
            w, h = int(sz[0]), int(sz[1])
        x = clamp(pet.winfo_x() + px(24), 0, max(0, pet.winfo_screenwidth() - w - 4))
        y = clamp(pet.winfo_y() + px(10), 0, max(0, pet.winfo_screenheight() - h - 4))
        self._init_win(w, h, "更多设置", pos=(x, y), close_cmd=self.destroy)
        self._build()
        pop_in(self, level=alpha_level(pet))
        self.after(120, self._silent_badge_check)

    def _build(self):
        pet = self.pet
        body = self.body
        pad = px(16)

        def row():
            f = tk.Frame(body, bg=BG)
            f.pack(fill="x", padx=pad, pady=(px(9), 0))
            return f

        # 字体大小
        r = row()
        tk.Label(r, text="字体大小", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        val = tk.DoubleVar(value=float(pet.cfg.get("font_scale", 1.0)))

        def on_font(v):
            pet.cfg["font_scale"] = round(float(v), 2)
            pet.apply_settings_live()
        sc = tk.Scale(r, from_=0.7, to=1.6, resolution=0.05, orient="horizontal",
                      length=px(140), variable=val, showvalue=0, bg=BG, fg=SUB,
                      troughcolor=CARD, activebackground=ACCENT_C, command=on_font)
        sc.pack(side="right")

        # 图标大小（与字号独立；布局间距按两者实际尺寸自动让开）
        r = row()
        tk.Label(r, text="图标大小", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        ival = tk.DoubleVar(value=float(pet.cfg.get("icon_scale", 1.0)))

        def on_icon(v):
            pet.cfg["icon_scale"] = round(float(v), 2)
            pet.apply_settings_live()
        isc = tk.Scale(r, from_=0.6, to=1.6, resolution=0.05, orient="horizontal",
                       length=px(140), variable=ival, showvalue=0, bg=BG, fg=SUB,
                       troughcolor=CARD, activebackground=ACCENT_C, command=on_icon)
        isc.pack(side="right")

        # 自动刷新间隔
        r = row()
        tk.Label(r, text="自动刷新间隔", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        hmap = {0: "关闭", 6: "6小时", 12: "12小时", 24: "24小时"}
        hinv = {v: k for k, v in hmap.items()}
        hvar = tk.StringVar(value=hmap.get(int(pet.cfg.get("auto_refresh_hours", 12)), "12小时"))

        def on_hours(sel):
            pet.cfg["auto_refresh_hours"] = hinv.get(sel, 12)
            pet.save_cfg()
            pet._schedule_auto_refresh()
            pet._schedule_badge_refresh()   # 版本探测间隔与之一致，改完立即生效
        om = tk.OptionMenu(r, hvar, *list(hmap.values()), command=on_hours)
        om.config(bg=BG, fg=TEXT, font=_font(FS["small"]), relief="flat",
                  highlightthickness=0, bd=0, activebackground=CARD)
        om["menu"].config(bg=BG, fg=TEXT, font=_font(FS["small"]))
        om.pack(side="right")

        # 主题色：HSV 色相环无级滑动条（整条色域任选，自动保证白字可读）
        r = row()
        tk.Label(r, text="主题色", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        hbar = tk.Canvas(r, width=px(178), height=px(24), bg=BG,
                         highlightthickness=0, bd=0)
        hbar.pack(side="right")
        hbar._no_drag = True          # 滑块拖动时不要带着整个窗口跑
        self._hue_bar = hbar
        self._hue_w = px(178)

        def draw_hue_bar(cur_h):
            hbar.delete("all")
            for x in range(self._hue_w):
                col = _hue_color(x * 360.0 / max(1, self._hue_w - 1))
                hbar.create_line(x, 3, x, px(21), fill=col)
            cx = clamp(int(cur_h / 360.0 * self._hue_w), 3, self._hue_w - 3)
            # 滑块加宽成小圆角把手，便于按住拖动
            hbar.create_rectangle(cx - px(5), 0, cx + px(5), px(24),
                                  fill="#FFFFFF", outline="#FFFFFF")
            hbar.create_line(cx - px(2), 2, cx - px(2), px(22), fill="#1B1F24", width=1)
            hbar.create_line(cx + px(2), 2, cx + px(2), px(22), fill="#1B1F24", width=1)

        def on_hue(event):
            h = clamp(float(event.x), 0, self._hue_w - 1) * 360.0 / max(1, self._hue_w - 1)
            pet.cfg["accent"] = _hue_color(h)
            pet.apply_settings_live()
            pet.save_cfg()
            draw_hue_bar(h)
            return "break"      # 阻断冒泡：不要穿透触发下层/全局拖拽

        hbar.bind("<Button-1>", on_hue)
        hbar.bind("<B1-Motion>", on_hue)
        draw_hue_bar(_hex_hue(pet.cfg.get("accent")))

        # 始终置顶
        r = row()
        tk.Label(r, text="始终置顶", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        tv = tk.BooleanVar(value=bool(pet.cfg.get("always_top", True)))

        def on_top():
            pet.cfg["always_top"] = bool(tv.get())
            pet._apply_always_top()
            pet.save_cfg()
        tk.Checkbutton(r, variable=tv, command=on_top, bg=BG, activebackground=BG,
                       selectcolor=ACCENT_C, relief="flat", highlightthickness=0).pack(side="right")

        # 开机自启动
        r = row()
        tk.Label(r, text="开机自启动", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        av = tk.BooleanVar(value=bool(pet.cfg.get("auto_start", False)))

        def on_auto():
            pet.cfg["auto_start"] = bool(av.get())
            pet._set_autostart(bool(av.get()))
            pet.save_cfg()
        tk.Checkbutton(r, variable=av, command=on_auto, bg=BG, activebackground=BG,
                       selectcolor=ACCENT_C, relief="flat", highlightthickness=0).pack(side="right")

        # 不在岗阈值
        r = row()
        tk.Label(r, text="不在岗阈值(天)", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        thr = ThemeSpin(r, from_=30, to=120, increment=5, width=5, bg=CARD, fg=TEXT,
                        font=_font(FS["small"]))

        def on_thr():
            try:
                pet.cfg["abnormal_leave_days"] = int(float(thr.get()))
            except Exception:
                return
            pet.abnormal_days = pet.cfg["abnormal_leave_days"]
            pet.save_cfg()
            pet._render()
        thr.delete(0, "end")
        thr.insert(0, str(int(pet.cfg.get("abnormal_leave_days", 60))))
        thr.config(command=on_thr)
        thr.bind("<Return>", lambda e: on_thr())
        thr.bind("<FocusOut>", lambda e: on_thr())
        thr.pack(side="right")

        # v6 数据过期提醒阈值（0=关闭本项；基本格式校验不可关闭）
        r = row()
        tk.Label(r, text="数据过期提醒(天)", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        stale = ThemeSpin(r, from_=0, to=60, increment=1, width=5, bg=CARD, fg=TEXT,
                          font=_font(FS["small"]))

        def on_stale():
            try:
                pet.cfg["anomaly_stale_days"] = max(0, int(float(stale.get())))
            except Exception:
                return
            pet.save_cfg()
            try:
                if getattr(pet.data, "people", None):
                    pet._run_data_checks(pet.data)
                    pet._update_check_badge()
            except Exception:
                pass
        stale.delete(0, "end")
        stale.insert(0, str(int(pet.cfg.get("anomaly_stale_days", 7))))
        stale.config(command=on_stale)
        stale.bind("<Return>", lambda e: on_stale())
        stale.bind("<FocusOut>", lambda e: on_stale())
        stale.pack(side="right")

        # v6 版本对比开关（关闭后仍可正常加载和查询）
        r = row()
        tk.Label(r, text="出行计划版本对比", bg=BG, fg=TEXT, font=_font(FS["head"]), anchor="w").pack(side="left")
        dv = tk.IntVar(value=1 if pet.cfg.get("travel_diff_enabled", True) else 0)

        def on_diff():
            pet.cfg["travel_diff_enabled"] = bool(dv.get())
            pet.save_cfg()
        tk.Checkbutton(r, variable=dv, command=on_diff, bg=BG, activebackground=BG,
                       selectcolor=ACCENT_C, relief="flat", highlightthickness=0).pack(side="right")

        # 底部：检查更新（次按钮） / 完成（主按钮），同一行平行
        rb = tk.Frame(body, bg=BG)
        rb.pack(fill="x", padx=pad, pady=(px(16), px(6)))
        self._update_btn = FlatButton(rb, "检查更新", command=self._check_update,
                   width=px(120), height=px(30),
                   bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.74),
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["head"]))
        self._update_btn.pack(side="left")
        FlatButton(rb, "完成", command=self.destroy, width=px(120), height=px(30),
                   bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15), radius=px(8),
                   surface=BG, font=_font(FS["head"])).pack(side="right")

    def _safe_after(self, delay, cb):
        """后台线程回调 UI：窗口已关/主循环退出时静默丢弃。"""
        try:
            self.after(delay, cb)
        except Exception:
            pass

    def _set_update_badge(self, on=True):
        """只更新设置页「检查更新」按钮上的红点。"""
        try:
            self._update_btn.set_badge(on)
        except Exception:
            pass

    def _set_badge(self, on=True):
        """两处红点同步：更多设置页按钮 + 主界面标题栏齿轮按钮。"""
        self._set_update_badge(on)
        self.pet._set_badge(on)

    def _silent_badge_check(self):
        """打开设置页时静默探测：间隔内复用缓存，否则请求一次；失败静默。
        间隔与自动刷新一致；自动刷新关闭时按 5 分钟缓存兜底，避免频繁请求。"""
        pet = self.pet
        import time as _time
        gap = pet._badge_interval_ms() / 1000.0 or 300
        if getattr(pet, "_badge_ts", 0) and _time.time() - pet._badge_ts < gap:
            self._safe_after(0, lambda: self._set_badge(bool(getattr(pet, "_badge_has", False))))
            return
        _badge_probe(pet)

    def _check_update(self):
        """后台检查 GitHub 上的最新版本；有新版则下载替换，重启生效。"""
        if getattr(self, "_updating", False):
            return
        self._updating = True
        self.pet._toast("正在检查更新…")

        def work():
            try:
                info = json.loads(_gh_file("version.json").decode("utf-8-sig"))
                remote = int(info.get("build", 0))
                if remote <= APP_BUILD:
                    self._safe_after(0, lambda: self._set_badge(False))
                    released = (str(info.get("date") or info.get("updated") or "")
                                .strip()[:32])
                    msg = "已是最新版本 %s" % APP_VERSION
                    if released:
                        msg += "（%s更新）" % released
                    self._safe_after(0, lambda m=msg: self.pet._toast(m))
                    return
                self._safe_after(0, lambda: self._set_badge(True))
                raw = _gh_file(UPDATE_SCRIPT_NAME)
                text = raw.decode("utf-8-sig").replace("\r\n", "\n")
                if "APP_BUILD" not in text or len(text) < 100000:
                    raise ValueError("下载内容不像完整脚本，已放弃")
                # 完整性加固：① 下载脚本里的 APP_BUILD 必须与 version.json 声明一致，
                # 防止拿到旧版/被替换的文件；② 语法编译检查，防止残缺脚本替换掉能用的程序。
                import re as _re
                mm = _re.search(r"^\s*APP_BUILD\s*=\s*(\d+)", text, _re.M)
                if not mm:
                    raise ValueError("下载脚本缺少 APP_BUILD，已放弃")
                got_build = int(mm.group(1))
                if got_build != remote:
                    raise ValueError("下载脚本构建号(%d)与版本清单(%d)不一致，已放弃"
                                     % (got_build, remote))
                try:
                    compile(text, UPDATE_SCRIPT_NAME, "exec")
                except SyntaxError as se:
                    raise ValueError("下载脚本语法检查失败（第%s行），已放弃" % se.lineno)
                self._safe_after(0, lambda t=text, i=info: self._apply_update(t, i))
            except Exception as e:
                self._safe_after(0, lambda e=e: self.pet._toast("检查更新失败：%s" % e))
            finally:
                self._updating = False

        threading.Thread(target=work, daemon=True).start()

    def _apply_update(self, text, info):
        target = os.path.abspath(__file__)
        tmp = target + ".new"
        bak = target + ".bak"
        # 替换前先备份当前可用版本：万一新文件有问题，可手动把 .bak 改回来。
        backup_ok = False
        try:
            if os.path.exists(target):
                with io.open(target, "rb") as src, io.open(bak, "wb") as dst:
                    dst.write(src.read())
                backup_ok = True
        except Exception:
            backup_ok = False
        try:
            with io.open(tmp, "w", encoding="utf-8", newline="\r\n") as f:
                f.write(text)
            # 再校验一次落盘文件：确认写完整、语法仍正确，才替换正在运行的程序。
            with io.open(tmp, encoding="utf-8") as f:
                written = f.read()
            compile(written, UPDATE_SCRIPT_NAME, "exec")
            os.replace(tmp, target)
            self.pet._toast("已更新到 %s，请重启悬浮窗生效（旧版备份在 %s）" %
                            (info.get("version") or ("build %s" % info.get("build")),
                             os.path.basename(bak) if backup_ok else "未生成"))
        except Exception as e:
            # 替换失败：清理残留临时文件；若备份成功，原程序从未被改动，无需回滚。
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
            self.pet._toast("下载成功但替换失败（%s），原程序未改动%s" %
                            (e, "；旧版备份在 %s" % os.path.basename(bak) if backup_ok else ""))

    def destroy(self):
        try:
            self.pet._settings_win = None
        except Exception:
            pass
        try:
            tk.Toplevel.destroy(self)
        except Exception:
            pass


# 边缘/角落拖拽缩放：热区宽度与各方向光标
RESIZE_EDGE = 7
CURSORS = {"nw": "size_nw_se", "se": "size_nw_se",
           "ne": "size_ne_sw", "sw": "size_ne_sw",
           "w": "size_ew", "e": "size_ew",
           "n": "size_ns", "s": "size_ns"}


# ====================== 界面业务窗口 · 主窗口 Pet ======================
class Pet(tk.Tk, RoundWin):
    def __init__(self):
        tk.Tk.__init__(self)
        bootstrap_data()          # 只拷 pyw 覆盖旧版时也能补齐/迁移数据文件
        self.cfg = self.load_cfg()   # 先读配置：窗口尺寸按上次手动调好的记忆恢复
        # 窗口宽度随屏幕尺寸自适应（小屏就窄一点，大屏保持舒适宽度）；
        # 用户手动拖过边缘后存下的 win_w 优先，夹在合理区间防止拉到看不了内容。
        sw = self.winfo_screenwidth()
        def_w = px(384) if sw >= 1400 else (px(352) if sw >= 1100 else px(320))
        self.W = int(clamp(self.cfg.get("win_w") or def_w, px(280), px(760)))
        self.cw = self.W - 2 * SHADOW - 2 * px(14)   # 内容区宽度（扣掉投影边距与内边距）
        self.data = TravelData()
        self._no_data = False
        self.diagnostics = []
        self.diff_result = None
        self._anomaly_hash = ""
        self._anomaly_reviewed = False
        self._baseline_toasted = False
        self._snapshot_store = None
        self.book = NameBook(NAMES_JSON)
        apply_theme(self.cfg)          # 先把主题色/字号倍率设成配置里的值
        self.note_view = "today"       # 便签模块默认只显示今日待办；每次启动都从今日开始
        self.hidden = set(self.cfg.get("hidden") or [])
        self.abnormal_days = int(self.cfg.get("abnormal_leave_days", ABNORMAL_LEAVE_DAYS_DEFAULT))
        self.today = dt.date.today()
        self._notes_day = self.today.isoformat()   # 「今日待办」上次渲染的日期，跨天自动重建
        self._day_offset = 0            # 翻页偏移（天）：三卡片整体平移，每次 ±3
        self.detail_win = None
        self.mini = None
        self._drag = None
        self._resize = None          # 边缘/角落拖拽缩放状态
        self._wndproc = None
        self.drop_ok = False
        self.batch_win = None
        self._popup = None
        self._drops = []
        self._auto_learn_mark = None
        self._reset_repeat_notes_done()   # 重复便签跨周期自动恢复未完成
        self._search_job = None

        x, y = self.cfg.get("x"), self.cfg.get("y")
        if x is None or y is None:
            x, y = sw - self.W - px(30), max(60, self.winfo_screenheight() // 2 - px(220))
        init_h = int(clamp(self.cfg.get("win_h") or px(430), px(320),
                           max(px(320), self.winfo_screenheight() * 0.8)))
        if self.cfg.get("win_h"):
            self._user_h = init_h      # 记忆高度优先，_fit 不再缩回内容高度
        self._init_win(self.W, init_h, "",
                       pos=(clamp(x, 0, max(0, sw - self.W)),
                            clamp(y, 0, max(0, self.winfo_screenheight() - px(120)))),
                       close_cmd=self.destroy)
        self._build_body()
        self._enable_drag_move()
        self._enable_drop()
        pop_in(self, level=alpha_level(self))
        self.refresh(force=True)
        self._fit()
        self.after(800, self.fetch_outlook_async)
        self.after(1500, self._first_badge_check)  # 有新版时点亮设置按钮红点
        self.after(3000, self._alarm_tick)   # 便签按日期/时间提醒
        self.after(1000, self._countdown_tick)  # 倒计时每秒递减、到点提醒
        self._schedule_auto_refresh()               # 每 N 小时自动从 Outlook 取表
        self._apply_always_top()                    # 始终置顶开关
        self.bind("<Map>", lambda _e: self._reapply_topmost())
        self.bind("<FocusIn>", lambda _e: self._reapply_topmost())

    # ------------------------------------------------ 配置
    CFG_DEFAULTS = {
        "outlook_fetch": True,
        "outlook_folder": "Administration",
        "auto_refresh_hours": 12,       # 0 = 关闭自动刷新
        "font_scale": 1.0,             # 字号倍率
        "icon_scale": 1.0,             # 图标倍率（与字号独立调节）
        "accent": "#2F6FED",           # 主题色
        "always_top": True,            # 始终置顶
        "auto_start": False,           # 开机自启动
        "abnormal_leave_days": 60,     # 离开多少天算「已离开」
        "memo_on": False,              # 主界面备忘录便签开关
        "memo_text": "",               # 备忘录内容
        "alarm_on": False,             # 主界面闹钟开关
        "alarm_time": "09:00",         # 闹钟时间 HH:MM
        "alarm_text": "",              # 旧版单条闹钟文字（迁移用）
        "module_order": [],            # 已勾选模块顺序；第一个=大模块，其余=小模块
        "capsule_on": [],              # 激活到桌面胶囊的模块；空=沿用旧行为（跟随大模块）
        "notes": [],                   # 便签 [{id,text,color}]
        "tasks": [],                   # 旧版待办（保留兼容）
        "countdowns": [],              # 倒计时 [{id,text,mode,seconds,target_time,end_ts,fired}]；mode=duration 目标时长 / time 24小时制目标时间
        # ---- v6 新增（全部 setdefault，旧配置不丢失） ----
        "travel_view": "days",          # 出行模块视图：days 三日卡片 / calendar 月历
        "calendar_last_month": "",      # 上次浏览月份 YYYY-MM
        "travel_diff_enabled": True,    # 版本快照与差异对比
        "travel_diff_retention": 30,    # 保留最近 N 个有效版本
        "anomaly_stale_days": 7,        # 数据日期过旧阈值；0=关闭该项（基本校验不可关）
        "capsule_show_data_alerts": True,
        "capsule_show_plan_changes": True,
    }

    def load_cfg(self):
        try:
            with open(CFG_JSON, encoding="utf-8") as f:
                cfg = json.load(f)
        except Exception:
            cfg = {}
        if not isinstance(cfg, dict):
            cfg = {}
        for k, v in self.CFG_DEFAULTS.items():      # 补齐缺失项，避免旧配置缺键报错
            cfg.setdefault(k, v)
        # 旧配置迁移：memo_on / alarm_on -> module_order；单条闹钟 -> tasks
        if not cfg.get("module_order"):
            order = ["travel"]
            if cfg.get("memo_on"):
                order.append("memo")
            if cfg.get("alarm_on"):
                order.append("alarm")
            cfg["module_order"] = order
        if not cfg.get("notes") and cfg.get("memo_text"):
            cfg["notes"] = [{"id": 1, "text": cfg["memo_text"], "color": self.NOTE_COLORS[0]}]
        if not cfg.get("tasks") and (cfg.get("alarm_text") or cfg.get("alarm_time", "09:00") != "09:00"):
            cfg["tasks"] = [{"id": 1, "time": cfg.get("alarm_time") or "09:00",
                             "text": cfg.get("alarm_text") or "", "done": False, "fired": ""}]
        # 旧定时待办 -> 倒计时：按今天那个时刻折算剩余秒数，过了就排到明天
        if not cfg.get("countdowns") and cfg.get("tasks"):
            now = dt.datetime.now()
            out = []
            for t in cfg["tasks"]:
                try:
                    hh, mm = [int(x) for x in str(t.get("time") or "09:00").split(":")]
                except Exception:
                    hh, mm = 9, 0
                when = now.replace(hour=hh % 24, minute=mm % 60, second=0, microsecond=0)
                if when <= now:
                    when += dt.timedelta(days=1)
                out.append({"id": int(t.get("id", len(out) + 1)),
                            "text": t.get("text") or "", "end_ts": when.timestamp(), "fired": ""})
            cfg["countdowns"] = out
        # 便签内容单独文件优先；首次运行把配置里的便签写一份出去
        try:
            nj = note_json_path()
            if os.path.exists(nj):
                with open(nj, encoding="utf-8") as f:
                    nd = json.load(f)
                if isinstance(nd, dict) and isinstance(nd.get("notes"), list):
                    cfg["notes"] = nd["notes"]
                elif isinstance(nd, list):
                    cfg["notes"] = nd
            elif cfg.get("notes"):
                os.makedirs(os.path.dirname(nj), exist_ok=True)
                with open(nj, "w", encoding="utf-8") as f:
                    json.dump({"notes": cfg["notes"]}, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        # 倒计时单独文件优先；空文件不覆盖刚从旧 tasks 迁出来的倒计时，
        # 避免「只拷 pyw + 旧配置里有 tasks」时倒计时被清空。
        try:
            cj = countdown_json_path()
            cd = {}
            if os.path.exists(cj):
                with open(cj, encoding="utf-8") as f:
                    cd = json.load(f)
            if isinstance(cd, dict) and isinstance(cd.get("countdowns"), list) and cd["countdowns"]:
                cfg["countdowns"] = cd["countdowns"]
            elif cfg.get("countdowns"):
                os.makedirs(os.path.dirname(cj), exist_ok=True)
                with open(cj, "w", encoding="utf-8") as f:
                    json.dump({"countdowns": cfg["countdowns"]}, f,
                              ensure_ascii=False, indent=1)
        except Exception:
            pass
        # 老倒计时没有总时长，补默认值，确保「重复」按钮能一键重开
        for c in cfg.get("countdowns") or []:
            try:
                if int(c.get("seconds") or 0) <= 0:
                    c["seconds"] = 300
            except Exception:
                c["seconds"] = 300
            # v6 目标时间模式：旧数据一律当「目标时长」，不丢原提醒
            c.setdefault("mode", "duration")
            if c.get("mode") == "time" and not c.get("target_time"):
                try:
                    lt = dt.datetime.fromtimestamp(float(c.get("end_ts") or 0))
                    c["target_time"] = "%02d:%02d" % (lt.hour, lt.minute)
                except Exception:
                    c["target_time"] = "09:00"
        return cfg

    def save_cfg(self):
        cfg_out = dict(self.cfg)
        cfg_out.pop("notes", None)       # 便签内容只放单独文件
        cfg_out.pop("countdowns", None)  # 倒计时同理，复制配置/脚本不会带走
        for path, obj in ((CFG_JSON, cfg_out),
                          (note_json_path(), {"notes": self.cfg.get("notes") or []}),
                          (countdown_json_path(), {"countdowns": self.cfg.get("countdowns") or []})):
            try:
                atomic_json_dump(path, obj)
            except Exception as e:
                # 原子写入失败：留下明确日志，避免"改了设置、重启又没了"却毫不知情。
                _log("保存失败 %s: %s" % (os.path.basename(path), e))
                try:
                    self._toast("保存 %s 失败，改动可能未保存" % os.path.basename(path))
                except Exception:
                    pass
        try:
            if self.mini and self.mini.winfo_exists():
                self.mini._paint()
        except Exception:
            pass

    # ------------------------------------------------ 自动刷新 / 置顶 / 毛玻璃 / 设置
    def _schedule_auto_refresh(self):
        """每 N 小时自动从 Outlook 取一次最新表（复用 fetch_outlook_async，
        它自带『已是最新就跳过』判断，不会重复下载、不卡界面）。0 = 关闭。"""
        hrs = float(self.cfg.get("auto_refresh_hours", 12))
        if hrs <= 0 or not self.cfg.get("outlook_fetch", True):
            return
        self.after(int(hrs * 3600 * 1000), self._auto_refresh)

    def _auto_refresh(self):
        try:
            if self.cfg.get("outlook_fetch", True):
                self.fetch_outlook_async()
        except Exception:
            pass
        self._schedule_auto_refresh()     # 续接下一次（写在 try 外，异常也不断链）

    def _reapply_topmost(self):
        """Windows 有时在子窗口关闭/失焦后悄悄取消 topmost，补一刀。"""
        try:
            if self.cfg.get("always_top", True):
                self.attributes("-topmost", True)
        except Exception:
            pass

    def _apply_always_top(self):
        val = bool(self.cfg.get("always_top", True))
        try:
            self.attributes("-topmost", val)
        except Exception:
            pass
        if val:
            try:
                self.lift()
            except Exception:
                pass
            self.after(80, self._reapply_topmost)

    def _on_header_right(self, event):
        """标题栏右键 -> 打开「更多设置」（只有点在标题栏区域才触发，避免误触正文）。"""
        if event.y <= self.M + px(HEAD_H):
            self.open_settings()

    def _rescale(self):
        """字号倍率变化后，刷新所有已建文字控件的字体（不改布局，_fit 负责重排）。"""
        f_small = _font(FS["small"])
        f_head = _font(FS["head"])
        f_body = _font(FS["body"])
        f_headb = _font(FS["head"], "bold")
        try:
            self.entry.config(font=f_head)
            self.search_hint.config(font=f_small)
            self.foot_file.config(font=f_small)
            self.foot_stat.config(font=f_small)
        except Exception:
            pass
        for s in self.sections.values():
            try:
                s["title"].config(font=f_headb)
                s["badge"].config(font=f_small)
                s["arr"].config(font=f_body)
                s["dep"].config(font=f_body)
            except Exception:
                pass

    def apply_settings_live(self):
        """设置改动后实时生效：重算主题色/字号、应用置顶、重绘并重排。"""
        apply_theme(self.cfg)
        self._apply_always_top()
        try:
            self.btn_cleanup.set_colors(HEAD_BTN_C, HEAD_BTN_HOVER_C)
            self.btn_mini.set_colors(HEAD_BTN_C, HEAD_BTN_HOVER_C)
            self._close_btn.set_colors(HEAD_BTN_C, RED)
            self.btn_query.set_colors(ACCENT_C, _mix(ACCENT_C, "#000000", 0.12))
            self.entry.config(insertbackground=ACCENT_C)
        except Exception:
            pass
        # 标题栏按钮四角底色要跟着渐变重算，否则换主题色后会露出色差三角。
        # 注意必须传「取色函数」_header_surface：传某个固定颜色（哪怕是渐变中段色）
        # 会把函数覆盖掉，之后按钮就再也跟不上渐变——换主题色时四角会重新露出来。
        for b in (self.btn_cleanup, self.btn_mini, self._close_btn):
            try:
                b.set_surface(_header_surface)
            except Exception:
                pass
        # 翻页按钮：主题色最浅一档 + 主题色文字（深了会压过卡片）
        # 自绘数字微调框的上下箭头也要跟着主题色重画
        for sp in list(_ALL_SPINS):
            try:
                if sp.winfo_exists():
                    sp._draw()
            except Exception:
                pass
        for b in (getattr(self, "btn_up", None), getattr(self, "btn_today", None),
                  getattr(self, "btn_down", None)):
            if b is None:
                continue
            try:
                b.set_colors(TINT_PAGER, TINT_PAGER_HOVER)
                b.fg = ACCENT_C
                b._draw()
            except Exception:
                pass
        # 底部数据源卡：主题色极浅底 + 同色描边
        try:
            self.foot_card.fill = TINT_FOOT
            self.foot_card.outline = TINT_FOOT_BD
            self.foot_card._outline = TINT_FOOT_BD
            self.foot_card._redraw()
            self.foot_file.configure(bg=TINT_FOOT)
            self.foot_stat.configure(bg=TINT_FOOT)
        except Exception:
            pass
        self._rebuild_modules()
        self._render()
        self._paint()
        self._rescale()
        self._fit()
        try:
            if self.mini and self.mini.winfo_exists():
                self.mini._paint()
        except Exception:
            pass

    def _pulse(self, btn):
        """刷新时给按钮一个短暂的呼吸/脉冲反馈（自终止，不开常驻定时器）。"""
        try:
            gen = getattr(self, "_pulse_gen", 0) + 1
            self._pulse_gen = gen
            base, hover = btn.base, btn.hover
            def frame(p):
                if getattr(self, "_pulse_gen", 0) != gen:
                    return
                # 一个完整正弦呼吸：0 → hover → base，不再逐帧硬切颜色。
                btn._set_color(_mix(base, hover, abs(math.sin(math.pi * p))))
            def done():
                if getattr(self, "_pulse_gen", 0) == gen:
                    btn._set_color(base)
            animate_value(self, 0.0, 1.0, 480, frame, on_done=done,
                          ease=None, interval=16)
        except Exception:
            pass

    def _pulse_source(self):
        """刷新反馈：数据源卡描边做一次主题色呼吸（替代旧的标题栏刷新按钮脉冲）。"""
        try:
            card = getattr(self, "foot_card", None)
            if card is None or not card.winfo_exists():
                return
            gen = getattr(self, "_src_pulse_gen", 0) + 1
            self._src_pulse_gen = gen
            base = TINT_FOOT_BD
            hi = ACCENT_C
            def frame(p):
                if getattr(self, "_src_pulse_gen", 0) != gen:
                    return
                card.outline = card._outline = _mix(base, hi, abs(math.sin(math.pi * p)))
                card._redraw()
            def done():
                if getattr(self, "_src_pulse_gen", 0) == gen:
                    card.outline = card._outline = base
                    card._redraw()
            animate_value(self, 0.0, 1.0, 520, frame, on_done=done,
                          ease=None, interval=16)
        except Exception:
            pass

    def _safe_after(self, delay, cb):
        """后台线程回调 UI：窗口已关/主循环退出时静默丢弃。"""
        try:
            self.after(delay, cb)
        except Exception:
            pass

    def _set_badge(self, on=True):
        """有新版时点亮标题栏齿轮按钮，并同步当前打开的设置页。"""
        try:
            self.btn_cleanup.set_badge(on)
        except Exception:
            pass
        sw = getattr(self, "_settings_win", None)
        if sw is not None:
            try:
                sw._set_update_badge(on)
            except Exception:
                pass

    def _badge_interval_ms(self):
        """版本探测间隔与设置里的「自动刷新间隔」一致；0 = 关闭。"""
        try:
            hrs = float(self.cfg.get("auto_refresh_hours", 12))
        except Exception:
            hrs = 12
        return int(hrs * 3600 * 1000) if hrs > 0 else 0

    def _schedule_badge_refresh(self):
        """按当前自动刷新间隔排下一次探测；改间隔后重新排，旧的先取消。"""
        try:
            if getattr(self, "_badge_job", None):
                self.after_cancel(self._badge_job)
        except Exception:
            pass
        self._badge_job = None
        ms = self._badge_interval_ms()
        if ms > 0:
            self._badge_job = self.after(ms, self._badge_refresh)

    def _first_badge_check(self):
        """启动后探测一次，然后按自动刷新间隔复查。"""
        if self._badge_interval_ms() > 0:
            _badge_probe(self)
        self._schedule_badge_refresh()

    def _badge_refresh(self):
        """定时复查：间隔内已有结果就复用，不重复请求；0 = 关闭后不再排期。"""
        import time as _time
        ms = self._badge_interval_ms()
        if ms > 0:
            try:
                if (getattr(self, "_badge_ts", 0)
                        and _time.time() - self._badge_ts < ms / 1000.0):
                    self._set_badge(bool(getattr(self, "_badge_has", False)))
                else:
                    _badge_probe(self)
            except Exception:
                pass
        self._schedule_badge_refresh()     # 续接写在 try 外，异常不掉线

    def open_settings(self):
        """打开二级「更多设置」窗口（设置项都集中在这里）。"""
        if getattr(self, "_settings_win", None) and self._settings_win.winfo_exists():
            self._settings_win.lift()
            return
        self._settings_win = SettingsWin(self)

    def _set_autostart(self, on):
        """写/删 Windows 开机自启动注册表项（仅当前用户，不影响发给别人的包）。"""
        try:
            import winreg
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                 r"Software\Microsoft\Windows\CurrentVersion\Run", 0,
                                 winreg.KEY_SET_VALUE)
            if on:
                winreg.SetValueEx(key, "CNPCIC出行速览", 0, winreg.REG_SZ, self._launcher_path())
            else:
                try:
                    winreg.DeleteValue(key, "CNPCIC出行速览")
                except Exception:
                    pass
            winreg.CloseKey(key)
        except Exception as e:
            _log("autostart: %s" % e)

    def _launcher_path(self):
        base = os.path.dirname(os.path.abspath(__file__))
        for cand in ("出行速览.vbs", "启动.bat", "出行速览.pyw"):
            p = os.path.join(base, cand)
            if os.path.exists(p):
                if cand.endswith(".pyw"):
                    return '"%s" "%s"' % (sys.executable, p)
                return p
        return '"%s" "%s"' % (sys.executable, os.path.abspath(__file__))

    def _fit(self):
        """按内容自适应窗口高度（要把标题栏、圆角留白和投影边距都算进去），
        并确保窗口始终完整落在屏幕内——之前「点刷新窗口不见了」多数是
        高度撑大后底部超出屏幕造成的。位置用记录的意图坐标，避免未映射时 winfo_x()=0。"""
        # 重建模块会清空 Canvas 滚动位置，操作便签/倒计时按钮后页面被刷回顶端、
        # 没法连续操作。_rebuild_modules 在动手前把位置存进 _keep_scroll_top，
        # 这里优先用它恢复；没有重建时（纯缩放/刷新）沿用当前 yview，保持视野。
        view = getattr(self, "body_view", None)
        keep = getattr(self, "_keep_scroll", None)
        self._keep_scroll = None
        keep_top = keep[0] if keep else None
        keep_h = keep[1] if keep else 0
        if keep_top is None and view is not None:
            try:
                keep_top = view.cv.yview()[0]
                sr = [float(x) for x in view.cv.cget("scrollregion").split()]
                keep_h = sr[3] - sr[1] if len(sr) == 4 else 0
            except Exception:
                keep_top = None
        self.update_idletasks()
        # 先把整体滚动视口展开到内容真实高度，need 才能反映全部模块；
        # 否则视口固定高会让 need 偏小，窗口自动缩得过矮。
        if view is not None:
            view.set_height(max(px(20), view.measure_content()))
            self.update_idletasks()
        need = self.body.winfo_reqheight() + px(HEAD_H) + 2 * SHADOW + BOTTOM_PAD
        # 用户拖过下边缘后，记住的高度优先；但不小于内容所需，避免内容被挤没
        user_h = getattr(self, "_user_h", None)
        # 用户拖过的高度优先：改宽度后不把窗口又撑回内容高度，
        # 内容靠各模块自己的滚动区容纳（否则「拉窄后又变高」看起来像没适配）。
        base = user_h if user_h else need
        h = int(clamp(base, px(320), self.winfo_screenheight() * 0.8))
        x = getattr(self, "_x", None)
        y = getattr(self, "_y", None)
        if x is None:
            x = self.winfo_x()
        if y is None:
            y = self.winfo_y()
        sh = self.winfo_screenheight()
        if y + h > sh - 8:                        # 底部放不下就整体上移，绝不出屏
            y = max(0, sh - h - 8)
        y = clamp(y, 0, max(0, sh - px(120)))
        self._x, self._y = x, y
        self.geometry("%dx%d+%d+%d" % (self.W, h, x, y))
        set_win_alpha(self, 1.0, alpha_level(self))   # 改几何后补回颜色键，防圆角发黑
        prev = getattr(self, "H", None)
        self.H = h
        top = px(HEAD_H) - 1
        body_h = h - top - 2 * self.M - BOTTOM_PAD
        self.body.place(x=self.M, y=top + self.M, width=self.W - 2 * self.M,
                        height=body_h)
        # 视口填满 body 可用高度：内容超出时出现滚动条，模块区不再被裁。
        if view is not None:
            view_w = self.W - 2 * self.M
            view.set_width(view_w)
            # 视口高度 = body 高度 − view 在 body 里的真实 y 偏移（搜索框等固定
            # 控件占的高度）。之前直接用整个 body_h，canvas 底部会溢出 body、
            # 画到窗口外，滚到底时"视口底"在窗口外，最后一张便签落进看不见的
            # 区域。用 winfo_y() 取真实偏移，canvas 底正好贴住 body 底。
            try:
                occupied = view.winfo_y()
            except Exception:
                occupied = 0
            # 真正留给模块的垂直预算（搜索框等固定区已经扣掉）。搜索结果弹出时
            # result_box 会逐帧变高，但它不该参与模块预算——否则每帧都触发一次
            # 模块重建，页面会一顿一顿地刷新。这里把它扣掉，模块布局只按窗口
            # 本身的可用高度算；结果区展开只压缩可视视口，不改模块内容。
            try:
                rb = getattr(self, "result_box", None)
                dynamic_h = rb.winfo_height() if rb is not None and rb.winfo_exists() else 0
            except Exception:
                dynamic_h = 0
            new_budget = max(px(120), body_h - occupied + int(dynamic_h))
            old_budget = getattr(self, "_layout_budget", None)
            old_width = getattr(self, "_layout_width", None)
            if (old_budget is None or old_width != self.W
                    or abs(int(old_budget) - int(new_budget)) > 2):
                self._layout_budget = new_budget
                self._layout_width = self.W
                self._rebuild_modules()
                self._keep_scroll = keep
                self.update_idletasks()
            # 视口吃满 body 可用高度：模块内容随窗口自适应填满，不滚动、不留白。
            view.set_height(max(px(30), body_h - occupied))
            self.update_idletasks()
            # 视口已对齐 body 底、不再溢出，滚动域用真实内容高度即可：滚到底
            # 最后一张正好贴住窗口内可见边缘——既不会切，也不多留空余。
            view._pad_bottom = 0
            view.cv.configure(scrollregion=(0, 0, view_w - view._bar_w,
                                            view.measure_content()))
            # 恢复滚动位置：按「重建前的像素偏移」还原，而不是按比例——便签勾选
            # 完成后条目移出今日待办、内容变短，按比例会被稀释、视野漂走。
            # 内容够不着滚动时跳过，避免把比例夹到 1 反而跳到底。
            if keep_top is not None and keep_top > 0.0001:
                try:
                    bb = [float(x) for x in view.cv.cget("scrollregion").split()]
                    vh = view.cv.winfo_height()
                    new_h = bb[3] - bb[1] if bb else 0
                    if new_h > vh + 1:
                        old_px = keep_top * keep_h if keep_h else keep_top * new_h
                        view.cv.yview_moveto(max(0.0, min(1.0, old_px / new_h)))
                except Exception:
                    pass
        self._layout_search()            # 宽度变化后查询按钮重新贴右
        if prev != h:                    # 高度没变就不重画，滚动/输入时更顺
            self._paint()

    def _layout_search(self):
        """按当前内容宽度重排搜索框与查询按钮：窗口拉宽后按钮始终贴卡片右侧。"""
        entry = getattr(self, "entry", None)
        btn = getattr(self, "btn_query", None)
        if not entry or not btn:
            return
        cw = self.cw
        entry.place(x=px(12), y=px(8), width=max(px(40), cw - px(100)), height=px(22))
        btn.place(x=cw - px(76), y=px(6))

    def _sync_viewport(self):
        """只同步滚动视口，不动窗口几何/模块布局。

        搜索结果展开动画每帧都会改 result_box 高度，进而改变 view 在 body 里的
        y 偏移。这里只把视口高度和滚动域对齐到当前可见区域，避免每帧跑完整
        _fit()（那会重排模块、重画标题栏、甚至重建卡片，滚动就卡住）。
        """
        view = getattr(self, "body_view", None)
        if view is None:
            return
        try:
            self.update_idletasks()
            top = px(HEAD_H) - 1
            body_h = getattr(self, "H", 0) - top - 2 * self.M - BOTTOM_PAD
            occupied = view.winfo_y()
            view.set_height(max(px(30), body_h - occupied))
            view._pad_bottom = 0
            view.cv.configure(scrollregion=(0, 0, view._sw - view._bar_w,
                                            view.measure_content()))
        except Exception:
            pass

    # ------------------------------------------------ 构建
    def _init_extra(self):
        """标题栏：左侧日期星期；右侧齿轮（功能+更多设置）/ 最小化 / 关闭，等距成组。"""
        # 刷新已并入数据源卡菜单；功能+设置合并为单个齿轮入口，设置放进功能菜单的「更多设置」。
        self.btn_cleanup = FlatButton(self.cv, "", command=self.show_more,
                                      width=px(28), height=px(26), bg=HEAD_BTN_C,
                                      hover=HEAD_BTN_HOVER_C, radius=px(13), surface=_header_surface,
                                      font=_font(FS["small"]), icon="gear")
        Tooltip(self.btn_cleanup, "功能 / 更多设置：模块开关、主题色、字体、置顶、检查更新")
        self.btn_mini = FlatButton(self.cv, "", command=self.minimize,
                                   width=px(28), height=px(26), bg=HEAD_BTN_C,
                                   hover=HEAD_BTN_HOVER_C, radius=px(13), surface=_header_surface,
                                   font=_font(FS["small"]), icon="min")
        # 主窗关闭按钮改为矢量图标 + 悬停旋转动画（其余弹窗仍保留 ✕ 文字）。
        self._close_btn.icon = "close"
        self._close_btn.text = ""
        self._close_btn._draw()

    def _paint_extra(self):
        """标题栏：左日期；右侧齿轮/最小化/关闭按窗口宽度贴右等距，拉宽时整组右移。"""
        y = self.M + px(HEAD_H) // 2
        # 日期略放大到与右侧图标按钮同一视觉高度，仍沿按钮中线排列。
        self.cv.create_text(self.M + px(16), y, text=fmt_date_cn(self.today),
                            anchor="w", fill="#CFE0FF", font=_font(FS["head"], "bold"))
        right = self.W - self.M
        self.cv.create_window(right - px(104), y, window=self.btn_cleanup)
        self.cv.create_window(right - px(64), y, window=self.btn_mini)
        # 关闭按钮由父类 _paint 放在 right - px(24)，三者间距 40px，成组贴右。

    def _build_body(self):
        b = self.body
        pad = px(14)

        # 搜索
        sw = tk.Frame(b, bg=BG)
        sw.pack(fill="x", padx=pad, pady=(px(12), 0))
        cw = self.cw
        card = RoundCard(sw, radius=9, fill=CARD, bg=BG, width=cw, height=px(38))
        card.pack(fill="x")
        self.PLACEHOLDER = "出行信息查询（人名或日期）"
        self._ph_on = True
        self.search_var = tk.StringVar()
        entry = tk.Entry(card, textvariable=self.search_var, bd=0, highlightthickness=0,
                         bg=CARD, fg=TEXT, insertbackground=ACCENT,
                         font=_font(FS["head"]), relief="flat")
        entry.insert(0, self.PLACEHOLDER)
        entry.config(fg="#868E99")
        entry.bind("<FocusIn>", self._ph_clear)
        entry.bind("<FocusOut>", self._ph_restore)
        entry.bind("<Return>", lambda ev: self.do_search(run_batch=True))
        entry.bind("<KeyRelease>", lambda ev: self._schedule_search())
        self.entry = entry
        self.btn_query = FlatButton(card, "查询", command=lambda: self.do_search(run_batch=True),
                                    width=px(56), height=px(26), bg=ACCENT_C,
                                    hover=_mix(ACCENT_C, "#000000", 0.12), radius=px(13),
                                    surface=CARD, font=_font(FS["small"]))
        self.search_card = card
        self._layout_search()

        self.search_hint = tk.Label(b, text="", bg=BG, fg=SUB, font=_font(FS["small"]), anchor="w")
        self._hint_pack = {"fill": "x", "padx": pad + px(2), "pady": (px(5), 0), "before": None}
        self.search_hint.pack(fill="x", padx=pad + px(2), pady=(px(5), 0))

        self.result_box = tk.Frame(b, bg=BG)
        self.result_box.pack(fill="x", padx=pad, pady=(px(4), 0))
        self._hint_pack["before"] = self.result_box

        # 模块化主区：外面套一层整体滚动视口。窗口被拖小、所有模块叠加超出
        # 可见高度时，整块内容能滚（便签/倒计时/出行速览通用），不再裁掉下面
        # 的模块。滚动条覆盖在右侧留白上，不挤占卡片宽度。
        self.body_view = ScrollBody(b, self.W, px(20), BG, overlay=True)
        self.body_view.pack(fill="x")
        self.modules_frame = tk.Frame(self.body_view.inner, bg=BG)
        self.modules_frame.pack(fill="x", padx=pad, pady=(px(6), 0))
        self.mod_tail = tk.Frame(self.modules_frame, bg=BG, height=1)
        self.mod_tail.pack(fill="x")
        self._day_dates = {}
        self._rebuild_modules()

        # 滚轮由 _enable_drag_move() 里的全局分发统一处理，不再逐控件绑定

        # 正文区右键 -> 原菜单；设置走标题栏「设置」按钮
        self.body.bind("<Button-3>", self._menu)

    def _make_day(self, parent, key, compact=False, gap_extra=0):
        # outer 是卡片占的「槽位」：高度固定住，翻转时卡片本体收缩但下面的卡片不跟着动。
        # 出行卡片一律保持 v5 原始高度（小模块 62px / 大模块 88px），不随窗口拉高而变高；
        # 窗口变高时优先增加卡片数量，零头摊到卡片间距里（见 _build_travel_module），
        # 既填满窗口，又不会把卡片本身拉高。
        slot = px(62) if compact else px(88)
        pad_bottom = px(5) if compact else px(8)
        outer = tk.Frame(parent, bg=BG, height=slot)
        outer.pack(fill="x", pady=(0, pad_bottom + max(0, int(gap_extra))))
        outer.pack_propagate(0)
        card = RoundCard(outer, radius=10, fill=CARD, bg=BG, width=self.cw, height=slot,
                         hover_outline="#B9CDF6", command=lambda: self.show_day_list(key))
        # 用 place 而不是 pack：翻转时要能改卡片的 y 和高度（并让它朝中线收）
        card.place(x=0, y=0, width=self.cw, height=slot)
        w = self.cw
        ty, ay, dy = ((px(5), px(22), px(40)) if compact else (px(8), px(32), px(56)))

        title = tk.Label(card, text="", bg=CARD, fg=TEXT, font=_font(FS["head"], "bold"), anchor="w")
        title.place(x=px(12), y=ty, width=w - px(150), height=px(18))
        badge = tk.Label(card, text="", bg=CARD, fg=SUB, font=_font(FS["small"]), anchor="e")
        badge.place(x=w - px(124), y=ty, width=px(110), height=px(18))

        lb_arr = tk.Label(card, text="到达", bg=CARD, fg=GREEN, font=_font(FS["small"]), anchor="w")
        lb_arr.place(x=px(12), y=ay, width=px(30), height=px(16))
        arr_v = tk.Label(card, text="—", bg=CARD, fg=TEXT, font=_font(FS["body"]), anchor="w")
        arr_v.place(x=px(46), y=ay - px(1), width=w - px(58), height=px(20))

        lb_dep = tk.Label(card, text="离开", bg=CARD, fg=ORANGE, font=_font(FS["small"]), anchor="w")
        lb_dep.place(x=px(12), y=dy, width=px(30), height=px(16))
        dep_v = tk.Label(card, text="—", bg=CARD, fg=TEXT, font=_font(FS["body"]), anchor="w")
        dep_v.place(x=px(46), y=dy - px(1), width=w - px(58), height=px(20))

        # 卡上的文字会挡住 canvas 的鼠标事件，所以悬停提示和点击都要挂到这些文字上
        labels = [title, badge, arr_v, dep_v]
        if key:
            for lb in labels:
                lb.bind("<Button-1>", lambda e, k=key: self.show_day_list(k))
                lb.config(cursor="hand2")
        # 翻牌时要用到的原始位置：静态标签（到达/离开）也要一起翻，否则翻的时候它们不动
        flip = []
        outer_geo = [title, badge, arr_v, dep_v, lb_arr, lb_dep]
        for wd in outer_geo:
            try:
                g = wd.place_info()
                flip.append((wd, int(float(g.get("y", 0))), int(float(g.get("height", 0)))))
            except Exception:
                pass
        return {"card": card, "outer": outer, "slot": slot, "title": title,
                "badge": badge, "arr": arr_v, "dep": dep_v,
                "flip": flip, "tip": Tooltip(card, "", also=labels)}

    def _day_tip_text(self, day):
        dep, arr = self.data.events_on(day)
        def fmt(names):
            if not names:
                return "无"
            show = [self.display(n) for n in names[:12]]
            return "、".join(show) + (" 等 %d 人" % len(names) if len(names) > 12 else "")
        return "到达 %d 人：%s\n离开 %d 人：%s" % (len(arr), fmt(arr), len(dep), fmt(dep))

    # ------------------------------------------------ 拖动（整个窗口都能拖）
    def _enable_drag_move(self):
        self.bind_all("<Button-1>", self._press, add="+")
        self.bind_all("<B1-Motion>", self._motion, add="+")
        self.bind_all("<ButtonRelease-1>", self._release, add="+")
        self.bind_all("<Motion>", self._hover_cursor, add="+")
        # 滚轮统一分发：鼠标停在哪个控件上都能滚，先滚所在的小模块，到底再滚整页。
        self.bind_all("<MouseWheel>", self._wheel_global, add="+")

    def _wheel_global(self, event):
        try:
            ScrollBody.dispatch_wheel(getattr(event, "widget", None),
                                      getattr(event, "delta", 0),
                                      fallback=getattr(self, "body_view", None))
        except Exception:
            pass

    def _draggable(self, widget):
        # 交互控件（输入框、滑块、下拉、复选等）一律不参与拖窗口，否则滑动字号滑块
        # 或点下拉时整个窗口会跟着跑
        if getattr(widget, "is_button", False) or getattr(widget, "_no_drag", False):
            return False
        if isinstance(widget, (tk.Entry, tk.Scale, tk.OptionMenu, tk.Menubutton,
                               tk.Spinbox, tk.Listbox, tk.Text, tk.Checkbutton,
                               tk.Radiobutton, tk.Button)):
            return False
        try:
            tl = widget.winfo_toplevel()
        except Exception:
            return False
        if tl is self:
            return True
        # 子窗口（Popup 系列、提醒气泡）也要能拖；MiniBar 自带拖拽，排除以免抢事件
        return bool(getattr(tl, "_is_popup", False))

    @staticmethod
    def _win_geom(tl):
        """读窗口几何：优先用拖拽中维护的意图值，避免每次鼠标移动都跨进程 winfo_*。"""
        x, y = getattr(tl, "_x", None), getattr(tl, "_y", None)
        w, h = getattr(tl, "W", None), getattr(tl, "H", None)
        if x is None:
            x = tl.winfo_x()
        if y is None:
            y = tl.winfo_y()
        if not w:
            w = tl.winfo_width()
        if not h:
            h = tl.winfo_height()
        return x, y, w, h

    def _resize_zone(self, event, tl):
        """鼠标是否落在窗口边缘/角落：返回 nw/ne/sw/se/w/e/n/s，否则 None。"""
        try:
            tx, ty, w, h = self._win_geom(tl)
            ex, ey = event.x_root - tx, event.y_root - ty
            e = px(RESIZE_EDGE)
            left, right = 0 <= ex <= e, max(0, w - e) <= ex <= w
            top, bottom = 0 <= ey <= e, max(0, h - e) <= ey <= h
            if top and left:
                return "nw"
            if top and right:
                return "ne"
            if bottom and left:
                return "sw"
            if bottom and right:
                return "se"
            if left:
                return "w"
            if right:
                return "e"
            if top:
                return "n"
            if bottom:
                return "s"
        except Exception:
            pass
        return None

    def _hover_cursor(self, event):
        """边缘显示双向箭头光标，中间还原；只改 Toplevel，不碰具体控件。"""
        try:
            tl = event.widget.winfo_toplevel()
            zone = self._resize_zone(event, tl) if self._draggable(event.widget) else None
            cur = CURSORS.get(zone, "")
            if getattr(tl, "_last_cursor", None) != cur:
                tl.configure(cursor=cur)
                tl._last_cursor = cur
        except Exception:
            pass

    def _press(self, event):
        if self._draggable(event.widget):
            tl = event.widget.winfo_toplevel()
            zone = self._resize_zone(event, tl)
            if zone:
                gx, gy, gw, gh = self._win_geom(tl)
                self._resize = (zone, event.x_root, event.y_root,
                                gx, gy, gw, gh, tl)
                # _resize 里的 w/h 每帧会更新成当前尺寸，另存起始值供松手判断是否真改过
                tl._resize_orig = (gw, gh)
                tl._resizing = True      # 拖拽期间挂起画布重绘，松手再一次性重排
                self._drag = None
                return
            self._drag = (event.x_root, event.y_root, tl.winfo_x(), tl.winfo_y(), 0, tl)

    def _motion(self, event):
        if self._resize:
            self._do_resize(event)
            return
        if not self._drag or self._drag[0] is None:
            return
        x0, y0, wx, wy, moved, tl = self._drag
        nx = wx + (event.x_root - x0)
        ny = wy + (event.y_root - y0)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        nx = max(-tl.winfo_width() + px(70), min(sw - px(70), nx))
        ny = max(0, min(sh - px(140), ny))
        # 必须用「尺寸+位置」完整 geometry：Tk 对只给位置的 geometry 会忽略，
        # 否则拖动时开场动画（pop_in 也只用位置）会把它反复拉回原位
        tl.geometry("%dx%d+%d+%d" % (tl.winfo_width(), tl.winfo_height(), nx, ny))
        set_win_alpha(tl, 1.0, alpha_level(self))   # 改几何后补回颜色键
        tl._x, tl._y = nx, ny          # 实时记录意图坐标，供 _fit/动画/保存使用
        self._drag = (x0, y0, wx, wy,
                      moved + abs(event.x_root - x0) + abs(event.y_root - y0), tl)

    def _do_resize(self, event):
        """按边缘/角落拖动改尺寸：拖动中只调几何与内容区，松手再重排模块，避免卡顿。"""
        zone, x0, y0, wx, wy, w0, h0, tl = self._resize
        dx, dy = event.x_root - x0, event.y_root - y0
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        minw = px(260) if tl is self else px(180)
        minh = px(300) if tl is self else px(150)
        nx, ny, w, h = wx, wy, w0, h0
        if "e" in zone:
            w = int(clamp(w0 + dx, minw, max(minw, sw - wx - 4)))
        if "w" in zone:
            nw = int(clamp(w0 - dx, minw, max(minw, wx + w0 - 4)))
            nx, w = wx + (w0 - nw), nw
        if "s" in zone:
            h = int(clamp(h0 + dy, minh, max(minh, sh - wy - 4)))
        if "n" in zone:
            nh = int(clamp(h0 - dy, minh, max(minh, wy + h0 - 4)))
            ny, h = wy + (h0 - nh), nh
        tl.geometry("%dx%d+%d+%d" % (w, h, nx, ny))
        tl._x, tl._y = nx, ny
        tl.W, tl.H = w, h
        if hasattr(tl, "body") and hasattr(tl, "M"):
            top = px(HEAD_H) - 1
            try:
                tl.body.place(x=tl.M, y=top + tl.M, width=w - 2 * tl.M,
                              height=h - top - 2 * tl.M - BOTTOM_PAD)
            except Exception:
                pass
        # 画布重绘已由 _resizing 挂起（Configure 回调跳过），松手后一次性补画；
        # 这里只补颜色键——Tk 改几何会冲掉分层窗口的透明色，不补四角会发黑。
        set_win_alpha(tl, 1.0, alpha_level(self))
        self._resize = (zone, event.x_root, event.y_root, nx, ny, w, h, tl)

    def _remember_size(self, tl, w, h):
        """保存用户调好的尺寸，并按新宽度重排内容。"""
        if tl is self:
            self.cfg["win_w"], self.cfg["win_h"] = int(w), int(h)
            self._user_h = int(h)
            self.cw = self.W - 2 * SHADOW - 2 * px(14)
            self.save_cfg()
            self._rebuild_modules()   # 内部已按新 cw 重排并 _render()
            self._fit()
            self._paint()             # 补画拖拽中挂起的圆角/标题栏（宽度变了也要重画）
        else:
            sizes = dict(self.cfg.get("popup_sizes") or {})
            # Popup 按标题分开记；其它窗口（设置、胶囊、气泡）仍按类名记。
            sizes[getattr(tl, "size_key", tl.__class__.__name__)] = [int(w), int(h)]
            self.cfg["popup_sizes"] = sizes
            tl._user_w, tl._user_h = int(w), int(h)
            self.save_cfg()
            try:
                if hasattr(tl, "_content"):
                    tl._content()      # 提醒气泡：文字与按钮按新尺寸重新居中
                else:
                    tl._paint()
            except Exception:
                pass

    def _release(self, event):
        if self._resize:
            _zone, _x0, _y0, _wx, _wy, w0, h0, tl = self._resize
            try:
                tl._resizing = False       # 恢复画布重绘
            except Exception:
                pass
            orig = getattr(tl, "_resize_orig", None)
            cur = (int(getattr(tl, "W", w0)), int(getattr(tl, "H", h0)))
            if orig is None or cur != tuple(orig):
                self._remember_size(tl, cur[0], cur[1])
            else:
                try:
                    if hasattr(tl, "_content"):
                        tl._content()
                    else:
                        tl._paint()
                except Exception:
                    pass
            self._resize = None
            return
        if self._drag and self._drag[4] > 2:
            tl = self._drag[5]
            if tl is self:              # 只有主窗口的位置需要记住，子窗口每次重新定位
                self.cfg["x"] = int(getattr(self, "_x", 0))
                self.cfg["y"] = int(getattr(self, "_y", 0))
                self.save_cfg()
        self._drag = None

    # ------------------------------------------------ 文件拖放
    def _enable_drop(self):
        if not ctypes:
            return
        try:
            self.update_idletasks()
            GA_ROOT = 2
            user32 = ctypes.windll.user32
            hwnd = wt.HWND(self.winfo_id())
            root_hwnd = user32.GetAncestor(hwnd, GA_ROOT)
            if root_hwnd:
                hwnd = wt.HWND(root_hwnd)
            self._drop_hwnd = hwnd.value
            _log("dnd hwnd=%s" % hwnd.value)
            self._ole_files = []
            self._drops = []
            self.after(400, self._poll_drops)
            # 优先用现代 OLE IDropTarget：跨 32/64 位都可用，分层透明窗口也稳。
            if _register_ole_drop(hwnd.value, self):
                self.drop_ok = True
                _log("dnd: OLE IDropTarget 注册成功")
                return
            _log("dnd: OLE 不可用，回退到传统 WM_DROPFILES")
            self._enable_drop_legacy(hwnd)
        except Exception as e:
            _log("dnd setup failed: %s" % e)

    def _enable_drop_legacy(self, hwnd):
        """老方案：DragAcceptFiles + WM_DROPFILES。仅在 32/64 位同位宽时可靠，
        作为 OLE 失败时的回退。"""
        try:
            user32 = ctypes.windll.user32
            shell32 = ctypes.windll.shell32
            self._shell32 = shell32          # 轮询回调里还要用，必须挂到实例上
            LONG_PTR = ctypes.c_longlong if ctypes.sizeof(ctypes.c_void_p) == 8 else ctypes.c_long
            WNDPROC = ctypes.WINFUNCTYPE(LONG_PTR, wt.HWND, ctypes.c_uint, wt.WPARAM, wt.LPARAM)
            GWLP_WNDPROC = -4
            WM_DROPFILES = 0x0233
            shell32.DragAcceptFiles.argtypes = [wt.HWND, ctypes.c_bool]
            shell32.DragAcceptFiles.restype = ctypes.c_bool
            shell32.DragQueryFileW.argtypes = [wt.HANDLE, ctypes.c_uint, ctypes.c_wchar_p, ctypes.c_uint]
            shell32.DragQueryFileW.restype = ctypes.c_uint
            shell32.DragFinish.argtypes = [wt.HANDLE]

            gproc = user32.GetWindowLongPtrW
            gproc.restype = ctypes.c_void_p
            gproc.argtypes = [wt.HWND, ctypes.c_int]
            old_proc = ctypes.c_void_p(gproc(hwnd, GWLP_WNDPROC))
            if not old_proc:
                _log("dnd: 取不到原窗口过程")
                return
            user32.CallWindowProcW.restype = LONG_PTR
            user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wt.HWND, ctypes.c_uint,
                                               wt.WPARAM, wt.LPARAM]

            def wndproc(h, msg, wp, lp):
                # 这个回调会被 Windows 高频调用。里面只做一次列表追加，
                # 任何 Tk / 复杂 Python 调用都可能导致进程崩溃，所以全部挪到 _poll_drops。
                if msg == WM_DROPFILES:
                    try:
                        self._drops.append(wp)
                    except Exception:
                        pass
                    return 0
                return user32.CallWindowProcW(old_proc, h, msg, wp, lp)

            self._wndproc = WNDPROC(wndproc)
            user32.SetWindowLongPtrW(hwnd, GWLP_WNDPROC, ctypes.cast(self._wndproc, ctypes.c_void_p))
            ok = shell32.DragAcceptFiles(hwnd, True)
            self.drop_ok = bool(ok)
            _log("dnd legacy registered=%s" % ok)
        except Exception as e:
            _log("dnd legacy setup failed: %s" % e)

    def _menu(self, event):
        m = tk.Menu(self, tearoff=0, font=_font(FS["small"]), bg=BG, fg=TEXT,
                    activebackground="#EEF2FF", activeforeground=TEXT)
        m.add_command(label="选择出行表文件…", command=self.pick_file)
        m.add_command(label="重新扫描文件夹", command=lambda: self.refresh(force=True))
        m.add_separator()
        m.add_command(label="取消置顶" if self.cfg.get("always_top", True) else "置顶显示",
                      command=self.toggle_top)
        m.add_command(label="关于", command=self.about)
        m.add_separator()
        m.add_command(label="退出", command=self.destroy)
        try:
            m.tk_popup(event.x_root, event.y_root)
        finally:
            m.grab_release()

    def _source_menu(self, event):
        """数据源一栏左键/右键 -> 弹出「查看数据源表 / 刷新」菜单。"""
        m = tk.Menu(self, tearoff=0, font=_font(FS["small"]), bg=BG, fg=TEXT,
                    activebackground="#EEF2FF", activeforeground=TEXT)
        m.add_command(label="查看数据源表", command=self._open_data_source)
        m.add_command(label="刷新", command=self._on_refresh)
        try:
            m.tk_popup(event.x_root, event.y_root)
        finally:
            m.grab_release()

    def _open_data_source(self):
        path = getattr(self.data, "path", None)
        if not path or not os.path.exists(path):
            self._toast("还没有可用的数据源表")
            return
        try:
            os.startfile(path)
        except Exception as e:
            self._toast("打开数据源失败：%s" % e)

    def toggle_top(self):
        cur = bool(self.cfg.get("always_top", True))
        self.cfg["always_top"] = not cur
        self._apply_always_top()
        self.save_cfg()

    def about(self):
        self._toast("CNPCIC 休假助手 · 出行速览  %s\n把出行表 Excel 拖到窗口上即可更新\n"
                    "用中文查过的人会自动记住姓名" % APP_VERSION)

    # ------------------------------------------------ 数据
    def auto_learn(self):
        """计划表里能拼音对上的中文名，静默补进姓名库。
        解析一次计划表开销不小，所以只在计划表或出行表变动时才跑。"""
        if not self.data.people:
            return
        try:
            plans = [p for p in glob.glob(os.path.join(BASE_DIR, PLAN_GLOB))
                     if not os.path.basename(p).startswith("~$")]
            if not plans:
                return
            plan = max(plans, key=lambda p: os.path.getmtime(p))
            mark = (plan, os.path.getmtime(plan), self.data.path)
            if self._auto_learn_mark == mark:
                return
            xls = Xlsx(plan)
            try:
                index = {}
                for nm in self.data.people:
                    index.setdefault(norm_name(nm), []).append(nm)
                skip = {"休假", "在岗", "日期", "培训", "考试", "月份", "备注", "合计",
                        "计划", "部门", "姓名", "出差", "轮休", "休息", "值班"}
                for sname in list(xls.sheets):
                    for _rno, cells in xls.iter_rows(sname):
                        for _c, v in cells.items():
                            if not isinstance(v, str):
                                continue
                            cn = v.strip()
                            if not (2 <= len(cn) <= 4) or not re.fullmatch(r"[\u4e00-\u9fff]+", cn):
                                continue
                            if cn in skip:
                                continue
                            cands, _ = cn_to_pinyin(cn)
                            if not cands:
                                continue
                            for py in cands:
                                hit = index.get(py)
                                if hit and len(hit) == 1:
                                    self.book.learn(hit[0], cn, "auto")
                                    break
            finally:
                xls.close()
            self._auto_learn_mark = mark
        except Exception as e:
            _log("auto_learn: %s" % e)

    def load_path(self, path, import_file=True):
        """加载指定的出行表。

        外部文件会先复制一份到脚本所在文件夹，这样以后靠「检索脚本目录」
        就能找到它，不必再记桌面上的绝对路径。解析放到后台线程，界面不卡。
        """
        if not path or not os.path.isfile(path):
            self._dnd_log("导入中止：文件不存在 %s" % path)
            return
        # 先校验是不是出行表，避免把错表复制进脚本目录、覆盖掉真正的数据源。
        probe = TravelData()
        if not probe.load(path) or sum(len(v) for v in probe.people.values()) == 0:
            self._dnd_log("不是有效的出行表，已忽略：%s" % os.path.basename(path))
            self._toast("这份文件不是出行表，已忽略\n（没有出发/到达日期，请拖入《TRAVELLING INFORMATION …》Excel）")
            return
        self._dnd_log("准备导入：%s" % path)
        target = path
        if import_file:
            try:
                if os.path.abspath(os.path.dirname(path)) != os.path.abspath(CODE_DIR):
                    dst = os.path.join(CODE_DIR, os.path.basename(path))
                    if os.path.abspath(dst) != os.path.abspath(path):
                        self._copy_file(path, dst)
                        target = dst
            except Exception as e:
                # 常见原因：Excel 正占着这个文件。复制失败也不影响直接读取
                _log("导入出行表失败：%s" % e)
                self._dnd_log("复制失败：%s" % e)
                self._toast("没能复制进脚本文件夹\n（多半是 Excel 正开着它）\n继续用原文件读取")
        self.after(30, lambda: self.refresh(force=True, async_=True))

    def _poll_drops(self):
        """主循环里取出拖进来的文件（此时不在 Windows 回调上下文中，安全）。
        顺便把各窗口的分层属性补回来——Tk 会不定期覆盖它们，圆角就会发黑。"""
        try:
            for win in (self, self._popup, self.mini):
                try:
                    if win is not None and win.winfo_exists():
                        set_win_alpha(win, 1.0, alpha_level(self))
                except Exception:
                    pass
        except Exception:
            pass
        shell32 = getattr(self, "_shell32", None) or ctypes.windll.shell32
        try:
            while self._drops:
                hdrop = self._drops.pop()
                try:
                    n = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                    self._dnd_log("收到拖放，共 %d 个" % n)
                    for i in range(n):
                        buf = ctypes.create_unicode_buffer(300)
                        shell32.DragQueryFileW(hdrop, i, buf, 300)
                        p = buf.value
                        self._dnd_log("  %s" % p)
                        if p.lower().endswith((".xlsx", ".xlsm")):
                            self._dnd_log("  是 Excel，开始导入")
                            self._import_file(p)
                        else:
                            self._dnd_log("  不是 Excel，忽略")
                except Exception as e:
                    self._dnd_log("拖放处理异常：%s" % e)
                    _log("dnd error %s" % e)
                finally:
                    try:
                        shell32.DragFinish(hdrop)
                    except Exception:
                        pass
            # OLE 路径：文件名已抽到主线程列表，这里消费
            ole = getattr(self, "_ole_files", None)
            if ole:
                while ole:
                    p = ole.pop()
                    self._dnd_log("OLE 收到：%s" % p)
                    if p.lower().endswith((".xlsx", ".xlsm")):
                        self._dnd_log("  是 Excel，开始导入")
                        self._import_file(p)
                    else:
                        self._dnd_log("  不是 Excel，忽略")
        except Exception as e:
            _log("poll error %s" % e)
        finally:
            self.after(300, self._poll_drops)

    def _import_file(self, path):
        """统一的导入入口：拖放和文件选择都走这里。"""
        self.load_path(path)

    def _copy_file(self, src, dst):
        """分块复制到临时文件，再原子替换目标。

        os.replace 本身支持覆盖已存在文件，不需要先 os.remove(dst)——
        先删后替换会在"删成功、替换失败"时把旧文件弄丢。失败时清理临时文件。
        """
        tmp = dst + ".tmp"
        try:
            with open(src, "rb") as fsrc, open(tmp, "wb") as fdst:
                while True:
                    chunk = fsrc.read(1024 * 256)
                    if not chunk:
                        break
                    fdst.write(chunk)
                fdst.flush()
                try:
                    os.fsync(fdst.fileno())
                except Exception:
                    pass
            os.replace(tmp, dst)   # 原子覆盖；失败时 dst 保持原样
        except Exception:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
            raise
        self._dnd_log("已复制到脚本目录：%s" % os.path.basename(dst))
        _log("已导入：%s" % dst)
        return dst

    def _dnd_log(self, msg):
        """拖放诊断日志，出问题时能查到到底有没有收到文件。"""
        try:
            fp = os.path.join(DATA_DIR, "_拖放日志.txt")
            if os.path.exists(fp) and os.path.getsize(fp) > 30000:
                os.remove(fp)                      # 别让日志无限长
            with open(fp, "a", encoding="utf-8") as f:
                f.write("%s  %s\n" % (dt.datetime.now().strftime("%m-%d %H:%M:%S"), msg))
        except Exception:
            pass

    def pick_file(self):
        from tkinter import filedialog
        p = filedialog.askopenfilename(title="选择出行计划表", initialdir=BASE_DIR,
                                       filetypes=[("Excel 文件", "*.xlsx;*.xlsm"), ("所有文件", "*.*")])
        if p:
            self.load_path(p)

    # ------------------------------------------------ v6 数据成功加载统一入口
    def _accept_loaded_data(self, data, announce=True):
        """同步/异步/Outlook/拖放所有入口共用；诊断与比较失败都不阻断展示。"""
        self._no_data = False
        try:
            self._run_data_checks(data, announce=announce)
        except Exception as e:
            _log("v6 data checks failed: %s" % e)
            self.diagnostics = []
            self.diff_result = None
        self.data = data
        self._apply_ignored()
        self.auto_learn()
        self._reset_search_box()
        self._render()

    def _run_data_checks(self, data, announce=True):
        cfg = self.cfg
        meta = getattr(data, "source_meta", {}) or {}
        h = meta.get("semantic_hash", "") or ""
        self.diagnostics = []
        self.diff_result = None
        self._anomaly_hash = h
        self._anomaly_reviewed = False
        store = TravelSnapshotStore(retention=cfg.get("travel_diff_retention", 30))
        self._snapshot_store = store
        try:
            self.diagnostics = TravelValidator(
                stale_days=cfg.get("anomaly_stale_days", 7),
                abnormal_days=cfg.get("abnormal_leave_days", 60)).validate(data)
        except Exception as e:
            _log("validator failed: %s" % e)
        try:
            self._anomaly_reviewed = bool(h) and store.reviewed_hash() == h
        except Exception:
            pass
        if not cfg.get("travel_diff_enabled", True):
            self.diff_result = {"same": True, "summary": "", "added": [],
                                "removed": [], "date_changed": [], "type_changed": []}
            return

        rowmap = {}
        for e in getattr(data, "raw_events", []) or []:
            rowmap.setdefault((e.get("person_key"), e.get("event_date"), e.get("event_type")),
                              e.get("row_no"))
        sid = time.strftime("%Y%m%d%H%M%S") + ("%06d" % int((time.time() % 1) * 1000000))
        # 每次加载都把当前 Excel 原件归档一份：用户是同名覆盖式更新，
        # 不趁现在留底，换表后上一版原件就再也调不出来了。
        archived = store.archive_excel(meta.get("source_path", ""), sid)
        snap = {
            "schema_version": 1,
            "snapshot_id": sid,
            "captured_at": time.time(),
            "source_file": meta.get("file_name", ""),
            "source_mtime": meta.get("file_mtime", ""),
            "filename_date": meta.get("filename_date", ""),
            "semantic_hash": h,
            "archived": archived,
            "name_variants": meta.get("name_variants", {}),
            "events": [{"person_key": k, "event_date": d.isoformat(),
                        "event_type": t, "source_row": rowmap.get((k, d.isoformat(), t), "")}
                       for k, evs in (data.people or {}).items() for d, t in evs],
        }
        empty = {"same": True, "summary": "", "added": [], "removed": [],
                 "date_changed": [], "type_changed": []}
        try:
            prev = store.latest()
            if prev is None:
                store.append(snap)
                self.diff_result = dict(empty, summary="已建立比较基线",
                                        cur_file=snap.get("source_file", ""),
                                        cur_archived=archived)
                if not getattr(self, "_baseline_toasted", False):
                    self._baseline_toasted = True
                    self._toast("已建立比较基线，从下一次更新开始记录变化")
                return
            if prev.get("semantic_hash") == h:
                # 内容没变时不能拿「刚存进去的当前快照」再比一次：重复刷新
                # 会让 prev 就是本次表，比出「最新 vs 最新」，把上一次真实
                # 对比（旧表→新表）从内存里覆盖掉，窗口就看不出差别了。
                # 沿用磁盘上针对这份快照保存的 diff；磁盘也没有才退回提示。
                saved = store.latest_diff()
                if saved and saved.get("cur_snapshot_id") == prev.get("snapshot_id"):
                    self.diff_result = saved
                elif not getattr(self, "diff_result", None):
                    self.diff_result = dict(empty, summary="与上一版计划内容一致",
                                            prev_file=prev.get("source_file", ""),
                                            cur_file=snap.get("source_file", ""),
                                            prev_archived=prev.get("archived", ""),
                                            cur_archived=archived)
                return
            diff = TravelDiffEngine.compare(prev, snap)
            # 写清对比双方是哪两份 Excel + 归档路径，弹窗里可一键调出上一版原件
            diff["prev_file"] = prev.get("source_file", "") or "上一份出行表"
            diff["cur_file"] = snap.get("source_file", "") or "当前出行表"
            diff["prev_archived"] = prev.get("archived", "") or ""
            diff["cur_archived"] = archived
            diff["prev_snapshot_id"] = prev.get("snapshot_id", "")
            diff["cur_snapshot_id"] = snap.get("snapshot_id", "")
            self.diff_result = diff
            store.append(snap)
            store.save_diff(diff)
            if not diff["same"] and announce:
                self._toast("出行计划已更新：%s" % diff["summary"])
        except Exception as e:
            _log("snapshot/diff failed: %s" % e)
            self.diff_result = dict(empty, summary="本次版本未纳入对比历史")
            if announce:
                self._toast("本次版本未纳入对比历史")

    def _diff_count(self):
        d = getattr(self, "diff_result", None) or {}
        # added/removed 按人合并后再数：同一人的离开+到达只算一个计划
        n = sum(len(TravelDiffEngine.merge_plan_events(d.get(k)))
                for k in ("added", "removed"))
        n += sum(len(d.get(k) or []) for k in ("date_changed", "type_changed"))
        return n

    def refresh(self, force=False, async_=False):
        # 始终以脚本目录里「最新」的出行表为准：新拖进来的会自然胜出，
        # 不用死守上次记住的路径（否则放了新表也不切换）
        # 每次重新定位一次数据目录：下载的出行表存在脚本所在文件夹（CODE_DIR），
        # 只用启动时的 BASE_DIR 可能看不到刚取回来的新表
        path = TravelData.find_file(find_base_dir())
        if not path:
            self._no_file()
            return
        try:
            mt = os.path.getmtime(path)
        except OSError:
            self._no_file()
            return
        if not force and self.data.path == path and abs(mt - self.data.mtime) < 0.5 and self.data.people:
            self._render()
            return
        if async_:
            self._load_async(path)
            return
        d = TravelData()
        if not d.load(path, self.book):
            self._no_file(d.error)
            return
        self._accept_loaded_data(d)

    # ------------------------------------------------ Outlook 取表（后台线程，失败一律静默）
    def _on_refresh(self, _e=None):
        """刷新（数据源菜单里）：数据源卡闪一下，先从 Outlook 取表，再读本地文件。"""
        self._pulse_source()
        self.fetch_outlook_async()
        self.refresh(force=True, async_=True)

    def fetch_outlook_async(self):
        """后台线程取表：COM 调用不能卡住界面；线程里要自己 CoInitialize（函数内已处理）。"""
        if getattr(self, "_fetching", False):
            return
        if not self.cfg.get("outlook_fetch", True):
            return
        self._fetching = True
        self._fetch_res = None

        def work():
            res = {"done": True, "path": None, "msg": None}
            try:
                res["path"], res["msg"] = outlook_fetch(CODE_DIR, self.cfg)
            except Exception as e:
                res["msg"] = "取表异常：%s" % e
            self._fetch_res = res

        threading.Thread(target=work, daemon=True).start()
        self.after(400, self._check_fetch)

    def _check_fetch(self):
        res = getattr(self, "_fetch_res", None)
        if not res or not res.get("done"):
            self.after(400, self._check_fetch)
            return
        self._fetching = False
        self._fetch_res = None
        path, msg = res.get("path"), res.get("msg")
        if path:
            self.save_cfg()          # outlook_fetch 会记下"已取到哪一封"，要落盘
            self.refresh(force=True)
            self._toast("出行表已更新：%s" % os.path.basename(path))
        elif msg:
            # Outlook 没开是用户能直接处理的情况，明确提示；其余（没装 pywin32、
            # 没有文件夹权限等）只记日志，不打扰
            if msg == OUTLOOK_NOT_RUNNING:
                self._toast(msg)
            else:
                _log("outlook: %s" % msg)

    # ------------------------------------------------ 后台加载（大文件也不卡界面）
    # 注意：Tkinter 不是线程安全的，工作线程里不能碰任何 Tk 调用（哪怕只是 after），
    # 否则会随机闪退。线程只写普通属性，由主线程轮询取结果。
    def _load_async(self, path):
        if getattr(self, "_loading", False):
            return
        self._loading = True
        try:
            self.foot_file.config(text="正在读取…")
        except Exception:
            pass
        self._pending = {"path": path, "data": None, "ok": False, "err": None, "done": False}

        def work():
            d = TravelData()
            ok = d.load(path, self.book)
            pend = self._pending
            if pend:
                pend["data"] = d
                pend["ok"] = ok
                pend["err"] = d.error
                pend["done"] = True

        threading.Thread(target=work, daemon=True).start()
        self.after(120, self._check_loaded)

    def _check_loaded(self):
        pend = getattr(self, "_pending", None)
        if not pend:
            self._loading = False
            return
        if not pend.get("done"):
            self.after(120, self._check_loaded)
            return
        self._loading = False
        self._pending = None
        path, d, ok, err = pend["path"], pend["data"], pend["ok"], pend["err"]
        if not ok:
            self._no_file(err or "读取失败")
            return
        self._accept_loaded_data(d)

    def _no_file(self, msg=None):
        self._no_data = True
        self.diagnostics = []
        self.diff_result = None
        self._anomaly_reviewed = False
        self._update_check_badge()
        if self.foot_file:
            self.foot_file.config(text=msg or "未找到出行计划表，可把 Excel 拖到窗口上")
        if self.foot_stat:
            self.foot_stat.config(text="")
        for s in self.sections.values():
            s["arr"].config(text="—", fg=SUB)
            s["dep"].config(text="—", fg=SUB)
            s["badge"].config(text="")
        self._paint()

    def _render(self, flip=False):
        self.today = dt.date.today()
        base = self.today + dt.timedelta(days=getattr(self, "_day_offset", 0))
        labels = ("今天", "明天", "后天") if self._day_offset == 0 else None
        for i, key in enumerate(self._day_key_list(getattr(self, "_travel_big", True))):
            if key not in self.sections:
                continue
            day = base + dt.timedelta(days=i)
            self._day_dates[key] = day
            self._render_day(key, day, labels[i] if labels and i < len(labels) else None)
        try:
            ts = dt.datetime.fromtimestamp(self.data.mtime).strftime("%m-%d %H:%M")
        except Exception:
            ts = ""
        on, off, gone = self.data.count_status(self.today, self.abnormal_days)
        # 「不计入统计」= 仍在册但离开已远超正常轮休(红色「已离开」) + 已手动「不再记录」隐藏的人
        not_counted = gone + len(self.hidden)
        # 文件名太长时截短显示（前缀都是 TRAVELLING INFORMATION，可以省），完整名放悬停提示
        fname = self.data.file_name or ""
        short = re.sub(r"^TRAVELLING\s+INFORMATION\s*", "", fname, flags=re.I) or fname
        if len(short) > 30:
            short = short[:28] + "…"
        if self.foot_file:
            self.foot_file.config(text="数据源：%s" % (short or "未找到出行表"))
        if self.foot_stat:
            self.foot_stat.config(text="在岗 %d · 休假 %d · 不计入统计 %d" % (on, off, not_counted))
        tip = "左键数据源：查看数据源表 / 刷新"
        tip += "\n完整文件名：%s" % (fname or "—")
        tip += "\n在岗/休假按出行表最后一条记录推算（到达=在岗，离开=休假）"
        tip += "\n不计入统计 = 离开已超 %d 天（红色「已离开」）%d 人 + 已「不再记录」隐藏 %d 人" % (
            self.abnormal_days, gone, len(self.hidden))
        if ts:
            tip += "\n读取于 " + ts
        if self.foot_card:
            Tooltip(self.foot_card, tip)
        self._update_check_badge()
        self._paint()
        self.do_search()

    def _fmt_names(self, names, max_show=2):
        if not names:
            return ""
        txt = "、".join(self.display(n) for n in names[:max_show])
        if len(names) > max_show:
            txt += " 等%d人" % len(names)
        return txt

    def display(self, en):
        return self.book.get(en) or en.title()

    # ------------------------------------------------ 搜索
    def _ph_clear(self, _e=None):
        if self._ph_on:
            self.entry.delete(0, "end")
            self.entry.config(fg=TEXT)
            self._ph_on = False

    def _ph_restore(self, _e=None):
        if not self.entry.get():
            self.entry.insert(0, self.PLACEHOLDER)
            self.entry.config(fg="#868E99")
            self._ph_on = True

    def _reset_search_box(self):
        """刷新数据后把搜索框恢复成真正的占位符状态（文本+颜色+标志一致）。"""
        self.search_var.set(self.PLACEHOLDER)
        try:
            self.entry.config(fg="#868E99")
        except Exception:
            pass
        self._ph_on = True

    def _schedule_search(self):
        """输入时防抖：停手 150ms 再查，边打字边重排会顿。"""
        if self._search_job:
            try:
                self.after_cancel(self._search_job)
            except Exception:
                pass
        self._search_job = self.after(150, lambda: self.do_search(run_batch=False))

    def _render_day(self, key, day, label=None):
        """只刷新一张日期卡的内容（翻牌动画在每张压到最扁的瞬间单独调它换内容）。"""
        if label is None:
            label = fmt_date_cn(day)
        dep, arr = self.data.events_on(day)
        s = self.sections[key]
        # 「今天/明天/后天」后面补上具体日期；翻到别的日子时 label 自带月日和星期，不再重复
        txt = ("%s %s 周%s" % (label, day.strftime("%m-%d"), WEEK_CN[day.weekday()])
               if label in ("今天", "明天", "后天") else label)
        s["title"].config(text=txt)
        # 星期已移到左侧标题里（"今天 09-22 周一"），徽标不再重复显示
        s["badge"].config(text="到%s／休%s" % (len(arr), len(dep)))
        s["arr"].config(text=self._fmt_names(arr) or "—", fg=TEXT if arr else SUB)
        s["dep"].config(text=self._fmt_names(dep) or "—", fg=TEXT if dep else SUB)
        if s.get("tip"):
            s["tip"].text = self._day_tip_text(day)

    # ------------------------------------------------ 功能菜单
    MODULE_NAMES = {"travel": "出行速览", "memo": "便签", "alarm": "倒计时"}

    def _module_on(self, key):
        return key in (self.cfg.get("module_order") or [])

    def _capsule_on(self, key):
        return key in (self.cfg.get("capsule_on") or [])

    def _module_state(self, key):
        """功能按钮三态：0=未启用 1=已上主页面 2=已激活桌面胶囊。"""
        if not self._module_on(key):
            return 0
        return 2 if self._capsule_on(key) else 1

    # 三态外观：未启用浅底常规字；上主页面深一点+粗体；激活胶囊实心主题色+白字+粗体。
    _MODULE_BTN_STYLE = {
        0: dict(mix=0.88, fg=None, bold=False, tip="单击：加到主页面；再点：激活桌面胶囊"),
        1: dict(mix=0.72, fg=None, bold=True, tip="已上主页面。单击：激活桌面胶囊；再点：关闭"),
        2: dict(mix=None,  fg="#FFFFFF", bold=True, tip="已上主页面+桌面胶囊。单击：关闭（一并移出主页面）"),
    }

    def show_more(self):
        """标题栏齿轮 -> 模块三态按钮 + 分隔线 + 「更多设置」（原独立设置页并入此处）。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        w = Popup(self, "功能", px(212), px(276))
        self._popup = w
        b = w.body
        pad = px(14)

        def row(label, state=0, command=None):
            r = tk.Frame(b, bg=BG)
            r.pack(fill="x", padx=pad, pady=(px(6), 0))
            st = self._MODULE_BTN_STYLE[state]
            bg = ACCENT_C if st["mix"] is None else _mix(ACCENT_C, BG, st["mix"])
            hover = ACCENT_D if st["mix"] is None else _mix(ACCENT_C, BG, 0.58)
            fg = st["fg"] or ACCENT_C
            btn = FlatButton(r, label, command=command, width=px(180), height=px(30),
                             bg=bg, hover=hover, fg=fg, radius=px(9), surface=BG,
                             font=_font(FS["head"], "bold" if st["bold"] else "normal"))
            btn.pack(side="left")
            Tooltip(btn, "%s\n%s" % (label, st["tip"]))

        row("管理久离人员", command=self._more_cleanup)
        for key in ("travel", "memo", "alarm"):
            row(self.MODULE_NAMES[key], self._module_state(key),
                lambda k=key: self._cycle_module(k))
        # 分隔线：把「模块开关」和「系统设置」两类操作视觉分开
        sep = tk.Frame(b, bg=_mix(BG, TEXT, 0.12), height=1)
        sep.pack(fill="x", padx=pad, pady=(px(10), px(2)))

        def open_more_settings():
            # 关掉本菜单，再打开独立设置窗（与新版本红点同步的是设置页自身）
            try:
                if self._popup and self._popup.winfo_exists():
                    self._popup.destroy()
            except Exception:
                pass
            self._popup = None
            self.open_settings()

        row("更多设置", command=open_more_settings)
        b.update_idletasks()
        # 这个菜单只有五行，按正文实测高度收紧底部留白，别留一大片空白。
        # pad 收到 16px 时同步减小 body 底部预留，保证最后一行不被裁掉。
        w.fit_to(b.winfo_reqheight(), min_h=px(120),
                 pad=px(16), bottom_pad=px(14))

    def _cycle_module(self, key):
        """三态循环：未启用 -> 上主页面 -> 激活桌面胶囊 -> 关闭（两处一起撤）。"""
        order = [k for k in (self.cfg.get("module_order") or []) if k in self.MODULE_NAMES]
        on = [k for k in (self.cfg.get("capsule_on") or []) if k in self.MODULE_NAMES]
        state = self._module_state(key)
        if state == 0:
            if key not in order:
                order.append(key)          # 先勾选的排前面 => 大模块
        elif state == 1:
            if key not in on:
                on.append(key)             # 保留在主页面，同时上桌面胶囊
        else:
            if key in order:
                order.remove(key)          # 关闭：模块与胶囊一起撤
            if key in on:
                on.remove(key)
        self.cfg["module_order"] = order
        self.cfg["capsule_on"] = on
        self.save_cfg()
        self._rebuild_modules()
        self._render()
        self._fit()
        # 胶囊栏数变了：重建已最小化的胶囊，让它按新的排列显示
        try:
            mini = getattr(self, "mini", None)
            if mini and mini.winfo_exists():
                self.cfg["mini_x"], self.cfg["mini_y"] = mini.winfo_x(), mini.winfo_y()
                mini.destroy()
                self.mini = MiniBar(self, home=(self.cfg["mini_x"], self.cfg["mini_y"]))
        except Exception:
            pass
        self.show_more()               # 重开菜单刷新三态外观

    def _toggle_module(self, key):
        """兼容旧调用：保留旧的两态切换语义（未启用<->上主页面）。"""
        order = [k for k in (self.cfg.get("module_order") or []) if k in self.MODULE_NAMES]
        if key in order:
            order.remove(key)          # 取消勾选：模块与数据源一起恢复原样
            on = [k for k in (self.cfg.get("capsule_on") or []) if k != key]
            self.cfg["capsule_on"] = on
        else:
            order.append(key)          # 先勾选的排前面 => 大模块
        self.cfg["module_order"] = order
        self.save_cfg()
        self._rebuild_modules()
        self._render()
        self._fit()
        self.show_more()

    def _more_cleanup(self):
        try:
            self._popup.destroy()
        except Exception:
            pass
        self._popup = None
        self.show_cleanup()

    # ------------------------------------------------ 模块骨架 + 拖拽排序
    def _rebuild_modules(self):
        """按勾选顺序重建模块：第一个=大模块，其余=小模块；窗口高度由 _fit 自适应。"""
        f = getattr(self, "modules_frame", None)
        if f is None:
            return
        # 销毁子控件会清空 Canvas 滚动位置。在动手前先记下来，交给随后 _fit() 恢复：
        # 操作便签/倒计时按钮后页面不该被刷回顶端，否则没法连续操作。
        view0 = getattr(self, "body_view", None)
        if view0 is not None:
            try:
                sr = [float(x) for x in view0.cv.cget("scrollregion").split()]
                self._keep_scroll = (view0.cv.yview()[0], sr[3] - sr[1] if len(sr) == 4 else 0)
            except Exception:
                self._keep_scroll = None
        for c in list(f.winfo_children()):
            if c is not getattr(self, "mod_tail", None):
                c.destroy()
        self.sections = {}
        self.foot_card = self.foot_file = self.foot_stat = None
        self.btn_up = self.btn_today = self.btn_down = None
        self._module_frames = {}
        order = [k for k in (self.cfg.get("module_order") or []) if k in self.MODULE_NAMES]
        self.module_order = order
        self._layout_plan()             # 用当前窗口高度重算各模块目标高度
        for idx, key in enumerate(order):
            big = (idx == 0)
            mf = tk.Frame(f, bg=BG)
            mf.pack(fill="x", before=self.mod_tail, pady=(0, px(6)))
            self._module_frames[key] = mf
            self._make_module_header(mf, key, big).pack(fill="x")
            if key == "travel":
                self._build_travel_module(mf, big)
            elif key == "memo":
                self._build_memo_module(mf, big)
            else:
                self._build_alarm_module(mf, big)
        if not order:
            tk.Label(f, text="点标题栏「功能」勾选模块", bg=BG, fg=SUB,
                     font=_font(FS["small"]), anchor="w").pack(fill="x", pady=(px(8), 0))
        # 新建的日期卡是空的，必须立刻渲染一遍，否则添加/切换/移动功能后看到空白
        try:
            self._render()
        except Exception:
            pass
        # 模块换过一批控件：滚动域交给随后 _fit() 刷新；滚轮走全局分发，无需重绑
        # 滚动位置由 _fit() 统一保存/恢复（所有操作最终都会走 _fit）。

    def _make_module_header(self, parent, key, big):
        r = tk.Frame(parent, bg=BG, height=px(20))
        r.pack_propagate(0)
        name = self.MODULE_NAMES.get(key, key)
        grip = tk.Label(r, text="≡ %s" % name,
                        bg=BG, fg=ACCENT_C, font=_font(FS["small"], "bold"),
                        anchor="w", cursor="fleur")
        grip.pack(side="left")
        grip._no_drag = True                 # 不让全局 bind_all 把窗口拖走
        grip.bind("<Button-1>", lambda e, k=key: self._module_drag_start(e, k))
        grip.bind("<B1-Motion>", self._module_drag_motion)
        grip.bind("<ButtonRelease-1>", self._module_drag_end)
        return r

    def _module_drag_start(self, event, key):
        self._mod_drag = key
        return "break"

    def _module_drag_motion(self, event):
        key = getattr(self, "_mod_drag", None)
        if not key:
            return "break"
        order = list(getattr(self, "module_order", []))
        if key not in order:
            return "break"
        idx = order.index(key)
        target = len(order) - 1
        for i, k in enumerate(order):
            mf = self._module_frames.get(k)
            if mf is None or not mf.winfo_exists():
                continue
            if event.y_root < mf.winfo_rooty() + mf.winfo_height() / 2.0:
                target = i
                break
        if target != idx:
            order.pop(idx)
            order.insert(target, key)
            self.module_order = order
            for k in order:                  # 实时换位置，松手后再按新顺序定大/小
                self._module_frames[k].pack(fill="x", before=self.mod_tail, pady=(0, px(6)))
        return "break"

    def _module_drag_end(self, event):
        if getattr(self, "_mod_drag", None):
            self.cfg["module_order"] = list(self.module_order)
            self.save_cfg()
            self._rebuild_modules()          # 顺序变了，大/小模块跟着换
            self._render()
            self._fit()
        self._mod_drag = None
        return "break"

    # ------------------------------------------------ 大/小模块：出行速览
    # ------------------------------------------------ v6 月历视图（仅大模块）
    def _init_calendar_month(self):
        raw = self.cfg.get("calendar_last_month") or ""
        try:
            y, m = [int(x) for x in raw.split("-")[:2]]
            if not (2000 <= y <= 2100 and 1 <= m <= 12):
                raise ValueError
        except Exception:
            y, m = self.today.year, self.today.month
        self._cal_year, self._cal_month = y, m

    def _cal_shift(self, delta):
        m, y = self._cal_month + delta, self._cal_year
        if m < 1:
            m, y = 12, y - 1
        elif m > 12:
            m, y = 1, y + 1
        self._cal_year, self._cal_month = y, m
        self.cfg["calendar_last_month"] = "%04d-%02d" % (y, m)
        self.save_cfg()
        self._draw_calendar()

    def _cal_this_month(self):
        self._cal_year, self._cal_month = self.today.year, self.today.month
        self.cfg["calendar_last_month"] = "%04d-%02d" % (self._cal_year, self._cal_month)
        self.save_cfg()
        self._draw_calendar()

    def set_travel_view(self, view, initial=False):
        """三日卡片与月历互切；不新增模块、不改 today 和 _day_offset。"""
        if not getattr(self, "_travel_big", True):
            return
        view = "calendar" if view == "calendar" else "days"
        self._travel_view = view
        if view != (self.cfg.get("travel_view") or "days"):
            self.cfg["travel_view"] = view
            self.save_cfg()
        days = getattr(self, "_big_days_frame", None)
        pg = getattr(self, "_big_pg", None)
        cal = getattr(self, "_big_cal_holder", None)
        tb = getattr(self, "_cal_toolbar", None)
        src = getattr(self, "_big_source_frame", None)
        before = {"before": src} if src is not None else {}
        for wd in (days, pg, cal, tb):
            if wd is not None:
                try:
                    wd.pack_forget()
                except Exception:
                    pass
        if view == "days":
            if days is not None:
                days.pack(fill="x", **before)
            if pg is not None:
                pg.pack(fill="x", pady=(px(2), 0), **before)
        else:
            if not hasattr(self, "_cal_year"):
                self._init_calendar_month()
            if tb is not None:
                tb.pack(fill="x", pady=(px(4), 0), **before)
            if cal is not None:
                cal.pack(fill="x", **before)
            self._draw_calendar()
        # 选中标记：选中项用实心主题色+白字并加粗，未选中用浅底深字。
        # FlatButton 是自绘 Canvas，config(bg=...) 不会改圆角填充，必须走 set_colors/set_fg。
        for btn, key in ((getattr(self, "btn_view_days", None), "days"),
                         (getattr(self, "btn_view_cal", None), "calendar")):
            if btn is None:
                continue
            on = (view == key)
            try:
                btn.set_colors(ACCENT_C if on else TINT_PAGER,
                               ACCENT_C if on else TINT_PAGER_HOVER)
                btn.set_fg("#FFFFFF" if on else ACCENT_C)
                btn.font = _font(FS["small"], "bold" if on else "normal")
                btn.set_text(btn.text)
            except Exception:
                pass
        if not initial:
            try:
                self._fit()
            except Exception:
                pass

    def _draw_calendar(self):
        holder = getattr(self, "_big_cal_holder", None)
        if holder is None or not hasattr(self, "_cal_year"):
            return
        for ch in list(holder.winfo_children()):
            ch.destroy()
        y, m = self._cal_year, self._cal_month
        self.lbl_cal_month.config(text="%d年%d月" % (y, m))
        first = dt.date(y, m, 1)
        start = first - dt.timedelta(days=first.weekday())   # 周一为第一列
        weeks = calendar.Calendar(firstweekday=0).monthdatescalendar(y, m)
        # 月历格子比原来高一些，并随大模块多出的高度继续长高（每多一行窗口给一格补一点）
        cell_h = px(34) + self._big_extra() // max(1, len(weeks))
        head_h = px(18)
        cv = tk.Canvas(holder, width=self.cw, height=head_h + len(weeks) * cell_h,
                       bg=BG, highlightthickness=0)
        cv.pack(fill="x")
        col_w = self.cw / 7.0
        for c, name in enumerate("一二三四五六日"):
            cv.create_text((c + 0.5) * col_w, head_h / 2, text=name,
                           fill=SUB, font=_font(FS["tiny"]))
        try:
            counts = CalendarIndex(self.data.people).month_counts(y, m)
        except Exception:
            counts = {}
        self._cal_cells = []
        for r, week in enumerate(weeks):
            for c, day in enumerate(week):
                x1, x2 = c * col_w + px(1), (c + 1) * col_w - px(1)
                y1 = head_h + r * cell_h + px(1)
                y2 = head_h + (r + 1) * cell_h - px(1)
                inside = (day.year == y and day.month == m)
                dep, arr = counts.get(day, (0, 0)) if inside else (0, 0)
                cv.create_rectangle(x1, y1, x2, y2, fill=CARD if inside else BG,
                                    outline=ACCENT_C if day == self.today else BORDER)
                fg = ACCENT_C if day == self.today else (TEXT if inside else SUB)
                cv.create_text(x1 + px(6), y1 + px(7), text=str(day.day),
                               fill=fg, font=_font(FS["tiny"], "bold"), anchor="w")
                if arr or dep:
                    cv.create_oval(x1 + px(6), y2 - px(10), x1 + px(11), y2 - px(5),
                                   fill=GREEN, outline="")
                    cv.create_oval(x1 + px(14), y2 - px(10), x1 + px(19), y2 - px(5),
                                   fill=ORANGE, outline="")
                    cv.create_text(x2 - px(4), y2 - px(8),
                                   text="%d/%d" % (arr, dep), fill=fg,
                                   font=_font(FS["tiny"]), anchor="e")
                self._cal_cells.append((day, (x1, y1, x2, y2)))
        cv.bind("<Button-1>", self._on_cal_click)

    def _on_cal_click(self, ev):
        hit = None
        for day, (x1, y1, x2, y2) in getattr(self, "_cal_cells", []):
            if x1 <= ev.x <= x2 and y1 <= ev.y <= y2:
                hit = day
                break
        if not hit:
            return
        if hit.year != self._cal_year or hit.month != self._cal_month:
            self._cal_year, self._cal_month = hit.year, hit.month
            self.cfg["calendar_last_month"] = "%04d-%02d" % (hit.year, hit.month)
            self.save_cfg()
            self._draw_calendar()
        self.show_day_list(day=hit)

    def _build_travel_module(self, parent, big):
        self._travel_big = big   # 大模块按预算显示若干天（默认 3）；小模块 1 天、翻页 ±1
        if big:
            # v6：仅大模块提供「三日速览｜月历」切换；小模块保持原来的单日卡片。
            vf = tk.Frame(parent, bg=BG)
            vf.pack(fill="x")
            bw = max(px(72), (self.cw - px(8)) // 2)
            self.btn_view_days = FlatButton(
                vf, "三日速览", command=lambda: self.set_travel_view("days"),
                width=bw, height=px(20), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                fg=ACCENT_C, radius=px(7), surface=BG, font=_font(FS["small"]))
            self.btn_view_days.pack(side="left")
            self.btn_view_cal = FlatButton(
                vf, "月历", command=lambda: self.set_travel_view("calendar"),
                width=bw, height=px(20), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                fg=ACCENT_C, radius=px(7), surface=BG, font=_font(FS["small"]))
            self.btn_view_cal.pack(side="left", padx=(px(8), 0))
            mf = tk.Frame(parent, bg=BG)
            self._cal_toolbar = mf
            mini_opt = dict(width=px(30), height=px(20), bg=TINT_PAGER,
                            hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(7),
                            surface=BG, font=_font(FS["small"]))
            FlatButton(mf, "◀", command=lambda: self._cal_shift(-1),
                       **mini_opt).pack(side="left")
            self.lbl_cal_month = tk.Label(mf, text="", bg=BG, fg=TEXT,
                                          font=_font(FS["small"], "bold"))
            self.lbl_cal_month.pack(side="left", padx=(px(6), px(6)))
            FlatButton(mf, "▶", command=lambda: self._cal_shift(1),
                       **mini_opt).pack(side="left")
            FlatButton(mf, "回到本月", command=self._cal_this_month,
                       width=px(66), height=px(20), bg=TINT_PAGER,
                       hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(7),
                       surface=BG, font=_font(FS["small"])).pack(side="right")
        df = tk.Frame(parent, bg=BG)
        df.pack(fill="x")
        self.days_frame = df
        self.sections = {}
        day_count = self._travel_day_count(big)
        # 卡片数取整后剩下的零头摊到卡片间距（不碰卡片高度），避免底部留大块空白。
        leftover = (self._module_target("travel", big) - self._travel_fixed_h(big)
                    - day_count * self._travel_card_unit(big))
        self._travel_gap_extra = min(max(0, leftover // max(1, day_count)), px(8))
        for key in self._day_key_list(big):
            self.sections[key] = self._make_day(df, key, compact=not big,
                                                gap_extra=self._travel_gap_extra)

        pg = tk.Frame(parent, bg=BG)
        pg.pack(fill="x", pady=(px(2), 0))
        gap = px(6)
        mid_w = max(px(64), (self.cw - 2 * gap) // 4)
        side_w = max(px(60), (self.cw - 2 * gap - mid_w) // 2)
        btn_opt = dict(height=px(20) if not big else px(22), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                       radius=px(11), fg=ACCENT_C, surface=BG,
                       font=_font(FS["small"]))
        self.btn_up = FlatButton(pg, "▲ 过去", command=lambda: self._page(-1),
                                 width=side_w, **btn_opt)
        self.btn_up.pack(side="left")
        self.btn_today = FlatButton(pg, "回到今天", command=self._go_today,
                                    width=mid_w, **btn_opt)
        self.btn_today.pack(side="left", padx=(gap, 0))
        self.btn_down = FlatButton(pg, "未来 ▼", command=lambda: self._page(1),
                                   width=side_w, **btn_opt)
        self.btn_down.pack(side="right")
        if big:
            self._big_days_frame = df
            self._big_pg = pg
            self._big_cal_holder = tk.Frame(parent, bg=BG)
        self._make_source_card(parent, not big)   # 数据源跟着出行速览走
        if big:
            view = self.cfg.get("travel_view") or "days"
            if view not in ("days", "calendar"):
                view = "days"
            self.set_travel_view(view, initial=True)

    def _make_source_card(self, parent, compact=False):
        foot = tk.Frame(parent, bg=BG)
        foot.pack(fill="x")
        if not compact:
            self._big_source_frame = foot
        h = px(40) if compact else px(48)
        fc = RoundCard(foot, radius=10, fill=TINT_FOOT, outline=TINT_FOOT_BD,
                       bg=BG, width=self.cw, height=h)
        fc.pack(fill="x")
        y1, y2 = (px(4), px(21)) if compact else (px(7), px(25))
        # 数据源卡不再放「数据检查」按钮（用户基本不用），文件名占满整行宽度。
        bw = 0
        self.foot_file = tk.Label(fc, text="", bg=TINT_FOOT, fg="#3C4A5C",
                                  font=_font(FS["small"]), anchor="w")
        self.foot_file.place(x=px(12), y=y1, width=self.cw - px(24) - bw, height=px(16))
        self.foot_stat = tk.Label(fc, text="", bg=TINT_FOOT, fg="#4A5C73",
                                  font=_font(FS["small"], "bold"), anchor="w")
        self.foot_stat.place(x=px(12), y=y2, width=self.cw - px(24), height=px(16))
        self.foot_card = fc
        self._check_btn = None
        for wd in (fc, self.foot_file, self.foot_stat):
            wd.bind("<Button-3>", self._source_menu)
            wd.bind("<Button-1>", self._source_menu)

    # ------------------------------------------------ 大/小模块：便签（Windows Sticky Notes 风格）
    NOTE_COLORS = ("#FFF3B0", "#FFE0E0", "#DFF3E4", "#E3EFFF", "#F3E3FF")

    def _big_base_h(self):
        """大模块内容区默认高度基准 = 三日速览三张卡片的区域，所有大模块统一按它。"""
        return px(88) * 3 + px(8) * 3

    # -------------------------------- 高度预算（大/小模块一起自适应）
    # 用户要的是「窗口里所有模块都能看到、尽量不滚动、也别留大片空白」。
    # 卡片高度必须保持 v5（小 62 / 大 88），大模块出行速览至少三日；
    # 所以窗口大就多塞卡片/拉长列表，窗口小优先压缩小模块的便签/倒计时列表。
    def _travel_card_unit(self, big):
        return (px(88) + px(8)) if big else (px(62) + px(5))

    def _travel_fixed_h(self, big):
        """出行模块除卡片外的固定高度：模块头 + 视图切换 + 翻页 + 数据源。"""
        h = px(20) + px(6) + (px(20) + px(2)) + (px(48) if big else px(40))
        if big:
            h += px(20)                              # 三日速览 / 月历切换行
        return h

    def _list_fixed_h(self, key):
        """便签/倒计时除列表外的固定高度：模块头 + 新建/页签行 + 模块间距。"""
        if key == "memo":
            return px(20) + px(22) + px(6)
        return px(20) + px(20) + px(6)

    def _list_pref_h(self, key, big):
        if key == "memo":
            return self._big_base_h() if big else px(180)
        return self._big_base_h() if big else px(150)

    def _list_min_h(self, key, big=False):
        """极端小窗口下的最小列表高度：至少容得下一条内容/空状态按钮。

        大模块保留正常下限；小模块（便签/倒计时）可以砍到只留一行的高度，
        把空间让给必须保持三日的大模块出行速览。
        """
        if big:
            return px(44) if key == "memo" else px(36)
        return px(30)

    def _module_pref_h(self, key, big):
        """模块「默认」高度：出行=三日卡，便签/倒计时=三日卡大小的列表。"""
        if key == "travel":
            return self._travel_fixed_h(big) + self._travel_card_unit(big) * (3 if big else 1)
        return self._list_fixed_h(key) + self._list_pref_h(key, big)

    def _module_min_h(self, key, big):
        """模块可压缩到的最小高度；大模块出行速览始终保持三日卡片。"""
        if key == "travel":
            n = 3 if big else 1           # 三日速览是最低配置，不能再减卡片
            return self._travel_fixed_h(big) + self._travel_card_unit(big) * n
        return self._list_fixed_h(key) + self._list_min_h(key, big)

    def _layout_plan(self):
        """按当前可用高度给每个模块分配目标高度，优先保持默认尺寸。

        预算由 _fit() 按真实 body 高度写入 _layout_budget；首次构建还没有预算时，
        按全默认高度排。窗口比默认小：按可压缩比例收缩；窗口比默认大：平均分摊
        增量。整数余数给小数部分最大的模块，保证各模块高度相加贴近可用高度。
        """
        order = [k for k in (getattr(self, "module_order", None) or []) if k in self.MODULE_NAMES]
        self._module_targets = {}
        if not order:
            return
        prefs, mins = [], []
        for idx, key in enumerate(order):
            big = (idx == 0)
            prefs.append(self._module_pref_h(key, big))
            mins.append(self._module_min_h(key, big))
        budget = getattr(self, "_layout_budget", None)
        if budget is None:
            targets = list(prefs)
        else:
            total_pref, total_min = sum(prefs), sum(mins)
            budget = max(total_min, int(budget)) if budget < total_min else int(budget)
            if budget >= total_pref:
                delta = budget - total_pref
                parts = [delta / len(order)] * len(order)
            else:
                delta = total_pref - budget
                caps = [max(0, prefs[i] - mins[i]) for i in range(len(order))]
                total_cap = sum(caps)
                parts = [(caps[i] * delta / total_cap) if total_cap else 0
                         for i in range(len(order))]
            base = [int(x) for x in parts]
            rem = delta - sum(base)
            for i in sorted(range(len(order)), key=lambda j: parts[j] - base[j], reverse=True)[:rem]:
                base[i] += 1
            if budget >= total_pref:
                targets = [prefs[i] + base[i] for i in range(len(order))]
            else:
                targets = [prefs[i] - base[i] for i in range(len(order))]
        self._module_targets = {key: targets[i] for i, key in enumerate(order)}

    def _module_target(self, key, big):
        """取模块分配到的目标高度；没有预算时回落到默认高度。"""
        val = (getattr(self, "_module_targets", None) or {}).get(key)
        return int(val) if val else self._module_pref_h(key, big)

    def _win_extra(self):
        """兼容旧调用：窗口高度相对默认布局多出的总高度。"""
        budget = getattr(self, "_layout_budget", None)
        if budget is None:
            return 0
        order = [k for k in (getattr(self, "module_order", None) or []) if k in self.MODULE_NAMES]
        total_pref = sum(self._module_pref_h(k, i == 0) for i, k in enumerate(order))
        return max(0, int(budget) - total_pref)

    def _module_extra(self):
        """兼容旧调用：单个模块从默认高度分到的增量。"""
        n = len(getattr(self, "module_order", None) or [])
        return self._win_extra() // max(1, n)

    def _big_extra(self):
        """大模块（月历）相对默认高度多出的份额，只取大模块自己的预算。"""
        order = [k for k in (getattr(self, "module_order", None) or []) if k in self.MODULE_NAMES]
        if not order:
            return 0
        key = order[0]
        return max(0, self._module_target(key, True) - self._module_pref_h(key, True))

    def _list_extra(self, big=False):
        """兼容旧调用：大/小模块都按同一份预算处理。"""
        return self._module_extra()

    def _travel_day_count(self, big):
        """出行速览要显示的日期卡张数；卡片本身始终维持 v5 高度。

        大模块默认 3 张且最少 3 张，窗口宽裕时加第 4/5 张（上限 9）；
        小模块固定 1 张、逐日翻页。张数只由分配给出行模块的目标高度决定。
        """
        if not big:
            return 1
        target = self._module_target("travel", True)
        avail = target - self._travel_fixed_h(True)
        n = avail // max(1, self._travel_card_unit(True))
        return int(max(3, min(n, 9)))

    def _day_key_list(self, big=None):
        """按当前卡片张数给出日期卡的 key 列表：today / t1 / t2 / t3 ..."""
        if big is None:
            big = getattr(self, "_travel_big", True)
        n = self._travel_day_count(big)
        return ["today"] + ["t%d" % i for i in range(1, n)]

    def _notes_scroll(self, parent, big):
        # 新建 + 两个页签 + 张数统计压在同一行，省下一整行垂直空间。
        # 用 place 精确分宽，避免 pack 在窄窗口下互相抢占导致页签被挤掉。
        head = tk.Frame(parent, bg=BG, height=px(22))
        head.pack(fill="x")
        head.pack_propagate(False)
        FlatButton(head, "＋ 新建便签", command=self._add_note, width=px(84),
                   height=px(20), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                   fg=ACCENT_C, radius=px(7), surface=BG,
                   font=_font(FS["small"])).place(x=0, y=px(1))
        notes = self.cfg.get("notes") or []
        if getattr(self, "note_view", "today") == "all":
            shown = notes
        else:
            # 空白便签也要留在今日视图，否则刚点「新建便签」就没地方写字。
            # 已完成的不再占今日待办；未完成但已过期的照常留下，渲染时标红提醒。
            shown = [n for n in notes
                     if not str(n.get("text") or "").strip()
                     or self._note_due_today(n)
                     or self._note_overdue(n)]
        cnt_w = px(34)
        tk.Label(head, text="%d 张" % len(shown), bg=BG, fg=SUB,
                 font=_font(FS["small"]), anchor="e").place(
                     x=max(0, self.cw - cnt_w), y=px(1), width=cnt_w, height=px(20))
        tab_w = max(px(44), (self.cw - px(84) - cnt_w - px(8)) // 2)
        tab_opt = dict(width=tab_w, height=px(20), radius=px(7),
                       surface=BG, font=_font(FS["small"]))

        def tab(label, view, x):
            on = getattr(self, "note_view", "today") == view
            b = FlatButton(head, label, command=lambda: self._set_note_view(view),
                           bg=ACCENT_C if on else TINT_PAGER,
                           hover=ACCENT_C if on else TINT_PAGER_HOVER,
                           fg="#FFFFFF" if on else ACCENT_C, **tab_opt)
            b.place(x=x, y=px(1))
            return b

        self._note_tab_today = tab("今日待办", "today", px(88))
        self._note_tab_all = tab("全部便签", "all", px(90) + tab_w)
        sc = ScrollBody(parent, self.cw, px(20), BG)
        sc.pack(fill="x")
        for n in shown:
            self._render_note(sc.inner, n, big)
        # 空状态引导：大模块把分配到的高度填满，空白里给出灰字提示 / 新建按钮，
        # 既避免大片死白，也告诉用户下一步能做什么。小模块只占一小段，保持紧凑。
        cap = max(self._list_min_h("memo", big),
                  self._module_target("memo", big) - self._list_fixed_h("memo"))
        if not shown:
            emp_h = min(cap, max(px(34), cap - px(10)))
            emp = tk.Frame(sc.inner, bg=BG, height=emp_h)
            emp.pack(fill="x")
            emp.pack_propagate(False)
            if getattr(self, "note_view", "today") == "all":
                FlatButton(emp, "＋ 新建待办便签", command=self._add_note,
                           width=px(140),
                           height=min(px(28), max(px(20), emp_h - px(2))),
                           bg=TINT_PAGER, hover=TINT_PAGER_HOVER, fg=ACCENT_C,
                           radius=px(9), surface=BG,
                           font=_font(FS["body"])).pack(expand=True)
            else:
                tk.Label(emp, text="今日还没有待办哦", bg=BG, fg=SUB,
                         font=_font(FS["body"])).pack(expand=True)
        sc.bind_wheel()
        sc.update_idletasks()
        content = sc.measure_content()
        # 视口高度取内容实际高度（上限 cap）：有内容就按内容撑、超出在模块内滚；
        # 空状态那一段本身已经按 cap 撑开，所以大模块会填满分配到的空间、不留白。
        h = max(px(24), min(content, cap))
        sc.set_height(h)
        try:
            sc.cv.configure(scrollregion=(0, 0, sc._sw - sc._bar_w, content))
        except Exception:
            pass
        return sc

    def _build_memo_module(self, parent, big):
        self._notes_scroll(parent, big)

    # 便签字号从页面统一字号表派生：大模块高一档、小模块低一档。
    NOTE_FS = {"big": FS["head"], "small": FS["body"]}
    NOTE_ICON = 14                      # 图标 14px 基准，随字体倍率缩放

    def _note_font(self, done=False, big=True):
        """便签正文字体；完成态加删除线，字号始终随字体倍率变化。"""
        size = self.NOTE_FS["big" if big else "small"]
        kw = {"family": FAMILY,
              "size": max(7, int(round(size * S * FONT_SCALE)))}
        if done:
            kw["overstrike"] = 1
        return tkfont.Font(**kw)

    def _note_icon_font(self):
        """图标字形随两个滑块一起缩放，始终装得进图标框。"""
        return _font(max(8, int(round(11 * ICON_SCALE))))  # _font() 已含字号倍率

    def _note_layout(self, note, big, font=None):
        """统一算折行宽度/真实行高/卡片高度；间距随图标实际尺寸放大，绝不挤在一起。"""
        f = font or self._note_font(big=big)
        ico = fpx(self.NOTE_ICON)
        gap = max(px(6), int(round(ico * 0.30)))   # 图标越大，间距越宽
        chk = ico + gap
        if big:
            # 大模块图标独占顶部一行，文字上下留白相等 → 文字落在卡片正中
            txt_w = max(px(14), self.cw - px(46) - ico)
        else:
            # 小模块图标在右上与正文同行，正文先扣掉四个图标和彼此间距
            txt_w = max(px(14), self.cw - px(46) - chk - 4 * ico - 4 * gap)
        lines = len(self._wrap_cjk(note.get("text") or " ", txt_w, f).split("\n"))
        line_h = max(px(14), int(f.metrics("linespace")))   # 用字体真实行高
        text_h = lines * line_h + px(2)                     # 给字体下沿留 2px
        # 上限跟着倍率放大，否则拉大字号后卡片不够高，文字会被挤回图标区
        zoom = max(FONT_SCALE, ICON_SCALE)
        if big:
            top = ico + gap + px(5)     # 图标栏加高后仍与正文留出空隙
            need = 2 * top + text_h
            h = int(clamp(need, px(50), max(int(px(172) * zoom), need)))
        else:
            top = 0
            need = text_h + 2 * gap
            h = int(clamp(need, px(36), max(int(px(92) * zoom), need)))
        text_y = max(0, (h - text_h) // 2)                  # 整张便签垂直正中
        return f, txt_w, lines, line_h, top, text_h, h, ico, gap, text_y

    def _note_height(self, note, big):
        """按内容多少算便签高度：短便签紧凑、长便签长开，超过上限由滚动区接管。"""
        return self._note_layout(note, big)[6]

    def _render_note(self, parent, note, big):
        (fmsg, txt_w, lines, line_h, top, text_h, h,
         ico, gap, text_y) = self._note_layout(note, big)
        color = note.get("color") or self.NOTE_COLORS[0]
        card = RoundCard(parent, radius=8, fill=color,
                         outline=_mix(color, "#000000", 0.12), bg=BG)
        card.pack(fill="x", pady=(0, px(6)))
        card.config(height=h)
        wid = self.cw - px(46)
        if big:
            bar = tk.Frame(card, bg=color)
            bar.place(x=px(6), y=px(3), width=wid, height=ico + px(6))
            for c in self.NOTE_COLORS:
                dot = tk.Label(bar, text="●", fg=c, bg=color, cursor="hand2",
                               font=_font(FS["small"]))
                dot.bind("<Button-1>", lambda e, cc=c: self._note_color(note, cc))
                dot._no_drag = True
                dot.pack(side="left")
            rtxt = self._repeat_text(note)
            # 从右往左 pack：✕ → 🔁 → ⏰ → 📅，视觉左到右就是 📅 ⏰ 🔁 ✕
            dele = tk.Label(bar, text="✕", fg="#8A6D3B", bg=color, cursor="hand2",
                            font=self._note_icon_font())
            dele.bind("<Button-1>", lambda e: self._note_delete(note))
            dele._no_drag = True
            dele.pack(side="right")
            if rtxt:
                tk.Label(bar, text=rtxt, bg=color, fg="#8A6D3B",
                         font=_font(FS["tiny"]), cursor="hand2").pack(side="right", padx=(0, px(2)))
            rec = tk.Label(bar, text="🔁", fg=ACCENT_C if rtxt else "#8A6D3B",
                           bg=color, cursor="hand2", font=self._note_icon_font())
            rec.bind("<Button-1>", lambda e: self._edit_note_repeat(note))
            rec._no_drag = True
            rec.pack(side="right")
            Tooltip(rec, ("重复：" + rtxt) if rtxt else "设置重复周期，点此修改")
            clock = tk.Label(bar, text="⏰",
                             fg=ACCENT_C if note.get("time") else "#8A6D3B",
                             bg=color, cursor="hand2",
                             font=self._note_icon_font())
            clock.bind("<Button-1>", lambda e: self._edit_note_time(note))
            clock._no_drag = True
            clock.pack(side="right")
            Tooltip(clock, ("提醒时间 " + note["time"] + "，点此修改") if note.get("time")
                    else "设置提醒时间，点此修改")
            cal = tk.Label(bar, text="📅",
                           fg=ACCENT_C if note.get("date") else "#8A6D3B",
                           bg=color, cursor="hand2",
                           font=self._note_icon_font())
            cal.bind("<Button-1>", lambda e: self._edit_note_date(note))
            cal._no_drag = True
            cal.pack(side="right")
            Tooltip(cal, ("提醒日期 " + note["date"] + "，点此修改") if note.get("date")
                    else "设置提醒日期，点此修改")
        else:
            ico_w, ico_h = ico, ico + px(6)   # 框高留足，emoji 底部不被裁
            ico_y = max(0, (h - ico_h) // 2)
            right = self.cw - px(8)
            places = {}
            for key in ("dele", "rec", "clock", "cal"):   # 从右往左排：✕ 🔁 ⏰ 📅
                places[key] = right - ico_w
                right -= ico_w + gap
            cal = tk.Label(card, text="📅",
                           fg=ACCENT_C if note.get("date") else "#8A6D3B",
                           bg=color, cursor="hand2",
                           font=self._note_icon_font())
            cal.place(x=places["cal"], y=ico_y, width=ico_w, height=ico_h)
            cal.bind("<Button-1>", lambda e: self._edit_note_date(note))
            cal._no_drag = True
            Tooltip(cal, ("提醒日期 " + note["date"] + "，点此修改") if note.get("date")
                    else "设置提醒日期，点此修改")
            rtxt = self._repeat_text(note)
            rec = tk.Label(card, text="🔁", fg=ACCENT_C if rtxt else "#8A6D3B",
                           bg=color, cursor="hand2", font=self._note_icon_font())
            rec.place(x=places["rec"], y=ico_y, width=ico_w, height=ico_h)
            rec.bind("<Button-1>", lambda e: self._edit_note_repeat(note))
            rec._no_drag = True
            Tooltip(rec, ("重复：" + rtxt) if rtxt else "设置重复周期，点此修改")
            clock = tk.Label(card, text="⏰",
                             fg=ACCENT_C if note.get("time") else "#8A6D3B",
                             bg=color, cursor="hand2",
                             font=self._note_icon_font())
            clock.place(x=places["clock"], y=ico_y, width=ico_w, height=ico_h)
            clock.bind("<Button-1>", lambda e: self._edit_note_time(note))
            clock._no_drag = True
            Tooltip(clock, ("提醒时间 " + note["time"] + "，点此修改") if note.get("time")
                    else "设置提醒时间，点此修改")
            dele = tk.Label(card, text="✕", fg="#8A6D3B", bg=color, cursor="hand2",
                            font=self._note_icon_font())
            dele.place(x=places["dele"], y=ico_y, width=ico_w, height=ico_h)
            dele.bind("<Button-1>", lambda e: self._note_delete(note))
            dele._no_drag = True
        done = bool(note.get("done"))
        # 空便签不给勾选框：写着内容的才需要标记完成。
        has_text = bool((note.get("text") or "").strip())
        state = {"h": h, "ty": text_y, "th": text_h, "tw": txt_w,
                 "has": has_text, "chk": None, "font": fmsg}

        def make_chk(cw, cy):
            c = tk.Label(card, text="☑" if done else "☐", bg=color,
                         fg=ACCENT_C if done else "#8A6D3B", cursor="hand2",
                         font=_font(self.NOTE_FS["big" if big else "small"]))
            c.place(x=px(8), y=cy, width=cw, height=cw)
            c.bind("<Button-1>", lambda e: self._note_toggle_done(note))
            c._no_drag = True
            Tooltip(c, "已完成，点此恢复" if done else "标记完成")
            return c

        if has_text:
            state["chk"] = make_chk(ico, text_y + max(0, (text_h - ico) // 2))
        txt_x = px(8) + ico + gap if has_text else px(8)
        overdue = self._note_overdue(note)
        fg = SUB if done else ("#D32F2F" if overdue else "#4A3B12")  # 逾期未完成→红字提醒
        txt = tk.Text(card, bd=0, highlightthickness=0, bg=color,
                      fg=fg,
                      font=self._note_font(done, big), wrap="char", relief="flat")
        txt.place(x=txt_x, y=text_y, width=txt_w, height=text_h)
        txt.insert("1.0", note.get("text") or "")

        def sync_layout():
            """只在当前卡片内挪控件，不重建模块：输入时不闪、不丢焦点。"""
            _f, tw, _lines, _lh, _top, th, nh, iw, gp, ty = self._note_layout(
                note, big, state["font"])   # 复用同一个 Font，按键时不新建字体对象
            has = bool((note.get("text") or "").strip())
            if (nh != state["h"] or ty != state["ty"] or th != state["th"]
                    or tw != state["tw"] or has != state["has"]):
                card.config(height=nh)
                txt.place(x=(px(8) + iw + gp if has else px(8)),
                          y=ty, width=tw, height=th)
                cy = ty + max(0, (th - iw) // 2)
                if has and state["chk"] is None:
                    state["chk"] = make_chk(iw, cy)
                elif not has and state["chk"] is not None:
                    state["chk"].destroy()
                    state["chk"] = None
                if state["chk"] is not None:
                    state["chk"].place(x=px(8), y=cy, width=iw, height=iw)
                state.update(h=nh, ty=ty, th=th, tw=tw, has=has)
                self._fit()

        def save(_e=None, final=False):
            note["text"] = txt.get("1.0", "end").rstrip("\n")
            archived = False
            if final:
                # 先设好日期再写字的情况：离开输入框时才归档，避免输入中途重建
                archived = self._note_archived_today(note)
                self._cancel_note_save()
                self.save_cfg()
            else:
                self._schedule_note_save()   # 落盘也防抖，避免每敲一个字写一次文件
            sync_layout()
            if final:
                if archived:
                    self._rebuild_modules()
                    self._render()
                    self._fit()
                self._refresh_note_capsule()
                if archived:
                    self._note_hint("已放入全部便签")

        txt.bind("<FocusOut>", lambda e: save(final=True))
        txt.bind("<KeyRelease>", lambda e: save(final=False))
        # tk.Text 在 class 层自带 <MouseWheel> 绑定，会抢在 bind_all 之前把滚轮
        # 吃掉——鼠标停在便签文字上时列表就滚不动。在 widget 层截获并交给统一
        # 分发（列表优先、到头再滚页面），再 break 阻止 Text 自己滚动。
        def _note_wheel(_e=None):
            self._wheel_global(_e)
            return "break"
        txt.bind("<MouseWheel>", _note_wheel)
        txt._no_drag = True

    def _cancel_note_save(self):
        job = getattr(self, "_note_save_job", None)
        if job:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        self._note_save_job = None

    def _schedule_note_save(self):
        """输入过程中先只改内存，停手后再落盘；不再每次按键重建界面。"""
        self._cancel_note_save()
        try:
            self._note_save_job = self.after(450, self._flush_note_save)
        except Exception:
            self._note_save_job = None
            self.save_cfg()

    def _flush_note_save(self):
        self._note_save_job = None
        self.save_cfg()

    def _refresh_note_capsule(self):
        """便签内容改完后刷新胶囊待办数（便签在胶囊里显示时刷新）。"""
        try:
            mini = getattr(self, "mini", None)
            if mini and mini.winfo_exists() and "memo" in mini._capsule_keys():
                mini._paint()
        except Exception:
            pass

    def _reset_repeat_notes_done(self):
        """重复便签勾选完成后，到下一个到期日自动恢复未完成，重新进入「今日待办」。

        判定依据：done_log 里最近一次完成日期早于今天，且按重复规则今天到期
        （忽略 done 标志）。当天刚勾选的保持完成，不会当场复活；无 done_log 的
        老数据不动，避免误改用户主动勾选的历史便签。
        """
        today = dt.date.today()
        changed = False
        for note in self.cfg.get("notes") or []:
            if not note.get("done") or not (note.get("repeat") or {}).get("unit"):
                continue
            log = note.get("done_log") or []
            if not log:
                continue
            try:
                last = dt.datetime.strptime(str(log[-1]), "%Y-%m-%d").date()
            except Exception:
                continue
            if last >= today:       # 今天完成：保持已完成，不当天复活
                continue
            probe = dict(note)
            probe["done"] = False
            if self._note_due_today(probe, today):
                note["done"] = False
                note["fired"] = ""
                changed = True
        if changed:
            self.save_cfg()

    def _refresh_notes_for_new_day(self):
        """跨天时重建便签/倒计时模块，让「今日待办」按新日期重新过滤。

        「今日待办」列表只在 _rebuild_modules() 里按 _note_due_today() 现算，
        而跨天的 refresh()->_render() 并不重建便签模块，所以过去列表停在昨天，
        要手动点页签/刷新才更新。这里比对日期，变了就重建；日期没变直接返回，
        绝不打断正在进行的便签输入。
        """
        td = dt.date.today().isoformat()
        if td == getattr(self, "_notes_day", None):
            return
        self._reset_repeat_notes_done()
        self._rebuild_modules()          # 内部已按新日期重新过滤并 _render()
        self._fit()
        self._notes_day = td             # 成功后才记下，失败下次 tick 再试
        # 胶囊的待办数/卡片也按新日期重绘（胶囊每 60s 自己会刷，这里立即跟上）
        try:
            mini = getattr(self, "mini", None)
            if mini and mini.winfo_exists():
                mini._paint()
        except Exception:
            pass

    def _relayout_note(self):
        """便签内容变化后重建模块并重新贴合窗口高度（出行速览也会一并重渲染）。"""
        try:
            self._rebuild_modules()
            self._render()
            self._fit()
        except Exception:
            pass

    def _set_note_view(self, view):
        """切换「今日待办 / 全部便签」：只重建便签模块，不改配置（每次启动仍默认今日）。"""
        if getattr(self, "note_view", "today") == view:
            return
        self.note_view = view
        self._rebuild_modules()
        self._fit()

    def _note_archived_today(self, note):
        """设置日期/周期后如果不再属于今天，自动归档到「全部便签」。"""
        if getattr(self, "note_view", "today") != "today":
            return False
        if not str(note.get("text") or "").strip():
            return False
        if note.get("done"):
            return False
        if self._note_due_today(note):
            return False
        self.note_view = "all"
        return True

    def _note_hint(self, text):
        """用悬浮气泡提示已归档；气泡出现在「全部便签」页签附近，几秒后自动收起。"""
        try:
            target = getattr(self, "_note_tab_all", None)
            if target is None or not target.winfo_exists():
                target = self
            tip = Tooltip(target, text)
            tip._mx = target.winfo_rootx() + target.winfo_width() // 2
            tip._my = target.winfo_rooty() + target.winfo_height() // 2
            tip._show()
            self.after(2600, tip._hide)
        except Exception:
            self._toast(text)

    def _add_note(self):
        notes = self.cfg.setdefault("notes", [])
        nid = max([int(n.get("id", 0)) for n in notes] or [0]) + 1
        notes.append({"id": nid, "text": "",
                      "color": self.NOTE_COLORS[len(notes) % len(self.NOTE_COLORS)]})
        self.save_cfg()
        self._rebuild_modules()
        self._fit()

    def _note_color(self, note, color):
        note["color"] = color
        self.save_cfg()
        self._rebuild_modules()
        self._fit()

    def _note_toggle_done(self, note):
        """勾选/取消完成：完成的便签不再计入胶囊待办，也不再触发到点提醒。

        勾选时把完成日期记入 done_log（YYYY-MM-DD），供「导出已完成任务」
        按时间段过滤；重复任务每完成一次就多一条，取消完成撤销最近一条。
        """
        if not note.get("done"):
            note.setdefault("done_log", []).append(dt.date.today().isoformat())
            note["done"] = True
            note["fired"] = ""
        else:
            note["done"] = False
            log = note.get("done_log") or []
            # 当天取消＝误勾，撤销这条；跨天取消＝历史保留，供重复任务再次完成累加
            if log and log[-1] == dt.date.today().isoformat():
                log.pop()
        self.save_cfg()
        self._relayout_note()

    def _note_delete(self, note):
        notes = self.cfg.get("notes") or []
        if note in notes:
            notes.remove(note)
        self.save_cfg()
        self._rebuild_modules()
        self._fit()

    def _edit_note_time(self, note):
        """给便签设/取消提醒时间：到点由胶囊弹气泡提醒，可留空取消。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        w = Popup(self, "提醒时间", px(224), px(150))
        self._popup = w
        b = w.body
        pad = px(14)
        r1 = tk.Frame(b, bg=BG); r1.pack(fill="x", padx=pad, pady=(px(10), 0))
        tk.Label(r1, text="时间", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        hh = ThemeSpin(r1, from_=0, to=23, width=3, format="%02.0f",
                       font=_font(FS["head"]))
        hh.pack(side="left", padx=(px(10), px(2)))
        tk.Label(r1, text=":", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        mm = ThemeSpin(r1, from_=0, to=59, width=3, format="%02.0f",
                       font=_font(FS["head"]))
        mm.pack(side="left", padx=px(2))
        cur = str(note.get("time") or "09:00").split(":")
        hh.delete(0, "end"); hh.insert(0, cur[0] if len(cur) == 2 else "09")
        mm.delete(0, "end"); mm.insert(0, cur[1] if len(cur) == 2 else "00")

        def finish(clear=False):
            try:
                v = "" if clear else "%02d:%02d" % (int(hh.get()) % 24, int(mm.get()) % 60)
            except Exception:
                v = ""
            note["time"] = v
            note["fired"] = ""
            self.save_cfg()
            self._rebuild_modules()
            self._fit()
            self._toast("提醒已取消" if clear else "提醒时间已设：%s" % (v or "—"))
            try:
                w.destroy()
            except Exception:
                pass
            self._popup = None

        rb = tk.Frame(b, bg=BG); rb.pack(fill="x", padx=pad, pady=(px(10), 0))
        FlatButton(rb, "取消提醒", command=lambda: finish(True), width=px(80), height=px(26),
                   bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.72),
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right")
        FlatButton(rb, "保存", command=finish, width=px(80), height=px(26),
                   bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15),
                   radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right", padx=(0, px(6)))
        w.fit_to(None, min_h=px(120), fit_w=True, pad=px(24))

    # ------------------------------------------------ 大/小模块：待办（Windows Todo 风格）
    def _countdown_left(self, c):
        """返回剩余秒数（向下取整，最小 0）。"""
        try:
            return max(0, int(float(c.get("end_ts") or 0) - time.time()))
        except Exception:
            return 0

    @staticmethod
    def _fmt_left(sec):
        """倒计时显示统一带空格：00 : 00，读起来更像翻牌计时器。"""
        if sec >= 3600:
            return "%d : %02d : %02d" % (sec // 3600, (sec % 3600) // 60, sec % 60)
        return "%02d : %02d" % (sec // 60, sec % 60)

    @staticmethod
    def _cd_mode(c):
        """兼容旧数据：没有 mode 字段的倒计时一律按「目标时长」处理。"""
        return "time" if (c or {}).get("mode") == "time" else "duration"

    @staticmethod
    def _cd_target(c):
        """返回 24 小时制目标时间 HH:MM；非目标时间模式返回空串。"""
        if Pet._cd_mode(c) != "time":
            return ""
        t = str((c or {}).get("target_time") or "")
        return t if re.match(r"^\d{1,2}:\d{2}$", t) else ""

    @staticmethod
    def _target_ts(hhmm, now=None):
        """目标时间（24 小时制）的下一次到点时间戳；已过则顺延到明天。"""
        now = time.time() if now is None else now
        try:
            hh, mm = [int(x) for x in str(hhmm).split(":")[:2]]
        except Exception:
            hh, mm = 9, 0
        local = dt.datetime.fromtimestamp(now)
        when = local.replace(hour=hh % 24, minute=mm % 60, second=0, microsecond=0)
        if when.timestamp() <= now:
            when += dt.timedelta(days=1)
        return when.timestamp()

    def _build_alarm_module(self, parent, big):
        cds = self.cfg.get("countdowns") or []
        head = tk.Frame(parent, bg=BG)
        head.pack(fill="x")
        # 小模块空白时中间已经有「新建倒计时」按钮，左上角不再重复放一个。
        if big or cds:
            FlatButton(head, "＋ 新建倒计时", command=lambda: self._edit_countdown(None),
                       width=px(98), height=px(20), bg=TINT_PAGER,
                       hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(7),
                       surface=BG, font=_font(FS["small"])).pack(side="left")
        running = len([c for c in cds if not c.get("fired") and self._countdown_left(c) > 0])
        tk.Label(head, text="%d 进行中" % running, bg=BG, fg=SUB,
                 font=_font(FS["small"]), anchor="e").pack(side="right")
        sc = ScrollBody(parent, self.cw, px(20), BG)
        sc.pack(fill="x")
        self._cd_labels = {}
        for c in cds:
            self._render_countdown(sc.inner, c, big)
        cap = max(self._list_min_h("alarm", big),
                  self._module_target("alarm", big) - self._list_fixed_h("alarm"))
        # 空状态引导：大模块填满分配到的高度、放一个新建按钮，避免大片死白。
        if not cds:
            emp_h = min(cap, max(px(34), cap - px(10)))
            emp = tk.Frame(sc.inner, bg=BG, height=emp_h)
            emp.pack(fill="x")
            emp.pack_propagate(False)
            FlatButton(emp, "＋ 新建倒计时", command=lambda: self._edit_countdown(None),
                       width=px(140), height=min(px(28), max(px(20), emp_h - px(2))),
                       bg=TINT_PAGER, hover=TINT_PAGER_HOVER, fg=ACCENT_C,
                       radius=px(9), surface=BG,
                       font=_font(FS["body"])).pack(expand=True)
        sc.bind_wheel()
        sc.update_idletasks()
        content = sc.measure_content()
        h = max(px(24), min(content, cap))
        sc.set_height(h)
        try:
            sc.cv.configure(scrollregion=(0, 0, sc._sw - sc._bar_w, content))
        except Exception:
            pass

    def _cd_icon(self, row, text, color, cmd, tip):
        """小模块图标：14px 基准、随字体倍率缩放，与便签图标同一套尺寸。"""
        box = tk.Frame(row, bg=BG, width=fpx(14), height=fpx(14))
        box.pack(side="right", padx=(0, px(2)))
        box.pack_propagate(0)
        lab = tk.Label(box, text=text, bg=BG, fg=color, cursor="hand2",
                       font=self._note_icon_font())
        lab.pack(fill="both", expand=True)
        lab.bind("<Button-1>", lambda e: cmd())
        lab._no_drag = True
        Tooltip(lab, tip)
        return lab

    def _render_countdown(self, parent, c, big):
        row = tk.Frame(parent, bg=BG, height=px(34) if big else px(26))
        row.pack(fill="x", pady=(0, px(2)))
        row.pack_propagate(0)
        left = self._countdown_left(c)
        fired = bool(c.get("fired"))
        msg = c.get("text") or "（无提醒内容）"
        lb = tk.Label(row, text=msg, bg=BG, fg=SUB if fired else TEXT,
                      font=_font(FS["small"]), anchor="w")
        lb.pack(side="left", fill="x", expand=True)
        lb.bind("<Button-1>", lambda e: self._edit_countdown(c))
        lb.config(cursor="hand2")
        tm = tk.Label(row, text="已完成" if fired else self._fmt_left(left),
                      bg=BG, fg=RED if fired else ACCENT_C,
                      font=_font(FS["small"], "bold"), width=7, anchor="e")
        tm._no_drag = True
        self._cd_labels[id(c)] = tm
        # side=right 是先靠右的排最右：依次 pack ✕、↻、原时长、状态，
        # 视觉左到右才是「已完成 → 原时长 → 重复 → 删除」。
        # 大小模块都要有删除按钮；side=right 先 pack 的排最右
        if big:
            dele = tk.Label(row, text="✕", bg=BG, fg=SUB, cursor="hand2",
                            font=_font(FS["small"]))
            dele.pack(side="right", padx=(0, px(2)))
            dele.bind("<Button-1>", lambda e: self._countdown_delete(c))
            dele._no_drag = True
            Tooltip(dele, "删除倒计时")
        else:
            dele = self._cd_icon(row, "✕", SUB,
                                 lambda: self._countdown_delete(c), "删除倒计时")
        if fired:
            # 到点才出现「重复」：一键按原时长重开，不用再次填写时长
            if big:
                rep = FlatButton(row, "↻ 重复", command=lambda: self._restart_countdown(c),
                                 width=px(58), height=px(20), bg=TINT_PAGER,
                                 hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(6),
                                 surface=BG, font=_font(FS["small"]))
                rep.pack(side="right", padx=(0, px(4)))
            else:
                rep = self._cd_icon(row, "↻", ACCENT_C,
                                    lambda: self._restart_countdown(c), "重新开始倒计时")
            rep._no_drag = True
            # 到点后显示这条倒计时原本设的几分几秒，不是写死的 00 : 00
            try:
                total = int(float(c.get("seconds") or 0))
            except Exception:
                total = 0
            dur = tk.Label(row, text=self._fmt_left(total), bg=BG, fg=RED,
                           font=_font(FS["small"]), width=7, anchor="e")
            dur.pack(side="right", padx=(0, px(4)))
            dur._no_drag = True
        tm.pack(side="right")
        # 目标时间模式：在剩余分秒左边补一个 24 小时制目标时间，
        # 让用户一眼看到「几点响」而不只是「还剩多久」。
        tgt = self._cd_target(c)
        if tgt:
            tg = tk.Label(row, text="目标 " + tgt, bg=BG, fg=SUB,
                          font=_font(FS["tiny"]), anchor="e")
            tg.pack(side="right", padx=(0, px(4)))
            tg._no_drag = True
            Tooltip(tg, "提醒目标时间 %s（24小时制）" % tgt)

    def _countdown_delete(self, c):
        cds = self.cfg.get("countdowns") or []
        if c in cds:
            cds.remove(c)
        self.save_cfg()
        self._rebuild_modules()
        self._render()
        self._fit()

    def _restart_countdown(self, c):
        """按目标时长重开；目标时间模式则顺延到下一次到点（今天已过就明天）。"""
        now = time.time()
        if self._cd_mode(c) == "time":
            target = self._cd_target(c) or "09:00"
            end = self._target_ts(target, now)
            total = max(1, int(end - now))
            msg = "已重设提醒：%s  %s" % (target, c.get("text") or "（无提醒内容）")
        else:
            try:
                total = int(float(c.get("seconds") or 0))
            except Exception:
                total = 0
            if total <= 0:
                total = 300
            end = now + total
            msg = "重新开始：%s  %s" % (self._fmt_left(total), c.get("text") or "（无提醒内容）")
        c["seconds"] = total
        c["start_ts"] = now
        c["end_ts"] = end
        c["fired"] = ""
        # 重开后旧的到点提醒不该还挂在胶囊上
        try:
            bub = getattr(self.mini, "_bubble", None) if self.mini else None
            if bub and bub.winfo_exists():
                bub.ack()
        except Exception:
            pass
        self.save_cfg()
        self._rebuild_modules()
        self._render()
        self._fit()
        self._toast(msg)

    def _edit_countdown(self, c):
        """新建/编辑倒计时：提醒内容 + 目标时长或 24 小时制目标时间。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        w = Popup(self, "倒计时" if c else "新建倒计时", px(256), px(176))
        self._popup = w
        b = w.body
        pad = px(16)
        tk.Label(b, text="提醒说明", bg=BG, fg=TEXT,
                 font=_font(FS["head"])).pack(anchor="w", padx=pad, pady=(px(10), 0))
        # 输入区做成可见的浅灰底+细边框，并放占位提示文字，用户一眼能看出这里可以打字
        tbox = tk.Frame(b, bg=BORDER, bd=0)
        tbox.pack(fill="x", padx=pad, pady=(px(4), 0))
        ent = tk.Text(tbox, height=2, width=20, bd=0, relief="flat", font=_font(FS["small"]),
                      bg=CARD, fg=TEXT, insertbackground=ACCENT_C, wrap="word",
                      highlightthickness=0)
        ent.pack(fill="x", padx=1, pady=1)
        initial = (c or {}).get("text") or ""
        ent.insert("1.0", initial)
        PH = "在这里输入提醒说明…"

        def _ph_on():
            if not ent.get("1.0", "end").strip():
                ent.configure(fg=SUB)
                ent.delete("1.0", "end")
                ent.insert("1.0", PH)

        def _ph_off():
            if ent.get("1.0", "end").strip() == PH:
                ent.delete("1.0", "end")
                ent.configure(fg=TEXT)
        ent.bind("<FocusIn>", lambda e: _ph_off())
        ent.bind("<FocusOut>", lambda e: _ph_on())
        if not initial:
            ent.configure(fg=SUB)
            ent.insert("1.0", PH)

        # 两种设定方式：目标时长（原行为）/ 目标时间（闹钟式 24 小时制）。
        # 分段按钮和底部操作按钮统一尺寸、各自在窗口内居中。
        state = {"mode": self._cd_mode(c) if c else "duration"}
        rf = tk.Frame(b, bg=BG)
        rf.pack(anchor="center", padx=pad, pady=(px(12), 0))
        bw = px(96)
        seg = dict(width=bw, height=px(30), radius=px(9), surface=BG,
                   font=_font(FS["head"]))
        btn_dur = FlatButton(rf, "目标时长", command=lambda: set_mode("duration"), **seg)
        btn_dur.pack(side="left")
        btn_time = FlatButton(rf, "目标时间", command=lambda: set_mode("time"),
                              **seg)
        btn_time.pack(side="left", padx=(px(10), 0))

        # 底部操作行先占住 pack 顺序的最后一位；下面切换模式时把内容行
        # pack 到它前面，避免重新 pack 后跑到确认/取消下方。
        rb = tk.Frame(b, bg=BG)
        rb.pack(anchor="center", pady=(px(16), 0))

        # 方式一：时长（分 : 秒）
        r_dur = tk.Frame(b, bg=BG)
        tk.Label(r_dur, text="时长", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        mm = ThemeSpin(r_dur, from_=0, to=999, width=4, format="%02.0f",
                       font=_font(FS["head"]))
        mm.pack(side="left", padx=(px(10), px(2)))
        tk.Label(r_dur, text="分", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        ss = ThemeSpin(r_dur, from_=0, to=59, width=3, format="%02.0f",
                       font=_font(FS["head"]))
        ss.pack(side="left", padx=(px(8), px(2)))
        tk.Label(r_dur, text="秒", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        if c:
            rest = max(0, self._countdown_left(c))
            mm.delete(0, "end"); mm.insert(0, "%02d" % (rest // 60))
            ss.delete(0, "end"); ss.insert(0, "%02d" % (rest % 60))
        else:
            mm.delete(0, "end"); mm.insert(0, "05")
            ss.delete(0, "end"); ss.insert(0, "00")

        # 方式二：目标时间（闹钟式 HH : MM，24 小时制）
        r_tgt = tk.Frame(b, bg=BG)
        rr = tk.Frame(r_tgt, bg=BG)
        rr.pack(fill="x")
        tk.Label(rr, text="提醒时间", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        hh = ThemeSpin(rr, from_=0, to=23, width=3, format="%02.0f",
                       font=_font(FS["head"]))
        hh.pack(side="left", padx=(px(10), px(2)))
        tk.Label(rr, text=":", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        mt = ThemeSpin(rr, from_=0, to=59, width=3, format="%02.0f",
                       font=_font(FS["head"]))
        mt.pack(side="left", padx=(px(2), px(6)))
        hint = tk.Label(r_tgt, text="", bg=BG, fg=SUB,
                        font=_font(FS["tiny"]), anchor="w", justify="left",
                        wraplength=px(220))
        hint.pack(fill="x", pady=(px(4), 0))
        initial_target = (self._cd_target(c) if c else "") or "09:00"
        hv, nv = initial_target.split(":")[:2]
        hh.delete(0, "end"); hh.insert(0, "%02d" % (int(hv) % 24))
        mt.delete(0, "end"); mt.insert(0, "%02d" % (int(nv) % 60))

        def update_hint():
            try:
                target = "%02d:%02d" % (max(0, int(hh.get())) % 24,
                                        max(0, int(mt.get())) % 60)
            except Exception:
                target = "09:00"
            end = self._target_ts(target)
            local = dt.datetime.fromtimestamp(end)
            day = "今天" if local.date() == self.today else "明天"
            hint.config(text="到点提醒：%s %s（24小时制）" % (day, target))

        for sp in (hh, mt):
            sp.config(command=update_hint)
            sp.bind("<KeyRelease>", lambda e=None: update_hint())

        def set_mode(mode, initial=False):
            state["mode"] = mode
            r_dur.pack_forget()
            r_tgt.pack_forget()
            (r_dur if mode == "duration" else r_tgt).pack(
                before=rb, fill="x", padx=pad, pady=(px(8), 0))
            for btn, key in ((btn_dur, "duration"), (btn_time, "time")):
                on = (mode == key)
                try:
                    btn.set_colors(ACCENT_C if on else TINT_PAGER,
                                   ACCENT_C if on else TINT_PAGER_HOVER)
                    btn.set_fg("#FFFFFF" if on else ACCENT_C)
                    btn.font = _font(FS["head"], "bold" if on else "normal")
                    btn.set_text(btn.text)
                except Exception:
                    pass
            if mode == "time":
                update_hint()
            if not initial:
                w.fit_to(None, min_h=px(120), fit_w=True, pad=px(20), bottom_pad=px(14))

        set_mode(state["mode"], initial=True)

        def save():
            now = time.time()
            saved_text = ent.get("1.0", "end").strip()
            if c is None:
                cds = self.cfg.setdefault("countdowns", [])
                nid = max([int(x.get("id", 0)) for x in cds] or [0]) + 1
                item = {"id": nid}
                cds.append(item)
            else:
                item = c
            item["text"] = "" if saved_text == PH else saved_text
            if state["mode"] == "time":
                try:
                    target = "%02d:%02d" % (max(0, int(hh.get())) % 24,
                                            max(0, int(mt.get())) % 60)
                except Exception:
                    target = "09:00"
                end = self._target_ts(target, now)
                total = max(1, int(end - now))
                item["mode"] = "time"
                item["target_time"] = target
                msg = "已设定提醒：%s  %s" % (target, item["text"] or "（无文字）")
            else:
                try:
                    m = max(0, int(mm.get())); s = max(0, int(ss.get())) % 60
                except Exception:
                    m, s = 5, 0
                total = m * 60 + s
                end = now + total
                item["mode"] = "duration"
                item["target_time"] = ""
                msg = "倒计时开始：%s  %s" % (self._fmt_left(total), item["text"] or "（无文字）")
            item["seconds"] = total          # 到点后「重复」按这个时长/目标重开
            item["start_ts"] = now
            item["end_ts"] = end
            item["fired"] = ""
            self.save_cfg()
            self._rebuild_modules()
            self._render()
            self._fit()
            self._toast(msg)
            try:
                w.destroy()
            except Exception:
                pass
            self._popup = None

        FlatButton(rb, "确认", command=save, width=bw, height=px(30),
                   bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15), radius=px(9),
                   surface=BG, font=_font(FS["head"])).pack(side="left")
        FlatButton(rb, "取消", command=lambda: (w.destroy(), setattr(self, "_popup", None)),
                   width=bw, height=px(30),
                   bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.72),
                   fg=ACCENT_C, radius=px(9), surface=BG,
                   font=_font(FS["head"])).pack(side="left", padx=(px(10), 0))
        w.fit_to(None, min_h=px(120), fit_w=True, pad=px(20), bottom_pad=px(14))

    def _countdown_tick(self):
        """每秒：刷新倒计时数字；到点弹气泡提醒一次；跨天立即重建「今日待办」。"""
        try:
            self._refresh_notes_for_new_day()   # 只是一次日期字符串比较，非跨天时零开销
        except Exception:
            pass
        try:
            now = time.time()
            changed = False
            for c in list(self.cfg.get("countdowns") or []):
                if c.get("fired"):
                    continue
                if self._countdown_left(c) > 0:
                    continue
                c["fired"] = "done"
                changed = True
                self._ring_alarm(c.get("text") or "倒计时结束", "alarm")
            if changed:
                self.save_cfg()
                # 到点后要立刻出现「重复」按钮，不能等下次切换模块才重建
                self._rebuild_modules()
                self._render()
                self._fit()
            else:
                for cid, tm in list(getattr(self, "_cd_labels", {}).items()):
                    if not tm.winfo_exists():
                        self._cd_labels.pop(cid, None)
                        continue
                    for c in self.cfg.get("countdowns") or []:
                        if id(c) != cid:
                            continue
                        fired = bool(c.get("fired"))
                        tm.config(text="已完成" if fired else self._fmt_left(self._countdown_left(c)),
                                  fg=RED if fired else ACCENT_C)
                        break
            if self.mini and self.mini.winfo_exists() and "alarm" in self.mini._capsule_keys():
                self.mini._paint()
        except Exception:
            pass
        self.after(1000, self._countdown_tick)

    def _edit_note_date(self, note):
        """给便签设/取消提醒日期（年/月/日），可与闹钟时间一起用。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        w = Popup(self, "提醒日期", px(230), px(158))
        self._popup = w
        b = w.body
        pad = px(14)
        r1 = tk.Frame(b, bg=BG); r1.pack(fill="x", padx=pad, pady=(px(12), 0))
        cur = str(note.get("date") or dt.date.today().strftime("%Y-%m-%d")).split("-")
        spins = []
        for val, lo, hi, suffix in ((cur[0] if len(cur) == 3 else "2026", 2020, 2099, "年"),
                                    (cur[1] if len(cur) == 3 else "01", 1, 12, "月"),
                                    (cur[2] if len(cur) == 3 else "01", 1, 31, "日")):
            sp = ThemeSpin(r1, from_=lo, to=hi, width=4, format="%02.0f",
                           font=_font(FS["head"]))
            sp.pack(side="left", padx=(px(2), px(2)))
            sp.delete(0, "end"); sp.insert(0, val)
            spins.append(sp)
            tk.Label(r1, text=suffix, bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")

        def finish(clear=False):
            v = ""
            if not clear:
                try:
                    v = "%04d-%02d-%02d" % (int(spins[0].get()),
                                            int(spins[1].get()), int(spins[2].get()))
                except Exception:
                    v = ""
            note["date"] = v
            note["fired"] = ""
            archived = self._note_archived_today(note)
            self.save_cfg()
            self._rebuild_modules()
            self._render()
            self._fit()
            self._toast("提醒日期已取消" if clear else "提醒日期已设：%s" % (v or "—"))
            if archived:
                self._note_hint("已放入全部便签")
            try:
                w.destroy()
            except Exception:
                pass
            self._popup = None

        rb = tk.Frame(b, bg=BG); rb.pack(fill="x", padx=pad, pady=(px(12), 0))
        FlatButton(rb, "取消日期", command=lambda: finish(True), width=px(76), height=px(26),
                   bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.72),
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right")
        FlatButton(rb, "保存", command=finish, width=px(72), height=px(26),
                   bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15),
                   radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right", padx=(0, px(6)))
        w.fit_to(None, min_h=px(120), fit_w=True, pad=px(24))

    # ------------------------------------------------ 便签重复周期（Windows To Do 风格）
    @staticmethod
    def _repeat_text(note):
        """人类可读的重复说明：每天 / 每2天 / 每周三 / 每周一、每周二 / 每月 / 每年。"""
        rep = (note or {}).get("repeat") or {}
        unit = rep.get("unit") or ""
        if not unit:
            return ""
        try:
            n = max(1, int(rep.get("n") or 1))
        except Exception:
            n = 1
        WK = "一二三四五六日"
        if unit == "day":
            return "每天" if n == 1 else "每%d天" % n
        if unit == "week":
            ds = sorted(int(x) for x in (rep.get("days") or []))
            if not ds:
                return "每周" if n == 1 else "每%d周" % n
            if n == 1:
                return "、".join("每周" + WK[i] for i in ds if 0 <= i <= 6)
            return "每%d周 %s" % (n, "、".join("周" + WK[i] for i in ds if 0 <= i <= 6))
        if unit == "month":
            return "每月" if n == 1 else "每%d月" % n
        if unit == "year":
            return "每年" if n == 1 else "每%d年" % n
        return ""

    def _note_due_today(self, note, today=None):
        """便签今天是否到期（胶囊「今日待办」与提醒共用）。

        参考 Microsoft To Do：重复以「提醒日期」为锚点，没有日期则没有滚动基准，
        此时按「每天到期」处理，保证只写了内容的便签也能在胶囊里出现。
        """
        today = today or dt.date.today()
        if isinstance(today, str):               # 胶囊传的是 YYYY-MM-DD 字符串
            try:
                today = dt.datetime.strptime(today, "%Y-%m-%d").date()
            except Exception:
                today = dt.date.today()
        if not str(note.get("text") or "").strip():
            return False
        if note.get("done"):                   # 勾选完成：不再计入待办、不再提醒
            return False
        rep = note.get("repeat") or {}
        unit = rep.get("unit") or ""
        try:
            n = max(1, int(rep.get("n") or 1))
        except Exception:
            n = 1
        ds = str(note.get("date") or "")
        anchor = None
        if ds:
            try:
                anchor = dt.datetime.strptime(ds, "%Y-%m-%d").date()
            except Exception:
                anchor = None
            if anchor and anchor > today:      # 起算日在未来：今天不到期
                return False
        if not unit:
            return (not anchor) or anchor == today
        if unit == "week":
            days = sorted(int(x) for x in (rep.get("days") or []))
            if days:
                if today.weekday() not in days:
                    return False
                if n == 1 or not anchor:
                    return True
                return ((today - anchor).days // 7) % n == 0
            if anchor:
                return (anchor.weekday() == today.weekday() and
                        ((today - anchor).days // 7) % n == 0)
            return True
        if not anchor:                          # 无日期锚点：视为每天到期
            return True
        diff = (today - anchor).days
        if unit == "day":
            return diff >= 0 and diff % n == 0
        if unit == "month":
            m = (today.year - anchor.year) * 12 + today.month - anchor.month
            return m >= 0 and m % n == 0 and today.day == anchor.day
        if unit == "year":
            y = today.year - anchor.year
            return (y >= 0 and y % n == 0 and
                    (today.month, today.day) == (anchor.month, anchor.day))
        return True

    def _note_overdue(self, note, today=None):
        """便签是否逾期：有日期、未完成、日期已过且今天不再到期。

        逾期的未完成便签继续留在「今日待办」并用红字提醒，避免跨天后昨天
        没做完的事凭空消失；一旦勾选完成就从今日待办移除（「全部便签」仍可见）。
        重复任务在到期当天算正常待办，不标红。
        """
        today = today or dt.date.today()
        if isinstance(today, str):
            try:
                today = dt.datetime.strptime(today, "%Y-%m-%d").date()
            except Exception:
                today = dt.date.today()
        if not str(note.get("text") or "").strip() or note.get("done"):
            return False
        ds = str(note.get("date") or "")
        if not ds:
            return False
        try:
            anchor = dt.datetime.strptime(ds, "%Y-%m-%d").date()
        except Exception:
            return False
        if anchor >= today:
            return False
        # 今天到期（含重复周期命中）算正常待办，不标红
        if self._note_due_today(note, today):
            return False
        return True

    def _edit_note_repeat(self, note):
        """设置便签重复周期：每 X 天/周/月/年；选周时多选周一~周日。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        w = Popup(self, "重复周期", px(236), px(150))
        self._popup = w
        b = w.body
        pad = px(14)
        rep = dict(note.get("repeat") or {})
        unit_var = {"v": rep.get("unit") or ""}
        day_sel = set(int(x) for x in (rep.get("days") or []))

        # 第一行：每 [X] [天][周][月][年]
        r1 = tk.Frame(b, bg=BG); r1.pack(fill="x", padx=pad, pady=(px(10), 0))
        tk.Label(r1, text="每", bg=BG, fg=TEXT, font=_font(FS["head"])).pack(side="left")
        num = ThemeSpin(r1, from_=1, to=99, width=2, format="%02.0f",
                        font=_font(FS["head"]))
        num.pack(side="left", padx=(px(6), px(8)))
        num.delete(0, "end")
        num.insert(0, str(max(1, int(rep.get("n") or 1))))

        def chip(parent, text, on, cmd, pdx=px(6)):
            lb = tk.Label(parent, text=text, cursor="hand2", font=_font(FS["small"]),
                          padx=pdx, pady=px(2),
                          bg=ACCENT_C if on else CARD,
                          fg="#FFFFFF" if on else TEXT)
            lb.bind("<Button-1>", lambda e: cmd())
            lb._no_drag = True
            return lb

        UNITS = (("day", "天"), ("week", "周"), ("month", "月"), ("year", "年"))
        unit_btns = {}

        def refresh_preview():
            tmp = {"repeat": {"unit": unit_var["v"], "n": num.get(),
                              "days": sorted(day_sel)}}
            txt = self._repeat_text(tmp)
            pv.config(text=("重复：" + txt) if txt else "不重复")

        def pick_unit(u):
            unit_var["v"] = u
            for k, lb in unit_btns.items():
                on = (k == u)
                lb.config(bg=ACCENT_C if on else CARD,
                          fg="#FFFFFF" if on else TEXT)
            if u == "week":
                if not week_row.winfo_ismapped():
                    # 必须插在按钮行之前：否则后 pack 会追加到保存/取消按钮下面被截断
                    try:
                        week_row.pack(fill="x", padx=pad, pady=(px(8), 0), before=rb)
                    except Exception:
                        week_row.pack(fill="x", padx=pad, pady=(px(8), 0))
            else:
                if week_row.winfo_ismapped():
                    week_row.pack_forget()
            refresh_preview()
            w.fit_to(None, min_h=px(120), fit_w=True, pad=px(24), shrink=True)

        for u, lab in UNITS:
            lb = chip(r1, lab, unit_var["v"] == u, lambda uu=u: pick_unit(uu))
            lb.pack(side="left", padx=px(2))
            unit_btns[u] = lb

        # 第二行：周一~周日（多选，仅「周」显示）
        week_row = tk.Frame(b, bg=BG)
        WK = "一二三四五六日"
        day_btns = {}

        def toggle_day(i):
            if i in day_sel:
                day_sel.remove(i)
            else:
                day_sel.add(i)
            for k, lb in day_btns.items():
                on = k in day_sel
                lb.config(bg=ACCENT_C if on else CARD,
                          fg="#FFFFFF" if on else TEXT)
            refresh_preview()

        for i in range(7):
            lb = chip(week_row, "周" + WK[i], i in day_sel,
                      lambda ii=i: toggle_day(ii), pdx=px(3))
            lb.pack(side="left", padx=px(1))
            day_btns[i] = lb

        # 实时预览（对应 To Do 在 Repeat 按钮旁显示周期说明）
        pv = tk.Label(b, text="", bg=BG, fg=ACCENT_C,
                      font=_font(FS["small"]), anchor="w")
        pv.pack(fill="x", padx=pad, pady=(px(10), 0))
        num.ent.bind("<KeyRelease>", lambda e: refresh_preview())
        if unit_var["v"] == "week":
            week_row.pack(fill="x", padx=pad, pady=(px(8), 0))

        def finish(clear=False):
            if clear:
                note["repeat"] = {}
            else:
                u = unit_var["v"]
                if not u:
                    note["repeat"] = {}
                else:
                    try:
                        nn = max(1, min(99, int(num.get())))
                    except Exception:
                        nn = 1
                    rule = {"unit": u, "n": nn}
                    if u == "week":
                        rule["days"] = sorted(day_sel)
                    note["repeat"] = rule
            note["fired"] = ""
            archived = self._note_archived_today(note)
            self.save_cfg()
            self._rebuild_modules()
            self._render()
            self._fit()
            txt = self._repeat_text(note)
            self._toast("重复已取消" if clear else ("重复：" + (txt or "无")))
            if archived:
                self._note_hint("已放入全部便签")
            try:
                w.destroy()
            except Exception:
                pass
            self._popup = None

        rb = tk.Frame(b, bg=BG); rb.pack(fill="x", padx=pad, pady=(px(10), 0))
        FlatButton(rb, "取消重复", command=lambda: finish(True), width=px(82), height=px(26),
                   bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.72),
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right")
        FlatButton(rb, "保存", command=finish, width=px(72), height=px(26),
                   bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15),
                   radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right", padx=(0, px(6)))
        refresh_preview()
        w.fit_to(None, min_h=px(120), fit_w=True, pad=px(24))

    def _alarm_tick(self):
        """每 20 秒扫便签：设了提醒日期/时间、当天没提醒过 -> 胶囊弹气泡；
        顺带检测跨天，自动重建「今日待办」列表，不用手动点页签/刷新。"""
        try:
            self._refresh_notes_for_new_day()
        except Exception:
            pass
        try:
            now = dt.datetime.now()
            hhmm = now.strftime("%H:%M")
            today = now.strftime("%Y-%m-%d")
            changed = False
            for n in list(self.cfg.get("notes") or []):
                if n.get("fired") == today:
                    continue
                tm = str(n.get("time") or "")
                if not tm:
                    continue
                if tm != hhmm:
                    continue
                if not self._note_due_today(n, now.date()):   # 重复周期：仅到期日提醒
                    continue
                n["fired"] = today
                changed = True
                self._ring_alarm(n.get("text") or "便签时间到了", "memo")
            if changed:
                self.save_cfg()
        except Exception:
            pass
        self.after(20000, self._alarm_tick)

    def _ring_alarm(self, msg, kind="alarm"):
        """提醒统一走胶囊：气泡写提醒词 + 胶囊抖动，直到点气泡里的「已阅」。"""
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except Exception:
            pass
        try:
            if not (self.mini and self.mini.winfo_exists()):
                self.minimize()          # 没胶囊就先收成胶囊，保证提醒看得见
            if self.mini and self.mini.winfo_exists():
                self.mini.notify(msg, kind)
                return
        except Exception:
            pass
        # 兜底：胶囊创建失败时仍弹原来的提醒窗
        w = tk.Toplevel(self)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        trans = False
        try:
            w.attributes("-transparentcolor", MASK)
            trans = True
        except Exception:
            pass
        bgt = MASK if trans else BG
        w.configure(bg=bgt)
        PW, PH = px(300), px(130)
        sw, sh = w.winfo_screenwidth(), w.winfo_screenheight()
        x = clamp(self.winfo_x(), 4, max(4, sw - PW - 4))
        y = clamp(self.winfo_y() + self.winfo_height() + px(8), 4, max(4, sh - PH - 8))
        w.geometry("%dx%d+%d+%d" % (PW, PH, x, y))
        cv = tk.Canvas(w, bg=bgt, highlightthickness=0, bd=0)
        cv.pack(fill="both", expand=True)
        M = px(0)
        cv.create_polygon(round_polygon(M + 1, M + 1, PW - M - 2, PH - M - 2, px(14)),
                          fill=ACCENT_C, outline="", smooth=1)
        cv.create_text(PW // 2, px(34), text="便签提醒" if kind == "memo" else "待办提醒",
                       fill="#FFFFFF", font=_font(FS["head"], "bold"))
        cv.create_text(PW // 2, px(66), text=msg, fill="#FFFFFF",
                       font=_font(FS["small"]), width=PW - px(32), justify="center")
        close = FlatButton(cv, "已阅", command=w.destroy, width=px(90), height=px(26),
                           bg=_mix(ACCENT_C, "#FFFFFF", 0.28), hover=_mix(ACCENT_C, "#FFFFFF", 0.4),
                           radius=px(9), fg="#FFFFFF", surface=ACCENT_C, font=_font(FS["small"]))
        cv.create_window(PW // 2, px(103), window=close)
        w.after(20000, lambda: w.destroy() if w.winfo_exists() else None)

    def _flip_duration(self):
        """翻牌整段时长：最后一张卡的启动延迟 + 单卡动画时长，留点余量。"""
        n = max(1, len(self._day_key_list(getattr(self, "_travel_big", True))))
        return 260 + (n - 1) * 70 + 60

    def _page(self, direction):
        """上下翻页：大模块一次平移「当前卡片张数」天（整块翻），小模块只有一张卡、逐日翻 1 天。带自上而下依次翻牌动画。"""
        if getattr(self, "_paging", False):
            return
        self._paging = True
        # 小模块只有一张卡：翻多天等于跳着看（今天→3天后），体验像翻页失灵；
        # 改成一次 1 天，逐日看过去/未来。大模块按当前显示张数整块翻。
        big = getattr(self, "_travel_big", True)
        step = 1 if not big else self._travel_day_count(True)
        self._day_offset = getattr(self, "_day_offset", 0) + direction * step
        self._flip_cards()          # 翻牌过程中逐张把内容换成新日期
        self.after(self._flip_duration(), lambda: setattr(self, "_paging", False))

    def _go_today(self):
        """回到今天：不重建界面，直接把各张卡片翻回今天/明天/后天/……。"""
        if getattr(self, "_paging", False):
            return
        if getattr(self, "_day_offset", 0) == 0:
            return
        self._paging = True
        self._day_offset = 0
        self._flip_cards()
        self.after(self._flip_duration(), lambda: setattr(self, "_paging", False))

    def _flip_cards(self):
        """三张卡片自上而下依次「绕水平中轴翻转」——翻的是**卡片本体**。

        关键点：卡片占的**槽位高度不变**（outer 固定高度 + pack_propagate(0)），
        所以翻转时下面的卡片不会跟着上下跳；变的是卡片自己的高度：
        按 f = |cos(πp)| 从 88 收到 0 再回到 88，并且始终居中——于是看着就是
        一张卡片绕它的中线转过去、侧成一条线、再从另一面转回来。
        翻过一半（背面朝上）时把底色略微压暗并换成新日期，更像真的翻牌。
        进度按真实经过时间推进（见 animate_value），机器卡也不会拖成慢动作。全自终止。
        """
        self._flip_gen = getattr(self, "_flip_gen", 0) + 1
        gen = self._flip_gen
        off = getattr(self, "_day_offset", 0)
        base = dt.date.today() + dt.timedelta(days=off)
        labels = ("今天", "明天", "后天") if off == 0 else None
        keys = [k for k in self._day_key_list(getattr(self, "_travel_big", True))
                if k in self.sections]

        def flip_card(i):
            if i >= len(keys):
                if gen == getattr(self, "_flip_gen", 0):
                    self._fit()
                return
            key = keys[i]
            s = self.sections[key]
            card = s["card"]
            parts = s.get("flip") or []
            H = s.get("slot") or card.winfo_height() or px(88)   # 槽位高度，全程不变
            back_c = _mix(CARD, "#0B1622", 0.07)                 # 翻到背面时略微压暗
            swapped = [False]
            side = [False]

            def swap():
                if gen != getattr(self, "_flip_gen", 0):
                    return
                try:
                    day = base + dt.timedelta(days=i)
                    self._day_dates[key] = day
                    self._render_day(key, day, labels[i] if labels and i < len(labels) else None)
                except Exception:
                    pass

            def frame(p):
                if gen != getattr(self, "_flip_gen", 0):
                    return
                # f = |cos(πp)|：1 -> 0 -> 1。这就是卡片绕水平中轴旋转时的投影高度比，
                # f=0 的瞬间正是卡片"侧过来"变成一条线的那一刻。
                f = abs(math.cos(math.pi * p))
                back = p >= 0.5
                if back != side[0]:            # 只在正/反面切换时重设底色，省重绘
                    side[0] = back
                    c = back_c if back else CARD
                    try:
                        card.fill = c
                        card._redraw()
                    except Exception:
                        pass
                    # 卡里的文字框底色必须跟着卡片一起变，否则背面卡片变暗、
                    # 文字框还是原来的浅色，就会整片泛白、很出戏
                    for wd, _y0, _h0 in parts:
                        try:
                            wd.config(bg=c)
                        except Exception:
                            pass
                if back and not swapped[0]:
                    swapped[0] = True
                    swap()
                # ① 卡片本体：高度按 f 收缩，并始终居中——所以是朝中线翻，不是往上缩
                nh = max(1, int(round(H * f)))
                try:
                    card.place_configure(y=int(round((H - nh) / 2.0)), height=nh)
                except Exception:
                    pass
                # ② 卡上的内容：在卡片坐标系里按 f 等比缩放。
                #    配合①的居中收缩，绝对坐标下内容正好收拢到中线，看着就是卡片在转。
                for wd, y0, h0 in parts:
                    try:
                        wd.place_configure(y=int(round(y0 * f)),
                                           height=max(1, int(round(h0 * f))))
                    except Exception:
                        pass

            def restore():
                try:
                    card.place_configure(y=0, height=H)
                    card.fill = CARD
                    card._redraw()
                except Exception:
                    pass
                for wd, y0, h0 in parts:
                    try:
                        wd.place_configure(y=y0, height=h0)
                        wd.config(bg=CARD)      # 正面：文字框底色回到卡片色
                    except Exception:
                        pass
                if gen == getattr(self, "_flip_gen", 0):
                    swap()          # 兜底：动画被打断也保证内容是最新的

            animate_value(self, 0.0, 1.0, 260, frame, on_done=restore)

        for i in range(len(keys)):
            self.after(i * 70, lambda k=i: flip_card(k))

    def _set_hint(self, text):
        """写搜索提示，并顺带决定这一行要不要占位。

        没有提示时那一行是**整行纯白**（约 23px），看着就是搜索框和卡片之间
        夹了一条宽白边，所以直接 pack_forget 收掉；有提示时再按原参数 pack 回
        result_box 之前，位置不变。
        """
        try:
            self.search_hint.config(text=text)
        except Exception:
            pass
        try:
            if text:
                opt = dict(getattr(self, "_hint_pack", {}))
                opt.pop("before", None)
                self.search_hint.pack(before=self.result_box, **opt)
            else:
                self.search_hint.pack_forget()
        except Exception:
            try:
                self.search_hint.pack(**dict(getattr(self, "_hint_pack", {})))
            except Exception:
                pass

    def _result_stop(self):
        """作废进行中的结果区动画（每次新搜索开始时调用）。

        否则上一轮的收尾回调（销毁子控件）会迟到，在新结果填好之后才执行，
        把刚显示出来的结果一起删掉。
        """
        self._result_gen = getattr(self, "_result_gen", 0) + 1

    def _set_result_h(self, h, gen=None):
        """设结果区高度并只同步滚动视口 -> 下方卡片平滑下移/上移。

        这里绝不调用 _fit()：那会重排/重建模块并重画整窗，滚轮搜索结果展开时
        每帧都跑一次，看起来就是「刷新好几帧」。窗口高度与模块布局保持不变，
        只让可视区跟着 result_box 的高度变化即可。
        """
        if gen is not None and gen != getattr(self, "_result_gen", 0):
            return
        try:
            self.result_box.config(height=max(0, int(round(h))))
            self._sync_viewport()
        except Exception:
            pass

    def _result_anim(self, target, on_done=None, duration=200):
        """结果区高度的平滑过渡。按真实经过时间推进，掉帧只是少画几帧，结束时刻不变。"""
        gen = getattr(self, "_result_gen", 0)

        def done():
            if gen == getattr(self, "_result_gen", 0) and on_done:
                try:
                    on_done()
                except Exception:
                    pass

        try:
            self.result_box.pack_propagate(0)
        except Exception:
            pass
        self.update_idletasks()
        start = self.result_box.winfo_height() or 0
        if abs(start - target) <= 1:
            self._set_result_h(target, gen)
            done()
            return
        animate_value(self, float(start), float(target), duration,
                      lambda v: self._set_result_h(v, gen),
                      on_done=done, ease=smoothstep)

    def _result_show(self):
        """结果填好后展开。

        顺序很关键：
        1) 先记住当前高度（动画起点）；
        2) 打开 pack_propagate 再量，才能量到子控件的自然高度——关掉之后
           winfo_reqheight() 返回的是「已配置的 height」，量出来会是 0（之前就是这么
           变成「提示找到 1 人，但结果区纹丝不动、人也显示不出来」的）；
        3) 关掉 propagate 后必须把高度**压回起点**，否则帧一多就直接是终点高度，没有动画。
        """
        try:
            cur = self.result_box.winfo_height() or 0
        except Exception:
            cur = 0
        try:
            self.result_box.pack_propagate(1)
            self.update_idletasks()
            target = self.result_box.winfo_reqheight()
        except Exception:
            target = 0
        try:
            self.result_box.pack_propagate(0)
            self.result_box.config(height=cur)
            self.update_idletasks()
        except Exception:
            pass
        if target < 2:
            self._set_result_h(target)
            return
        self._result_anim(target, duration=200)

    def _result_hide(self):
        """平滑收起：先动画到 0 高，再销毁子控件——避免留下一片收不回的白色区域。"""
        def finish():
            self._clear_results()
            # 收到底后把 propagate 放开：没有子控件时自然高度就是 0，
            # 不留残余高度（否则每次收起都会剩下 2px，日积月累）
            try:
                self.result_box.pack_propagate(1)
            except Exception:
                pass
            self._sync_viewport()

        try:
            cur = self.result_box.winfo_height() or 0
            has = bool(self.result_box.winfo_children())
        except Exception:
            cur, has = 0, False
        if cur <= 1 and not has:
            self._set_result_h(0)
            return
        self._result_anim(0, on_done=finish, duration=160)

    def _clear_results(self):
        """清空搜索结果（保留 result_box 本身已 pack 在搜索栏下方，只销毁子控件）。"""
        for w in self.result_box.winfo_children():
            try:
                w.destroy()
            except Exception:
                pass

    def do_search(self, event=None, run_batch=False):
        raw = self.search_var.get()
        if self._ph_on and raw.strip() and raw.strip() != self.PLACEHOLDER:
            # 刷新/异步加载后可能把输入框清空但没同步占位符状态；
            # 用户已经打进字了就必须搜，不能再被过期标志吞掉。
            self._ph_on = False
            try:
                self.entry.config(fg=TEXT)
            except Exception:
                pass
        q = "" if self._ph_on or raw.strip() == self.PLACEHOLDER else raw.strip()
        self._result_stop()      # 作废上一轮动画，别让它的收尾误删新结果
        # —— 日期搜索（优先于人名，因为人名不含纯数字/月）——
        if q and not re.search(r"[A-Za-z]", q):
            day, note = parse_search_date(q)
            if day is not None:
                self._do_date_search(day, note, run_batch)
                return
            if looks_like_date_query(q):
                self._set_hint(SEARCH_DATE_HINT)
                self._result_hide()
                return
        self._clear_results()        # 同步清掉旧内容，高度随后由动画过渡到新值
        if not q:
            self._set_hint("")
            self._result_hide()
            return

        names = split_query_names(q, known_names(self.book))
        is_batch = ("\n" in raw) or len(names) > 1
        if is_batch:
            if not run_batch:
                # 正在输入，先别弹窗（否则每敲一个字就冒一个窗口，像关不掉）
                self._set_hint("识别到 %d 个名字，回车或点「查询」批量查" % len(names))
                self._result_hide()
                return
            self.show_batch(q)
            self._fit()
            return

        hits, bad = search_people(self.data, self.book, q)
        if not hits:
            self._set_hint(("「%s」字还没学过，试试拼音或只打姓" % bad) if bad else "没找到匹配的人")
            self._result_hide()
            return
        # 找得到人就不提示缺字，别打扰
        self._set_hint("找到 %d 人，点击查看详情" % len(hits))

        # 唯一命中时静默学习（learn 内部会反推生字读音）
        if re.search(r"[\u4e00-\u9fff]", q) and len(hits) == 1:
            if self.book.learn(hits[0][0], q, "user"):
                hits, bad = search_people(self.data, self.book, q)
                self._set_hint("找到 %d 人，点击查看详情" % len(hits))

        for nm, _sc in hits:
            self._person_row(self.result_box, nm, BG, self.book.get(nm))
        self._result_show()

    # ------------------------------------------------ 状态三态 / 隐藏名单
    def _status_kind(self, nm):
        """('onduty'|'leave'|'gone', 起始日, 持续天数)。gone=离开远超正常轮休。"""
        st, start, days = self.data.status_on(nm, self.today)
        if st == "onduty":
            return "onduty", start, days
        if start and (self.today - start).days > self.abnormal_days:
            return "gone", start, days
        return "leave", start, days

    def _apply_ignored(self):
        """刷新读表后，把隐藏名单里的人从本次内存数据中剔除（不碰 Excel）。"""
        if not getattr(self, "hidden", None):
            return
        for nm in list(self.data.people):
            if nm in self.hidden:
                del self.data.people[nm]

    def _do_hide(self, nm):
        self.hidden.add(nm)
        if nm in self.data.people:
            del self.data.people[nm]
        self._save_hidden()
        if self.detail_win and self.detail_win.winfo_exists():
            try:
                self.detail_win.close()
            except Exception:
                pass
        self._toast("已不再记录：%s" % self.display(nm))
        self._render()

    def _do_hide_many(self, names):
        for nm in names:
            self.hidden.add(nm)
            if nm in self.data.people:
                del self.data.people[nm]
        self._save_hidden()
        self._toast("已不再记录 %d 人" % len(names))
        self._render()

    def _restore_person(self, nm):
        self.hidden.discard(nm)
        self._save_hidden()
        self.refresh(force=True)   # 重新读表把其人加回来
        self._toast("已恢复记录：%s" % self.display(nm))

    def _restore_many(self, names):
        for nm in names:
            self.hidden.discard(nm)
        self._save_hidden()
        self.refresh(force=True)
        self._toast("已恢复记录 %d 人" % len(names))

    def _save_hidden(self):
        self.cfg["hidden"] = sorted(self.hidden)
        self.save_cfg()

    def hide_person(self, nm):
        cn = self.display(nm)
        self._confirm_dialog("不再记录？",
                             "确定不再记录 %s 吗？\n之后刷新或更新出行表也不会再显示此人（可在标题栏「清理」里恢复）。" % cn,
                             ok_text="不再记录", danger=True,
                             on_ok=lambda: self._do_hide(nm))

    def _confirm_dialog(self, title, msg, ok_text="确定", danger=False, on_ok=None):
        # 宽度留余量、且测量与渲染同字号：量出来的宽度会比实际渲染略窄，
        # 不加余量长句末尾会被裁掉一两个字。
        w = Popup(self, title, px(352), px(210))
        fnt = _font(FS["body"])
        try:
            f = tkfont.Font(family=FAMILY, size=max(7, int(round(FS["body"] * S))))
            msg = self._wrap_cjk(msg, px(292), f)
        except Exception:
            pass
        lb = tk.Label(w.body, text=msg, bg=BG, fg=TEXT, font=fnt, anchor="w",
                      justify="left")
        lb.pack(padx=px(18), pady=(px(16), px(10)))
        bar = tk.Frame(w.body, bg=BG)
        bar.pack(fill="x", pady=(px(4), px(12)), padx=px(16))

        def cancel():
            w.close()

        FlatButton(bar, "取消", command=cancel, width=px(90), height=px(30),
                   bg="#E9EEF6", hover="#D7DEE9", fg="#5A6B80", radius=px(8),
                   surface=BG, font=_font(FS["small"])).pack(side="right")
        FlatButton(bar, ok_text, command=lambda: (w.close(), on_ok() if on_ok else None),
                   width=px(96), height=px(30), bg=RED if danger else ACCENT,
                   hover="#C0392B" if danger else ACCENT_D, radius=px(8), surface=BG,
                   fg="#FFFFFF", font=_font(FS["small"])).pack(side="right", padx=px(8))
        # 按实际文字高度撑开弹窗，保证整段话都完整看得见
        try:
            w.update_idletasks()
            w.fit_to(lb.winfo_reqheight() + px(56))
        except Exception:
            pass

    # ------------------------------------------------ 日期搜索结果
    def _do_date_search(self, day, year_unspecified, run_batch):
        dep, arr = self.data.events_on(day)
        # 只输了月日（年份是补的）：当年没记录就顺带回退上一年再试
        if not dep and not arr and year_unspecified:
            try:
                prev = day.replace(year=day.year - 1)
            except ValueError:                 # 2 月 29 日这种闰年边界
                prev = day - dt.timedelta(days=365)
            pd, pa = self.data.events_on(prev)
            if pd or pa:
                day, dep, arr = prev, pd, pa
        if not dep and not arr:
            self._set_hint("%s 没有到/离记录" % day.strftime("%Y-%m-%d"))
            self._result_hide()
            return
        self._set_hint("%s 周%s：到达 %d 人、离开 %d 人" % (
            day.strftime("%Y-%m-%d"), WEEK_CN[day.weekday()], len(arr), len(dep)))
        self._clear_results()
        tk.Label(self.result_box, text="到达 %d 人" % len(arr), bg=BG, fg=GREEN,
                 font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", pady=(px(2), 0))
        for nm in arr:
            self._person_row(self.result_box, nm, BG, self.book.get(nm),
                             show_status=False, allow_bind=False)
        tk.Label(self.result_box, text="离开 %d 人" % len(dep), bg=BG, fg=ORANGE,
                 font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", pady=(px(6), 0))
        for nm in dep:
            self._person_row(self.result_box, nm, BG, self.book.get(nm),
                             show_status=False, allow_bind=False)
        self._result_show()

    # ------------------------------------------------ 异常 / 久离人员清理
    def show_cleanup(self, _toggle=False):
        """列出所有「离开且未返回」的人，可批量加入隐藏名单；已隐藏的人默认折叠，展开可批量恢复。

        高度自适应：先按内容算出正文高度再用 fit_to 撑开弹窗，
        所以折叠 / 展开时窗口高度会变化；展开后隐藏区最多显示 15 人，超出可滚动。
        """
        if not _toggle:
            self._cleanup_hidden_open = False      # 每次从标题栏打开都默认折叠
        if self.batch_win and self.batch_win.winfo_exists():
            try:
                self.batch_win.destroy()
            except Exception:
                pass
        rows = []
        for nm in self.data.people:
            st, start, days = self.data.status_on(nm, self.today)
            if st == "onduty":
                continue
            kind, _, _ = self._status_kind(nm)
            rows.append((nm, start, days, kind == "gone"))
        rows.sort(key=lambda x: -x[2])

        hidden = sorted(self.hidden)
        opened = bool(getattr(self, "_cleanup_hidden_open", False)) and bool(hidden)

        # ---------- 先按内容算高度：折叠与展开的高度不同，弹窗整体跟着变 ----------
        ROW = px(26)
        sub_h = px(42)
        bar_h = px(44)
        head_h = px(28)
        hbar_h = px(42) if opened else 0
        dep_h = min(ROW * len(rows) + px(10), px(240)) if rows else px(44)
        # 展开后最多显示 7 人，再多就滚动
        hid_h = min(ROW * len(hidden) + px(10), ROW * 7 + px(10)) if opened else 0
        other = sub_h + bar_h + head_h + hbar_h + px(20)
        max_body = self.winfo_screenheight() * 0.82 - px(HEAD_H) - px(52)
        over = (dep_h + hid_h + other) - max_body
        if over > 0:                       # 屏幕放不下：先压缩上方名单，再压缩隐藏区
            cut = min(over, max(0, dep_h - px(90)))
            dep_h -= cut
            over -= cut
            if over > 0:
                hid_h = max(px(60), hid_h - over)
        body_need = int(dep_h + hid_h + other)

        w = self._open_popup("异常 / 久离人员", px(420),
                             int(clamp(body_need + px(HEAD_H) + px(52), px(220),
                                       self.winfo_screenheight() * 0.82)))
        self.batch_win = w
        b = w.body

        sub = "勾选后点「删除选中」将其加入隐藏名单（更新出行表也不再显示）。\n红色=离开已远超正常轮休（%d 天）。" % self.abnormal_days
        try:
            f = tkfont.Font(family=FAMILY, size=max(7, int(round(FS["small"] * S))))
            sub = self._wrap_cjk(sub, self.cw - px(20), f)
        except Exception:
            pass
        tk.Label(b, text=sub, bg=BG, fg=SUB, font=_font(FS["small"]), anchor="w",
                 justify="left").pack(fill="x", padx=px(16), pady=(px(8), px(4)))

        if not rows and not self.hidden:
            tk.Label(b, text="当前没有「离开」状态的人，无需清理。", bg=BG, fg=TEXT,
                     font=_font(FS["body"]), anchor="w").pack(padx=px(16), pady=px(10))

        sc = ScrollBody(b, px(396), int(dep_h), BG)
        sc.pack(fill="x", padx=px(12), pady=(px(4), px(4)))

        vars_ = []
        for nm, start, days, is_gone in rows:
            r = tk.Frame(sc.inner, bg=BG)
            r.pack(fill="x", pady=(px(1), px(2)))
            v = tk.BooleanVar(value=is_gone)
            vars_.append((nm, v, is_gone))
            cb = tk.Checkbutton(r, variable=v, bg=BG, activebackground=BG,
                                 selectcolor=BG, relief="flat")
            cb.pack(side="left", padx=(px(2), px(4)))
            col = KIND_COLOR["gone"] if is_gone else KIND_COLOR["leave"]
            tk.Label(r, text=("已离开" if is_gone else "休假"), bg=BG, fg=col,
                     font=_font(FS["tiny"], "bold"), anchor="w").pack(side="left", padx=(0, px(4)))
            tk.Label(r, text=self.display(nm), bg=BG, fg=TEXT, font=_font(FS["body"]),
                     anchor="w").pack(side="left", fill="x", expand=True)
            sd = start.strftime("%Y-%m-%d") if start else "—"
            tk.Label(r, text="离开 %s · %d天" % (sd, days), bg=BG, fg=SUB,
                     font=_font(FS["tiny"]), anchor="e").pack(side="right", padx=px(6))
            if self.book.get(nm):
                tk.Label(r, text=nm.title(), bg=BG, fg=SUB, font=_font(FS["tiny"]),
                         anchor="e").pack(side="right")

        sc.bind_wheel()          # 内容建好后再绑滚轮，行上的文字才能接收到

        bar = tk.Frame(b, bg=BG)
        bar.pack(fill="x", pady=(px(6), px(8)), padx=px(12))

        def do_del():
            sel = [nm for nm, _v, _g in vars_ if _v.get()]
            if not sel:
                self._toast("没有勾选任何人")
                return
            self._confirm_dialog("确认移除 %d 人？" % len(sel),
                                 "将把勾选的 %d 人加入隐藏名单，主窗口与统计都不再显示他们（下方可恢复）。" % len(sel),
                                 ok_text="删除选中", danger=True,
                                 on_ok=lambda: self._do_hide_many(sel))
            w.close()

        FlatButton(bar, "全选异常", command=lambda: [v.set(True) for _nm, v, g in vars_ if g],
                   width=px(88), height=px(30), bg="#E9EEF6", hover=ACCENT, fg="#5A6B80",
                   radius=px(8), surface=BG, font=_font(FS["small"])).pack(side="right", padx=px(8))
        FlatButton(bar, "删除选中", command=do_del, width=px(110), height=px(30),
                   bg=RED, hover="#C0392B", radius=px(8), surface=BG, fg="#FFFFFF",
                   font=_font(FS["small"])).pack(side="right")

        if hidden:
            # 折叠区：默认收起（省地方），点标题展开；展开后弹窗会变高，最多显示 7 人
            head = tk.Frame(b, bg=BG)
            head.pack(fill="x", padx=px(16), pady=(px(6), 0))
            arrow = tk.Label(head, text=("▾" if opened else "▸"), bg=BG, fg=SUB,
                             font=_font(FS["small"]), anchor="w")
            arrow.pack(side="left")
            tk.Label(head, text="已隐藏 %d 人（点击%s）" % (len(hidden), "收起" if opened else "展开"),
                     bg=BG, fg=SUB, font=_font(FS["small"], "bold"), anchor="w").pack(side="left")

            def toggle(_e=None):
                self._cleanup_hidden_open = not opened
                try:
                    w.destroy()
                except Exception:
                    pass
                self.show_cleanup(_toggle=True)   # 重建：两种布局高度不同，重画最稳

            for wd in (head, arrow) + tuple(head.winfo_children()):
                try:
                    wd.bind("<Button-1>", toggle)
                    wd.config(cursor="hand2")
                except Exception:
                    pass

            if opened:
                hsc = ScrollBody(b, px(396), int(hid_h), BG)
                hsc.pack(fill="x", padx=px(12), pady=(px(2), px(4)))
                hv = []
                for nm in hidden:
                    r = tk.Frame(hsc.inner, bg=BG)
                    r.pack(fill="x", pady=(px(1), px(2)))
                    v = tk.BooleanVar(value=False)
                    hv.append((nm, v))
                    cb = tk.Checkbutton(r, variable=v, bg=BG, activebackground=BG,
                                        selectcolor=BG, relief="flat")
                    cb.pack(side="left", padx=(px(2), px(4)))
                    tk.Label(r, text=self.display(nm), bg=BG, fg=SUB, font=_font(FS["body"]),
                             anchor="w").pack(side="left", fill="x", expand=True)
                    FlatButton(r, "恢复", command=lambda n=nm: self._restore_person(n),
                               width=px(56), height=px(22), bg="#E9EEF6", hover=GREEN, fg="#5A6B80",
                               radius=px(6), surface=BG, font=_font(FS["tiny"])).pack(side="right", padx=px(6))

                hsc.bind_wheel()

                hbar = tk.Frame(b, bg=BG)
                hbar.pack(fill="x", pady=(px(2), px(8)), padx=px(12))

                def restore_sel():
                    sel = [n for n, v in hv if v.get()]
                    if not sel:
                        self._toast("没有勾选任何人")
                        return
                    self._confirm_dialog("确认恢复 %d 人？" % len(sel),
                                         "将把勾选的 %d 人从隐藏名单移除，重新计入在岗/休假统计。" % len(sel),
                                         ok_text="恢复选中",
                                         on_ok=lambda: self._restore_many(sel))
                    w.close()

                FlatButton(hbar, "全选", command=lambda: [v.set(True) for _n, v in hv],
                           width=px(64), height=px(28), bg="#E9EEF6", hover=ACCENT, fg="#5A6B80",
                           radius=px(8), surface=BG, font=_font(FS["small"])).pack(side="right", padx=px(6))
                FlatButton(hbar, "恢复选中", command=restore_sel, width=px(96), height=px(28),
                           bg=GREEN, hover="#0B8A5E", radius=px(8), surface=BG, fg="#FFFFFF",
                           font=_font(FS["small"])).pack(side="right")

        # 按算好的正文高度撑开弹窗：折叠 / 展开高度不同，统一在这里收口
        try:
            w.update_idletasks()
            w.fit_to(body_need)
        except Exception:
            pass

    def _person_row(self, parent, nm, bg, cn=None, show_status=True, allow_bind=True):
        row = tk.Frame(parent, bg=bg, height=px(28))
        row.pack(fill="x", pady=(0, px(3)))
        row.pack_propagate(False)
        kind, _start, _days = self._status_kind(nm)
        color = KIND_COLOR[kind]
        dot = tk.Canvas(row, width=px(12), height=px(28), bg=bg, highlightthickness=0)
        dot.pack(side="left", padx=(px(8), 0))
        dot.create_oval(px(2), px(11), px(9), px(18), fill=color, outline="")
        tk.Label(row, text=cn or nm.title(), bg=bg, fg=TEXT,
                 font=_font(FS["body"]), anchor="w").pack(side="left", fill="x", expand=True,
                                                          padx=(px(6), 0))
        # 状态/英文名靠右，名字占满剩余宽度，长名字也不会被截断
        if show_status and (cn or not allow_bind):
            tk.Label(row, text=KIND_LABEL[kind], bg=bg, fg=color,
                     font=_font(FS["small"]), anchor="e").pack(side="right", padx=px(10))
        if cn:
            tk.Label(row, text=nm.title(), bg=bg, fg=SUB,
                     font=_font(FS["tiny"]), anchor="e").pack(side="right")
        if not cn and allow_bind:
            FlatButton(row, "＋名字", command=lambda: self._inline_bind(row, nm, bg),
                       width=px(56), height=px(20), bg="#E9EEF6", hover=ACCENT,
                       fg="#5A6B80", radius=px(6), surface=bg,
                       font=_font(FS["tiny"])).pack(side="right", padx=px(8))
        parts = [row, dot] + [w for w in row.winfo_children()
                              if not getattr(w, "is_button", False)]
        for wd in parts:
            wd.bind("<Button-1>", lambda e, n=nm: self.show_detail(n))
        if bg == BG:
            # 结果行与页面同色（不显出方框），改用极淡的悬停高亮提示「这行可以点」
            hov = _mix(BG, ACCENT_C, 0.06)

            def tint(color):
                for wd in parts:
                    try:
                        wd.config(bg=color)
                    except Exception:
                        pass
            for wd in parts:
                wd.bind("<Enter>", lambda e: tint(hov), add="+")
                wd.bind("<Leave>", lambda e: tint(bg), add="+")
        return row

    def _inline_bind(self, row, nm, bg):
        """行内补中文名：回车保存，顺手把这个字的读音学会。"""
        for w in row.winfo_children():
            w.destroy()
        var = tk.StringVar()
        e = tk.Entry(row, textvariable=var, bg=SOFT_BLUE, bd=0, relief="flat",
                     font=_font(FS["body"]), highlightthickness=1,
                     highlightcolor=ACCENT, highlightbackground=BORDER,
                     insertbackground=ACCENT)
        e.pack(side="left", fill="both", expand=True, padx=px(8), pady=px(2))
        e.focus_set()

        def done(_=None):
            v = var.get().strip()
            if v:
                self.book.set_manual(nm, v)
                self._toast("已记住：%s = %s" % (nm.title(), v))
            self._render()
            self.do_search()

        e.bind("<Return>", done)
        e.bind("<Escape>", lambda _e: self.do_search())
        e.bind("<FocusOut>", lambda _e: self.after(150, done))

    # ------------------------------------------------ v6 数据检查 / 版本差异弹窗
    def _update_check_badge(self):
        btn = getattr(self, "_check_btn", None)
        if not btn:
            return
        try:
            if not btn.winfo_exists():
                return
        except Exception:
            return
        diags = getattr(self, "diagnostics", []) or []
        actionable = [d for d in diags if d.get("level") in ("high", "medium", "low")]
        n = len(actionable)
        # 按钮文字固定「数据检查」（用户口径），只用颜色提示有无需核对项；胶囊不再挂红点
        text = "数据检查"
        if not actionable:
            fg, tip = SUB, ("当前导入表未发现需要核对的问题" if not diags
                            else "仅有数据日期提示，点开查看")
        elif getattr(self, "_anomaly_reviewed", False):
            fg, tip = SUB, "有%d项需核对，已标记查看；数据变化后会重新提醒" % n
        else:
            rank = {"high": 0, "medium": 1, "low": 2}
            lv = min((x.get("level") for x in actionable), key=lambda x: rank.get(x, 9))
            fg = {"high": "#C0392B", "medium": ORANGE, "low": SUB}.get(lv, SUB)
            tip = "有%d项需核对；点开逐项查看原因、人员和来源行" % n
        try:
            btn.set_text(text)
            btn.fg = fg
            btn._draw()
            Tooltip(btn, tip)
        except Exception:
            pass
        try:
            if self.mini and self.mini.winfo_exists():
                self.mini._paint()
        except Exception:
            pass

    def _diag_color(self, level):
        return {"high": "#C0392B", "medium": ORANGE,
                "low": SUB, "info": SUB}.get(level, SUB)

    def _show_anomalies(self, _e=None):
        diags = getattr(self, "diagnostics", []) or []
        w = self._open_popup("数据检查", px(430), px(360))
        counts = {}
        for d in diags:
            lv = d.get("level") or "info"
            counts[lv] = counts.get(lv, 0) + 1
        summary = "共 %d 项" % len(diags)
        if counts:
            summary += "　" + "｜".join("%s %d" % (DIAG_LEVEL_CN.get(k, k), counts[k])
                                      for k in DIAG_LEVELS if k in counts)
        tk.Label(w.body, text=summary, bg=BG, fg=TEXT,
                 font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", padx=px(12), pady=(px(6), px(2)))
        tk.Label(w.body, text="检查基于当前导入表；表中未出现某人某条记录，不等于计划已取消。",
                 bg=BG, fg=SUB, font=_font(FS["small"]), anchor="w",
                 wraplength=px(392)).pack(fill="x", padx=px(12), pady=(0, px(4)))
        sc = ScrollBody(w.body, px(396), px(190), BG)
        sc.pack(fill="x", padx=px(8), pady=px(2))
        cats = ("日期异常", "重复记录", "同日冲突", "数据日期", "其他提示")
        for cat in cats:
            items = [d for d in diags if d.get("category") == cat]
            if not items:
                continue
            tk.Label(sc.inner, text="%s（%d）" % (cat, len(items)), bg=BG, fg=TEXT,
                     font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", pady=(px(6), px(2)))
            for d in items:
                line = "[%s] %s" % (DIAG_LEVEL_CN.get(d.get("level"), ""), d.get("desc", ""))
                tk.Label(sc.inner, text=line, bg=BG, fg=self._diag_color(d.get("level")),
                         font=_font(FS["small"]), anchor="w", wraplength=px(384),
                         justify="left").pack(fill="x")
                if d.get("action"):
                    tk.Label(sc.inner, text="建议：%s" % d["action"], bg=BG, fg=SUB,
                             font=_font(FS["small"]), anchor="w", wraplength=px(384),
                             justify="left").pack(fill="x", padx=px(10))
        if not diags:
            tk.Label(sc.inner, text="检查正常，未发现需要核对的问题。", bg=BG, fg=GREEN,
                     font=_font(FS["body"]), anchor="w").pack(fill="x", pady=px(10))
        sc.bind_wheel()
        w.update_idletasks()
        sc.set_height(max(px(70), min(sc.measure_content(), px(240))))
        bar = tk.Frame(w.body, bg=BG)
        bar.pack(fill="x", padx=px(12), pady=(px(6), px(4)))
        FlatButton(bar, "标记已查看", command=self._mark_anomalies_reviewed,
                   width=px(96), height=px(24), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="left")
        FlatButton(bar, "重新检查", command=self._recheck_anomalies,
                   width=px(86), height=px(24), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="left", padx=(px(8), 0))
        w.fit_to(pad=px(16))

    def _mark_anomalies_reviewed(self):
        try:
            store = getattr(self, "_snapshot_store", None)
            if store:
                store.mark_reviewed(getattr(self, "_anomaly_hash", ""))
            self._anomaly_reviewed = True
            self._update_check_badge()
        except Exception as e:
            _log("mark reviewed failed: %s" % e)
            self._toast("标记已查看失败")
        try:
            if self._popup and self._popup.winfo_exists():
                self._popup.destroy()
        except Exception:
            pass

    def _recheck_anomalies(self):
        try:
            self._run_data_checks(self.data)
            self._update_check_badge()
            self._show_anomalies()
        except Exception as e:
            _log("recheck failed: %s" % e)
            self._toast("重新检查失败")

    def _diff_label(self, item, kind):
        person = item.get("person", "")
        cn = self.book.get(person) if person else ""
        who = ("%s（%s）" % (cn, person)) if cn and cn != person else (cn or person)
        typ = "到达" if item.get("event_type") == "arrive" else "离开"
        if kind in ("added", "removed"):
            # 同一人离开+到达合并成一条：把该人本次全部事件并排写出来
            pairs = item.get("plan_dates") or [(item.get("date", ""), item.get("event_type", ""))]
            desc = " / ".join("%s%s" % (str(d)[5:] if len(str(d)) >= 10 else d,
                                         "离开" if t == "depart" else "到达")
                              for d, t in pairs)
            if kind == "added":
                return "新增计划：%s，%s" % (who, desc)
            return "本版未再出现：%s，%s（需核对，不代表取消）" % (who, desc)
        if kind == "date_changed":
            ot = "到达" if item.get("event_type") == "arrive" else "离开"
            return "日期调整：%s %s由 %s 调整为 %s" % (
                who, ot, item.get("old_date", ""), item.get("new_date", ""))
        if kind == "type_changed":
            ot = "离开" if item.get("old_type") == "depart" else "到达"
            nt = "到达" if item.get("new_type") == "arrive" else "离开"
            return "事件类型变化：%s，%s 由%s调整为%s" % (
                who, item.get("date", ""), ot, nt)
        return str(item)

    def _show_latest_diff(self, _e=None):
        store = getattr(self, "_snapshot_store", None)
        raw = getattr(self, "diff_result", None) or (store.latest_diff() if store else None) or {}
        # 兼容旧 diff：同一人的离开/到达合并成一条计划，摘要也按新口径重算
        diff = dict(raw)
        diff["added"] = TravelDiffEngine.merge_plan_events(raw.get("added"))
        diff["removed"] = TravelDiffEngine.merge_plan_events(raw.get("removed"))
        parts = []
        if diff["added"]:
            parts.append("新增%d个计划" % len(diff["added"]))
        if diff["removed"]:
            parts.append("未再出现%d个计划" % len(diff["removed"]))
        for key, label in (("date_changed", "日期调整"), ("type_changed", "类型变化")):
            if diff.get(key):
                parts.append("%s%d项" % (label, len(diff[key])))
        diff["summary"] = ("、".join(parts) if parts else
                           ("与上一版计划内容一致" if diff.get("same") else ""))
        w = self._open_popup("出行计划变更", px(440), px(360))
        meta = getattr(self.data, "source_meta", {}) or {}
        prev_name = diff.get("prev_file") or "上一份出行表"
        cur_name = diff.get("cur_file") or meta.get("file_name") or "当前出行表"
        # 上一版 / 当前各占一行，写清是拿哪两份 Excel 在比
        info = tk.Frame(w.body, bg=BG)
        info.pack(fill="x", padx=px(12), pady=(px(6), px(2)))
        tk.Label(info, text="上一版：%s" % prev_name, bg=BG, fg=SUB,
                 font=_font(FS["small"]), anchor="w", wraplength=px(408)).pack(fill="x")
        tk.Label(info, text="当前：%s" % cur_name, bg=BG, fg=TEXT,
                 font=_font(FS["small"], "bold"), anchor="w", wraplength=px(408)).pack(fill="x")
        prev_arch = diff.get("prev_archived") or ""

        def _open_prev():
            if prev_arch and os.path.isfile(prev_arch):
                try:
                    os.startfile(prev_arch)
                except Exception:
                    try:
                        subprocess.Popen(["explorer", "/select,", prev_arch])
                    except Exception:
                        pass
            else:
                self._toast("上一版原件未归档（旧快照），无法调出")

        btns = tk.Frame(w.body, bg=BG)
        btns.pack(fill="x", padx=px(12), pady=(0, px(4)))
        FlatButton(btns, "打开上一版 Excel", command=_open_prev,
                   width=px(130), height=px(24), bg=TINT_PAGER, hover=TINT_PAGER_HOVER,
                   fg=ACCENT_C, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="left")
        if prev_arch and os.path.isfile(prev_arch):
            tk.Label(btns, text=os.path.basename(prev_arch), bg=BG, fg=SUB,
                     font=_font(FS["tiny"]), anchor="w").pack(side="left", padx=(px(8), 0))
        tk.Label(w.body, text=diff.get("summary") or "暂无变更记录", bg=BG, fg=SUB,
                 font=_font(FS["small"]), anchor="w").pack(fill="x", padx=px(12), pady=(0, px(4)))
        filt = tk.Frame(w.body, bg=BG)
        filt.pack(fill="x", padx=px(10))
        holder = tk.Frame(w.body, bg=BG)
        holder.pack(fill="x", padx=px(8), pady=px(4))
        kinds = (("全部", None), ("新增", "added"), ("未再出现", "removed"),
                 ("调整", "date_changed"), ("类型", "type_changed"))
        self._diff_filter = getattr(self, "_diff_filter", None)

        def draw():
            for ch in list(holder.winfo_children()):
                ch.destroy()
            sc = ScrollBody(holder, px(400), px(180), BG)
            sc.pack(fill="x")
            shown = []
            for k in ("added", "removed", "date_changed", "type_changed"):
                if self._diff_filter and self._diff_filter != k:
                    continue
                for item in (diff.get(k) or []):
                    shown.append((k, item))
            if not shown:
                tk.Label(sc.inner, text="无符合条件的变更", bg=BG, fg=SUB,
                         font=_font(FS["body"]), anchor="w").pack(fill="x", pady=px(8))
            for k, item in shown:
                tk.Label(sc.inner, text=self._diff_label(item, k), bg=BG,
                         fg=GREEN if k == "added" else (ORANGE if k == "removed" else TEXT),
                         font=_font(FS["small"]), anchor="w", wraplength=px(388),
                         justify="left").pack(fill="x", pady=px(2))
            sc.bind_wheel()
            holder.update_idletasks()
            sc.set_height(max(px(60), min(sc.measure_content(), px(230))))

        filter_btns = []

        def paint_filter():
            """每次点选后重刷五个筛选按钮的选中态，不能只在建按钮时算一次。"""
            for btn, key in filter_btns:
                on = self._diff_filter == key
                btn.set_colors(ACCENT_C if on else TINT_PAGER,
                               ACCENT_C if on else TINT_PAGER_HOVER)
                btn.set_fg("#FFFFFF" if on else ACCENT_C)
                btn.font = _font(FS["small"], "bold" if on else "normal")
                btn.set_text(btn.text)

        for label, key in kinds:
            on = self._diff_filter == key
            btn = FlatButton(filt, label,
                             command=lambda k=key: (setattr(self, "_diff_filter", k),
                                                    paint_filter(), draw()),
                             width=px(60), height=px(22),
                             bg=ACCENT_C if on else TINT_PAGER,
                             hover=ACCENT_C if on else TINT_PAGER_HOVER,
                             fg="#FFFFFF" if on else ACCENT_C, radius=px(7), surface=BG,
                             font=_font(FS["small"]))
            btn.pack(side="left", padx=(0, px(4)))
            filter_btns.append((btn, key))
        paint_filter()
        draw()
        w.fit_to(pad=px(16))

    def _open_popup(self, title, w, h):
        """左侧弹窗同一时刻只留一个：开新的先收掉旧的，避免层层叠叠。"""
        if self._popup and self._popup.winfo_exists():
            try:
                self._popup.destroy()
            except Exception:
                pass
        self._popup = Popup(self, title, w, h)
        return self._popup

    # ------------------------------------------------ 当天完整名单
    def show_day_list(self, key=None, day=None):
        """原有按卡片 key 调用不变；v6 月历可直接传任意 date。"""
        if day is None:
            day = self._day_dates.get(key) if key else None
        if not day:
            return
        dep, arr = self.data.events_on(day)
        label = ({"today": "今天", "t1": "明天", "t2": "后天"}.get(key, "") if key else "")
        title = ("%s %s 周%s" % (label, day.strftime("%m-%d"), WEEK_CN[day.weekday()])
                 if label else "%s 周%s" % (day.strftime("%Y-%m-%d"), WEEK_CN[day.weekday()]))
        w = self._open_popup(title, px(400), px(320))
        sc = ScrollBody(w.body, px(376), px(160), BG)
        # fill="x" 即可：高度由 set_height 决定，避免 expand=True 把框架撑得比 canvas 大导致视觉截断。
        sc.pack(fill="x", padx=px(12), pady=(px(6), px(8)))

        def group(name, names, color):
            tk.Label(sc.inner, text="%s %d 人" % (name, len(names)), bg=BG, fg=color,
                     font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", pady=(px(4), px(2)))
            if not names:
                tk.Label(sc.inner, text="—", bg=BG, fg=SUB,
                         font=_font(FS["body"]), anchor="w").pack(fill="x", padx=px(8))
            for nm in names:
                self._person_row(sc.inner, nm, BG, self.book.get(nm))

        group("到达", arr, GREEN)
        group("离开", dep, ORANGE)

        # 月历/日卡联动：同一天要做的便签待办。用 _note_due_today 判定（周重复、日期锚点
        # 都复用同一套规则）；已完成的也列出并打勾，方便回看当天工作安排。
        # 新建的待办直接写入便签系统（cfg notes，date=所点日期），这里即时刷新列表。
        def new_todo():
            notes = self.cfg.setdefault("notes", [])
            nid = max([int(n.get("id", 0)) for n in notes] or [0]) + 1
            color = self.NOTE_COLORS[len(notes) % len(self.NOTE_COLORS)]
            note = {"id": nid, "text": "", "date": day.strftime("%Y-%m-%d"), "color": color}
            notes.append(note)
            self.save_cfg()
            self._rebuild_modules()
            self._render()
            self._fit()
            render_todos()
            self.after_idle(fit_popup)
            # 弹出文本输入框，让用户直接填内容；留空也不会留下空便签
            inp = Popup(self, "新建待办 · %s" % day.strftime("%m-%d"), px(276), px(132))
            ib = inp.body
            pad = px(14)
            tk.Label(ib, text="在这一天添加待办", bg=BG, fg=TEXT,
                     font=_font(FS["head"])).pack(anchor="w", padx=pad, pady=(px(10), 0))
            box = tk.Frame(ib, bg=BORDER, bd=0)
            box.pack(fill="x", padx=pad, pady=(px(4), 0))
            ent = tk.Text(box, height=2, width=20, bd=0, relief="flat", font=_font(FS["small"]),
                          bg=CARD, fg=TEXT, insertbackground=ACCENT_C, wrap="word",
                          highlightthickness=0)
            ent.pack(fill="x", padx=1, pady=1)
            ent.focus_set()
            PH = "输入待办内容…"
            ent.configure(fg=SUB)
            ent.insert("1.0", PH)
            ent.bind("<FocusIn>", lambda e: (
                ent.delete("1.0", "end"), ent.configure(fg=TEXT)) if ent.get("1.0", "end").strip() == PH else None)

            def finish(delete=False):
                txt = ent.get("1.0", "end").strip()
                if not txt or txt == PH:
                    if delete and note in (self.cfg.get("notes") or []):
                        (self.cfg.get("notes") or []).remove(note)
                        self.save_cfg()
                        self._rebuild_modules()
                        self._render()
                        self._fit()
                        render_todos()
                        self.after_idle(fit_popup)
                else:
                    note["text"] = txt
                    self._cancel_note_save()
                    self.save_cfg()
                    self._rebuild_modules()
                    self._render()
                    self._fit()
                    render_todos()
                    self.after_idle(fit_popup)
                    self._toast("已加入 %s 待办" % day.strftime("%m-%d"))
                try:
                    inp.destroy()
                except Exception:
                    pass

            rb = tk.Frame(ib, bg=BG); rb.pack(fill="x", padx=pad, pady=(px(10), 0))
            FlatButton(rb, "取消", command=lambda: finish(True), width=px(72), height=px(26),
                       bg=_mix(ACCENT_C, BG, 0.86), hover=_mix(ACCENT_C, BG, 0.72),
                       fg=ACCENT_C, radius=px(8), surface=BG,
                       font=_font(FS["small"])).pack(side="right")
            FlatButton(rb, "添加", command=finish, width=px(72), height=px(26),
                       bg=ACCENT_C, hover=_mix(ACCENT_C, "#000000", 0.15),
                       radius=px(8), surface=BG,
                       font=_font(FS["small"])).pack(side="right", padx=(0, px(6)))
            ent.bind("<Return>", lambda e: (finish(), "break")[1])
            inp.fit_to(None, min_h=px(112), fit_w=True, pad=px(24))

        def render_todos():
            for ch in list(todo_holder.winfo_children()):
                ch.destroy()
            due_notes = []
            for n in (self.cfg.get("notes") or []):
                if not str(n.get("text") or "").strip():
                    continue
                probe = dict(n)
                probe["done"] = False       # 到期判定不受完成状态影响，完成状态只反映在展示上
                if self._note_due_today(probe, day):
                    due_notes.append(n)
            head = tk.Frame(todo_holder, bg=BG)
            head.pack(fill="x", pady=(px(8), px(2)))
            tk.Label(head, text="当天待办 %d 项" % len(due_notes), bg=BG, fg=ACCENT_C,
                     font=_font(FS["body"], "bold"), anchor="w").pack(side="left")
            FlatButton(head, "＋ 新建待办事项", command=new_todo,
                       width=px(104), height=px(20), bg=TINT_PAGER,
                       hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(6),
                       surface=BG, font=_font(FS["tiny"])).pack(side="right")
            if not due_notes:
                tk.Label(todo_holder, text="—", bg=BG, fg=SUB,
                         font=_font(FS["body"]), anchor="w").pack(fill="x", padx=px(8))
            for n in due_notes:
                row = tk.Frame(todo_holder, bg=BG)
                row.pack(fill="x", pady=px(1))
                dot = tk.Canvas(row, width=px(10), height=px(14), bg=BG, highlightthickness=0)
                dot.pack(side="left", padx=(px(8), px(4)))
                dot.create_oval(px(1), px(3), px(9), px(11),
                                fill=n.get("color") or ACCENT_C, outline="")
                done = bool(n.get("done"))
                tk.Label(row, text=str(n.get("text") or ""), bg=BG,
                         fg=SUB if done else TEXT, font=_font(FS["small"]),
                         anchor="w").pack(side="left")
                if done:
                    tk.Label(row, text="✓", bg=BG, fg=GREEN,
                             font=_font(FS["small"]), anchor="e").pack(side="right")

        todo_holder = tk.Frame(sc.inner, bg=BG)
        todo_holder.pack(fill="x")
        render_todos()

        def fit_popup():
            if not w.winfo_exists():
                return
            sc.bind_wheel()
            w.update_idletasks()
            # inner 是 Canvas 的 window item，直接 winfo_reqheight() 经常偏小（Canvas 还没把
            # window item 高度同步过来），人多时尤其明显，导致窗口被截断。改为遍历每个子控件
            # 累加真实高度（每个子控件的 winfo_reqheight 是可靠的）。
            content_h = sc.measure_content()
            sh = self.winfo_screenheight()
            top = px(HEAD_H) - 1
            pad = px(6) + px(8)
            # 正文区最大可用高度 = 屏幕 82% 减去标题栏 + 四周留白 + 底部圆角留白
            # （2*w.M 是左右 shadow 边距，必须扣掉，否则列表会高出 body 一个边距而被截断）
            max_list = int(sh * 0.82) - top - 2 * w.M - BOTTOM_PAD - pad
            # 列表高度最多占满正文区，超出时 Scrollbar 自然出现
            list_h = max(px(80), min(content_h, max_list))
            sc.set_height(list_h)
            # 显式把滚动域设为真实内容高度：内容超出时滚动条出现、可滚到底；
            # 内容不多时 scrollregion == 可视高度，滚动条自动隐藏。
            try:
                sc.cv.configure(scrollregion=(0, 0, sc._sw - sc._bar_w, content_h))
            except Exception:
                pass
            # 关键修复：把算出的列表高度真正应用到「窗口」上（之前只改了 ScrollBody、
            # 没改窗口本身，列表被撑高后溢出弹窗被截断）。与 show_batch 一致，直接重设
            # geometry + body 尺寸并重新绘制圆角。
            total_h = int(clamp(list_h + pad + top + 2 * w.M + BOTTOM_PAD, px(220), sh * 0.82))
            x = w.winfo_x()
            y = clamp(w.winfo_y(), 0, max(0, sh - total_h - 8))
            w.geometry("%dx%d+%d+%d" % (w.W, total_h, x, y))
            w.H = total_h
            w.body.place(x=w.M, y=top + w.M, width=w.W - 2 * w.M,
                         height=total_h - top - 2 * w.M - BOTTOM_PAD)
            w._paint()

        fit_popup()

    # ------------------------------------------------ 批量查询
    def show_batch(self, text):
        """批量查询结果。只保留右上角关闭，不重复弹窗。"""
        if self.batch_win and self.batch_win.winfo_exists():
            try:
                self.batch_win.destroy()
            except Exception:
                pass
        on, off, miss = batch_query(self.data, self.book, text, self.today)
        w = self._open_popup("批量查询结果", px(360), px(420))
        self.batch_win = w

        tk.Label(w.body, text="共 %d 人 · 在岗 %d · 休假 %d · 未找到 %d" % (
            len(on) + len(off) + len(miss), len(on), len(off), len(miss)),
            bg=BG, fg=SUB, font=_font(FS["small"]), anchor="w").pack(
            fill="x", padx=px(16), pady=(px(8), 0))
        sc = ScrollBody(w.body, px(336), px(160), BG)
        # fill="x"：高度由 set_height 决定，避免 expand=True 把框架撑得比 canvas 大
        sc.pack(fill="x", padx=px(12), pady=(px(4), px(8)))

        def header(txt, color):
            tk.Label(sc.inner, text=txt, bg=BG, fg=color,
                     font=_font(FS["body"], "bold"), anchor="w").pack(fill="x", pady=(px(6), px(2)))

        for title, grp, color in (("在岗 %d 人" % len(on), on, GREEN),
                                  ("休假 %d 人" % len(off), off, ORANGE)):
            header(title, color)
            if not grp:
                tk.Label(sc.inner, text="—", bg=BG, fg=SUB,
                         font=_font(FS["body"]), anchor="w").pack(fill="x", padx=px(10))
            for _q, nm in grp:
                self._person_row(sc.inner, nm, BG, self.book.get(nm), allow_bind=False)
        if miss:
            header("未找到 %d 人" % len(miss), SUB)
            for q, _nm in miss:
                tk.Label(sc.inner, text=q, bg=BG, fg=SUB,
                         font=_font(FS["body"]), anchor="w").pack(fill="x", padx=px(10))
        sc.bind_wheel()
        # 量真实内容高度再重设窗口高度 + 滚动域，避免最后一行被截断 / 滚不到底
        content_h = sc.measure_content()
        sh = self.winfo_screenheight()
        top = px(HEAD_H) - 1
        head_h = px(40)
        max_list = int(sh * 0.78) - top - BOTTOM_PAD - head_h - px(16)
        list_h = max(px(120), min(content_h, max_list))
        sc.set_height(list_h)
        try:
            sc.cv.configure(scrollregion=(0, 0, sc._sw - sc._bar_w, content_h))
        except Exception:
            pass
        total_h = int(clamp(head_h + list_h + px(16) + BOTTOM_PAD + top, px(220), sh * 0.82))
        x = w.winfo_x()
        y = clamp(w.winfo_y(), 0, max(0, sh - total_h - 8))
        w.geometry("%dx%d+%d+%d" % (w.W, total_h, x, y))
        w.H = total_h
        w.body.place(x=w.M, y=top + w.M, width=w.W - 2 * w.M,
                     height=total_h - top - 2 * w.M - BOTTOM_PAD)
        w._paint()

    # ------------------------------------------------ 详情
    def show_detail(self, nm):
        w = self._open_popup("人员详情", px(380), px(430))
        self.detail_win = w
        b = w.body

        cn = self.book.get(nm)
        kind, start, days = self._status_kind(nm)
        color = KIND_COLOR[kind]

        # 头部固定区（姓名 + 状态卡 + 提示 + 标题）：始终可见，不随列表滚动
        head = tk.Frame(b, bg=BG)
        head.pack(fill="x")

        top = tk.Frame(head, bg=BG)
        top.pack(fill="x", padx=px(16), pady=(px(10), px(6)))
        tk.Label(top, text=cn or nm.title(), bg=BG, fg=TEXT,
                 font=_font(FS["title"] + 2, "bold"), anchor="w").pack(anchor="w")
        tk.Label(top, text=nm.title(), bg=BG, fg=SUB,
                 font=_font(FS["small"]), anchor="w").pack(anchor="w")

        card = RoundCard(head, radius=10, fill=CARD, bg=BG, height=px(52))
        card.pack(fill="x", padx=px(16), pady=(0, px(6)))
        tk.Label(card, text=(" 在岗 " if kind == "onduty" else (" 休假中 " if kind == "leave" else " 已离开 ")),
                 bg=color, fg="#FFFFFF", font=_font(FS["small"], "bold")).place(x=px(12), y=px(14))
        if start:
            if kind == "onduty":
                tip = "自 %s 返岗，已 %d 天" % (start.strftime("%Y-%m-%d"), days)
            elif kind == "gone":
                tip = "已离开 %d 天（远超正常轮休）" % days
            else:
                tip = "自 %s 起休假，已 %d 天" % (start.strftime("%Y-%m-%d"), days)
            tk.Label(card, text=tip, bg=CARD, fg=SUB, font=_font(FS["small"]), anchor="w").place(
                x=px(92), y=px(16), width=px(210))
        if kind in ("leave", "gone") and start and (self.today - start).days > self.abnormal_days:
            msg = "离开已达 %d 天，远超正常轮休；可点底部「不再记录」将其从统计中移除" % (self.today - start).days
            try:
                f = tkfont.Font(family=FAMILY, size=max(7, int(round(FS["tiny"] * S))))
                msg = self._wrap_cjk(msg, self.cw - px(36), f)
            except Exception:
                pass
            tk.Label(head, text=msg, bg=BG, fg=SUB, font=_font(FS["tiny"]), anchor="w",
                     justify="left").pack(anchor="w", padx=px(18), pady=(0, px(4)))

        tl_head = tk.Frame(head, bg=BG)
        tl_head.pack(fill="x", padx=px(18), pady=(0, px(2)))
        tl_title = tk.Label(tl_head, text="出行计划", bg=BG, fg=SUB,
                            font=_font(FS["small"]), anchor="w")
        tl_title.pack(side="left")

        # 出行计划列表：行数多时在本区域内滚动，不再被窗口高度截断；滚轮跟手
        sc = ScrollBody(b, px(348), px(160), BG)
        sc.pack(fill="x", padx=px(16), pady=(0, px(2)))

        # 底部固定区：中文名绑定（始终可见，不随列表滚动）
        bar = tk.Frame(b, bg=BG)
        bar.pack(fill="x", side="bottom", pady=(px(4), px(8)), padx=px(16))

        def _fit_list():
            # 默认按全部事件的实际高度撑开窗口，内容全量显示；
            # 只有超过屏幕 82% 高度时才退回列表内滚动。
            try:
                b.update_idletasks()
                head_h = head.winfo_reqheight()
                bar_h = bar.winfo_reqheight()
                bar_block = bar_h + px(4) + px(8)
                sc_pad = px(2)
                content_h = sc.measure_content()
                want_h = max(px(60), content_h)
                sc.set_height(int(want_h))
                w.fit_to(head_h + bar_block + sc_pad + want_h,
                         pad=px(20), fit_w=True)
                b.update_idletasks()
                sc.set_width(max(px(348), w.W - px(32)))
                avail = b.winfo_height() - head_h - bar_block - sc_pad
                # fit_to 可能被屏幕高度截断，按最终可用高度再收一次；
                # 内容装得下时保持原尺寸，不为了填满窗口把行距拉大。
                sc.set_height(int(max(px(60), min(want_h, avail))))
                sc.bind_wheel()
            except Exception:
                pass

        def render_events():
            for ch in list(sc.inner.winfo_children()):
                ch.destroy()
            full = bool(getattr(self, "_timeline_full", False))
            if full:
                evs = self.data.people.get(nm, [])
                lines = [(d, k, d <= self.today) for d, k in evs]
            else:
                before, after = self.data.plan_of(nm, self.today)
                lines = [(d, k, True) for d, k in before] + [(d, k, False) for d, k in after]
            if not lines:
                tk.Label(sc.inner, text="出行表中暂无该员工记录", bg=BG, fg=SUB,
                         font=_font(FS["body"])).pack(anchor="w", pady=px(6))
            cur_kind = "depart" if kind != "onduty" else "arrive"
            inserted = False
            # 完整时间轴：按日期顺序累计相邻事件，到达行显示刚结束的休假天数、
            # 离开行显示刚结束的在岗天数（第一个事件没有上一段，不显示天数）。
            # 口径：到达日算在岗、休假开始日也算在岗，故休假=相隔天数-1、在岗=相隔天数+1
            # （与「上60/休32」制度吻合）。第一个事件没有上一段，不显示天数。
            last_depart = None
            last_arrive = None
            for d, k, is_past in lines:
                if full:
                    if k == "arrive":
                        if last_depart:
                            span = " · 休假%d天" % max(1, (d - last_depart).days - 1)
                        else:
                            span = ""
                        last_arrive = d
                    else:
                        if last_arrive:
                            span = " · 在岗%d天" % ((d - last_arrive).days + 1)
                        else:
                            span = ""
                        last_depart = d
                else:
                    span = ""
                if full and not inserted and d > self.today:
                    tk.Label(sc.inner, text="当前：%s　推算%s（%s）" % (
                        self.today.strftime("%Y-%m-%d"),
                        "在岗" if kind == "onduty" else ("休假中" if kind == "leave" else "已离开"),
                        "根据计划表最后一条记录推算"),
                        bg=BG, fg=ACCENT_C, font=_font(FS["tiny"], "bold"),
                        anchor="w").pack(fill="x", pady=(px(4), px(2)))
                    inserted = True
                row = tk.Frame(sc.inner, bg=BG, height=px(24))
                row.pack(fill="x")
                row.pack_propagate(False)
                strong = (start is not None and d == start and k == cur_kind)
                fg = TEXT if strong else SUB
                fnt = _font(FS["body"], "bold") if strong else _font(FS["body"])
                tk.Label(row, text=d.strftime("%Y-%m-%d"), bg=BG, fg=fg, font=fnt, anchor="w").pack(side="left")
                dot = tk.Canvas(row, width=px(12), height=px(24), bg=BG, highlightthickness=0)
                dot.pack(side="left", padx=(px(6), 0))
                dot.create_oval(px(2), px(9), px(9), px(15),
                                fill=(GREEN if k == "arrive" else ORANGE), outline="")
                desc = (("到达" if k == "arrive" else "离开") + span) if full else (
                    "到达 N'Djamena" if k == "arrive" else "离开 N'Djamena")
                tk.Label(row, text=desc, bg=BG, fg=fg, font=fnt, anchor="w").pack(side="left")
                gap = (d - self.today).days
                tk.Label(row, text=("今天" if gap == 0 else ("%d天后" % gap if gap > 0 else "%d天前" % -gap)),
                         bg=BG, fg=SUB, font=_font(FS["tiny"]), anchor="e").pack(side="right")
                if full:
                    copied = "%s %s %s" % (d.strftime("%Y-%m-%d"), desc, "计划" if gap > 0 else "记录")
                    for wd in (row,):
                        wd.bind("<Button-1>", lambda _e, t=copied: (
                            self.clipboard_clear(), self.clipboard_append(t), self._toast("已复制该事件")))

        def toggle_timeline():
            full = not bool(getattr(self, "_timeline_full", False))
            self._timeline_full = full
            tl_title.config(text="完整时间轴" if full else "出行计划")
            # tl_btn 是自绘 FlatButton（Canvas），没有 Tk 的 -text 选项，
            # 必须走 set_text()；用 config(text=) 会抛 TclError 中断整段回调，
            # 导致 render_events 不执行、看起来「点击没反应」。
            tl_btn.set_text("返回简版" if full else "查看完整时间轴")
            render_events()
            b.after_idle(_fit_list)

        tl_btn = FlatButton(tl_head, "查看完整时间轴", command=toggle_timeline,
                            width=px(104), height=px(20), bg=TINT_PAGER,
                            hover=TINT_PAGER_HOVER, fg=ACCENT_C, radius=px(6),
                            surface=BG, font=_font(FS["tiny"]))
        tl_btn.pack(side="right")
        self._timeline_full = False
        render_events()
        b.after_idle(_fit_list)

        var = tk.StringVar(value=cn or "")
        tk.Entry(bar, textvariable=var, bd=0, highlightthickness=1, highlightcolor=BORDER,
                 bg=CARD, fg=TEXT, font=_font(FS["small"]), relief="flat",
                 insertbackground=ACCENT).pack(side="left", ipady=px(3))
        def bind_cn():
            v = var.get().strip()
            if not v:
                return
            ok = self.book.set_manual(nm, v)
            self._toast(("已绑定：%s = %s" % (nm.title(), v)) if ok else "没绑定成功")
            if ok:
                self.refresh(force=True)
                w.close()
        FlatButton(bar, "不再记录", command=lambda: self.hide_person(nm),
                   width=px(84), height=px(26), bg="#EEF1F6", hover=RED, fg="#9AA4B2",
                   radius=px(8), surface=BG, font=_font(FS["small"])).pack(side="right", padx=px(6))
        FlatButton(bar, "绑定中文名", command=bind_cn, width=px(88), height=px(26),
                   bg=ACCENT, hover=ACCENT_D, radius=px(8), surface=BG,
                   font=_font(FS["small"])).pack(side="right")
    # ------------------------------------------------ 最小化
    def minimize(self):
        home = (self.winfo_x(), self.winfo_y())     # 先记位置，withdraw 后就取不到了
        self.withdraw()
        if not (self.mini and self.mini.winfo_exists()):
            self.mini = MiniBar(self, home=home)

    def _wrap_cjk(self, text, max_w, f):
        """按像素宽度换行：中文没有空格，Tk 默认只在空格处断行会导致长句被截断，
        这里用字体度量逐字符测量，保证任意中英文混排都能正确折行。"""
        out = []
        for para in text.split("\n"):
            if not para:
                out.append("")
                continue
            cur = ""
            for ch in para:
                if f.measure(cur + ch) <= max_w:
                    cur += ch
                else:
                    out.append(cur)
                    cur = ch
            out.append(cur)
        return "\n".join(out)

    def _toast(self, text):
        """轻提示：文字自动换行，高度跟着内容走。"""
        w = tk.Toplevel(self)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        try:
            w.attributes("-transparentcolor", MASK)
            bgt = MASK
            w.trans_ok = True
        except Exception:
            bgt = "#1B1F24"
            w.trans_ok = False
        w.configure(bg=bgt)
        PW = px(320)
        max_w = PW - px(28)
        try:
            f = tkfont.Font(family=FAMILY, size=max(7, int(round(FS["small"] * S))), weight="normal")
            text = self._wrap_cjk(text, max_w, f)
        except Exception:
            pass
        x = self.winfo_x()
        y = min(self.winfo_y() + self.winfo_height() + px(8), self.winfo_screenheight() - px(200))
        w.geometry("%dx%d+%d+%d" % (PW, px(70), x, y))
        cv = tk.Canvas(w, bg=bgt, highlightthickness=0, bd=0)
        cv.pack(fill="both", expand=True)
        # 先量文字：canvas 的 create_text 给 width 就会自动换行
        item = cv.create_text(px(14), px(12), text=text, anchor="nw", fill="#FFFFFF",
                              width=PW - px(28), font=_font(FS["small"]), justify="left")
        w.update_idletasks()
        bb = cv.bbox(item)
        th = int((bb[3] - bb[1]) + px(26)) if bb else px(60)
        th = max(px(58), min(th, max(px(58), self.winfo_screenheight() - y - px(12))))
        w.geometry("%dx%d+%d+%d" % (PW, th, x, y))
        cv.config(width=PW, height=th)
        cv.delete("all")
        cv.create_polygon(round_polygon(0, 0, PW - 1, th - 1, px(12)),
                          fill="#1B1F24", outline="")
        cv.create_text(px(14), th // 2, text=text, anchor="w", fill="#FFFFFF",
                       width=PW - px(28), font=_font(FS["small"]), justify="left")
        w.after(3600, w.destroy)
        pop_in(w, level=1.0, dy=10, steps=5, interval=14)

    def _tick(self):
        try:
            if dt.date.today() != self.today:
                self.refresh(force=True)
            else:
                self.refresh()
        except Exception:
            pass
        self.after(120000, self._tick)


# ======================== 界面业务窗口 · 胶囊 ========================
class MiniBar(tk.Toplevel):
    """最小化后的悬浮小胶囊：今天到/休人数，点一下恢复。
    苹果风：圆角白面板 + 柔和投影；拖动时边框出现「液态流动」高亮（仅拖动那几秒跑，松手即停）。"""

    H = px(52) + 2 * SHADOW   # 含投影边距；宽度按胶囊栏数动态计算

    def __init__(self, pet, home=None):
        tk.Toplevel.__init__(self, pet)
        self.pet = pet
        # 胶囊要显示的模块，按页面排版顺序（module_order）从左到右；
        # capsule_on 为空时沿用旧行为：只显示排在第一位的大模块。
        self.keys = self._capsule_keys()
        self.W = px(126) * len(self.keys) + 2 * SHADOW
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        trans = False
        try:
            self.attributes("-transparentcolor", MASK)
            trans = True
        except Exception:
            pass
        self.trans_ok = trans              # 必须挂到实例上，set_win_alpha 要用
        self.bgt = MASK if trans else BG
        self.configure(bg=self.bgt)
        self.M = SHADOW
        self._drag = None
        self._dragging = False
        self._flow = 0
        self._bubble = None
        self._shaking = False
        x = pet.cfg.get("mini_x")
        y = pet.cfg.get("mini_y")
        if x is None or y is None:
            base = home if (home and home[0] > 0) else (pet.winfo_screenwidth() - self.W - px(30), 200)
            x, y = base[0] + (pet.W - self.W) // 2, base[1]
        sw, sh = pet.winfo_screenwidth(), pet.winfo_screenheight()
        x = clamp(x, 0, max(0, sw - self.W))
        y = clamp(y, 0, max(0, sh - self.H - 8))
        self.geometry("%dx%d+%d+%d" % (self.W, self.H, x, y))
        self._x, self._y = x, y
        # 同上：胶囊也不加系统投影，方形投影和圆角胶囊对不上
        # 圆角裁切也要等映射后才生效（SetWindowRgn 在尚未映射的窗口上不生效）
        self.after(45, lambda: round_window(_top_hwnd(self), self.W, self.H, px(15)))
        self.cv = tk.Canvas(self, bg=self.bgt, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)
        self._paint()
        bind_repaint_on_resize(self.cv, self._paint)   # 只在尺寸变化时重绘（拖动不卡）
        self.cv.bind("<Button-1>", self._press)
        self.cv.bind("<B1-Motion>", self._move)
        self.cv.bind("<ButtonRelease-1>", self._release)
        self.cv.bind("<Button-3>", self._menu)
        # v6：出行栏悬停摘要（鼠标移到别的模块栏时自动清空，不打扰）
        self._travel_tip = Tooltip(self.cv, "", delay=350)
        self.cv.bind("<Motion>", self._motion_tip, add="+")
        pop_in(self, level=alpha_level(self.pet))
        self.after(60000, self._tick)
        self.after(1000, self._sec_tick)

    def _sec_tick(self):
        """倒计时作为大模块时每秒重绘胶囊，让秒数真的在跳。"""
        try:
            if "alarm" in self._capsule_keys():
                self._paint()
        except Exception:
            pass
        try:
            self.after(1000, self._sec_tick)
        except Exception:
            pass

    def _paint(self):
        w, h = self.W, self.H
        M = self.M
        r = px(15)
        # 胶囊始终裁成圆角矩形（消除方角）；毛玻璃开启时面板透明，Acrylic 模糊透出来。
        # 拖动流动动画每帧都会重绘画布，但窗口区域没变时不必反复 SetWindowRgn。
        rgn_key = (w, h, r)
        if getattr(self, "_rgn_key", None) != rgn_key:
            try:
                round_window(_top_hwnd(self), w, h, r)
                self._rgn_key = rgn_key
            except Exception:
                pass
        self.cv.delete("all")
        keys = self._capsule_keys()
        # 单栏沿用旧外观（便签栏用便签颜色）；多栏统一白底，栏间用细分隔线
        panel = self._panel_color(keys[0]) if len(keys) == 1 else BG
        # 面板圆角必须与 round_window 裁的窗口区域严丝合缝：区域是 (0,0,w,h) 半径 r，
        # 面板若画在 (M,M,w-M,h-M) 就会在弧线边缘露出 MASK 缝，深色背景下就是四角
        # 那些离散的像素残影。这里让面板比窗口区域外扩 1px、半径 +1，最终外形由
        # 窗口区域裁切决定；不 smooth（样条会内收留毛边）。内容仍按 M 内边距排版。
        self.cv.create_polygon(round_polygon(-1, -1, w + 1, h + 1, r + 1),
                               fill=panel, outline="")
        # 拖动时：主题色边框「液态流动」（dash 相位随时间移动）；平时无边框
        if self._dragging:
            pts = round_polygon(M + 2, M + 2, w - M - 2, h - M - 2, r - 2)
            self.cv.create_line(*pts, *pts[:2], smooth=True, fill=ACCENT_C,
                               width=px(2), dash=(px(14), px(9)), dashoffset=self._flow)
        n = len(keys)
        col_w = px(126)
        for i, kind in enumerate(keys):
            x0 = M + i * col_w
            x1 = x0 + col_w
            if i:   # 栏间分隔线
                self.cv.create_line(x0, M + px(9), x0, h - M - px(9),
                                    fill=_mix(BG, SUB, 0.55), width=1)
            # 多栏时便签栏保持白色（与其余栏一致）；单栏时才用便签颜色铺底
            if kind == "memo":
                self._paint_memo(x0, x1, h)
            elif kind == "alarm":
                self._paint_alarm(x0, x1, h)
            else:
                self._paint_travel(x0, x1, h)
        set_win_alpha(self, 1.0, alpha_level(self.pet))   # 防止颜色键被 Tk 覆盖后四角发黑

    def _capsule_keys(self):
        """胶囊要显示的模块：按主页面排版顺序取 capsule_on 里激活的项；
        capsule_on 为空时沿用旧行为——只显示排第一位的大模块。"""
        order = [k for k in (self.pet.cfg.get("module_order") or [])
                 if k in self.pet.MODULE_NAMES]
        on = [k for k in (self.pet.cfg.get("capsule_on") or [])
              if k in self.pet.MODULE_NAMES]
        keys = [k for k in order if k in on]
        return keys or (order[:1] if order else ["travel"])

    def _style(self):
        """兼容旧调用：胶囊的首个模块样式。"""
        return self._capsule_keys()[0]

    def _panel_color(self, kind):
        if kind == "memo":
            notes = self.pet.cfg.get("notes") or []
            return (notes[0].get("color") if notes else None) or self.pet.NOTE_COLORS[0]
        return BG

    def _travel_alerts(self):
        """返回 (未查看异常数, 最近变更数)，均受配置开关控制。"""
        try:
            cfg = self.pet.cfg
            diags = getattr(self.pet, "diagnostics", []) or []
            # 信息级（久离/数据过期）不进胶囊徽标，避免长期挂红点
            na = sum(1 for d in diags if d.get("level") in ("high", "medium", "low"))
            if na and getattr(self.pet, "_anomaly_reviewed", False):
                na = 0
            if not cfg.get("capsule_show_data_alerts", True):
                na = 0
            nd = self.pet._diff_count() if cfg.get("capsule_show_plan_changes", True) else 0
            return na, nd
        except Exception:
            return 0, 0

    def _travel_stale(self):
        """出行数据是否疑似未更新：只认 V04 里「超过阈值未更新」那条。

        V04 也可能来自「表格日期晚于今天」，那种不是过期，不挂黄点。
        """
        for d in (getattr(self.pet, "diagnostics", []) or []):
            if d.get("code") == "V04" and "未更新" in (d.get("desc") or ""):
                return True
        return False

    def _travel_state(self):
        """胶囊数据状态：读不到数据 > 数据过期 > 正常（只显示一个点）。"""
        if getattr(self.pet, "_no_data", False):
            return "no_data"
        return "stale" if self._travel_stale() else "ok"

    def _travel_summary(self):
        d = self.pet.today
        dep, arr = self.pet.data.events_on(d)
        meta = getattr(self.pet.data, "source_meta", {}) or {}
        ts = meta.get("loaded_at")
        when = dt.datetime.fromtimestamp(ts).strftime("%m-%d %H:%M") if ts else "—"
        na, nd = self._travel_alerts()
        s = "今日到达%d人 / 离开%d人\n最近更新：%s" % (len(arr), len(dep), when)
        state = self._travel_state()
        if state == "no_data":
            s += "\n读不到数据"
        elif state == "stale":
            s += "\n数据疑似未更新"
        if na:
            s += "\n数据异常：%d项未查看" % na
        if nd:
            s += "\n计划变更：%d项" % nd
        return s

    def _motion_tip(self, ev):
        tip = getattr(self, "_travel_tip", None)
        if tip is None:
            return
        keys = self._capsule_keys()
        if "travel" not in keys:
            tip.text = ""
            return
        i = keys.index("travel")
        x0 = self.M + i * px(126)
        tip.text = self._travel_summary() if x0 <= ev.x <= x0 + px(126) else ""

    def _paint_travel(self, x0, x1, h):
        d = self.pet.today
        dep, arr = self.pet.data.events_on(d)
        cx = (x0 + x1) // 2
        # 数据状态小点：正常不显示；读不到数据挂红点，数据疑似未更新挂黄点（只显示一个）。
        state = self._travel_state()
        dot_color = {"no_data": RED, "stale": ORANGE}.get(state)
        if dot_color:
            self.cv.create_oval(x0 + px(8), px(11), x0 + px(13), px(16),
                                fill=dot_color, outline="")
        self.cv.create_text(cx, px(14), text=fmt_date_cn(d),
                            fill=SUB, font=_font(FS["small"]))
        self.cv.create_text(cx - px(28), px(34), text="到%d" % len(arr),
                            fill=GREEN, font=_font(FS["head"], "bold"))
        self.cv.create_text(cx + px(26), px(34), text="离%d" % len(dep),
                            fill=ORANGE, font=_font(FS["head"], "bold"))
        # 角标按用户口径全部去掉：异常 !N、变更 ΔN/Δ9+ 都不画。
        # 变更项数仍保留在悬浮说明和右键「查看最近变更」入口里。

    def _paint_memo(self, x0, x1, h):
        """便签胶囊：第一行「今日待办」，第二行「待办文字等N项」，放不下就「N项」。"""
        today = dt.date.today().strftime("%Y-%m-%d")
        notes = self.pet.cfg.get("notes") or []
        due = [n for n in notes
               if self.pet._note_due_today(n, today)
               or self.pet._note_overdue(n, today)]
        cx = (x0 + x1) // 2
        self.cv.create_text(cx, px(14), text="今日待办",
                            fill=SUB, font=_font(FS["small"]))
        n = len(due)
        if n == 0:
            sub, color = "无待办", SUB
        else:
            fsz = _font(FS["head"], "bold")
            f = tkfont.Font(family=fsz[0], size=fsz[1], weight=fsz[2])
            avail = x1 - x0 - px(10)
            first = " ".join(str((due[0].get("text") or "")).split())
            cand = "%s等%d项" % (first, n)
            # 放不下就只写项数，不做省略号截断——截断后的文字反而看不懂
            sub = cand if f.measure(cand) <= avail else ("%d项" % n)
            color = ACCENT_C
        self.cv.create_text(cx, px(34), text=sub,
                            fill=color, font=_font(FS["head"], "bold"))

    def _paint_alarm(self, x0, x1, h):
        """倒计时胶囊：最快到点那条的内容 + 秒数一秒一秒减。"""
        cds = [c for c in (self.pet.cfg.get("countdowns") or []) if not c.get("fired")]
        cds = [c for c in cds if self.pet._countdown_left(c) > 0]
        cds.sort(key=lambda c: self.pet._countdown_left(c))
        cx = (x0 + x1) // 2
        if cds:
            nxt = cds[0]
            left = self.pet._countdown_left(nxt)
            line = " ".join(str(nxt.get("text") or "").split())[:10] or "倒计时"
            self.cv.create_text(cx, px(14), text=line,
                                fill=TEXT, font=_font(FS["small"]))
            # 胶囊只显示剩余分秒：目标 HH:MM 留给列表/详情，胶囊空间小不堆时间
            self.cv.create_text(cx, px(36), text=self.pet._fmt_left(left),
                                fill=ACCENT_C, font=_font(FS["head"], "bold"))
        else:
            self.cv.create_text(cx, px(14), text="倒计时",
                                fill=SUB, font=_font(FS["small"]))
            self.cv.create_text(cx, px(36), text="点开新建",
                                fill=SUB, font=_font(FS["small"]))

    def notify(self, msg, kind="alarm"):
        """弹提醒气泡：胶囊间歇轻抖，气泡文字保持静止，直到点「已阅」。"""
        if getattr(self, "_bubble", None) and self._bubble.winfo_exists():
            try:
                self._bubble.destroy()
            except Exception:
                pass
        self._bubble = ReminderBubble(self, msg, kind)
        self._start_shake()

    def _start_shake(self):
        if getattr(self, "_shaking", False):
            return
        self._shaking = True
        self._base = (self.winfo_x(), self.winfo_y())
        self._shake_n = 0
        self._shake_step()

    def _shake_step(self):
        """短促轻抖 + 间歇停稳：胶囊保持提醒感，气泡文字不跟着晃，方便读。"""
        if not getattr(self, "_shaking", False) or not self.winfo_exists():
            return
        # 每 24 帧里前 8 帧抖（约 0.56 秒），后 16 帧停稳（约 1.1 秒）
        offsets = (0, -4, 0, 4, 0, -3, 0, 3)
        idx = self._shake_n % 24
        off = offsets[idx] if idx < len(offsets) else 0
        self._shake_n += 1
        bx, by = self._base
        try:
            self.geometry("%dx%d+%d+%d" % (self.W, self.H, bx + off, by))
            set_win_alpha(self, 1.0, alpha_level(self.pet))  # 抖动改几何后补回颜色键
        except Exception:
            pass
        # 气泡停在原位：抖动时文字不会被来回拖着走；箭头仍贴着胶囊，
        # 4px 内的错位看不出来，但提醒文字始终静止可读。
        self.after(70, self._shake_step)

    def _stop_shake(self):
        self._shaking = False
        bx, by = getattr(self, "_base", (self.winfo_x(), self.winfo_y()))
        try:
            self.geometry("%dx%d+%d+%d" % (self.W, self.H, bx, by))
            set_win_alpha(self, 1.0, alpha_level(self.pet))  # 改几何后补回颜色键
        except Exception:
            pass
        self._x, self._y = bx, by
        bub = getattr(self, "_bubble", None)
        if bub and bub.winfo_exists():
            try:
                bub.geometry("%dx%d+%d+%d" % (bub.W, bub.H, bub._x, bub._y))
                set_win_alpha(bub, 1.0, alpha_level(self.pet))  # 改几何会冲掉颜色键，立刻补回
            except Exception:
                pass
        self._bubble = None

    def _flow_anim(self):
        """拖动时持续重绘流动边框；松手后 self._dragging 置 False，循环自然停止。"""
        if not self._dragging:
            return
        self._flow = (self._flow + 1) % 1000
        self._paint()
        self.after(24, self._flow_anim)   # 约 40fps；圆角区域已缓存，重绘很轻

    def _press(self, event):
        if getattr(self, "_shaking", False):   # 提醒中：先点气泡「已阅」，不跟着拖
            return "break"
        self._drag = (event.x_root, event.y_root, self.winfo_x(), self.winfo_y(), 0)
        self._dragging = True
        self._flow_anim()

    def _move(self, event):
        if not self._drag:
            return
        x0, y0, wx, wy, moved = self._drag
        nx = wx + (event.x_root - x0)
        ny = wy + (event.y_root - y0)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        nx = max(-self.W + px(50), min(sw - px(50), nx))
        ny = max(0, min(sh - px(30), ny))
        self.geometry("%dx%d+%d+%d" % (self.W, self.H, nx, ny))
        self._x, self._y = nx, ny
        self._drag = (x0, y0, wx, wy, moved + abs(event.x_root - x0) + abs(event.y_root - y0))

    def _release(self, event):
        if self._drag:
            moved = self._drag[4]
            self.pet.cfg["mini_x"] = self.winfo_x()
            self.pet.cfg["mini_y"] = self.winfo_y()
            self.pet.save_cfg()
            self._drag = None
            self._dragging = False
            self._paint()                 # 停掉流动边框，回到静态苹果风
            if moved < 6:
                self.restore()

    def _pet_popup(self, fn):
        """先恢复主窗口，再在空闲时开弹窗；避免隐藏状态下创建不可见弹窗。"""
        pet = self.pet
        self.restore()
        try:
            pet.after_idle(fn)
        except Exception:
            pass

    def _quick_refresh(self):
        try:
            self.pet.refresh(force=True)
        except Exception as e:
            _log("mini refresh failed: %s" % e)

    def _menu(self, event):
        m = tk.Menu(self, tearoff=0, font=_font(FS["small"]), bg=BG, fg=TEXT,
                    activebackground="#EEF2FF", activeforeground=TEXT)
        m.add_command(label="查看数据异常", command=lambda: self._pet_popup(self.pet._show_anomalies))
        m.add_command(label="查看最近变更", command=lambda: self._pet_popup(self.pet._show_latest_diff))
        m.add_command(label="立即刷新", command=self._quick_refresh)
        m.add_separator()
        m.add_command(label="展开窗口", command=self.restore)
        m.add_separator()
        m.add_command(label="退出", command=self.pet.destroy)
        try:
            m.tk_popup(event.x_root, event.y_root)
        finally:
            m.grab_release()

    def restore(self):
        self.pet.mini = None
        self.destroy()
        self.pet.deiconify()
        pop_in(self.pet, level=alpha_level(self.pet))

    def _tick(self):
        try:
            # 跨天时主动让主窗口重新取一次日期：主窗口被收起（withdraw）时
            # 它自己的 tick 可能还没到点，胶囊这里先兜一下，保证日期会翻页
            if dt.date.today() != self.pet.today:
                self.pet.refresh(force=True)
            self._paint()
        except Exception:
            pass
        # 续接必须放在 try 外面：以前写在 try 里，_paint 一抛异常就 return，
        # 定时器直接断掉，胶囊日期就再也不会更新了
        try:
            self.after(60000, self._tick)
        except Exception:
            pass


class ReminderBubble(tk.Toplevel):
    """从胶囊弹出的提醒气泡：写着提醒词，带「已阅」按钮。"""

    _is_popup = True      # 纳入主窗口拖拽/缩放体系
    W, H = px(236), px(112)

    def __init__(self, mini, msg, kind="alarm"):
        tk.Toplevel.__init__(self, mini)
        self.mini = mini
        self.kind = kind
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        trans = False
        try:
            self.attributes("-transparentcolor", MASK)
            trans = True
        except Exception:
            pass
        # 必须挂到实例上：set_win_alpha 靠它决定是否给分层窗口带 LWA_COLORKEY。
        # 漏掉这行会让 Tk 设好的透明色键被 set_win_alpha 的 LWA_ALPHA 覆盖，
        # 那圈近黑 MASK 遮罩就露出来变成大黑边。
        self.trans_ok = trans
        self.bgt = MASK if trans else BG
        self.configure(bg=self.bgt)
        self.M = SHADOW
        # 提醒文字按真实宽度折行、气泡高度随行数伸缩；_wrap_cjk 返回的是
        # 换行后的「字符串」，不是行列表——当成列表切片会把一句话拆成一行一个字
        text = str(msg or "时间到了")
        fsz = _font(FS["small"])
        f = tkfont.Font(family=fsz[0], size=fsz[1], weight=fsz[2])
        all_lines = mini.pet._wrap_cjk(text, px(236) - px(32), f).split("\n")
        lines = all_lines[:3]
        if len(all_lines) > 3:
            lines[-1] = lines[-1][:-1] + "…"
        self._lines = lines
        self.W = px(236)
        self.H = px(76) + len(lines) * px(18)
        sz = (mini.pet.cfg.get("popup_sizes") or {}).get(self.__class__.__name__)
        if sz and len(sz) == 2:
            self.W, self.H = int(sz[0]), int(sz[1])
        # 位置要读胶囊的意图坐标 _x/_y：提醒触发时胶囊可能还没映射完，
        # winfo_x/y() 会拿到 0，气泡就跑到屏幕左上角
        mx, my = getattr(mini, "_x", None), getattr(mini, "_y", None)
        if mx is None or my is None:
            mx, my = mini.winfo_x(), mini.winfo_y()
        sw, sh = mini.winfo_screenwidth(), mini.winfo_screenheight()
        x = clamp(mx + (mini.W - self.W) // 2, 4, max(4, sw - self.W - 4))
        if my - self.H - px(12) >= 4:
            y = my - self.H - px(12)
            self._arrow_bottom = True
        else:
            y = my + mini.H + px(12)
            self._arrow_bottom = False
        y = clamp(y, 4, max(4, sh - self.H - 8))
        self.geometry("%dx%d+%d+%d" % (self.W, self.H, x, y))
        self._x, self._y = x, y
        self.cv = tk.Canvas(self, bg=self.bgt, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)
        self._content()
        set_win_alpha(self, 1.0, alpha_level(mini.pet))
        pop_in(self, level=alpha_level(mini.pet))

    def _content(self):
        """重绘气泡全部内容：拖拽改尺寸后文字与按钮重新居中。"""
        self.cv.delete("all")
        self._paint()
        top = self.M + (0 if self._arrow_bottom else px(10))
        bottom = self.H - self.M - (px(10) if self._arrow_bottom else 0)
        title = "便签提醒" if self.kind == "memo" else "待办提醒"
        self.cv.create_text(self.W // 2, top + px(20), text=title,
                            fill="#FFFFFF", font=_font(FS["head"], "bold"))
        # 已经按像素折好行，create_text 不再传 width（传 width 会按字符数二次折行）
        self.cv.create_text(self.W // 2, top + px(46), text="\n".join(self._lines),
                            fill="#FFFFFF", font=_font(FS["small"]),
                            justify="center")
        btn = FlatButton(self.cv, "已阅", command=self.ack, width=px(80), height=px(24),
                         bg=_mix(ACCENT_C, "#FFFFFF", 0.3),
                         hover=_mix(ACCENT_C, "#FFFFFF", 0.42),
                         radius=px(8), fg="#FFFFFF", surface=ACCENT_C,
                         font=_font(FS["small"]))
        self.cv.create_window(self.W // 2, bottom - px(18), window=btn)

    def _paint(self):
        M, W, H = self.M, self.W, self.H
        top = M + (0 if self._arrow_bottom else px(10))
        bottom = H - M - (px(10) if self._arrow_bottom else 0)
        pts = round_polygon(M + 1, top + 1, W - M - 2, bottom - 1, px(13))
        self.cv.create_polygon(pts, fill=ACCENT_C, outline="", smooth=1)
        if self._arrow_bottom:
            self.cv.create_polygon(W // 2 - px(10), bottom - px(2),
                                   W // 2 + px(10), bottom - px(2),
                                   W // 2, H - M - px(1), fill=ACCENT_C)
        else:
            self.cv.create_polygon(W // 2 - px(10), top + px(2),
                                   W // 2 + px(10), top + px(2),
                                   W // 2, M + px(1), fill=ACCENT_C)

    def ack(self):
        try:
            self.mini._stop_shake()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass


def fmt_date_cn(d):
    return "%d月%d日 周%s" % (d.month, d.day, WEEK_CN[d.weekday()])


# ============================================================ 从 Outlook 公用文件夹取最新出行表
OUTLOOK_NOT_RUNNING = "Outlook 没有运行，已跳过自动取表（打开 Outlook 后再点刷新即可）"


def prune_old_travel(folder, keep_path):
    """新表到手后，把同一目录里更旧的出行表移到 归档/ 子目录（不删除）。

    只处理 TRAVELLING INFORMATION*.xlsx；只处理"文件名日期确实更旧"的那些，
    日期认不出来的一律留着（保守）。归档到子目录后，旧表既不干扰自动识别，
    又保留了历史行程资料；移不动（比如 Excel 正开着）就跳过，不报错。
    返回被归档的文件名列表。
    """
    archived = []
    try:
        keep = os.path.abspath(keep_path)
        keep_d = TravelData._date_from_filename(keep_path)
        dest_dir = os.path.join(folder, "归档")
        for fn in os.listdir(folder):
            low = fn.lower()
            if not low.startswith("travelling information"):
                continue
            if not low.endswith((".xlsx", ".xlsm")):
                continue
            full = os.path.abspath(os.path.join(folder, fn))
            if full == keep:
                continue
            d = TravelData._date_from_filename(fn)
            if not (keep_d and d):        # 日期认不出来就不动，避免误处理
                continue
            if d >= keep_d:               # 只处理更旧的
                continue
            try:
                if not os.path.isdir(dest_dir):
                    os.makedirs(dest_dir, exist_ok=True)
                target = os.path.join(dest_dir, fn)
                if os.path.exists(target):
                    continue              # 已归档过，跳过
                os.replace(full, target)  # 原子移动；失败则原文件保持不动
                archived.append(fn)
            except Exception:
                pass
    except Exception:
        pass
    return archived


def outlook_fetch(dest_dir, cfg=None):
    """从 Exchange 公用文件夹取最新一份出行表附件，保存到 dest_dir。

    只读承诺（很重要）：
      · 不修改 / 移动 / 删除任何邮件或文件夹，不标已读，不改任何属性
      · 不读取发件人、收件人地址（避开 Outlook 安全提示框）
      · 唯一的"写"是 att.SaveAsFile 把附件存到我们自己的目录，
        这一步只是从 Outlook 读出来，不会改动 Outlook 里的内容
    返回 (本地文件路径 or None, 说明文字)。任何一步失败都静默返回 None。
    """
    cfg = cfg or {}
    if not cfg.get("outlook_fetch", True):
        return None, "配置里已关闭 Outlook 取表"
    try:
        import win32com.client as win32
        import pythoncom
    except ImportError:
        return None, "未安装 pywin32"
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        # 只连接"已经在运行"的 Outlook；没运行就跳过，绝不主动启动它
        try:
            outlook = win32.GetActiveObject("Outlook.Application")
        except Exception:
            return None, OUTLOOK_NOT_RUNNING
        try:
            ns = outlook.GetNamespace("MAPI")
            folder = ns.GetDefaultFolder(18)        # 18 = 所有的公用文件夹
            for name in str(cfg.get("outlook_folder") or "Administration").split(">"):
                name = name.strip()
                if name and name != folder.Name:
                    folder = folder.Folders(name)
        except Exception as e:
            return None, "定位公用文件夹失败：%s" % e

        try:
            items = folder.Items
            items.Sort("[ReceivedTime]", True)      # 最新的排前面
        except Exception as e:
            return None, "读取邮件列表失败：%s" % e

        chosen = None
        try:
            for idx, mail in enumerate(items):
                if idx >= 40:                       # 只看最近 40 封，够了也快
                    break
                try:
                    atts = mail.Attachments
                    cnt = atts.Count
                except Exception:
                    continue
                for k in range(1, cnt + 1):
                    try:
                        att = atts.Item(k)
                        fn = att.FileName or ""
                    except Exception:
                        continue
                    low = fn.lower()
                    if "travelling" in low and low.endswith((".xlsx", ".xlsm")):
                        chosen = (mail, att, fn)
                        break
                if chosen:
                    break
        except Exception as e:
            return None, "扫描邮件失败：%s" % e

        if not chosen:
            return None, "公用文件夹里没找到出行表附件"

        mail, att, fn = chosen
        dest = os.path.join(dest_dir, fn)

        # 这一封邮件的"身份证"：文件名 + 附件大小 + 收件时间（墙上时间）
        # 用它判断是否已经取过，完全不受时区影响（见下面注释）
        try:
            key = "%s|%s|%s" % (fn, att.Size,
                                mail.ReceivedTime.strftime("%Y-%m-%d %H:%M:%S"))
        except Exception:
            key = None
        # 兜底用的时间：按"本地墙上时间"理解邮件时间。
        # 不能用 ReceivedTime.timestamp()——Outlook 给的时间带的是它自己的时区标记
        # （实测比本机时间晚 1 小时），那样比较永远不成立，会每次都重复下载。
        try:
            mail_ts = time.mktime(mail.ReceivedTime.timetuple())
        except Exception:
            mail_ts = None

        if os.path.exists(dest):
            if key and cfg.get("outlook_last") == key:
                old = prune_old_travel(dest_dir, dest)
                return None, ("本地已是最新：%s" % fn) + ("，已归档旧表 %d 份" % len(old) if old else "")
            if mail_ts and os.path.getmtime(dest) >= mail_ts:
                old = prune_old_travel(dest_dir, dest)
                return None, ("本地已是最新：%s" % fn) + ("，已归档旧表 %d 份" % len(old) if old else "")
        try:
            att.SaveAsFile(dest)                    # 只读邮件 -> 写到我们自己的目录
        except Exception as e:
            return None, "保存附件失败：%s" % e
        if key:
            cfg["outlook_last"] = key               # 记住这封，下次就不用再下
        old = prune_old_travel(dest_dir, dest)      # 新表到手，旧表就可以删了
        msg = "已从 Outlook 取到：%s" % fn
        if old:
            msg += "，已归档旧表 %d 份" % len(old)
        return dest, msg
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ============================================================ 命令行
def cli():
    bootstrap_data()
    path = TravelData.find_file(BASE_DIR)
    if not path:
        print("未找到出行计划表：%s" % BASE_DIR)
        return 1
    d = TravelData()
    if not d.load(path, NameBook(NAMES_JSON)):
        print("读取失败：%s" % d.error)
        return 1
    today = dt.date.today()
    print("数据源：%s" % os.path.basename(path))
    print("识别到 %d 人，%d 条出行记录" % (len(d.people), sum(len(v) for v in d.people.values())))
    for label, day in (("今天", today), ("明天", today + dt.timedelta(days=1)),
                       ("后天", today + dt.timedelta(days=2))):
        dep, arr = d.events_on(day)
        print("\n【%s %s 周%s】" % (label, day, WEEK_CN[day.weekday()]))
        print("  到达(%d)：%s" % (len(arr), "、".join(arr) or "—"))
        print("  离开(%d)：%s" % (len(dep), "、".join(dep) or "—"))
    return 0


if __name__ == "__main__":
    bootstrap_data()
    load_extra_pinyin()
    if "--cli" in sys.argv:
        sys.exit(cli())
    if "--fetch" in sys.argv:                 # 只从 Outlook 取一次表，不开窗口（调试用）
        p, msg = outlook_fetch(CODE_DIR)
        print("[fetch] %s | %s" % (msg, p or ""))
        sys.exit(0 if p else 1)
    try:
        app = Pet()
        app.after(500, lambda: app.after(120000, app._tick))
        if "--smoke" in sys.argv:
            app.after(1000, app.destroy)
        app.mainloop()
    except Exception:
        import traceback
        traceback.print_exc()
