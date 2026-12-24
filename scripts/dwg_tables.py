# -*- coding: utf-8 -*-

"""
从 DWG/DXF 图纸中识别并重建燃气工程的「材料表」。

适用图纸特征（详见 references/layout.md）：
  * 表头一行含「序号 / 物 料 描 述 / 单位 / 数量」（还可有 标准号、备注 列）
  * 材料表由独立 TEXT/MTEXT 文字加表格线构成（非 AutoCAD TABLE 对象）
  * 一张 DWG 可含多个材料表：多页「工艺设备材料表」，或另有一张「竣工图」材料表
  * 表格可能自上而下排，也可能自下而上排；可能分上下两段续表共用一个表头

核心算法：
  1. 以表头文字的 x 坐标作为列锚点，相邻锚点中点作为列边界
  2. 以「序号」列中连续数字作为行锚点，相邻序号 y 坐标的中点作为行边界
     —— 与排版方向无关，且能自动把跨两行的物料描述合并成 "主描述\\n续行"
  3. 序号从 1 重新开始时自动切分为新段（续表 / 新页），按出现顺序拼接

实体来源（按优先级）：
  * Windows COM：浩辰CAD / GstarCAD / AutoCAD / 中望CAD，读 TEXT/MTEXT
  * 缓存 JSON：inspect --cache 保存一次，之后 --from-json 可离线反复解析
  * DXF：安装 ezdxf 后可直接传 .dxf（可选依赖）

CLI：
  python dwg_tables.py inspect <drawing> [--cache entities.json] [--from-json entities.json]
  python dwg_tables.py extract <drawing> [--stage auto|竣工图|施工图] [--tables 1,2]
                       [--cache entities.json] [--from-json entities.json] [--out rows.json]
"""

from __future__ import annotations

__author__ = "lonyii"
__email__ = "lonyii@qq.com"

import argparse
import codecs
import json
import os
import re
import shutil
import sys
import time

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding=sys.stdout.encoding or "utf-8",
                               errors="replace")
    except Exception:                          # noqa: BLE001
        pass

HEADER_KEYS = ("序号", "物料描述", "名称及规格", "名称", "规格", "单位", "数量",
               "标准号现行", "备注")
REQUIRED_HEADERS = ("序号", "物料描述", "单位", "数量")
# 2026 年新图框：表头为「序号 / 标准号或图号 / 名称 / 规格 / 单位 / 数量」，
# 另有一行「材料 / 质量(kg)」；物料描述拆成「名称 + 规格 + 材料」三列。
NEW_LAYOUT_HEADERS = ("序号", "名称", "单位", "数量")
# 2025 年起另一版图框：表头为「序号 / 标准号或图号 / 名称及规格 /
# （或性能等级）/ 单位 / 数量 / 单总 / 备注」，名称与规格合并成一列，
# 另有一行「材料 / 质量(kg)」。物料描述只取「名称及规格」这一列。
MERGED_LAYOUT_HEADERS = ("序号", "名称及规格", "单位", "数量")
# 参考图框「序号→单位」两个表头锚点的间距（图形单位）。
# 不同设计院/不同比例出图会整体缩放，所有固定偏移与容差都按此比例换算，
# 这样同一套算法可同时处理 1:1 图框与 1:2 缩放图框（实测 NC25D007 / ID24E107）。
REF_SEQ_UNIT = 10126.0
CAD_PROGIDS = (
    "GStarCAD.Application",
    "Gcad.Application",
    "AutoCAD.Application",
    "ZWCAD.Application",
)


# --------------------------------------------------------------------------- #
# 文本清洗
# --------------------------------------------------------------------------- #
def clean_text(raw: str) -> str:
    """清理 CAD 文字里的格式码与转义，保留物料描述本身。"""
    if raw is None:
        return ""
    s = str(raw)
    for a, b in (("%%D", "°"), ("%%d", "°"), ("%%C", "φ"), ("%%c", "φ"),
                 ("%%P", "±"), ("%%p", "±")):
        s = s.replace(a, b)
    s = re.sub(r"\\[Pp]", "\n", s)                 # MText 换行
    s = re.sub(r"\{\\[^;{}]*;", "", s)             # {\C2; ... 格式组起始
    s = re.sub(r"\\[A-Za-z][^;{}\\]*;", "", s)     # \fArial|b0|...; 等
    s = s.replace("{", "").replace("}", "")
    s = s.replace("\r", "").strip()
    # 全角空格 / 连续空格规整（不动物料描述内部的下划线与括号）
    return s


def norm_header(s: str) -> str:
    return re.sub(r"[\s\u3000（）()]", "", clean_text(s))


def norm_desc(s: str) -> str:
    """物料描述归一化，用于施工/竣工两侧匹配。"""
    s = clean_text(s)
    s = s.replace("（", "(").replace("）", ")").replace("＊", "*")
    s = s.replace("～", "~").replace("—", "-").replace("–", "-")
    s = re.sub(r"\s+", "", s)
    return s


def is_header_row(desc: str, unit: str, qty) -> bool:
    if not desc:
        return False
    if unit or qty is not None:
        return False
    if desc.endswith(("：", ":")):
        return True
    if ("材料" in desc or "部分" in desc) and len(desc) < 24:
        return True
    # 分组标题常见写法：「配合工程（长度不超过10m无外管编号）」「配套工程部分」等，
    # 通常以「工程」结尾或含「工程（」「工程(」，且整行只有标题文字。
    if len(desc) < 40 and ("工程" in desc and
                           (desc.endswith("工程") or "工程（" in desc or "工程(" in desc
                            or desc.endswith("工程部分"))):
        return True
    return False


def parse_qty(s: str):
    s = clean_text(s).replace(",", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


# --------------------------------------------------------------------------- #
# 实体读取
# --------------------------------------------------------------------------- #
def _reset_com_cache():
    """清除损坏的 pywin32 gen_py 缓存（常见于 CLSIDToClassMap 缺失）。"""
    try:
        import win32com.client.gencache as gencache
        path = gencache.GetGeneratePath()
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
            print("[COM] 已清理损坏的 gen_py 缓存：%s" % path)
    except Exception:                          # noqa: BLE001
        pass


def open_cad_app(retries=3):
    """
    打开一个 CAD COM 实例，返回 (app, owns)。
    批量读图时应只调用一次并复用 app：反复 DispatchEx/Quit 会让 DCOM
    偶发「无效的类字符串」，因此这里同时做多 ProgID 与多轮重试。
    """
    try:
        import win32com.client as win32
    except ImportError as exc:
        raise RuntimeError("需要 pywin32：python -m pip install pywin32") from exc
    last = None
    cache_reset = False
    for attempt in range(retries):
        for pid in CAD_PROGIDS:
            for factory in ("DispatchEx", "Dispatch"):
                try:
                    app = getattr(win32, factory)(pid)
                    return app, factory == "DispatchEx"
                except Exception as exc:       # noqa: BLE001
                    last = exc
                    text = str(exc)
                    if not cache_reset and (
                            "CLSIDTo" in text or "gen_py" in text.lower()
                            or "AttributeError" in type(exc).__name__):
                        _reset_com_cache()
                        cache_reset = True
                        # 缓存重建后立刻重试当前 ProgID
                        try:
                            app = getattr(win32, factory)(pid)
                            return app, factory == "DispatchEx"
                        except Exception as exc2:  # noqa: BLE001
                            last = exc2
        if attempt < retries - 1:
            time.sleep(1.5)
    raise RuntimeError("未找到可用的 CAD COM 组件（浩辰/AutoCAD/中望）。最后一次错误：%s" % last)


def close_cad_app(app, owns=True):
    """只关闭自己创建的实例，避免影响用户已打开的 CAD。"""
    if app is not None and owns:
        try:
            app.Quit()
        except Exception:                      # noqa: BLE001
            pass


def read_entities_lisp(path: str, app):
    """用 LISP 在 CAD 进程内一次性导出全部文字，远快于逐实体 COM 遍历。

    实测：COM 遍历 12000 实体需 ~88s（每实体一次跨进程往返，约 6ms），
    LISP 在 CAD 内 ssget+entget 批量导出同样数据仅 0.3s（提速约 300 倍）。
    文字以 GBK 写入临时文件：文本|x|y|图层|布局名。
    失败返回 None，调用方回退到 read_entities_com。
    """
    import tempfile
    tag = "%d_%d" % (os.getpid(), int(time.time() * 1000) % 100000)
    tmp_dir = tempfile.gettempdir()
    lsp_path = os.path.join(tmp_dir, "dwg2xls_dump_%s.lsp" % tag).replace("\\", "/")
    out_path = os.path.join(tmp_dir, "dwg2xls_dump_%s.txt" % tag).replace("\\", "/")
    for p in (lsp_path.replace("/", "\\"), out_path.replace("/", "\\")):
        try:
            if os.path.isfile(p):
                os.remove(p)
        except OSError:                            # noqa: BLE001
            pass
    lisp = '''(vl-load-com)
(setq *f* (open "%s" "w"))
(defun dump-ss (ss / i n e ed tx pt lay sp)
  (setq i 0 n (sslength ss))
  (while (< i n)
    (setq e (ssname ss i))
    (setq ed (entget e))
    (setq tx (cdr (assoc 1 ed)))
    (setq pt (cdr (assoc 10 ed)))
    (setq lay (cdr (assoc 8 ed)))
    (setq sp (cdr (assoc 410 ed)))
    (if (and tx pt)
      (write-line
        (strcat
          (vl-string-translate "|" " " tx)
          "|" (rtos (car pt) 2 4) "|" (rtos (cadr pt) 2 4)
          "|" (if lay lay "") "|" (if sp sp ""))
        *f*))
    (setq i (1+ i))
  )
)
(setq *ss* (ssget "_X" '((0 . "TEXT,MTEXT,ATTRIB,ATTDEF"))))
(if *ss* (dump-ss *ss*))
(close *f*)
''' % out_path
    with open(lsp_path.replace("/", "\\"), "w", encoding="ascii") as f:
        f.write(lisp)
    try:
        doc = app.ActiveDocument
        doc.SendCommand('(load "%s")\n' % lsp_path)
        out_file = out_path.replace("/", "\\")
        if not os.path.isfile(out_file):
            return None
        raw = open(out_file, "rb").read()
        # LISP 用 CAD 的 ANSI 代码页写文件（简中为 GBK）。个别图纸的文字里
        # 夹有 GBK 非法字节（实测 NC26E546 的 0xFD），旧的 gbk 严格解码会整份
        # 失败、退回 UTF-8+replace，结果所有中文都变成 U+FFFD，表头词全丢、
        # 5 页材料表识别为 0 张。gb18030 是 GBK 超集，可多吃下这些字节；
        # 无论哪种编码都用 replace 兜底，保证局部坏字节不毁掉整张图。
        if raw.startswith(codecs.BOM_UTF8):
            text = raw.decode("utf-8-sig", errors="replace")
        else:
            text = raw.decode("gb18030", errors="replace")
        ents, seen = [], set()
        for line in text.splitlines():
            parts = line.rsplit("|", 4)
            if len(parts) != 5:
                continue
            tx, xs, ys, lay, sp = parts
            tx = tx.strip()
            if not tx:
                continue
            try:
                x, y = float(xs), float(ys)
            except ValueError:
                continue
            # 与原 COM 逻辑一致：大图的 ModelSpace 是建筑底图（十几万实体），
            # 材料表都在布局空间；跳过 MODEL 可避免多识别底图上的零散表格。
            space_tag = "MODEL" if sp.strip().lower() in ("model", "") else "PAPER"
            if space_tag == "MODEL":
                continue
            key = (round(x, 2), round(y, 2), tx)
            if key in seen:
                continue
            seen.add(key)
            ents.append({"t": tx, "x": x, "y": y, "kind": "TEXT",
                         "space": space_tag, "layer": lay.strip()})
        return ents
    except Exception:                              # noqa: BLE001
        return None
    finally:
        for p in (lsp_path.replace("/", "\\"), out_path.replace("/", "\\")):
            try:
                if os.path.isfile(p):
                    os.remove(p)
            except OSError:                        # noqa: BLE001
                pass


def read_entities_com(path: str, app=None):
    """通过 CAD COM 读取所有 TEXT/MTEXT 的插入点与文字；app 可复用以减少启动次数。

    浩辰 COM 遍历偶发漏实体（实测同一张图读到 461 / 1019 两种结果，少的那份缺了
    竣工表区域）。读取后做完整性自检：若存在材料表表头词、却识别不到任何表，
    关闭文档重开再读，最多 3 次。大图用文件大小辅助判断是否跳过模型空间，
    避免 COM Count 误报导致去遍历十几万实体而漏读。
    """
    owns_app = False
    if app is None:
        app, owns_app = open_cad_app()

    path = os.path.abspath(path)
    try:
        app.Visible = False
    except Exception:                         # noqa: BLE001
        pass
    try:
        app.DisplayAlerts = False
    except Exception:                         # noqa: BLE001  浩辰不支持该属性
        pass

    big = os.path.isfile(path) and os.path.getsize(path) > 1_500_000
    heads = {"序号", "单位", "数量", "物料描述", "名称"}
    best = []
    try:
        for attempt in range(2):               # 读取端最多 2 次，避免与 load_drawing 叠加成 9 次
            doc = app.Documents.Open(path)
            # 首选 LISP 进程内批量导出（大图从 88s → 0.3s）；失败才逐实体 COM 遍历
            ents = read_entities_lisp(path, app)
            if ents:
                if len(ents) > len(best):
                    best = ents
                n_head = sum(1 for e in ents
                             if clean_text(e.get("t", "")).strip() in heads)
                if n_head >= 1 and not detect_tables(ents):
                    print("  [读取自检] LISP 第%d次读到 %d 实体但 0 张表，"
                          "重开文档再读…" % (attempt + 1, len(ents)), flush=True)
                    try:
                        doc.Close(False)
                    except Exception:          # noqa: BLE001
                        pass
                    continue
                try:
                    doc.Close(False)
                except Exception:              # noqa: BLE001
                    pass
                return best
            ents, seen = [], set()

            def walk(space, tag):
                try:
                    count = space.Count
                except Exception:             # noqa: BLE001
                    return
                for i in range(count):
                    try:
                        e = space.Item(i)
                        name = str(getattr(e, "EntityName", "") or getattr(e, "ObjectName", ""))
                        if "Text" not in name and "Attribute" not in name:
                            continue
                        txt = clean_text(getattr(e, "TextString", ""))
                        if not txt:
                            continue
                        pt = e.InsertionPoint
                        x, y = float(pt[0]), float(pt[1])
                        key = (round(x, 2), round(y, 2), txt)
                        if key in seen:
                            continue
                        seen.add(key)
                        ents.append({"t": txt, "x": x, "y": y,
                                     "kind": "MTEXT" if "MText" in name else "TEXT",
                                     "space": tag, "layer": str(getattr(e, "Layer", ""))})
                    except Exception:         # noqa: BLE001  跳过坏实体
                        continue

            # 大图优化：建筑底图在 ModelSpace 有十几万实体，逐个 COM 访问会超时/漏读。
            # 文件大小 >1.5MB 直接跳过；否则再按 COM Count 判断（>50000 跳过）。
            try:
                model_count = doc.ModelSpace.Count
            except Exception:                 # noqa: BLE001
                model_count = 0
            if big or model_count > 50000:
                print("  [大图] %s %d 实体 / %.1fMB，跳过模型空间只读布局空间" %
                      ("ModelSpace" if model_count > 50000 else "文件",
                       model_count, os.path.getsize(path) / 1e6), flush=True)
            else:
                walk(doc.ModelSpace, "MODEL")
            walk(doc.PaperSpace, "PAPER")
            try:
                for lay in doc.Layouts:
                    if str(getattr(lay, "Name", "")).lower() == "model":
                        continue
                    walk(lay.Block, "LAYOUT")
            except Exception:                 # noqa: BLE001
                pass
            try:
                doc.Close(False)
            except Exception:                 # noqa: BLE001
                pass

            if len(ents) > len(best):
                best = ents
            n_head = sum(1 for e in ents
                         if clean_text(e.get("t", "")).strip() in heads)
            # 自检：有材料表表头词却识别不到任何表 → 可能是漏读，重试。
            incomplete = n_head >= 1 and not detect_tables(ents)
            if not incomplete:
                break
            print("  [读取自检] 第%d次读到 %d 实体、%d 表头词但 0 张表，"
                  "重开文档再读…" % (attempt + 1, len(ents), n_head), flush=True)
        return best
    finally:
        close_cad_app(app, owns_app)


def read_entities_dxf(path: str):
    """可选后端：用 ezdxf 读取 DXF（pip install ezdxf）。"""
    try:
        import ezdxf
    except ImportError as exc:
        raise RuntimeError("读取 DXF 需要：python -m pip install ezdxf") from exc
    doc = ezdxf.readfile(path)
    ents = []
    for layout in doc.layouts:
        for e in layout:
            if e.dxftype() not in ("TEXT", "MTEXT", "ATTRIB"):
                continue
            txt = clean_text(e.text if e.dxftype() == "MTEXT" else e.dxf.text)
            if not txt:
                continue
            p = e.dxf.insert
            ents.append({"t": txt, "x": float(p.x), "y": float(p.y),
                         "kind": e.dxftype(), "space": layout.name,
                         "layer": str(e.dxf.layer)})
    return ents


def load_entities(drawing: str, from_json: str | None = None,
                  cache: str | None = None, app=None):
    if from_json:
        data = json.load(open(from_json, encoding="utf-8"))
        return data["entities"], data
    ext = os.path.splitext(drawing)[1].lower()
    ents = read_entities_dxf(drawing) if ext == ".dxf" else read_entities_com(drawing, app=app)
    meta = {"drawing": os.path.abspath(drawing), "version": 1, "entities": ents}
    if cache:
        with open(cache, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False)
    return ents, meta


# --------------------------------------------------------------------------- #
# 表格识别与重建
# --------------------------------------------------------------------------- #
def _table_scale(a):
    """表头「序号→单位」间距相对参考图框的比例，用于换算所有绝对容差。"""
    w = a["单位"] - a["序号"]
    if w <= 0:
        return 1.0
    # 下限放到 0.01：实测 IE26I004 在模型空间画了极扁的材料表（序号→单位仅 128，
    # 正常约 10126），比例约 0.013；旧下限 0.2 会把列偏移放大 16 倍导致整表串列。
    return max(0.01, min(4.0, w / REF_SEQ_UNIT))


def detect_tables(ents):
    """返回按 (y, x) 排序的材料表定义列表，并自带比例与阶段标注。"""
    headers = []
    for c in ents:
        if norm_header(c["t"]) != "序号":
            continue
        # 同一水平线可并排放多张表：每个表头列取距离本「序号」最近的那个，
        # 避免把隔壁表的列锚点错配过来。
        #
        # 搜索半径不能写死：实测 NC26I013（恒茂国际都会）序号→单位达 50634，
        # 约参考图框 10126 的 5 倍，写死的 22000 会把「物料描述/单位/数量」
        # 锚点全排除，导致标准表头识别失败、退回 headerless、有效行 0。
        # 做法：先按本「序号」到最近「单位/数量」实测列距估一个局部比例，
        # 再按比例放大搜索窗口（至少保留原 22000）。列距正常的图纸估值≈1，
        # 窗口与旧版一致，行为完全不变。
        c_near = [e for e in ents if abs(e["y"] - c["y"]) <= 320
                  and -1000 <= e["x"] - c["x"] <= 300000]
        span = 22000
        unit_e = [e for e in c_near if norm_header(e["t"]) == "单位"]
        qty_e = [e for e in c_near if norm_header(e["t"]) == "数量"]
        ref = (unit_e or qty_e)
        if ref:
            gap = min(e["x"] - c["x"] for e in ref if e["x"] > c["x"]) if any(
                e["x"] > c["x"] for e in ref) else 0
            if gap > 0:
                span = max(22000, int(gap * 2.2))
        near = [e for e in c_near if e["x"] - c["x"] <= span]
        anchors = {}
        for key in HEADER_KEYS:
            matches = [e for e in near if norm_header(e["t"]) == key]
            if matches:
                anchors[key] = min(matches, key=lambda e: abs(e["x"] - c["x"]))["x"]
        # 扁表格（实测 IE26I004，列间距仅约 128）里，并排表的锚点会互相串：
        # 右栏表头会把左栏的单位/数量当成自己的。用第一步估出的 scale 收紧 x 下界，
        # 重算一次：列锚点应在本表序号右侧，不允许越过左边界去取隔壁表的列。
        if "单位" in anchors and "序号" in anchors:
            w0 = anchors["单位"] - anchors["序号"]
            sc0 = max(0.01, min(4.0, w0 / REF_SEQ_UNIT))
            # 仅扁表格（比例 < 0.1）需要收紧 x 下界防止并排表串列；
            # 正常图保持 -1000，避免切掉正常居中排版的列锚点。
            if sc0 < 0.1:
                left_bound = -60 * sc0
                near2 = [e for e in near if e["x"] - c["x"] >= left_bound]
                anchors = {}
                for key in HEADER_KEYS:
                    matches = [e for e in near2 if norm_header(e["t"]) == key]
                    if matches:
                        anchors[key] = min(matches,
                                           key=lambda e: abs(e["x"] - c["x"]))["x"]
        old_ok = all(k in anchors for k in REQUIRED_HEADERS)
        new_ok = all(k in anchors for k in NEW_LAYOUT_HEADERS)
        merged_ok = all(k in anchors for k in MERGED_LAYOUT_HEADERS)
        if old_ok or new_ok or merged_ok:
            layout = "old" if old_ok else ("name-spec" if new_ok else "merged-spec")
            headers.append({"y": c["y"], "anchors": anchors, "layout": layout})
    # 同一图纸中的多页：先按表头 y 降序（上下并排时上页在前），
    # 同一水平线再按 x 升序（左右并排时左页在前）。
    headers.sort(key=lambda h: (-round(h["y"] / 1000), h["anchors"]["序号"]))

    # 去重（同一表头可能被多个布局重复遍历到）
    # 注意：旧代码把 y 容差写死 200（图形单位），在极扁图框（实测 NC26B009
    # 序号→单位仅 50.6、行距 4）里，上下叠页表头 y 只差 150 就会被误判为
    # 同一表头，直接丢掉一整页。y/x 两个维度都必须按图框比例缩放：
    # 正常图 scale≈1 时 y 容差仍为 200，行为与旧版完全一致。
    uniq = []
    for h in headers:
        sc_h = _table_scale(h["anchors"])
        lim = 5000 * sc_h
        y_tol = 200 * sc_h
        if not any(abs(h["y"] - u["y"]) < y_tol and
                   abs(h["anchors"]["序号"] - u["anchors"]["序号"]) < lim for u in uniq):
            uniq.append(h)

    tables = []
    for i, h in enumerate(uniq):
        a = h["anchors"]
        seq_x = a["序号"]
        sc = _table_scale(a)
        next_seq = [u["anchors"]["序号"] for u in uniq
                    if u["anchors"]["序号"] > seq_x + 5000 * sc
                    and abs(u["y"] - h["y"]) < 8000 * sc]
        right_by_col = a.get("备注", a.get("标准号现行",
                                           a["数量"] + 2000 * sc)) + 3000 * sc
        x_right = min([right_by_col] + ([min(next_seq) - 1000 * sc] if next_seq else []))
        x_left = seq_x - 1500 * sc
        table = {
            "id": i + 1,
            "header_y": h["y"],
            "anchors": a,
            "scale": sc,
            "layout": h.get("layout", "old"),
            "x_left": x_left,
            "x_right": x_right,
            "bounds": _column_bounds(a, x_left, x_right, sc, h.get("layout", "old")),
            "stage": detect_stage(ents, h, x_left, x_right, sc),
            "title": detect_title(ents, h, x_left, x_right, sc),
            "project": detect_table_project(ents, h, x_left, x_right, sc),
            "no": detect_table_no(ents, h, x_left, x_right, sc),
            "page": detect_table_page(ents, h, x_left, x_right, sc),
        }
        table["row_pitch"] = _estimate_row_pitch(ents, table)
        tables.append(table)

    # 同列上下叠放的多页表：给上方表设「数据区下界」= 下方紧邻表的表头 y。
    # 否则 _seq_entities 的 42000*sc 搜索窗会把下方表的序号一并吞进来，
    # 同一批材料被上下两张表各解析一次（实测 NC26E546：T1 吞入 T5 的 1~14 行）。
    # 判定「同列」用序号锚点 x 接近（< 2500*sc），不影响左右并排的多栏表。
    for t in tables:
        below = [u for u in tables
                 if u["id"] != t["id"]
                 and abs(u["anchors"]["序号"] - t["anchors"]["序号"]) < 2500 * t["scale"]
                 and u["header_y"] < t["header_y"]]
        if below:
            t["y_floor"] = max(u["header_y"] for u in below)

    # 记录每张表的序号走向与范围，供多表拼接排序使用：
    # top-down = 序号1在最上（沿 y 递减方向递增）；bottom-up = 序号1在最下。
    for t in tables:
        seqs = _seq_entities(ents, t)
        nums = [s["seq"] for s in seqs if s["seq"] <= 200]
        if len(seqs) >= 2:
            diffs = [seqs[i + 1]["seq"] - seqs[i]["seq"]
                     for i in range(min(8, len(seqs) - 1))]
            inc = sum(d > 0 for d in diffs) >= sum(d < 0 for d in diffs)
            t["seq_dir"] = "bottom-up" if inc else "top-down"
        else:
            t["seq_dir"] = "unknown"
        t["seq_min"] = min(nums) if nums else 9999
        t["seq_max"] = max(nums) if nums else 0

    # 同一图框并排的多栏表，工程名常只写在其中一栏的表头附近：
    # 让 y 接近、x 相邻的「未标注工程」表继承相邻表的工程名。
    # 关键修复（NC25E096 混入 NC24H337 表）：若两表都识别到了「项目编号」且编号
    # 不同，则它们是不同工程，绝不能继承工程名——否则会像本例那样把 NC24H337 的
    # 外管配合表工程名串成 NC25E096，导致后续按工程名选表时无法剔除。
    def _no_conflict(t, u):
        nt, nu = t.get("no"), u.get("no")
        return bool(nt) and bool(nu) and nt.upper() != nu.upper()

    for t in tables:
        if t.get("project"):
            continue
        near = [u for u in tables if u.get("project") and u["id"] != t["id"]
                and not _no_conflict(t, u)
                and abs(u["header_y"] - t["header_y"]) <= 8000 * t["scale"]
                and abs(u["anchors"]["序号"] - t["anchors"]["序号"]) <= 20000 * t["scale"]]
        if near:
            nearest = min(near, key=lambda u: abs(
                u["anchors"]["序号"] - t["anchors"]["序号"]))
            t["project"] = nearest["project"]

    # 多工程图：给每张表打标，parse_table 据此只保留「首行序号紧贴本表表头」的段，
    # 避免序号跨越到相邻工程的表格。单工程图不打标，保持原有跨页长表行为。
    # 编号比工程名可靠：一张图两个工程名可能只差「外管配合」等字样甚至被继承串味，
    # 但「项目编号」唯一。任一维度（编号/工程名）出现多于一种即视为多工程图。
    nos = {t["no"].upper() for t in tables if t.get("no")}
    projs = {t["project"] for t in tables if t.get("project")}
    multi_project = len(nos) > 1 or len(projs) > 1
    if multi_project:
        for t in tables:
            t["multi_project"] = True

    # 同一图框左右并排的多页表，常只有一页带图签阶段文字：
    # 让 y 接近、x 相邻的「未标注」表继承最近已标注表，避免漏掉整页材料。
    # 多轮传播：并排多页时图签往往只写在其中一页，可能位于最右/最左；
    # 单轮按 id 顺序处理会让「左侧未标注页」在右侧页尚未获得阶段时找不到候选
    # （实测 NC25E096 竣工图 4 并排表：表1 在最右带「竣工图」、表2 最左与表1
    # 的 x 差超出 4w，单轮下表2 漏继承、整页 31 行材料被当「未标注」排除）。
    # 每轮把能继承的都继承，直到一轮内无新增，阶段沿相邻关系扩散到全部页。
    for _ in range(len(tables)):
        changed = False
        for t in tables:
            if t["stage"] != "未标注":
                continue
            w = t["anchors"]["单位"] - t["anchors"]["序号"]
            cands = [u for u in tables
                     if u["stage"] != "未标注" and u["id"] != t["id"]
                     and abs(u["header_y"] - t["header_y"]) < 2.5 * w
                     and 0 < abs(u["anchors"]["序号"] - t["anchors"]["序号"]) < 4 * w]
            if cands:
                best = min(cands, key=lambda u: abs(u["header_y"] - t["header_y"])
                           + 0.1 * abs(u["anchors"]["序号"] - t["anchors"]["序号"]))
                t["stage"] = best["stage"]
                t["stage_inherited"] = True
                changed = True
        if not changed:
            break
    # 重复表去重：同一张材料表在设计时被复制成两份（整体平移、内容逐格相同），
    # 若都提取会让竣工/施工材料翻倍（实测 NC26I026 广场东路恒茂华城：竣工图
    # 两张表各 13 行、描述/单位/数量完全一致，仅 x 整体偏移 23493、y 差 4000）。
    # 判据刻意严格，避免误删真正的多页/多工程表：
    #   1) 两表有效行逐格一致（seq/描述/单位/数量），行数相同且 >= 2；
    #   2) 各列锚点相对「序号」的偏移逐列一致（证明是平移复制，而非两栏独立表）；
    #   3) 同阶段、同 layout、比例接近；
    # 满足时保留图签信息更全的那张（有工程编号/表名/非继承阶段优先）。
    if len(tables) >= 2:
        def _sig(t):
            return [(r.get("seq"), str(r.get("desc", "")).strip(),
                     str(r.get("unit", "")).strip(), r.get("qty"))
                    for r in parse_table(ents, t) if r.get("desc")]
        def _anch_rel(t):
            sx = t["anchors"]["序号"]
            return {k: round((v - sx) / max(t["scale"], 0.01))
                    for k, v in t["anchors"].items()}
        def _richness(t):
            return (1 if t.get("no") else 0) + (1 if t.get("title") else 0) + \
                   (1 if not t.get("stage_inherited") else 0) + \
                   (1 if t.get("project") else 0)
        kept = []
        for t in tables:
            dup_of = None
            ts, ar = _sig(t), _anch_rel(t)
            for u in kept:
                if len(ts) < 2 or ts != _sig(u):
                    continue
                if t.get("stage") != u.get("stage") or \
                   t.get("layout") != u.get("layout") or \
                   abs(t["scale"] - u["scale"]) > 0.15 * max(t["scale"], u["scale"]):
                    continue
                if ar != _anch_rel(u):
                    continue
                dup_of = u
                break
            if dup_of is None:
                kept.append(t)
            elif _richness(t) > _richness(dup_of):
                kept[kept.index(dup_of)] = t
        # 重新编号并修正 _seq_entities 依赖的 id
        for idx, t in enumerate(kept, 1):
            t["id"] = idx
        tables = kept

    # 回退：标准表头（序号/单位/数量）一张都没识别到时，尝试无表头横向材料表。
    # 部分设计单位（实测 NC26E213 施工图）的材料表不画表头文字，只有数据行：
    # 标准号 | 名称 | 规格 | 材料 | 单位 | 数量，且左右两栏并排、序号只在左栏。
    if not tables:
        tables = detect_headerless_tables(ents)
    return tables


# 无表头材料表：以「单位词」列聚类定位各栏，按相对单位列的 x 偏移还原名称/规格/数量。
HEADERLESS_UNITS = {"米", "个", "台", "套", "件", "组", "kg", "千克", "t", "根",
                    "块", "片", "把", "部", "处", "张", "m", "m²", "只", "支"}


def _visual_rows(ents, tol=200):
    rows = []
    for e in ents:
        t = clean_text(e["t"]).strip()
        if not t:
            continue
        placed = False
        for r in rows:
            if abs(r["y"] - e["y"]) <= tol:
                r["items"].append((e["x"], t))
                placed = True
                break
        if not placed:
            rows.append({"y": e["y"], "items": [(e["x"], t)]})
    rows.sort(key=lambda r: -r["y"])
    return rows


def detect_headerless_tables(ents):
    """无表头横向材料表回退识别：返回每栏一张虚拟表（layout=headerless）。

    判据：至少有一个单位词（米/个/台…）在 ≥3 个视觉行的同一 x 列出现。
    每个这样的列视为一栏材料表，生成虚拟表供 parse_table 分流解析。
    """
    rows = _visual_rows(ents)
    ux_count = {}
    for r in rows:
        for x, t in r["items"]:
            if t in HEADERLESS_UNITS:
                ux_count.setdefault(round(x / 100) * 100, []).append(r["y"])
    cands = [(x, len(ys)) for x, ys in ux_count.items() if len(ys) >= 3]
    cands.sort(key=lambda kv: -kv[1])
    unit_cols = []
    for x, n in cands:
        if all(abs(x - u) > 5000 for u in unit_cols):   # 同列只取一次
            unit_cols.append(x)
    if not unit_cols:
        return []
    unit_cols.sort()
    tables = []
    for i, ux in enumerate(unit_cols, 1):
        tables.append({
            "id": i, "layout": "headerless", "stage": "未标注",
            "header_y": max(r["y"] for r in rows) + 1000,
            "anchors": {"序号": ux - 12700, "单位": ux, "数量": ux + 1000},
            "unit_x": ux, "rows": rows,
            "x_left": ux - 22000, "x_right": ux + 4000,
            "scale": 1.0, "row_pitch": 800.0, "bounds": {},
            "title": "", "project": "", "headerless": True,
        })
    return tables


def order_tables(tables):
    """
    决定同一张图里多张材料表的拼接顺序（图纸无「第X页」标注时的习惯规则）：

      1. 序号连贯（各表主序号段首尾相接）→ 按序号从小到大；
      2. 序号从上到下（表头在上、序号1在最上）→ 整表从左到右（x 升序）；
      3. 序号从下到上（序号1在最下）→ 整表从右到左（x 降序）。

    只影响「多张表」的先后；单表原样返回。调用方应先把不同工程/不同阶段的表分开，
    本函数只排已经属于同一成品的那些表。
    """
    tables = list(tables)
    if len(tables) <= 1:
        return tables
    # 图签标了「第 X 页」时页码是作者的权威顺序，优先于空间位置。
    # 实测 NC26E546 五页在图上排布为 3-4-1-5-2，按 x/序号走向排会错序。
    pages = [t.get("page") for t in tables]
    if all(isinstance(p, int) and 1 <= p <= 99 for p in pages) \
            and len(set(pages)) == len(pages):
        return sorted(tables, key=lambda t: t["page"])
    mins = [t.get("seq_min", 9999) for t in tables]
    # 序号连贯：各表起始序号不同，且按起始排序后前一表的最大序号紧接后一表的最小序号
    # （区间首尾相接、不重叠），如 1-26 / 27-52。
    by_start = sorted(tables, key=lambda t: t.get("seq_min", 9999))
    contiguous = (len(set(mins)) == len(mins) and all(
        by_start[i].get("seq_max", 0) + 1 == by_start[i + 1].get("seq_min", 9999)
        for i in range(len(by_start) - 1)))
    if contiguous:
        return by_start
    # 按多数表的序号走向决定左右顺序
    ups = sum(1 for t in tables if t.get("seq_dir") == "bottom-up")
    downs = sum(1 for t in tables if t.get("seq_dir") == "top-down")
    if downs > ups:                       # 序号从上到下 → 从左到右
        return sorted(tables, key=lambda t: t["anchors"]["序号"])
    return sorted(tables, key=lambda t: -t["anchors"]["序号"])   # 从下到上 → 从右到左


def _column_bounds(a, x_left, x_right, scale=1.0, layout="old"):
    """
    列边界。

    注意：CAD 表头文字常居中排版（如 " 物   料   描   述 " 带大量前导空格），
    其插入点 x 明显右于同列数据文字，不能直接用表头锚点的中点切列。
    这里以稳定表头锚点加固定偏移定界；所有偏移按 scale（本图框相对参考
    图框的缩放比例）换算，兼容不同比例出图。

    layout="name-spec" 对应 2026 年新图框：物料描述拆成「名称 / 规格 /
    材料」三列，表头还多一列「标准号或图号」，列序与旧图框完全不同。
    """
    seq, unit, qty = a["序号"], a["单位"], a["数量"]
    if layout == "name-spec":
        std = a.get("标准号现行", seq + 1000 * scale)
        name = a.get("名称", std + 2500 * scale)
        spec = a.get("规格", name + 2200 * scale)
        mat = a.get("材料", spec + 2500 * scale)
        note = a.get("备注", qty + 2500 * scale)
        b = {
            "序号": (x_left, std - 400 * scale),
            "标准号现行": (std - 400 * scale, name - 1200 * scale),
            "名称": (name - 1200 * scale, spec - 1200 * scale),
            "规格": (spec - 1200 * scale, mat - 1200 * scale),
            "材料": (mat - 1200 * scale, unit - 400 * scale),
            "单位": (unit - 400 * scale, qty - 300 * scale),
            "数量": (qty - 300 * scale, note - 1200 * scale),
            "备注": (note - 1200 * scale, x_right),
        }
    elif layout == "merged-spec":
        # 「名称及规格」合并列：序号/标准号/名称及规格/(性能等级)/单位/数量/单总/备注。
        # 单位与数量锚点很近（本图框约 1000），用较小偏移避免吞并相邻列。
        std = a.get("标准号现行", seq + 1000 * scale)
        mname = a["名称及规格"]
        note = a.get("备注", qty + 3000 * scale)
        # 材料/性能等级列（如 Q235B、KTH350-10）位于名称列与单位列之间，
        # 成品不写入它，故名称列右界取在材料列左侧：单位锚点 - 4000*scale。
        name_right = unit - 4000 * scale
        b = {
            "序号": (x_left, std - 300 * scale),
            "标准号现行": (std - 300 * scale, mname - 1500 * scale),
            "名称及规格": (mname - 1500 * scale, name_right),
            "单位": (name_right, qty - 300 * scale),
            "数量": (qty - 300 * scale, note - 1500 * scale),
            "备注": (note - 1500 * scale, x_right),
        }
    else:
        std = a.get("标准号现行", qty + 2500 * scale)
        note = a.get("备注", std + 2800 * scale)
        # 扁表格（比例<0.1）里表头文字居中严重偏右，而数据文字紧跟序号列：
        # 如师大南路老图「物料描述」表头 x=786、实际物料 x=765、序号 x=761。
        # 用 600*scale 作序号列右界会把物料误判为序号，只有图签人名落入描述列。
        # 扁图改用 seq+2 作分界；正常图保持 600*scale 不变。
        seq_right = seq + (2.0 if scale < 0.1 else 600 * scale)
        b = {
            "序号": (x_left, seq_right),
            "物料描述": (seq_right, unit - 1500 * scale),
            "单位": (unit - 1500 * scale, qty - 600 * scale),
            "数量": (qty - 600 * scale, qty + 700 * scale),
            "标准号现行": (qty + 700 * scale, note - 1500 * scale),
            "备注": (note - 1500 * scale, x_right),
        }
    keep = set(REQUIRED_HEADERS) | {"名称", "规格", "名称及规格", "材料"}
    return {k: v for k, v in b.items() if k in a or k in keep}


def detect_stage(ents, header, x_left, x_right, scale=1.0):
    """从图签里判断本表属于「施工图」还是「竣工图」。"""
    hits = []
    for e in ents:
        if not (x_left <= e["x"] <= x_right):
            continue
        if abs(e["y"] - header["y"]) > 12000 * scale:
            continue
        t = clean_text(e["t"]).strip()
        if t in ("竣工图", "施工图"):
            hits.append((abs(e["y"] - header["y"]), t))
    if not hits:
        return "未标注"
    hits.sort()
    return hits[0][1]


def detect_title(ents, header, x_left, x_right, scale=1.0):
    for e in ents:
        if x_left <= e["x"] <= x_right and abs(e["y"] - header["y"]) < 8000 * scale:
            t = clean_text(e["t"])
            if "材料表" in t:
                return t[:40]
    return ""


# 一张施工图 DWG 内可能并排放多个工程的材料表。每张表的表头上方/附近会写
# 所属工程名（如「三米粥铺师大四食堂店厨房燃气工程」）。下面常量用于识别它。
_PROJECT_SUFFIXES = ("燃气工程", "天然气工程", "煤气工程", "工程")


def detect_table_project(ents, header, x_left, x_right, scale=1.0):
    """
    返回本材料表所属的工程名称（用于一张施工图含多个工程时按竣工图筛选表）。

    工程名通常写在表头 y 上方 1500~4500、x 在表序号列右侧 0~16000 的图签区；
    排除设计院名、通用图集名与「设计阶段/版次」等图签标签。找不到返回 ""。
    """
    seq_x = header["anchors"]["序号"]
    cands = []
    for e in ents:
        dy = e["y"] - header["y"]
        # 表头上方为主（dy>0），也容忍表头正下方一点（个别图纸）
        if not (1000 * scale <= dy <= 5000 * scale):
            continue
        if not (seq_x - 2000 * scale <= e["x"] <= x_right + 16000 * scale):
            continue
        t = clean_text(e["t"]).strip()
        if not (8 <= len(t) <= 48):
            continue
        # 工程名可能带括号后缀，如「…铸铁管改造工程（室内接管）」（实测 NC26C002）。
        # 去掉尾部括号后再判断是否以「工程」结尾，否则这张表会被判为无工程名，
        # 进而被误并入同图另一工程。
        probe = re.sub(r"[（(][^）)]*[）)]\s*$", "", t)
        if not any(probe.endswith(sx) for sx in _PROJECT_SUFFIXES):
            continue
        if any(bad in t for bad in ("设计有限公司", "设计院", "通用图集", "技术标准",
                                     "燃气集团", "建设单位", "项目名称", "项 目 名 称")):
            continue
        # 距离表头越近越可能是本表的工程名；同高时 x 越靠近表头列越优先
        cands.append((dy, abs(e["x"] - (seq_x + 5000 * scale)), t))
    if not cands:
        return ""
    cands.sort(key=lambda x: (x[0], x[1]))
    return cands[0][2]


_TABLE_NO_RE = re.compile(r"[A-Z]{2}\d{2}[A-Z]\d{3}", re.I)


def detect_table_page(ents, header, x_left, x_right, scale=1.0):
    """
    从图签「第  页 / 共  页」里取本表页码。

    这类图签把「第  页」「共  页」写成两个标签实体，页码/总页数是紧挨在
    标签右侧的独立数字实体（实测 NC26E546：标签 y=13158，右侧 770 处为
    页码，右侧约 3700 处为总页数「5」）。只认「第」标签右侧最近的数字，
    不会把「共」的总页数当成本页页码。找不到返回 None。

    比例必须用「本表序号→单位」的真实列距换算，不能用 _table_scale 的
    钳制值：后者下限 0.01，而极扁图框（实测 NC26B009，列距仅 50.6、
    行距 4）真实比例约 0.005，图签相对表头只高 6.6（<1000*0.01=10），
    旧代码因此扫不到「第页」标签，page 全为 None，页序退化成按 x 排序
    （竣工图拼成 3-2 的错序）。正常图 fs≈scale，行为完全不变。
    """
    w = header["anchors"]["单位"] - header["anchors"]["序号"]
    fs = w / REF_SEQ_UNIT if w > 0 else 0.0
    if fs <= 0:
        fs = scale
    labels = []
    for e in ents:
        if "x" not in e or "y" not in e:
            continue
        dy = e["y"] - header["y"]
        if not (1000 * fs <= dy <= 6000 * fs):
            continue
        if not (x_left - 2000 * fs <= e["x"] <= x_right + 4000 * fs):
            continue
        t = re.sub(r"\s+", "", clean_text(e["t"]).strip())
        m = re.fullmatch(r"第(\d{1,2})页", t)       # 页码与标签写在同一实体
        if m:
            n = int(m.group(1))
            if 1 <= n <= 30:
                return n
        if t == "第页":                              # 页码是右侧的独立实体
            labels.append(e)
    for lab in labels:
        cands = [e for e in ents
                 if "x" in e and "y" in e
                 and 0 < e["x"] - lab["x"] <= 2200 * fs
                 and abs(e["y"] - lab["y"]) <= 1600 * fs
                 and re.fullmatch(r"\d{1,2}", clean_text(e["t"]).strip())]
        cands.sort(key=lambda e: (abs(e["y"] - lab["y"]), e["x"] - lab["x"]))
        for e in cands:
            n = int(clean_text(e["t"]).strip())
            if 1 <= n <= 30:
                return n
    return None


def detect_table_no(ents, header, x_left, x_right, scale=1.0):
    """
    从本表图签的「项目编号」右侧取工程编号（如 NC26C002）。
    一张 DWG 并排多个工程时，编号比工程名更可靠：两个工程名可能只差
    「庭院」「（室内接管）」等字样。找不到返回 ""。
    """
    seq_x = header["anchors"]["序号"]
    lo = seq_x - 2000 * scale
    hi = x_right + 16000 * scale
    own_hi = x_right + 2000 * scale       # 本表右边界附近才算本表图签
    found = []                            # (标签x, 编号)
    labels = []
    for e in ents:
        dy = e["y"] - header["y"]
        if not (1000 * scale <= dy <= 5200 * scale):
            continue
        if not (lo <= e["x"] <= hi):
            continue
        t = clean_text(e["t"]).strip()
        # 标签与值写在同一实体：项目编号:NC26C002
        m = re.match(r"^(?:项目编号|工程编号|项目号)\s*[:：]?\s*"
                     r"([A-Z]{2}\d{2}[A-Z]\d{3})", t, re.I)
        if m:
            found.append((e["x"], m.group(1).upper()))
        if re.sub(r"\s+", "", t) in ("项目编号", "工程编号", "项目号"):
            labels.append(e)
    for lab in labels:
        cands = [e for e in ents if abs(e["y"] - lab["y"]) <= 500
                 and e["x"] > lab["x"] + 100]
        cands.sort(key=lambda e: e["x"] - lab["x"])
        for e in cands:
            m = _TABLE_NO_RE.search(clean_text(e["t"]))
            if m:
                found.append((lab["x"], m.group(0).upper()))
                break
    if not found:
        return ""
    # 并排多表时宽窗口会抓到隔壁表的「项目编号」（实测 NC26E466 设计图
    # 左表错取右表的 NC26E463）。优先取标签位于本表 x 范围内的编号；
    # 本表范围内没有时（图签在表外）才退回离本表右边界最近的一个。
    own = [no for x, no in found if x_left - 2000 * scale <= x <= own_hi]
    if own:
        return own[0]
    found.sort(key=lambda p: abs(p[0] - x_right))
    return found[0][1]


def _estimate_row_pitch(ents, table):
    """
    从序号列的相邻 y 间距估计真实行高（图形单位）。

    正常图框行距数百、表头「序号→单位」间距约 10126；但某些图（实测 IE26I004）
    把材料表压得很扁：列间距仅 128、行距仅 8，此时按表头间距推算的 scale=0.2
    会把 8 的行距当成噪声合并，导致几十行并成 1 行。这里直接用实测行距，
    让后续去重/聚类容差自适应，而不是依赖表头间距比例。
    """
    lo, hi = table["bounds"]["序号"]
    hy = table["header_y"]
    ys = sorted({round(e["y"], 2) for e in ents
                 if lo <= e["x"] < hi and abs(e["y"] - hy) <= 42000
                 and re.fullmatch(r"\d{1,3}", clean_text(e["t"]).strip())})
    gaps = [ys[i + 1] - ys[i] for i in range(len(ys) - 1)
            if 0 < ys[i + 1] - ys[i] < 5000]
    if not gaps:
        return 0.0
    gaps.sort()
    return float(gaps[len(gaps) // 2])      # 中位数，抗零散图签数字干扰


def _seq_entities(ents, table):
    lo, hi = table["bounds"]["序号"]
    sc = table.get("scale", 1.0)
    hy = table["header_y"]
    y_floor = table.get("y_floor")   # 同列下方紧邻表头：本表数据不得越过
    raw = []
    for e in ents:
        if not (lo <= e["x"] < hi):
            continue
        if y_floor is not None and e["y"] < y_floor:
            continue
        t = clean_text(e["t"]).strip()
        if re.fullmatch(r"\d{1,3}", t):
            raw.append({"y": e["y"], "seq": int(t)})
    raw.sort(key=lambda s: s["y"])
    if not raw:
        return []
    # 以表头附近（原 42000*sc 窗口内）的序号为种子，保持原有选行行为。
    seed_idx = [i for i, s in enumerate(raw) if abs(s["y"] - hy) <= 42000 * sc]
    if not seed_idx:
        return []
    # 大行距图纸（实测 IC25E098：行距 4000、单表高约 19 万，固定窗口只有
    # 42000*4=16.8 万）末段行会落在窗口外被整段漏掉。按实测行距从种子两端
    # 连续扩展：只有与本表行距连续的序号才纳入，隔开的其它表格不会被吞入。
    pitch = table.get("row_pitch", 0.0)
    step = 2.5 * pitch if pitch else 0.0
    i0, i1 = min(seed_idx), max(seed_idx)
    if step:
        while True:
            grew = False
            if (i1 + 1 < len(raw) and raw[i1 + 1]["y"] - raw[i1]["y"] <= step):
                i1 += 1
                grew = True
            if (i0 - 1 >= 0 and raw[i0]["y"] - raw[i0 - 1]["y"] <= step):
                i0 -= 1
                grew = True
            if not grew:
                break
    out = raw[i0:i1 + 1]
    # 同一 y 去重：容差取动态行距的一部分，避免扁表格被合并
    dedup_tol = min(60 * sc, pitch * 0.5) if pitch else 60 * sc
    out.sort(key=lambda s: s["y"])
    dedup = []
    for s in out:
        if dedup and abs(s["y"] - dedup[-1]["y"]) < dedup_tol:
            continue
        dedup.append(s)
    return dedup


def _split_segments(seqs):
    """把序号序列按排版方向与「序号从 1 重启」切成段。"""
    if not seqs:
        return []
    asc = [s["seq"] for s in seqs]
    # 判断 y 升序时序号是递增还是递减
    diffs = [asc[i + 1] - asc[i] for i in range(min(6, len(asc) - 1))]
    increasing = sum(d > 0 for d in diffs) >= sum(d < 0 for d in diffs)
    ordered = seqs if increasing else list(reversed(seqs))
    segments, cur = [], []
    for s in ordered:
        if cur and s["seq"] == 1 and cur[-1]["seq"] > 1:
            segments.append(cur)
            cur = []
        cur.append(s)
    if cur:
        segments.append(cur)
    # 只保留从 1 开始、且大体连续的段，过滤图签里的零散数字
    return [seg for seg in segments
            if seg and seg[0]["seq"] == 1 and len(seg) >= 2]


SIGN_WORDS = (
    "编 制", "编制", "校 核", "校核", "审 核", "审核", "审 定", "日 期",
    "版 次", "第    页", "共    页", "设 计", "制 图", "图 号", "建设单位",
    "项 目 名 称", "专业负责人", "项目负责人", "设计阶段", "比    例",
    "专    业", "设 计 阶 段", "工 程 名 称",
)


def _is_sign_text(s):
    return any(w in s for w in SIGN_WORDS)


def _valid_unit(s):
    return (0 < len(s) <= 3 and " " not in s and "\u3000" not in s
            and not re.search(r"\d", s) and not _is_sign_text(s))


def _hl_pick(items, lo, hi, pred=None):
    cand = [(x, t) for x, t in items if lo <= x < hi and (pred is None or pred(t))]
    return max(cand, key=lambda p: p[0])[1] if cand else ""


def parse_headerless(ents, table):
    """解析无表头横向材料表的一栏（NC26E213 类设计单位图纸）。

    列位置按相对「单位列」的 x 偏移确定：规格约 -6200..-3000，名称约
    -12500..-6400，材料约 -3000..-1000，标准号更左；数量在单位右侧。
    描述按成品格式拼成「名称 空格 规格」，忽略材料列。
    """
    ux = table["unit_x"]
    rows = table.get("rows") or _visual_rows(ents)
    out = []
    for r in rows:
        items = sorted(r["items"])
        unit = next(((x, t) for x, t in items
                     if t in HEADERLESS_UNITS and abs(x - ux) <= 600), None)
        if not unit:
            continue
        x0 = unit[0]
        spec = _hl_pick(items, x0 - 6200, x0 - 3000,
                        lambda t: not re.fullmatch(r"[\d.]+", t))
        name = _hl_pick(items, x0 - 12500, x0 - 6400,
                        lambda t: bool(re.search(r"[\u4e00-\u9fff]", t)))
        # 序号：本栏最左侧的 1~3 位数字；右栏无独立序号时取行内最左序号
        seq = ""
        left = [(x, t) for x, t in items if x < x0 - 1000]
        if left:
            lx = min(x for x, _ in left)
            for x, t in sorted(left):
                if x <= lx + 300 and re.fullmatch(r"\d{1,3}", t):
                    seq = t
                    break
        if not seq:
            for x, t in items:
                if t in HEADERLESS_UNITS:
                    continue
                if x < x0 - 15000 and re.fullmatch(r"\d{1,3}", t):
                    seq = t
                    break
        qty = None
        for x, t in sorted(items):
            if x > x0 + 100:
                q = parse_qty(t)
                if q is not None:
                    qty = q
                    break
        desc = (name + " " + spec).strip() if name and spec else (name or spec)
        if not desc or _is_sign_text(desc):
            continue
        out.append({"seq": int(seq) if seq.isdigit() else None,
                    "desc": desc, "unit": unit[1], "qty": qty,
                    "is_header": False, "table": table["id"], "stage": table["stage"]})
    return out


def parse_table(ents, table):
    """
    先把文字按 y 聚成「视觉行」，再把每个视觉行按 x 归入各列；
    以带序号的视觉行为记录锚点，把相邻的、无序号的文字行归入最近的锚点。
    这样既能合并拆成两行的物料描述，又不会把相邻行或图签文字串进来。
    """
    if table.get("headerless"):
        return parse_headerless(ents, table)
    segs = _split_segments(_seq_entities(ents, table))
    if not segs:
        return []
    bounds = table["bounds"]
    sc = table.get("scale", 1.0)
    # 多工程图：序号搜索会跨越相邻工程的表头混入其它表的数据段，
    # 只保留「首行序号紧贴本表表头」的段（6000*sc 内）。
    # 单工程图/跨页长表/1:2 缩放图框不打这个标，行为完全不变。
    if table.get("multi_project"):
        hy = table["header_y"]
        def _top(seg):
            return max(s["y"] for s in seg)
        near = [seg for seg in segs if 0 <= (hy - _top(seg)) <= 6000 * sc]
        if near:
            segs = near
    # 表头上方还可能有「图纸目录」等带序号的其它表格，序号列 x 相同会被
    # _seq_entities 一并抓进来（实测 NC26E761 设计图：page2 表头 y=47127，
    # 却混入了 y 55703~76503 的图纸目录 1~28）。这些远端段的 y 中点会把
    # 「段区间」算反、使本页 0 行。若存在紧贴本表表头的段，只保留表头下方
    # 及紧邻的段，丢弃远在表头上方的其它表格段。
    if len(segs) > 1:
        hy = table["header_y"]
        keep = [seg for seg in segs
                if max(s["y"] for s in seg) <= hy + 2000 * sc]
        if keep:
            segs = keep
    # 同一表头下还可能在「下方」混入另一张带序号的表：实测 NC26B009 施工图
    # 第2页（y=614、序号列 x=2948.9）正下方 y=470/350 的「图纸目录」序号列
    # x=2947.7 与本表几乎重合，被 _seq_entities 一起抓进来，多出 23 行目录。
    # 真正的本表段首行紧贴表头（dy 约 6），目录段首行远在 100 以外。
    # 当存在紧贴表头的段时，只保留离表头最近的那一段；
    # 阈值按实测行距自适应（扁图行距 4 → 容差 40），正常图不会误切跨页长表。
    if len(segs) > 1:
        hy = table["header_y"]
        pitch = table.get("row_pitch", 0.0) or 800.0
        near_tol = max(6000 * sc, 10 * pitch)
        def _seg_top(seg):
            return max(s["y"] for s in seg)
        near = [seg for seg in segs if 0 <= (hy - _seg_top(seg)) <= near_tol]
        if near:
            best = min(near, key=lambda seg: hy - _seg_top(seg))
            segs = [best]
    all_y = [s["y"] for seg in segs for s in seg]
    y_lo, y_hi = min(all_y) - 900 * sc, max(all_y) + 900 * sc

    # 图签行整行排除：扁表格里图签与最后一条材料 y 只差 1~2，
    # 若不过滤，物料描述末尾会混入设计师姓名（实测师大南路老图「毕倩如」）。
    # 先找签名标签（编制/校核/审核/日期…）所在的视觉 y，再把同 y 的人名一并排除。
    sign_ys = [e["y"] for e in ents
               if y_lo <= e["y"] <= y_hi and _is_sign_text(clean_text(e["t"]).strip())]
    # 极扁表格（实测 NC26H037 scale=0.01、行距 4）里标签与人名分处相邻两个视觉行，
    # 差距约半行（2），旧容差 0.6 抓不到，导致「殷 婷 / 李 颖」被当成 seq29 物料。
    # 只对扁表格放宽到半行距，正常表格仍保持 0.6，避免误删紧邻材料行。
    sign_tol = 0.6
    pitch0 = table.get("row_pitch", 0.0)
    if pitch0 and pitch0 < 100:
        sign_tol = max(0.6, min(pitch0 * 0.6, 300 * sc))

    items = []
    for e in ents:
        if not (table["x_left"] <= e["x"] <= table["x_right"]):
            continue
        if not (y_lo <= e["y"] <= y_hi):
            continue
        t = clean_text(e["t"]).strip()
        if not t:
            continue
        # 默认 0.6：签名标签与人名插入点 y 完全相同，而相邻材料行至少差 4，
        # 用 2 会误删紧邻的材料行（实测师大南路 DN40 被删）。
        # 扁表格用 sign_tol（半行距）覆盖「标签在上、人名在下一行」的排版。
        if any(abs(e["y"] - sy) <= sign_tol for sy in sign_ys):
            continue
        items.append((e["y"], e["x"], t))
    items.sort(key=lambda a: (-a[0], a[1]))

    # 行聚类容差：正常图用 300*sc；扁表格（行距很小）改用实测行距的一部分，
    # 避免把相邻材料行并成一条超长描述（实测 IE26I004 行距仅 8）。
    pitch = table.get("row_pitch", 0.0)
    line_tol = min(300 * sc, pitch * 0.5) if pitch else 300 * sc
    lines = []
    for it in items:
        if lines and abs(lines[-1]["y"] - it[0]) <= line_tol:
            lines[-1]["items"].append(it)
        else:
            lines.append({"y": it[0], "items": [it]})

    for ln in lines:
        ln["is_header_line"] = any(norm_header(t) in HEADER_KEYS for _, _, t in ln["items"])
        cols = {k: [] for k in bounds}
        for _, x, t in ln["items"]:
            for key, (blo, bhi) in bounds.items():
                if blo <= x < bhi:
                    # 超长的名称（实测 NC26E546「可燃气体探测器探头（含控制器）…
                    # C2-镀锌管」）左端会越过描述列左界、落进序号列。序号列里
                    # 的非数字文字不是序号也不是图签，并入描述列，避免整行漏项。
                    if key == "序号" and "物料描述" in cols \
                            and not re.fullmatch(r"\d{1,3}", t) \
                            and len(t) >= 2 and not _is_sign_text(t):
                        cols["物料描述"].append(t)
                    else:
                        cols[key].append(t)
                    break
        seqs = [t for t in cols.get("序号", []) if re.fullmatch(r"\d{1,3}", t)]
        ln["seq"] = int(seqs[0]) if seqs and not ln["is_header_line"] else None
        if ln["is_header_line"]:
            ln["descs"] = []
        elif table.get("layout") == "name-spec":
            # 新图框：成品表只取「名称 + 规格」两列，物料材质列（如 Q235B、
            # KTH350-10）不写入物料描述；名称列内部的下划线/空格原样保留。
            ln["descs"] = [t for key in ("名称", "规格")
                           for t in cols.get(key, [])
                           if len(t) >= 2 and not re.fullmatch(r"[\d.\s]+", t)
                           and not _is_sign_text(t)]
        elif table.get("layout") == "merged-spec":
            # 「名称及规格」合并列：成品描述就是这一列原样，忽略材料列。
            ln["descs"] = [t for t in cols.get("名称及规格", [])
                           if len(t) >= 2 and not re.fullmatch(r"[\d.\s]+", t)
                           and not _is_sign_text(t)]
        else:
            ln["descs"] = [t for t in cols.get("物料描述", [])
                           if len(t) >= 2 and not re.fullmatch(r"[\d.\s]+", t)
                           and not _is_sign_text(t)]
        units = [] if ln["is_header_line"] else [t for t in cols.get("单位", []) if _valid_unit(t)]
        ln["unit"] = units[0] if units else ""
        qtys = [] if ln["is_header_line"] else [
            q for q in (parse_qty(t) for t in cols.get("数量", [])) if q is not None]
        ln["qty"] = qtys[0] if qtys else None

    # 上下两段续表共用表头时，段区间用相邻段中点切开，避免同一视觉行被解析两次
    seg_ranges = []
    def _seg_boundary(cur, other):
        """两段在 y 上相邻时的分界线。

        segs 的顺序按序号走向，可能是从上到下（当前段在上方），也可能是从下到上
        （当前段在下方）。旧代码固定用「当前段最大 y + 另一段最小 y」求中点，
        在当前段位于上方时会错用两段的外侧边界，把当前段绝大部分行切掉
        （实测 NC26E546 施工图材料表 29 行只剩 1 行）。这里按相对位置取两段
        最近的内侧边界求中点。
        """
        cy = [s["y"] for s in cur]
        oy = [s["y"] for s in other]
        if min(cy) > max(oy):          # 当前段在上方
            return (min(cy) + max(oy)) / 2
        return (max(cy) + min(oy)) / 2  # 当前段在下方

    def _apply_boundary(lo, hi, ys, b):
        """把相邻段分界线只作用在当前段的外侧，避免反向截断本段行。"""
        if b <= min(ys):
            return max(lo, b), hi      # 邻段在下方：约束下界
        if b >= max(ys):
            return lo, min(hi, b)      # 邻段在上方：约束上界
        return lo, hi                  # 两段 y 重叠时不强行切割

    for k, seg in enumerate(segs):
        ys = [s["y"] for s in seg]
        lo, hi = min(ys) - 700 * sc, max(ys) + 700 * sc
        if k > 0:
            lo, hi = _apply_boundary(lo, hi, ys, _seg_boundary(seg, segs[k - 1]))
        if k + 1 < len(segs):
            lo, hi = _apply_boundary(lo, hi, ys, _seg_boundary(seg, segs[k + 1]))
        seg_ranges.append((lo, hi))

    rows = []
    for seg, (lo, hi) in zip(segs, seg_ranges):
        seg_lines = [ln for ln in lines
                     if lo <= ln["y"] <= hi and not ln["is_header_line"]]
        increasing_y = seg[0]["y"] < seg[-1]["y"]
        seg_lines.sort(key=lambda l: l["y"] if increasing_y else -l["y"])
        anchors = [i for i, ln in enumerate(seg_lines) if ln["seq"] is not None]
        if not anchors:
            continue
        # 无序号行分两类：分组标题（如「厨房部分」「调压前材料：」）应独立成行，
        # 其余（续行描述）才归给最近的材料锚点。
        # 材料表大标题（如「厨房工程（ID26E025）」）位于第一条材料之前，
        # 括号内是纯工程编号；数据区中部同形式的文字则是真正的分组标题，应保留。
        first_anchor_idx = anchors[0]

        def _desc_of(ln):
            return " ".join(x.strip() for x in ln["descs"]).strip()

        def _numbered_title_at_top(ln, idx):
            """位于第一条材料之前、括号内为纯工程编号的材料表大标题。"""
            if idx >= first_anchor_idx:
                return False
            d = _desc_of(ln)
            return bool(re.search(r"[（(][A-Z]{2}\d{2}[A-Z]\d{3}[）)]", d))

        def _standalone_header(ln, idx):
            if ln["seq"] is not None or ln["is_header_line"]:
                return False
            if ln["unit"] or ln["qty"] is not None:
                return False
            d = _desc_of(ln)
            if not d or not is_header_row(d, "", None):
                return False
            return not _numbered_title_at_top(ln, idx)

        standalone = {i for i, ln in enumerate(seg_lines) if _standalone_header(ln, i)}
        table_titles = {i for i, ln in enumerate(seg_lines)
                        if ln["seq"] is None and not ln["is_header_line"]
                        and not ln["unit"] and ln["qty"] is None
                        and _numbered_title_at_top(ln, i)}
        owner = {}
        for i, ln in enumerate(seg_lines):
            if i in standalone or i in table_titles or ln["seq"] is not None:
                continue
            if not (ln["descs"] or ln["unit"] or ln["qty"] is not None):
                continue
            owner[i] = min(anchors, key=lambda j: abs(seg_lines[j]["y"] - ln["y"]))

        def _line_desc(group):
            if table.get("layout") in ("name-spec", "merged-spec"):
                # 成品表格式：名称列原样（含内部空格/下划线）+ 单个空格 + 规格列原样，
                # 不拼接材料列，也不把内部空格换成下划线。
                # 例：热镀锌钢管_燃气专用 DN50（D60.3×3.8）
                return " ".join(d.strip() for ln in group
                                for d in ln["descs"]).strip()
            return "\n".join(d for ln in group for d in ln["descs"]).strip()

        made = {}   # idx -> row
        for idx in anchors:
            anchor = seg_lines[idx]
            extra = [seg_lines[i] for i, j in owner.items() if j == idx]
            group = [anchor] + extra
            group.sort(key=lambda l: -l["y"])       # 描述按视觉从上到下拼接
            desc = _line_desc(group)
            if not desc:
                continue
            unit = anchor["unit"] or next((ln["unit"] for ln in extra if ln["unit"]), "")
            qty = anchor["qty"]
            if qty is None:
                qty = next((ln["qty"] for ln in extra if ln["qty"] is not None), None)
            made[idx] = {
                "seq": anchor["seq"],
                "desc": desc,
                "unit": unit,
                "qty": qty,
                "is_header": is_header_row(desc, unit, qty),
                "table": table["id"],
                "stage": table["stage"],
                "_y": anchor["y"],
            }
        for i in standalone:
            ln = seg_lines[i]
            desc = _line_desc([ln])
            if not desc:
                continue
            made[i] = {
                "seq": None, "desc": desc, "unit": "", "qty": None,
                "is_header": True, "table": table["id"], "stage": table["stage"],
                "_y": ln["y"],
            }
        # 按视觉顺序（与 seg_lines 一致）输出
        order = {id(ln): n for n, ln in enumerate(seg_lines)}
        ordered = sorted(made.items(),
                         key=lambda kv: order.get(id(seg_lines[kv[0]]), 0))
        # 长型号串被拆成两行、各自带序号时合并（实测 NC25E096 竣工图调压柜）：
        # 图纸把「标准区域调压柜_0.2-0.4MPa_…_不带流量」写成序号3、把续文
        # 「计接口_不锈钢箱体（出口设定压力：20KPa）」另编序号4，且只有第4行
        # 有单位/数量。若按两个锚点输出，前者描述被截断、数量空，后者描述
        # 从半截开始，二者都无法与施工图完整描述匹配。
        # 判据刻意严格以免误并独立物料（实测 NC26B009 的「U型压力计」曾误并入
        # 上一行）：①前行无单位无数量且是含下划线的长型号串；②后行紧邻、
        # 序号恰好+1、有单位有数量；③后行描述以连接符 `_` 开头，或前行末尾
        # 与后行开头拼接后不产生重复/断裂（前行以截断词「不带流量」结尾、
        # 后行以「计接口」开头）；④后行不是常见独立物料开头。
        def _continuation(prev, nxt):
            p = str(prev.get("desc", "")).rstrip()
            n = str(nxt.get("desc", "")).strip()
            if not p or not n:
                return False
            # 前行以「_」结尾（下划线未闭合，明确是半个型号串）时，续行几乎
            # 必为补全；否则要求续行以连接符「_」或截断补全词开头。
            p_end_underscore = p.endswith("_")
            if not p_end_underscore and not n.startswith("_"):
                for cut, join in (("不带流量", "计接口"), ("不带", "")):
                    if p.endswith(cut) and (not join or n.startswith(join)):
                        return True
                return False
            return True

        merged = []
        k = 0
        while k < len(ordered):
            i, r = ordered[k]
            r_has = bool(r.get("unit")) or r.get("qty") is not None
            if (k + 1 < len(ordered) and r.get("seq") is not None
                    and not r.get("is_header")
                    and len(str(r.get("desc", ""))) >= 20
                    and "_" in str(r.get("desc", ""))):
                j, nx = ordered[k + 1]
                nx_has = bool(nx.get("unit")) or nx.get("qty") is not None
                # 两行中「恰好一行」有单位数量：另一行是被拆开的续文/前缀。
                # 竣工图是前行无单位数量、后行有；施工图是前行有、后行无
                # （单位数量 y 落在两行之间被归给前行）。两种都要合并。
                xor_qty = r_has != nx_has
                if (nx.get("seq") == r["seq"] + 1
                        and not nx.get("is_header")
                        and xor_qty
                        and abs(nx["_y"] - r["_y"]) <= 1.6 * (pitch or 800.0 * sc)
                        and _continuation(r, nx)
                        and not nx.get("desc", "").startswith(
                            ("DN", "PE", "20#", "U型"))):
                    r["desc"] = str(r["desc"]).rstrip() + str(nx["desc"]).strip()
                    if not r_has:       # 单位数量只在后行时沿用后行
                        r["unit"] = nx["unit"]
                        r["qty"] = nx["qty"]
                    k += 2
                    merged.append((i, r))
                    continue
            merged.append((i, r))
            k += 1
        ordered = merged
        for _, r in ordered:
            r.pop("_y", None)
            rows.append(r)
    return rows


def assign_groups(rows):
    """给每行标注所属分组（跨表/跨页继承最近的分组标题）。"""
    group = ""
    for r in rows:
        if r["is_header"]:
            group = r["desc"]
            r["group"] = group
        else:
            r["group"] = group
    return rows


def extract_rows(drawing, from_json=None, cache=None, stage="auto", tables=None,
                 project_no=None):
    ents, meta = load_entities(drawing, from_json=from_json, cache=cache)
    detected = detect_tables(ents)
    # 编号过滤留痕：调用方要靠 excluded_nos 区分「整张图都是别的编号工程」
    # （如 IC26E333 任务喂进 IC26E335 配套图）与「本工程图但图签没写编号」，
    # 前者不能在筛空后回退全取，否则等于又把外工程材料量并回来。
    pf = {"want": (project_no or "").strip().upper(), "all_nos": [],
          "excluded_nos": [], "kept_unnumbered": 0}
    # 一张 DWG 混放多个工程时，按项目编号精确剔除别的工程的表（实测 NC25E096
    # 施工图含 NC24H337 外管配合表）。编号唯一可靠，优先于工程名。
    if project_no:
        want = project_no.strip().upper()
        numbered = [t for t in detected if t.get("no")]
        if numbered:
            # 只保留编号等于目标的表；无编号的表保留（老图纸图签可能没写编号），
            # 交由后续工程名/阶段筛选处理。这样既不混入别工程，也不误删本工程表。
            pf["all_nos"] = sorted({t["no"].upper() for t in numbered})
            pf["excluded_nos"] = sorted({
                t["no"].upper() for t in numbered if t["no"].upper() != want})
            pf["kept_unnumbered"] = sum(1 for t in detected if not t.get("no"))
            detected = [t for t in detected
                        if not t.get("no") or t["no"].upper() == want]
    chosen = [t for t in detected if t["id"] in tables] if tables else \
             [t for t in detected if stage == "auto" or t["stage"] == stage]
    if not chosen and tables is None and stage != "auto":
        # 图签缺少阶段标注时退化为全部表，避免静默产出空表
        chosen = detected
    # 手动指定表编号时，按用户给出的顺序拼接（可调整左右页先后）；
    # 自动选表时按检测顺序（先 y 后 x）。
    if tables:
        by_id = {t["id"]: t for t in chosen}
        chosen = [by_id[i] for i in tables if i in by_id]
    else:
        # 无「第X页」标注时按序号走向/连贯性决定多表拼接顺序
        chosen = order_tables(chosen)
    rows = []
    for t in chosen:
        rows.extend(parse_table(ents, t))
    assign_groups(rows)
    return {"meta": {k: v for k, v in meta.items() if k != "entities"},
            "tables": [{k: v for k, v in t.items() if k != "bounds"} for t in detected],
            "selected": [t["id"] for t in chosen],
            "project_filter": pf,
            "rows": rows}


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _ids(s):
    return [int(x) for x in s.split(",") if x.strip()] if s else None


def main(argv=None):
    p = argparse.ArgumentParser(description="识别并提取 DWG 图纸中的材料表")
    p.add_argument("command", choices=("inspect", "extract"))
    p.add_argument("drawing", help="DWG/DXF 路径；配 --from-json 时仅为标识，可任意填")
    p.add_argument("--from-json", help="使用 inspect --cache 保存的实体 JSON，离线解析")
    p.add_argument("--cache", help="把实体缓存写入该 JSON 文件")
    p.add_argument("--stage", default="auto", choices=("auto", "竣工图", "施工图"))
    p.add_argument("--tables", help="手动指定表编号，逗号分隔，如 1,2（配合 inspect 使用）")
    p.add_argument("--project-no", dest="project_no",
                   help="按图签「项目编号」过滤表，只提取该工程的表（一张 DWG 混放多工程时用，如 NC25E096）")
    p.add_argument("--out", help="extract 结果 JSON 输出路径（不指定则打印到 stdout）")
    args = p.parse_args(argv)

    ids = _ids(args.tables)
    if args.command == "inspect":
        ents, meta = load_entities(args.drawing, from_json=args.from_json, cache=args.cache)
        tables = detect_tables(ents)
        print("图纸：%s" % meta.get("drawing", args.drawing))
        print("文字实体：%d 个；检测到材料表：%d 张" % (len(ents), len(tables)))
        for t in tables:
            rows = parse_table(ents, t)
            filled = [r for r in rows if r["desc"]]
            print("  #%d  [%s%s]  编号=%s  工程=%s  %s | 表头y=%.0f  序号列x=%.0f  比例=%.2f  有效行=%d  首行=%s" % (
                t["id"], t["stage"], "(继承)" if t.get("stage_inherited") else "",
                t.get("no") or "(无)", t.get("project") or "(未标注)",
                t["title"] or "(未取到表名)", t["header_y"],
                t["anchors"]["序号"], t.get("scale", 1.0), len(filled),
                repr(filled[0]["desc"])[:46] if filled else "-"))
        nos = {t["no"] for t in tables if t.get("no")}
        if len(nos) > 1:
            print("\n⚠ 检测到多个项目编号：%s —— 请用 --project-no <编号> 只提取目标工程的表，"
                  "避免混入其它工程。" % ", ".join(sorted(nos)))
        print("\n提示：用 --tables 指定表号，或用 --project-no 按工程编号过滤；extract 输出 JSON 供导入脚本使用。")
        return 0

    result = extract_rows(args.drawing, from_json=args.from_json, cache=args.cache,
                          stage=args.stage, tables=ids, project_no=args.project_no)
    payload = json.dumps(result, ensure_ascii=False, indent=1)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(payload)
        print("已输出 %d 行 -> %s" % (len(result["rows"]), args.out))
        print("选用表：%s" % result["selected"])
    else:
        print(payload)
    return 0


if __name__ == "__main__":
    sys.exit(main())
