#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
kb.py —— 一个部门/个人都能用的 AI 知识库小工具（只用 Python 自带库）。

一句话：资料按类目归位、登记成台账、抽出全文供搜索、问答结论回流成页；
改共享文件一律先“提案”，合并脚本先出预览码再落盘，还能撤销。

常用命令（在知识库根目录下运行）：
  python kb.py init            向导式建库
  python kb.py demo            在一个演示目录里把整套流程跑一遍
  python kb.py stats           看一眼库的家底
  python kb.py add 文件 ...    把一份文件收进库（复制副本+生成入库提案）
  python kb.py extract         抽全文（增量，只抽新增/变化的）
  python kb.py search 词 ...   查全文 / 台账
  python kb.py propose-page ... 生一张结论页提案（共享文件走提案-合并）
  python kb.py settle ...      统一沉淀出口：一次补齐页面/总索引/首页/别名/全文五联
  python kb.py merge --proposal 提案.json --dry            预览，出12位校验码
  python kb.py merge --proposal 提案.json --preview-code 码  正式合并
  python kb.py undo P-260101-01                            撤销（先预览，加 --confirm-undo 才恢复）
  python kb.py checkup         体检并出一份报告
  python kb.py brief 主题      打一个速读包
"""
from __future__ import annotations

import argparse
import codecs
import datetime as _dt
import hashlib
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import time
import zipfile
from contextlib import contextmanager
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as _xml_escape

APP_VERSION = "1.3.0"

# ---------------------------------------------------------------------------
# 默认配置（全部可改；写到库根目录 config.json 后，以 config.json 为准）
# ---------------------------------------------------------------------------
DEFAULT_CONFIG = {
    "kb_name": "我的知识库",
    "paths": {
        "index": "00_索引",          # 编译层：台账、结论页、全文库、提案箱
        "inbox": "99_回流",          # 回流层：单次问答结论与核实记录
        "archive": "90_归档",        # 归档层
        "backup": "00_索引/_备份",   # 合并前自动备份
    },
    "categories": [
        {"code": "01", "name": "台账与清单"},
        {"code": "02", "name": "技术资料"},
        {"code": "03", "name": "运行记录"},
        {"code": "04", "name": "备件与物资"},
        {"code": "05", "name": "安全管理"},
        {"code": "06", "name": "体系与标准化"},
        {"code": "07", "name": "预算与费用"},
        {"code": "08", "name": "人员与培训"},
        {"code": "09", "name": "汇报总结"},
        {"code": "10", "name": "部门事务"},
    ],
    "line_codes": ["全线", "A线", "B线"],
    "security_levels": ["可共享", "受控", "绝密"],
    "credibility_levels": ["实测", "文档", "扫描件", "待确认"],
    "date_suffix": "-%y%m%d",
    "index_columns": [
        "相对路径", "一级目录", "文件日期", "产线", "设备",
        "密级", "版本", "主题标签", "可信度", "关联结论页", "更新日期",
        "状态", "复核日期",
    ],
    "index_statuses": ["现行", "作废", "待确认"],
    "alias_file": "检索关键词别名.xlsx",
    "homepage_prefix": "首页-知识库导航-",
    "index_file": "资料总索引.xlsx",
    "fixed_name_files": ["规则-资料管理员.md", "资料总索引.xlsx"],
    "page_prefixes": {"摘要": "摘要-", "综合": "综合-", "回流": "", "边界": "边界-"},
    "max_extract_mb": 80,
    "sensitive_keywords": ["身份证", "银行账号", "口令", "密码", "工资", "薪酬",
                           "合同", "报价", "手机号", "联系电话", "人员评价",
                           "绩效考核", "人事档案", "保密协议"],
}

# 索引列的固定键序（与 index_columns 一一对应）
INDEX_KEYS = ["relpath", "category", "filedate", "line", "machine",
              "security", "version", "tag", "credibility", "page", "updated",
              "status", "review"]

INDEX_HEADER_DEFAULT = DEFAULT_CONFIG["index_columns"]


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------
def now_str() -> str:
    return _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_yymmdd() -> str:
    return _dt.datetime.now().strftime("%y%m%d")


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


class KBError(Exception):
    pass


def find_root(start: str | None = None) -> Path:
    """从当前目录往上找带 config.json 的目录，就是知识库根。"""
    p = Path(start or os.getcwd()).resolve()
    for cur in [p, *p.parents]:
        if (cur / "config.json").is_file():
            return cur
    raise KBError("没找到知识库：当前目录没有 config.json。请先进到知识库根目录，或先跑 python kb.py init。")


class KB:
    def __init__(self, root: Path, cfg: dict):
        self.root = root
        self.cfg = cfg

    # ---- 路径 ----
    @property
    def index_dir(self) -> Path:
        return self.root / self.cfg["paths"]["index"]

    @property
    def inbox_dir(self) -> Path:
        return self.root / self.cfg["paths"]["inbox"]

    @property
    def backup_dir(self) -> Path:
        return self.root / self.cfg["paths"]["backup"]

    @property
    def prop_box(self) -> Path:
        return self.index_dir / "_提案收件箱"

    @property
    def index_path(self) -> Path:
        return self.index_dir / self.cfg["index_file"]

    @property
    def alias_path(self) -> Path:
        return self.index_dir / self.cfg.get("alias_file", "检索关键词别名.xlsx")

    @property
    def homepage_prefix(self) -> str:
        return self.cfg.get("homepage_prefix", "首页-知识库导航-")

    @property
    def fulltext_dir(self) -> Path:
        return self.index_dir / "全文库"

    @property
    def ft_db(self) -> Path:
        return self.fulltext_dir / "全文库.sqlite"

    @property
    def log_path(self) -> Path:
        return self.index_dir / f"_写入日志-{today_yymmdd()}.md"

    def business_dirs(self) -> list[Path]:
        out = []
        for c in self.cfg["categories"]:
            d = self.root / f"{c['code']}_{c['name']}"
            if d.is_dir():
                out.append(d)
        ad = self.root / self.cfg["paths"]["archive"]
        if ad.is_dir():
            out.append(ad)
        return out

    def category_dir(self, code_or_name: str) -> Path:
        for c in self.cfg["categories"]:
            dname = f"{c['code']}_{c['name']}"
            if code_or_name in (c["code"], c["name"], dname):
                return self.root / dname
        raise KBError(f"没有这个类目：{code_or_name}。可选：{', '.join(c['code'] + c['name'] for c in self.cfg['categories'])}")

    def inside(self, base: Path, target: Path) -> bool:
        try:
            target.resolve().relative_to(base.resolve())
            return True
        except ValueError:
            return False

    def safe_rel(self, raw: str, base: Path | None = None, label: str = "路径") -> tuple[str, Path]:
        """把相对路径规范成库内路径；绝对路径、盘符、.. 越界一律拒绝。返回(相对库根的路径, 完整路径)。"""
        if not isinstance(raw, str) or not raw.strip():
            raise KBError(f"{label}不能为空。")
        s = raw.strip().replace("\\", "/")
        if s.startswith("/") or s.startswith("//") or re.match(r"^[A-Za-z]:", s):
            raise KBError(f"{label}必须写知识库里面的相对路径，不能写绝对路径：{raw}")
        parts = [x for x in s.split("/") if x not in ("", ".")]
        if not parts or any(x == ".." for x in parts):
            raise KBError(f"{label}不能带 ..（不许跑到知识库外面）：{raw}")
        base = base or self.root
        target = base.joinpath(*parts)
        if not self.inside(self.root, target) or not self.inside(base, target):
            raise KBError(f"{label}跑到知识库外面了，拒收：{raw}")
        rel = target.resolve().relative_to(self.root.resolve()).as_posix()
        return rel, target

    def norm_rel(self, p: Path) -> str:
        try:
            return p.resolve().relative_to(self.root.resolve()).as_posix()
        except ValueError:
            raise KBError(f"这个路径不在知识库里面，拒收：{p}")


# ---------------------------------------------------------------------------
# 最小 xlsx 读写（不依赖任何第三方包）
# ---------------------------------------------------------------------------
def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _xlsx_cell(ref: str, val) -> str:
    if val is None:
        val = ""
    s = _xml_escape(str(val))
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{s}</t></is></c>'


def _xlsx_sheet_xml(header: list[str], rows: list[list]) -> str:
    all_rows = [header] + [list(r) for r in rows]
    parts = []
    for i, row in enumerate(all_rows, start=1):
        cells = "".join(_xlsx_cell(f"{_col_letter(j)}{i}", v) for j, v in enumerate(row, start=1))
        parts.append(f'<row r="{i}">{cells}</row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(parts)}</sheetData></worksheet>')


def write_xlsx_sheets(path: Path, sheets: list[tuple[str, list[str], list[list]]]) -> None:
    """把多张表写成 .xlsx（inlineStr 方式，Excel/WPS 都能打开）。sheets=[(表名, 表头, 行列表)]。"""
    if not sheets:
        raise KBError("写 xlsx 至少要有一张表。")
    sheets_xml = []
    wb_sheets = []
    rels = []
    overrides = []
    for i, (name, header, rows) in enumerate(sheets, start=1):
        safe_name = re.sub(r'[\\/*?:\[\]]+', "_", str(name or f"Sheet{i}"))[:31] or f"Sheet{i}"
        sheets_xml.append((f"xl/worksheets/sheet{i}.xml", _xlsx_sheet_xml(header, rows)))
        wb_sheets.append(f'<sheet name="{_xml_escape(safe_name)}" sheetId="{i}" r:id="rId{i}"/>')
        rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
        overrides.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    wb_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
              f'<sheets>{"".join(wb_sheets)}</sheets></workbook>')
    wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               + "".join(rels) + '</Relationships>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                 '</Relationships>')
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                     + "".join(overrides) + '</Types>')
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f"{path.name}.tmp-{os.getpid()}")
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", content_types)
            z.writestr("_rels/.rels", root_rels)
            z.writestr("xl/workbook.xml", wb_xml)
            z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            for arc, xml in sheets_xml:
                z.writestr(arc, xml)
        os.replace(tmp, path)
    except Exception:
        _cleanup_tmp(tmp)
        raise


def write_xlsx(path: Path, header: list[str], rows: list[list], sheet_name: str = "总索引") -> None:
    """把表头和行写成 .xlsx（单张表；多张表用 write_xlsx_sheets）。"""
    write_xlsx_sheets(path, [(sheet_name, header, rows)])


_NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

# 解压/XML 尺寸上限（防“压缩包炸弹”把内存撑爆）
MAX_ZIP_MEMBER = 200 * 1024 * 1024
MAX_ZIP_TOTAL = 400 * 1024 * 1024


def _zip_guard(z: zipfile.ZipFile, path: Path | None = None) -> None:
    total = 0
    for info in z.infolist():
        total += info.file_size
        if info.file_size > MAX_ZIP_MEMBER or total > MAX_ZIP_TOTAL:
            name = path.name if path else "压缩包"
            raise KBError(f"{name} 解开后太大（单个上限 {MAX_ZIP_MEMBER // (1024 * 1024)}MB、合计上限 {MAX_ZIP_TOTAL // (1024 * 1024)}MB），跳过不抽。")


def _xlsx_sheets(z: zipfile.ZipFile, names: list[str]) -> list[tuple[str, str]]:
    """按 workbook.xml 里登记的顺序返回 [(表名, 包内路径)]。"""
    sheets: list[tuple[str, str]] = []
    if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
        try:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            RNS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
            rmap = {r.get("Id"): r.get("Target") for r in rels.findall(f"{RNS}Relationship")}
            RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            for s in wb.iter(f"{_NS_MAIN}sheet"):
                tgt = rmap.get(s.get(RID), "")
                if not tgt:
                    continue
                if not tgt.startswith("xl/"):
                    tgt = "xl/" + tgt.lstrip("/")
                tgt = tgt.replace("/./", "/")
                if tgt in names:
                    sheets.append((s.get("name", "Sheet"), tgt))
        except Exception:
            sheets = []
    if not sheets:
        sheets = [(f"Sheet{i+1}", n) for i, n in
                  enumerate(sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)))]
    return sheets


def read_xlsx(path: Path) -> list[list[str]]:
    """读第一张工作表，返回二维字符串列表。"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        _zip_guard(z, path)
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(f"{_NS_MAIN}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{_NS_MAIN}t")))
        # 按工作簿登记顺序找第一张表
        sheets = _xlsx_sheets(z, names)
        if not sheets:
            raise KBError(f"读不了 {path.name}：里面没有工作表")
        root = ET.fromstring(z.read(sheets[0][1]))
        rows: list[list[str]] = []
        for row in root.iter(f"{_NS_MAIN}row"):
            vals: list[str] = []
            for c in row.findall(f"{_NS_MAIN}c"):
                t = c.get("t", "")
                ref = c.get("r", "A1")
                m = re.match(r"([A-Z]+)", ref)
                col = 0
                for ch in (m.group(1) if m else "A"):
                    col = col * 26 + (ord(ch) - 64)
                while len(vals) < col:
                    vals.append("")
                if t == "inlineStr":
                    v = "".join(x.text or "" for x in c.iter(f"{_NS_MAIN}t"))
                elif t == "s":
                    vnode = c.find(f"{_NS_MAIN}v")
                    try:
                        v = shared[int(vnode.text)] if vnode is not None else ""
                    except Exception:
                        v = ""
                else:
                    vnode = c.find(f"{_NS_MAIN}v")
                    v = vnode.text if vnode is not None and vnode.text is not None else ""
                vals[col - 1] = v
            rows.append(vals)
        return rows


def read_xlsx_sheets(path: Path) -> dict[str, list[list[str]]]:
    """读全部工作表，返回 {表名: 二维字符串列表}（按工作簿顺序）。"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        _zip_guard(z, path)
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(f"{_NS_MAIN}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{_NS_MAIN}t")))
        out: dict[str, list[list[str]]] = {}
        for sname, target in _xlsx_sheets(z, names):
            root = ET.fromstring(z.read(target))
            rows: list[list[str]] = []
            for row in root.iter(f"{_NS_MAIN}row"):
                vals: list[str] = []
                for c in row.findall(f"{_NS_MAIN}c"):
                    t = c.get("t", "")
                    ref = c.get("r", "A1")
                    m = re.match(r"([A-Z]+)", ref)
                    col = 0
                    for ch in (m.group(1) if m else "A"):
                        col = col * 26 + (ord(ch) - 64)
                    while len(vals) < col:
                        vals.append("")
                    if t == "inlineStr":
                        v = "".join(x.text or "" for x in c.iter(f"{_NS_MAIN}t"))
                    elif t == "s":
                        vnode = c.find(f"{_NS_MAIN}v")
                        try:
                            v = shared[int(vnode.text)] if vnode is not None else ""
                        except Exception:
                            v = ""
                    else:
                        vnode = c.find(f"{_NS_MAIN}v")
                        v = vnode.text if vnode is not None and vnode.text is not None else ""
                    vals[col - 1] = v
                rows.append(vals)
            out[sname] = rows
        return out


def load_index(kb: KB) -> tuple[list[str], list[dict]]:
    """返回 (表头, 行字典列表)。表头字段与 INDEX_KEYS 一一对应。

    先按表头列名取列：认得出任何一个已知列名就按名字映射；缺列/重列报中文错。
    表头一个已知列名都认不出（旧表/无表头）时才按位置兼容旧表。
    """
    if not kb.index_path.is_file():
        return list(kb.cfg["index_columns"]), []
    try:
        raw = read_xlsx(kb.index_path)
    except KBError:
        raise
    except OSError as e:
        msg = _occupied_msg(e, kb.index_path.name)
        if msg:
            raise KBError(msg) from e
        raise KBError(f"读不了资料总索引（{kb.index_path.name}）：{type(e).__name__}: {e}。文件可能损坏，可从 00_索引/_备份 里找一份恢复。") from e
    if not raw:
        return list(kb.cfg["index_columns"]), []
    header = [h.strip() for h in raw[0]]
    cols = kb.cfg["index_columns"]
    # 列名 → 表头位置；同一列名出现两次直接报错
    pos_by_name: dict[str, int] = {}
    duplicates: list[str] = []
    for j, h in enumerate(header):
        if not h:
            continue
        if h in pos_by_name:
            duplicates.append(h)
        else:
            pos_by_name[h] = j
    if duplicates:
        raise KBError(f"台账表头里列名重复了：{', '.join(dict.fromkeys(duplicates))}。请在 Excel/WPS 里改成不重复的列名。")
    recognized = [c for c in cols if c in pos_by_name]
    if len(cols) > len(INDEX_KEYS):
        raise KBError("config.json 里的 index_columns 列数超过了脚本支持的固定键数，请对照 kb/config.example.json 核对。")
    out: list[dict] = []
    if recognized:
        missing = [c for c in cols if c not in pos_by_name]
        if missing:
            raise KBError(f"台账缺列：{', '.join(missing)}。请在 Excel/WPS 里恢复列名，不要删列/改列名；改坏了可从 00_索引/_备份 里的旧表恢复。")
        for r in raw[1:]:
            if not any(x.strip() for x in r):
                continue
            d = {k: "" for k in INDEX_KEYS}
            for i, c in enumerate(cols):
                j = pos_by_name[c]
                d[INDEX_KEYS[i]] = (r[j] if j < len(r) else "").strip()
            out.append(d)
    else:
        # 表头一个已知列名都认不出（旧表/无表头）：按位置读，保持兼容
        for r in raw[1:]:
            if not any(x.strip() for x in r):
                continue
            d = {k: "" for k in INDEX_KEYS}
            for i, k in enumerate(INDEX_KEYS[:len(cols)]):
                d[k] = (r[i] if i < len(r) else "").strip()
            out.append(d)
    return header, out


def _cleanup_tmp(p: Path) -> None:
    try:
        if p.exists():
            p.unlink()
    except OSError:
        pass


def _occupied_msg(e: OSError, name: str) -> str:
    """文件被占用（共享冲突/拒绝访问）时返回中文提示；不是占用问题返回空串。"""
    if getattr(e, "winerror", None) in (32, 5) or getattr(e, "errno", None) == 13:
        return f"{name} 正被 Excel/WPS 之类程序打开着，把这个文件关掉后重跑这条命令。"
    return ""


def save_index(kb: KB, rows: list[dict]) -> None:
    """原子写台账：先写同目录临时文件，写完再替换正式文件；被占用给中文提示。"""
    cols = kb.cfg["index_columns"]
    keys = INDEX_KEYS[:len(cols)]
    data = [[r.get(k, "") for k in keys] for r in rows]
    target = kb.index_path
    tmp = target.with_name(f"{target.name}.tmp-{os.getpid()}")
    try:
        write_xlsx(tmp, cols, data, sheet_name="总索引")
        os.replace(tmp, target)
    except OSError as e:
        _cleanup_tmp(tmp)
        msg = _occupied_msg(e, target.name)
        if msg:
            raise KBError(msg) from e
        raise


# ---------------------------------------------------------------------------
# 正文抽取（只用自带库；PDF 为“软依赖”：有组件就抽，没有就登记为待抽）
# ---------------------------------------------------------------------------
TEXT_EXT = {".txt", ".md", ".csv", ".json", ".log", ".py", ".ini", ".yml", ".yaml"}


def _extract_xlsx(path: Path):
    """返回 (pages[(loc,text)], cells[(sheet,row,col,val)])"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        _zip_guard(z, path)
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(f"{_NS_MAIN}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{_NS_MAIN}t")))
        sheets = _xlsx_sheets(z, names)
        pages, cells = [], []
        for sname, spath in sheets:
            if spath not in names:
                continue
            root = ET.fromstring(z.read(spath))
            lines = []
            for row in root.iter(f"{_NS_MAIN}row"):
                vals = []
                for c in row.findall(f"{_NS_MAIN}c"):
                    t = c.get("t", "")
                    if t == "inlineStr":
                        v = "".join(x.text or "" for x in c.iter(f"{_NS_MAIN}t"))
                    else:
                        vn = c.find(f"{_NS_MAIN}v")
                        raw = vn.text if vn is not None and vn.text is not None else ""
                        if t == "s":
                            try:
                                v = shared[int(raw)]
                            except Exception:
                                v = ""
                        else:
                            v = raw
                    if v == "":
                        continue
                    vals.append(v)
                    ref = c.get("r", "A1")
                    m = re.match(r"([A-Z]+)(\d+)", ref)
                    if m:
                        col, rnum = 0, 0
                        for ch in m.group(1):
                            col = col * 26 + (ord(ch) - 64)
                        rnum = int(m.group(2))
                        cells.append((sname, rnum, col, v))
                if vals:
                    lines.append("\t".join(vals))
            pages.append((f"Sheet:{sname}", "\n".join(lines)))
        return pages, cells


def _extract_docx(path: Path):
    with zipfile.ZipFile(path) as z:
        _zip_guard(z, path)
        try:
            xml = z.read("word/document.xml")
        except KeyError:
            return [], []
        root = ET.fromstring(xml)
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        lines = []
        for p in root.iter(f"{W}p"):
            txt = "".join(t.text or "" for t in p.iter(f"{W}t"))
            if txt.strip():
                lines.append(txt)
        for tbl in root.iter(f"{W}tbl"):
            for tr in tbl.iter(f"{W}tr"):
                cells = []
                for tc in tr.iter(f"{W}tc"):
                    cells.append("".join(t.text or "" for t in tc.iter(f"{W}t")))
                if any(c.strip() for c in cells):
                    lines.append("\t".join(cells))
        text = "\n".join(lines)
        # 简单分段：每 120 行一段
        pages = []
        chunk = 120
        for i in range(0, max(len(lines), 1), chunk):
            seg = "\n".join(lines[i:i + chunk])
            pages.append((f"第{i//chunk + 1}段", seg))
        return pages, []


def _extract_pptx(path: Path):
    pages = []
    with zipfile.ZipFile(path) as z:
        _zip_guard(z, path)
        slides = sorted(
            (n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
            key=lambda n: int(re.search(r"slide(\d+)", n).group(1)),
        )
        A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        for n in slides:
            root = ET.fromstring(z.read(n))
            txt = "\n".join(t.text or "" for t in root.iter(f"{A}t") if (t.text or "").strip())
            idx = int(re.search(r"slide(\d+)", n).group(1))
            pages.append((f"第{idx}页", txt))
    return pages, []


def _import_pymupdf():
    """依次试 pymupdf（新名）和 fitz（旧名），顺手压掉弃用警告。"""
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            import pymupdf  # type: ignore
            return pymupdf
        except Exception:
            pass
        try:
            import fitz  # type: ignore
            return fitz
        except Exception:
            return None


def _extract_pdf(path: Path):
    """软依赖：依次试 PyMuPDF(fitz) → pypdf → 系统 pdftotext；都没有返回 None。"""
    mod = _import_pymupdf()
    if mod is not None:
        try:
            doc = mod.open(str(path))
            pages = [(f"第{i+1}页", doc.load_page(i).get_text() or "") for i in range(doc.page_count)]
            doc.close()
            return pages, [], "fitz"
        except Exception:
            pass
    try:
        from pypdf import PdfReader  # type: ignore
        r = PdfReader(str(path))
        pages = [(f"第{i+1}页", (pg.extract_text() or "")) for i, pg in enumerate(r.pages)]
        return pages, [], "pypdf"
    except Exception:
        pass
    exe = shutil.which("pdftotext")
    if exe:
        try:
            out = subprocess.run([exe, "-layout", str(path), "-"], capture_output=True, timeout=120).stdout.decode("utf-8", "ignore")
            parts = out.split("\f")
            pages = [(f"第{i+1}页", t) for i, t in enumerate(parts) if t.strip()]
            return pages, [], "pdftotext"
        except Exception:
            pass
    return None, [], ""


def _read_text_file(path: Path) -> str:
    """读纯文本：认 BOM，UTF-8 不行就按 GB18030（兼容 GBK）试，不乱码。"""
    data = path.read_bytes()
    if data.startswith(codecs.BOM_UTF8):
        return data.decode("utf-8-sig", errors="replace")
    if data.startswith(codecs.BOM_UTF16_LE) or data.startswith(codecs.BOM_UTF16_BE):
        return data.decode("utf-16", errors="replace")
    for enc in ("utf-8", "gb18030"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def extract_any(path: Path):
    """返回 (pages, cells, engine)；pages 为 None 表示这个文件现阶段抽不了。出错直接抛出，由调用方记“失败”。"""
    ext = path.suffix.lower()
    if ext == ".xlsx":
        p, c = _extract_xlsx(path)
        return p, c, "xlsx"
    if ext == ".docx":
        p, c = _extract_docx(path)
        return p, c, "docx"
    if ext == ".pptx":
        p, c = _extract_pptx(path)
        return p, c, "pptx"
    if ext == ".pdf":
        return _extract_pdf(path)
    if ext in TEXT_EXT:
        try:
            t = _read_text_file(path)
        except Exception:
            t = ""
        return [("全文", t)], [], "text"
    return None, [], ""


def _sensitive_keywords(kb: KB) -> list[str]:
    """配置里的敏感词清单；配置缺了或格式不对就退回默认清单。"""
    kws = kb.cfg.get("sensitive_keywords")
    if not isinstance(kws, list) or not kws:
        kws = DEFAULT_CONFIG["sensitive_keywords"]
    return [str(x) for x in kws if str(x).strip()]


def scan_sensitive(kb: KB, src: Path) -> tuple[str, str]:
    """扫文件名和能读出来的正文；返回 (命中的词, 位置[文件名/正文])，没命中返回 ("", "")。抽不出正文不报错。"""
    kws = _sensitive_keywords(kb)
    name = src.name
    for kw in kws:
        if kw in name:
            return kw, "文件名"
    body = ""
    try:
        pages, _, _ = extract_any(src)
        if pages:
            body = "\n".join(t or "" for _, t in pages)
    except Exception:
        body = ""
    for kw in kws:
        if kw in body:
            return kw, "正文"
    return "", ""


# ---------------------------------------------------------------------------
# 全文库（sqlite + FTS5 trigram）
# ---------------------------------------------------------------------------
def _init_ft_schema(con: sqlite3.Connection) -> None:
    con.executescript("""
    CREATE TABLE IF NOT EXISTS docs(
        relpath TEXT PRIMARY KEY, sha TEXT, size INTEGER, mtime REAL,
        category TEXT, line TEXT, machine TEXT, security TEXT, credibility TEXT,
        status TEXT, pages INTEGER, chars INTEGER, engine TEXT, updated TEXT
    );
    CREATE TABLE IF NOT EXISTS pages(doc_id TEXT, loc TEXT, text TEXT);
    CREATE TABLE IF NOT EXISTS cells(doc_id TEXT, sheet TEXT, row INTEGER, col INTEGER, value TEXT);
    CREATE INDEX IF NOT EXISTS idx_pages_doc ON pages(doc_id);
    CREATE INDEX IF NOT EXISTS idx_cells_doc ON cells(doc_id);
    """)
    try:
        con.execute("CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(doc_id UNINDEXED, loc UNINDEXED, text, tokenize='trigram')")
    except sqlite3.OperationalError:
        # 旧 sqlite 没有 trigram，降级用 unicode61（对中文按字切分也能用）
        con.execute("CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(doc_id UNINDEXED, loc UNINDEXED, text)")
    con.commit()


def open_db(kb: KB) -> sqlite3.Connection:
    """打开全文库；发现文件被写坏（不是数据库）时先改名备份，再重建空库并提示重抽。"""
    kb.fulltext_dir.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(kb.ft_db), timeout=5)
    try:
        con.execute("PRAGMA busy_timeout=5000")
        _init_ft_schema(con)
        chk = con.execute("PRAGMA quick_check").fetchone()
        if not chk or str(chk[0]).lower() != "ok":
            raise sqlite3.DatabaseError("quick_check 未通过")
        return con
    except sqlite3.DatabaseError as e:
        try:
            con.close()
        except Exception:
            pass
        bak = kb.ft_db.with_name(f"全文库-损坏备份-{_dt.datetime.now().strftime('%y%m%d-%H%M%S')}.sqlite")
        try:
            os.replace(kb.ft_db, bak)
        except OSError:
            pass
        con = sqlite3.connect(str(kb.ft_db), timeout=5)
        con.execute("PRAGMA busy_timeout=5000")
        _init_ft_schema(con)
        print(f"【提示】全文库文件坏了（{e}），旧文件已挪到 {bak.name}，并重建了一个空库；请重新跑一遍 kb.py extract 把正文补抽回来。", file=sys.stderr)
        return con


def _index_meta(kb: KB) -> dict[str, dict]:
    _, rows = load_index(kb)
    return {r["relpath"]: r for r in rows}


def cmd_extract(kb: KB, rebuild: bool = False, only: list[str] | None = None) -> dict:
    """抽全文：一个文件坏了只记“失败”，不影响别的文件；超大的记“超限跳过”；删掉的文件清掉旧记录。"""
    with _locked(kb):
        con = open_db(kb)
        try:
            meta = _index_meta(kb)
            files = []
            scan_dirs = list(kb.business_dirs())
            for extra in (kb.inbox_dir, kb.index_dir / "摘要页", kb.index_dir / "综合页"):
                if extra.is_dir():
                    scan_dirs.append(extra)
            for d in scan_dirs:
                for f in d.rglob("*"):
                    if f.is_file() and not f.name.startswith("~$"):
                        files.append(f)
            stats = {"新增": 0, "更新": 0, "未变": 0, "待抽": 0, "失败": 0, "跳过": 0, "已移除": 0}
            limit = kb.cfg.get("max_extract_mb", 80) * 1024 * 1024
            failed: list[tuple[str, str, str]] = []
            skipped: list[tuple[str, int]] = []
            seen: set[str] = set()
            docs_cols = ("INSERT OR REPLACE INTO docs VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)")
            for f in files:
                try:
                    rel = kb.norm_rel(f)
                except KBError:
                    continue
                if only and not any(o in rel for o in only):
                    continue
                seen.add(rel)
                try:
                    size = f.stat().st_size
                    mtime = f.stat().st_mtime
                    sha = sha256_file(f)
                except OSError:
                    continue
                old = con.execute("SELECT sha, status FROM docs WHERE relpath=?", (rel,)).fetchone()
                if old and old[0] == sha and not rebuild and old[1] == "已抽":
                    stats["未变"] += 1
                    continue
                m = meta.get(rel, {})
                base_cols = (rel, sha, size, mtime, m.get("category", ""), m.get("line", ""), m.get("machine", ""),
                             m.get("security", ""), m.get("credibility", ""))
                if size > limit:
                    stats["跳过"] += 1
                    skipped.append((rel, size))
                    for t in ("pages", "cells", "pages_fts"):
                        con.execute(f"DELETE FROM {t} WHERE doc_id=?", (rel,))
                    con.execute(docs_cols, base_cols + ("超限跳过", 0, 0, "", now_str()))
                    con.commit()
                    continue
                if old:
                    stats["更新"] += 1
                else:
                    stats["新增"] += 1
                try:
                    pages, cells, engine = extract_any(f)
                    if pages is not None and sum(len((t or "").strip()) for _, t in pages) == 0:
                        pages = None   # 没有文字层（扫描件/加密件/空文件）
                    for t in ("pages", "cells", "pages_fts"):
                        con.execute(f"DELETE FROM {t} WHERE doc_id=?", (rel,))
                    if pages is None:
                        stats["待抽"] += 1
                        con.execute(docs_cols, base_cols + ("待抽", 0, 0, "", now_str()))
                    else:
                        nchar = 0
                        for loc, text in pages:
                            if not text:
                                continue
                            nchar += len(text)
                            con.execute("INSERT INTO pages VALUES (?,?,?)", (rel, loc, text))
                            con.execute("INSERT INTO pages_fts(doc_id, loc, text) VALUES (?,?,?)", (rel, loc, text))
                        for (sname, r, c, v) in cells:
                            con.execute("INSERT INTO cells VALUES (?,?,?,?,?)", (rel, sname, r, c, v))
                        con.execute(docs_cols, base_cols + ("已抽", len(pages), nchar, engine, now_str()))
                    con.commit()
                except Exception as e:
                    stats["失败"] += 1
                    failed.append((rel, type(e).__name__, str(e)[:120]))
                    try:
                        con.rollback()
                        for t in ("pages", "cells", "pages_fts"):
                            con.execute(f"DELETE FROM {t} WHERE doc_id=?", (rel,))
                        con.execute(docs_cols, base_cols + ("失败", 0, 0, type(e).__name__, now_str()))
                        con.commit()
                    except Exception:
                        pass
            # 磁盘上已经没有的文件，把旧记录清掉（只在全量抽取时做，--only 不动没扫到的）
            if not only:
                for (rp,) in con.execute("SELECT relpath FROM docs").fetchall():
                    if rp not in seen:
                        for t in ("pages", "cells", "pages_fts"):
                            con.execute(f"DELETE FROM {t} WHERE doc_id=?", (rp,))
                        con.execute("DELETE FROM docs WHERE relpath=?", (rp,))
                        stats["已移除"] += 1
                con.commit()
        finally:
            con.close()
    if skipped:
        print("以下文件超过 max_extract_mb，这轮跳过了（已在全文库记成“超限跳过”，体检单列）：", file=sys.stderr)
        for rel, size in skipped:
            print(f"  - {rel}（{size / 1024 / 1024:.1f} MB）", file=sys.stderr)
    if failed:
        print("以下文件抽取失败（已在全文库记成“失败”，不影响别的文件）：", file=sys.stderr)
        for rel, ename, msg in failed:
            print(f"  - {rel}（{ename}：{msg}）", file=sys.stderr)
    return stats


def _fts_available(con: sqlite3.Connection) -> bool:
    try:
        con.execute("SELECT count(*) FROM pages_fts WHERE pages_fts MATCH '\"a\"'").fetchone()
        return True
    except sqlite3.OperationalError:
        return False


def _like_escape(s: str) -> str:
    return s.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def search_pages(kb: KB, query: str, limit: int = 10, security_max: str | None = None) -> dict:
    """全文检索：≥3 字的词走全文索引；短词或没有索引时用模糊匹配兜底。"""
    tokens = [t for t in re.split(r"\s+", (query or "").strip()) if t]
    if not tokens:
        return {"命中": [], "命中数": 0, "候选数": 0, "方式": "", "说明": "空查询"}
    con = open_db(kb)
    try:
        allowed = None
        if security_max is not None and security_max != "全量":
            levels = kb.cfg.get("security_levels", [])
            if security_max not in levels:
                raise KBError(f"密级上限「{security_max}」不在配置的密级里：{' / '.join(levels)}（从宽到严）；不想限制请写 全量。")
            allowed = set(levels[:levels.index(security_max) + 1])
        meta = _index_meta(kb) if allowed is not None else None
        hits: list[tuple] = []
        method = ""
        try:
            if all(len(t) >= 3 for t in tokens):
                expr = " AND ".join('"' + t.replace('"', '""') + '"' for t in tokens)
                q = ("""SELECT p.doc_id, p.loc, p.text FROM pages_fts f JOIN pages p
                        ON p.doc_id = f.doc_id AND p.loc = f.loc
                        WHERE pages_fts MATCH ? LIMIT ?""")
                try:
                    cur = con.execute(q, (expr, limit * 4))
                    hits = cur.fetchall()
                    method = "全文索引"
                except sqlite3.OperationalError:
                    hits = []
            if not hits:
                method = "模糊匹配"
                where = " AND ".join("text LIKE ? ESCAPE '\\'" for _ in tokens)
                hits = con.execute(f"SELECT doc_id, loc, text FROM pages WHERE {where} LIMIT ?",
                                   tuple(f"%{_like_escape(t)}%" for t in tokens) + (limit * 4,)).fetchall()
        finally:
            pass
    finally:
        con.close()

    out = []
    for doc_id, loc, text in hits:
        if allowed is not None:
            sec = (meta.get(doc_id, {}).get("security") or "").strip()
            if sec not in allowed:
                continue
        # 截摘录
        pos = -1
        for t in tokens:
            pos = text.find(t)
            if pos >= 0:
                break
        if pos < 0:
            pos = 0
        start = max(0, pos - 60)
        snip = text[start:start + 200].replace("\n", " ").strip()
        out.append({"文件": doc_id, "位置": loc, "摘录": ("…" if start > 0 else "") + snip})
        if len(out) >= limit:
            break
    return {"命中": out, "命中数": len(out), "候选数": len(hits), "方式": method}


def search_index(kb: KB, query: str = "", line: str = "", category: str = "", limit: int = 20) -> list[dict]:
    _, rows = load_index(kb)
    out = []
    for r in rows:
        hay = " ".join(r.values())
        if query and not all(t in hay for t in query.split()):
            continue
        if line and line not in r.get("line", ""):
            continue
        if category and category not in r.get("category", ""):
            continue
        out.append(r)
        if len(out) >= limit:
            break
    return out


# ---------------------------------------------------------------------------
# 建库
# ---------------------------------------------------------------------------
TASK_BOARD_HEAD = """# 任务板（先写先占）

规则：认领人在下表登记即生效；状态＝待认领 / 进行中 / 待审 / 待拍板 / 已完成；超 24 小时未动可被他人回收。

| 编号 | 主题 | 认领人 | 状态 | 产出/结果 | 备注 |
|---|---|---|---|---|---|
"""

ALIAS_HEADER = ["编号", "类别", "主题/设备", "标准词", "别名/同义词（中文）",
                "英文/缩写/符号写法", "建议查询组合（按需试）", "依据文件/位置", "备注"]
VERIFY_HEADER = ["题号", "建议查询", "产线过滤", "预期命中", "实测结果", "结果", "备注"]


def render_homepage(cfg: dict, date_yymmdd: str | None = None) -> str:
    dd = date_yymmdd or today_yymmdd()
    return (f"# {cfg.get('homepage_prefix', '首页-知识库导航-')}{dd}\n\n"
            "> 本页是知识库首页：现行结论页都从这里挂链；每日版按日期命名。\n"
            "> 新建或替换页面统一走 `python kb.py settle`，由脚本自动挂链。\n\n"
            "## 一、结论页\n\n"
            "| 主题 | 页面 | 摘要 |\n|---|---|---|\n")


def init_kb(root: Path, cfg: dict, quiet: bool = False, force: bool = False) -> KB:
    root.mkdir(parents=True, exist_ok=True)
    cfg_path = root / "config.json"
    if cfg_path.exists() and not force:
        raise KBError(f"这个目录已经有知识库了（{cfg_path.name} 已存在）。重新初始化会覆盖你的配置；"
                      f"确认要覆盖请加 --force（旧配置会先备份到 {cfg['paths']['backup']}/ 下）。")
    if cfg_path.exists() and force:
        try:
            bakdir = root / cfg["paths"]["backup"] / f"旧配置-{_dt.datetime.now().strftime('%y%m%d-%H%M%S')}"
            bakdir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(cfg_path, bakdir / "config-旧.json")
            if not quiet:
                print(f"【提示】旧 config.json 已备份到：{bakdir.relative_to(root)}", file=sys.stderr)
        except Exception:
            pass
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    kb = KB(root, cfg)
    # 目录
    for c in cfg["categories"]:
        (root / f"{c['code']}_{c['name']}").mkdir(parents=True, exist_ok=True)
    for k in ("index", "inbox", "archive", "backup"):
        (root / cfg["paths"][k]).mkdir(parents=True, exist_ok=True)
    for sub in ("摘要页", "综合页", "全文库", "_提案收件箱/payload", "_提案收件箱/_已处理",
                "_提案收件箱/_回执", "_提案收件箱/_拒收", "_提案收件箱/预览"):
        (kb.index_dir / sub).mkdir(parents=True, exist_ok=True)
    if not kb.index_path.is_file():
        save_index(kb, [])
    tb = kb.index_dir / "_任务板.md"
    if not tb.is_file():
        tb.write_text(TASK_BOARD_HEAD, encoding="utf-8")
    lg = kb.log_path
    if not lg.is_file():
        lg.write_text("# 写入日志 " + today_yymmdd() + "\n\n| 时间 | 提案编号 | 提出者 | 动作 | 目标 | 改前SHA256(前12) | 改后SHA256(前12) | 备份 |\n|---|---|---|---|---|---|---|---|\n",
                      encoding="utf-8")
    # 规则文件（从配置生成，不写死任何具体规定）
    rule = kb.index_dir / cfg["fixed_name_files"][0]
    if not rule.is_file():
        rule.write_text(render_rules(cfg), encoding="utf-8")
    # 协作约定模板（角色、密级上限留空给用户自己填）
    agree = kb.index_dir / "协作约定.md"
    if not agree.is_file():
        agree.write_text(render_agreement(cfg), encoding="utf-8")
    # 当日首页（五联之一：页面挂链用）
    home = kb.index_dir / f"{kb.homepage_prefix}{today_yymmdd()}.md"
    if not home.is_file() and not list(kb.index_dir.glob(f"{kb.homepage_prefix}*.md")):
        home.write_text(render_homepage(cfg), encoding="utf-8")
    # 检索关键词别名表（五联之一：检索别名＋实测验证）
    if not kb.alias_path.is_file():
        write_xlsx_sheets(kb.alias_path, [
            ("关键词别名", ALIAS_HEADER, []),
            ("检索验证", VERIFY_HEADER, []),
        ])
    open_db(kb).close()
    if not quiet:
        print(f"【成功】知识库已建好：{root}")
        print(f"   类目 {len(cfg['categories'])} 个，索引表 {kb.index_path.name}，全文库目录 {kb.fulltext_dir.name}")
    return kb


def render_rules(cfg: dict) -> str:
    cats = "\n".join(f"- {c['code']}_{c['name']}" for c in cfg["categories"])
    lines = "\n".join(f"- {x}" for x in cfg["line_codes"])
    secs = " / ".join(cfg["security_levels"])
    creds = " ＞ ".join(cfg["credibility_levels"])
    return f"""# 规则-资料管理员（{cfg['kb_name']}）

> 本文件由建库向导生成，是所有接入者进库必读的第一份文件。规则只管“角色”，不管“用哪家工具”，可随时按自家情况改。

## 一、检索顺序与证据口径
1. 先读本规则与 `{cfg['paths']['index']}\\{cfg['index_file']}`，再查 `{cfg['paths']['index']}\\{cfg.get('alias_file', '检索关键词别名.xlsx')}`（关键词别名表）；
2. 查法的顺序：关键词精确（全文库 FTS／LIKE＋检索别名表）→ 主引擎语义判读（摘要页／综合页）→ 双链与引用追溯；库内脚本目前只提供关键词全文检索与别名建议，不另设语义／图谱检索工具；
3. 关键结论至少要有两个独立来源，不足就标“待确认”；
4. 回答只认库内证据：不凭会话记忆或模型记忆补结论；库外知识（个人经验、模型常识、未入库资料）必须显式标“库外”或“待确认”，不得混充库内结论；
5. 关键结论的出处写到“文件名＋页码或工作表＋原文引句”；查不到就直说查不到，不拿相近内容凑数。

## 二、可信度分级（从高到低）
{creds}
回答时语气不得超过证据强度；没查到就说没查到。

## 三、产线/条线代号
{lines}
（按本单位实际改 `config.json` 里的 `line_codes`。）

## 四、保密红线（最高优先级，触发即停）
密级分三级：{secs}。
- “绝密”不进库、不联网、不给任何接入方；
- “受控”只在本地用，不交云端与速读端；
- 含证件号、账号口令、联系方式的台账按“受控”处理；
- 敏感词清单在 `config.json` 的 `sensitive_keywords`：add 入库时脚本自动按清单拦截，确需入库用 `--allow-sensitive`。

## 五、写回与统一沉淀出口（2026-12-26 版口径）
- **主引擎新建／替换页面（结论页、摘要页、综合页、日报等）一律走统一沉淀出口**：`python kb.py settle ...`。先 `--dry` 零落盘预览拿 12 位校验码，再带 `--confirm --preview-code` 正式落盘；不再自己往 `{cfg['paths']['inbox']}\\` 或页面目录里直写文件，也不许只报“已做”就算入库；脚本不可用时只报“待补”。
- **速读端结论也只走统一沉淀出口**：速读端（只读型工具）出的结论仅限可共享级，由用户转交主引擎，经 `settle` 落库并补齐五联；`{cfg['paths']['inbox']}\\` 下的结论页同样不得手工直写。
- **五联清单（缺一不算关单）**：①页面本体 ②总索引行（含 `状态`、`复核日期`）③当日首页 `{cfg['homepage_prefix']}YYMMDD.md` 挂链 ④`{cfg.get('alias_file', '检索关键词别名.xlsx')}` 的检索别名＋实测验证 ⑤全文库单件增量＋检索验证通过；落盘后回读五项才算入库。
- **页面前缀自动分流**：标题以 `摘要-` 开头自动落 `{cfg['paths']['index']}\\摘要页\\`，以 `综合-` 开头自动落 `{cfg['paths']['index']}\\综合页\\`，其余默认落 `{cfg['paths']['inbox']}\\`；显式写 `--dir` 时按指定的来，文件名缺前缀会自动补上。
- **共享文件改已有内容**：总索引、已有页面、规则文件一律走“提案 → 合并脚本”（`propose-page` / `merge`），不直接改；提案先 `--dry` 拿码再带码合并。
- **旧页被替代要留标注**：新结论取代旧页时，用 `python kb.py supersede --old 旧页 --new 新页`（先 `--dry` 拿码再 `--confirm --preview-code`）：旧页首行加“> ⚠️ 已被 [[新页名]] 替代｜仅留痕，不作引用依据”，正文不改不删；新页在关联处写“替代 [[旧页名]]”；总索引旧行的 `状态` 列改“作废”（`版本` 列仍记原版）。脚本不可用时只报“待补”。
- **库外边界**：交付目录、报告目录、备份目录只作留底，不是知识库正件；月度体检、缺口清单、新鲜度清单、恢复演练等操作报表出在库外留底（`checkup` 默认写到库根同级的 `<库名>-操作报表` 目录），本身不作知识库正文页；其中要沉淀的结论仍走统一沉淀出口另建页。库外存量文件不回补、密级不放宽。

## 六、摘要页四段固定
1. 核心结论；2. 关键实体（至少 3 个）；3. 与其他页面的关联（[[页面名]]）；4. 原文引用位置。

## 七、命名
我方新建或改写的文件一律 `中文名-YYMMDD`，改内容同步改日期；两个固定名文件（{ '、'.join(cfg['fixed_name_files']) }）只改正文里的版本/日期。
同一天同名：追加时间戳，不覆盖、不静默跳过。

## 八、分类
{cats}

## 九、不删除
不物理删、不送回收站；要清走先问，同意后走同盘根“待删备份-YYMMDD”“待删-YYMMDD”中转。

## 十、角色（只认角色、不认产品）
- 主引擎（本地读写型）：读写底座、出结论页、日常问答、定稿；
- 提案写回端：通读、摘录、出初稿，只提提案，不直接合并共享文件；
- 速读端：只拿打包好的速读资料，不碰受控与绝密，不直接写库；它出的结论由用户转交主引擎，经统一沉淀出口落库；
- 具体谁挂哪个角色、给什么密级上限，见 `{cfg['paths']['index']}\\协作约定.md`（建库时已生成一份空表，按需填）或你自己写的接入说明。
"""


def render_agreement(cfg: dict) -> str:
    secs = " / ".join(cfg["security_levels"])
    return f"""# 协作约定（{cfg['kb_name']}）

> 建库时自动生成的空表。按你们自己的情况填；不填也能用，只是“谁能看什么”靠口头约定。

## 一、角色与密级上限

| 接入方（人 / 工具） | 角色（主引擎 / 提案写回端 / 速读端） | 密级上限（{secs}） | 备注 |
|---|---|---|---|
|  |  |  |  |
|  |  |  |  |

## 二、冲突听谁的（从高到低）

主人最新口头指令 → 本约定与规则文件 → 更接近原始资料的一方 → 任务板先登记方 → 主引擎裁定。

## 三、补充约定（按需写）

- 
"""


def ask(prompt: str, default: str) -> str:
    try:
        s = input(f"{prompt}（回车用默认：{default}）\n> ").strip()
    except EOFError:
        s = ""
    return s or default


def cmd_init(args) -> int:
    root = Path(args.path or os.getcwd()).resolve()
    cfg = json.loads(json.dumps(DEFAULT_CONFIG, ensure_ascii=False))
    if not args.yes and sys.stdin.isatty():
        print("=== 建库向导（一路回车就是默认，想改就照提示敲）===")
        cfg["kb_name"] = ask("1/5 这个库叫什么名字", cfg["kb_name"])
        cats = ask("2/5 分哪几个类目（用逗号隔开，编号自动编 01、02…）",
                   ",".join(c["name"] for c in cfg["categories"]))
        names = [x.strip() for x in re.split(r"[,，、]", cats) if x.strip()]
        if names:
            cfg["categories"] = [{"code": f"{i+1:02d}", "name": n} for i, n in enumerate(names)]
        else:
            print("【提示】类目留空了，已用默认类目。")
        lines = ask("3/5 产线/条线代号（逗号隔开，第一项建议写“全线”）", ",".join(cfg["line_codes"]))
        lns = [x.strip() for x in re.split(r"[,，、]", lines) if x.strip()]
        if lns:
            cfg["line_codes"] = lns
        else:
            print("【提示】产线代号留空了，已用默认值。")
        sec = ask("4/5 密级分几档（逗号隔开，从宽到严）", ",".join(cfg["security_levels"]))
        scs = [x.strip() for x in re.split(r"[,，、]", sec) if x.strip()]
        if scs:
            cfg["security_levels"] = scs
        else:
            print("【提示】密级留空了，已用默认值。")
        ds = ask("5/5 文件名日期后缀格式（%y%m%d 是六位年月日，如 -260101）", cfg["date_suffix"])
        cfg["date_suffix"] = ds
    elif not args.yes:
        print("【提示】当前不是可交互的终端（脚本/管道），已跳过 5 个提问、按默认配置建库；要改就编辑 config.json，或加 --name。")
    if args.name:
        cfg["kb_name"] = args.name
    kb = init_kb(root, cfg, force=getattr(args, "force", False))
    print("下一步：python kb.py demo  看整套流程跑一遍；或 python kb.py add 你的文件 --category 02")
    return 0


def cmd_demo(args) -> int:
    """把整套流程跑一遍：默认建在系统临时目录的演示库里，不碰你自己的库。"""
    import tempfile
    if getattr(args, "path", None):
        base = Path(args.path).resolve()
        if (base / "config.json").is_file():
            raise KBError(f"{base} 里已经有知识库了（有 config.json），演示不能在这儿跑，免得碰你的数据；换一个空目录。")
        if base.exists() and any(base.iterdir()):
            base = base.with_name(base.name + "-" + _dt.datetime.now().strftime("%H%M%S"))
    else:
        base = Path(tempfile.mkdtemp(prefix="kb-demo-"))
    cfg = json.loads(json.dumps(DEFAULT_CONFIG, ensure_ascii=False))
    cfg["kb_name"] = "演示知识库"
    kb = init_kb(base, cfg, quiet=True)
    src_dir = base / "_演示源文件"
    src_dir.mkdir(exist_ok=True)
    (src_dir / "A线烘箱操作要点-261225.md").write_text(
        "# A线烘箱操作要点\n\n烘箱共 7 个区段，每区独立送风。外排风手动风门位于箱体北侧，停链夹前须确认风门开度。\n\n"
        "热风循环风机轴承温度不得超过 90℃，升温速率不大于 5℃/min。\n\n张力辊点检：每班听音、每周测振。\n",
        encoding="utf-8")
    (src_dir / "备件清单示例-261225.csv").write_text(
        "编码,名称,规格,库存,备注\nB001,烘箱循环风机皮带,SPB-2500,2,易损\nB002,张力辊轴承,6206,4,通用\n",
        encoding="utf-8")
    (src_dir / "台账示例-261225.txt").write_text(
        "资产编号,设备名称,所在线,型号\nEQ-001,横向拉伸机,A线,TDO-7\nEQ-002,收卷机,A线,RW-2\n",
        encoding="utf-8")

    def hr(t):
        print("\n" + "=" * 60 + f"\n{t}\n" + "=" * 60)

    old = os.getcwd()
    # 演示里的子进程输出按 UTF-8 读回；Windows 重定向时默认可能是 GBK，这里统一给子进程定编码
    os.environ["PYTHONIOENCODING"] = "utf-8"
    os.chdir(base)
    try:
        hr("① 建库完成：目录骨架、索引表、规则文件、全文库都已就位")
        print("   ", base)
        for f in sorted(src_dir.iterdir()):
            r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "add", str(f),
                                "--category", "02", "--line", "A线", "--machine", "烘箱", "--tag", "演示"],
                               capture_output=True, text=True, encoding="utf-8", errors="replace")
            print("   add:", f.name, "→", (r.stdout.strip().splitlines() or [""])[-1]
                  if r.returncode == 0 else r.stderr.strip())
        hr("② 入库提案进了提案箱，先 --dry 预览拿校验码，再带码正式合并")
        box = kb.prop_box
        props = sorted(x for x in box.glob("提案-*.json"))
        for p in props:
            r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "merge", "--proposal", str(p), "--dry"],
                               capture_output=True, text=True, encoding="utf-8", errors="replace")
            m = re.search(r"校验码[:：]\s*([0-9a-f]{12})", r.stdout)
            print(r.stdout.strip())
            if m:
                r2 = subprocess.run([sys.executable, str(Path(__file__).resolve()), "merge", "--proposal", str(p),
                                     "--preview-code", m.group(1)], capture_output=True, text=True, encoding="utf-8", errors="replace")
                print(r2.stdout.strip())
        hr("③ 抽全文（增量）")
        r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "extract"], capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        hr("④ 查全文：搜“风门”")
        r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "search", "风门"], capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        hr("⑤ 出一张结论页（先写草稿 → 生提案 → 合并）")
        draft = base / "_演示草稿.md"
        draft.write_text(
            "# 摘要-烘箱要点-261225\n\n执行：演示｜2026-12-25｜依据：A线烘箱操作要点-261225.md\n\n"
            "## 1. 核心结论\n7 个区段，外排风风门在箱体北侧，升温≤5℃/min，轴承≤90℃。\n\n"
            "## 2. 关键实体\n烘箱、外排风风门、张力辊\n\n## 3. 关联\n[[首页-知识库导航]]\n\n"
            "## 4. 原文引用\nA线烘箱操作要点-261225.md 第 3、5 行\n", encoding="utf-8")
        r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "propose-page", "--dir", "摘要页",
                             "--name", "摘要-烘箱要点-261225.md", "--src", str(draft), "--proposer", "演示"],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        newp = None
        mm = re.search(r"(提案-[^\s]+\.json)", r.stdout)
        if mm:
            newp = box / mm.group(1)
        if newp and newp.exists():
            r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "merge", "--proposal", str(newp), "--dry"],
                               capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r.stdout.strip())
            m = re.search(r"校验码[:：]\s*([0-9a-f]{12})", r.stdout)
            if m:
                r2 = subprocess.run([sys.executable, str(Path(__file__).resolve()), "merge", "--proposal", str(newp),
                                     "--preview-code", m.group(1)], capture_output=True, text=True, encoding="utf-8", errors="replace")
                print(r2.stdout.strip())
        hr("⑥ 统一沉淀出口：一次补齐五联（页面＋总索引＋首页＋别名＋全文库）")
        draft2 = base / "_演示沉淀草稿.md"
        draft2.write_text(
            "热风循环风机轴承温度不得超过 90℃，每班听音、每周测振；发现异响先停机再查。\n", encoding="utf-8")
        settle_base = [sys.executable, str(Path(__file__).resolve()), "settle",
                       "--title", "热风循环风机点检要点", "--src", str(draft2),
                       "--aliases", "热风循环风机;循环风机;风机轴承温度",
                       "--basis", "A线烘箱操作要点-261225.md", "--summary", "风机轴承温度上限与点检频次",
                       "--security", "可共享", "--credibility", "文档", "--line", "A线",
                       "--machine", "烘箱", "--actor", "演示", "--dry"]
        r = subprocess.run(settle_base, capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        m = re.search(r"校验码[:：]\s*([0-9a-f]{12})", r.stdout)
        if m:
            r2 = subprocess.run(settle_base[:-1] + ["--confirm", "--preview-code", m.group(1)],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r2.stdout.strip() or r2.stderr.strip())
        hr("⑦ 旧页被替代：旧页首行加标注、新页写替代关系、总索引旧行状态改作废")
        draft3 = base / "_演示修订草稿.md"
        draft3.write_text(
            "热风循环风机点检周期修订为每班听音、每周测振；轴承温度上限仍为 90℃。\n", encoding="utf-8")
        settle2 = [sys.executable, str(Path(__file__).resolve()), "settle",
                   "--title", "热风循环风机点检要点（修订）", "--src", str(draft3),
                   "--aliases", "热风循环风机;循环风机;点检周期",
                   "--basis", "A线烘箱操作要点-261225.md", "--summary", "风机点检周期修订版",
                   "--security", "可共享", "--credibility", "文档", "--line", "A线",
                   "--machine", "烘箱", "--actor", "演示", "--dry"]
        r = subprocess.run(settle2, capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        m = re.search(r"校验码[:：]\s*([0-9a-f]{12})", r.stdout)
        if m:
            r2 = subprocess.run(settle2[:-1] + ["--confirm", "--preview-code", m.group(1)],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r2.stdout.strip() or r2.stderr.strip())
            dd = today_yymmdd()
            sup_base = [sys.executable, str(Path(__file__).resolve()), "supersede",
                        "--old", f"热风循环风机点检要点-{dd}", "--new", f"热风循环风机点检要点（修订）-{dd}",
                        "--actor", "演示", "--dry"]
            r3 = subprocess.run(sup_base, capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r3.stdout.strip())
            m3 = re.search(r"校验码[:：]\s*([0-9a-f]{12})", r3.stdout)
            if m3:
                r4 = subprocess.run(sup_base[:-1] + ["--confirm", "--preview-code", m3.group(1)],
                                    capture_output=True, text=True, encoding="utf-8", errors="replace")
                print(r4.stdout.strip() or r4.stderr.strip())
        hr("⑧ 打一个速读包")
        out = base / "速读包-烘箱.md"
        r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "brief", "烘箱 风门", "--out", str(out)],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        hr("⑨ 体检")
        r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "checkup"], capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(r.stdout.strip())
        hr("⑩ 撤销演示：把刚才那张摘要页撤掉")
        pid = None
        for rc in (kb.prop_box / "_回执").glob("回执-*.md"):
            t = rc.read_text(encoding="utf-8")
            if "新页面" in t and "摘要页" in t:
                pid = rc.stem.replace("回执-", "")
        if pid:
            r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "undo", pid], capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r.stdout.strip())
            r = subprocess.run([sys.executable, str(Path(__file__).resolve()), "undo", pid, "--confirm-undo"], capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(r.stdout.strip())
            print("撤销后摘要页还在不在：", (kb.index_dir / "摘要页" / "摘要-烘箱要点-261225.md").exists())
        print("回执：", len(list((kb.prop_box / "_回执").glob("回执-*.md"))), "份；写入日志与备份都在 00_索引 下。演示到这儿结束。")
        print("\n演示库位置：", base)
        print("你可以照着 docs/02-怎么用.md 在自己的库里做同样的事。")
    finally:
        os.chdir(old)
    return 0


# ---------------------------------------------------------------------------
# 入库（复制副本 + 生成提案）
# ---------------------------------------------------------------------------
def next_proposal_no(kb: KB) -> str:
    day = today_yymmdd()
    pat = re.compile(rf"P-{day}-(\d+)")
    mx = 0
    paths = list(kb.prop_box.rglob("*"))
    lg = kb.index_dir / f"_写入日志-{day}.md"
    if lg.is_file():
        paths.append(lg)
    for p in paths:
        if p.is_file() and p.suffix in (".json", ".md", ".txt"):
            try:
                txt = p.read_text(encoding="utf-8", errors="ignore")
            except Exception:
                continue
            for m in pat.finditer(txt):
                mx = max(mx, int(m.group(1)))
    return f"P-{day}-{mx + 1:02d}"


def _safe_name_part(s: str) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s or "")).strip(" .")
    return s[:40] or "本人"


def _write_proposal(kb: KB, proposer: str, basis: str, actions: list[dict], note: str = "") -> Path:
    pid = next_proposal_no(kb)
    prop = {"id": pid, "proposer": proposer, "created": now_str(), "basis": basis, "note": note, "actions": actions}
    out = kb.prop_box / f"提案-{pid}-{_safe_name_part(proposer)}.json"
    out.write_text(json.dumps(prop, ensure_ascii=False, indent=2), encoding="utf-8")
    return out


def _warn_enum(kb: KB, name: str, value: str, allowed: list[str]) -> None:
    if value and allowed and value not in allowed:
        print(f"【提示】{name}「{value}」不在配置里的可选值中（{'、'.join(allowed)}），已照收；若是笔误请改配置或重来。", file=sys.stderr)


def _find_same_content(kb: KB, src_size: int, src_sha: str) -> str:
    """在业务目录里找内容一样的文件（先比大小再比指纹，快）。"""
    for d in kb.business_dirs():
        for f in d.rglob("*"):
            if not f.is_file() or f.name.startswith("~$"):
                continue
            try:
                if f.stat().st_size != src_size:
                    continue
                if sha256_file(f) == src_sha:
                    return kb.norm_rel(f)
            except (OSError, KBError):
                continue
    return ""


def cmd_add(args) -> int:
    kb = _load_kb()
    src = Path(args.file).resolve()
    if not src.is_file():
        raise KBError(f"找不到文件：{src}")
    allow_sensitive = getattr(args, "allow_sensitive", False)
    kw_hit, where = scan_sensitive(kb, src)
    if kw_hit and not allow_sensitive:
        raise KBError(
            f"【敏感词拒收】这份文件命中敏感词「{kw_hit}」（在{where}里），默认不收进库，也没生成副本和提案。"
            "请先核对密级：含绝密信息的不进库；确需入库且确认不含绝密后，加 --allow-sensitive 再跑一次。")
    if allow_sensitive and kw_hit:
        print("【提醒】已按 --allow-sensitive 放行这份文件；请自己确认密级，按“受控/绝密”规则保管，不得外发。")
    _warn_enum(kb, "产线", args.line, kb.cfg["line_codes"])
    _warn_enum(kb, "密级", args.security, kb.cfg["security_levels"])
    _warn_enum(kb, "可信度", args.credibility, kb.cfg["credibility_levels"])
    with _locked(kb):
        cat = args.category or kb.cfg["categories"][0]["code"]
        cdir = kb.category_dir(cat)
        sub = cdir
        if args.subpath:
            _, sub = kb.safe_rel(args.subpath, base=cdir, label="子目录")
        src_sha = sha256_file(src)
        src_size = src.stat().st_size
        dst = sub / src.name
        if dst.exists() and sha256_file(dst) == src_sha:
            print(f"库里已有同名同内容的文件：{kb.norm_rel(dst)}，不重复收。")
            return 0
        same = _find_same_content(kb, src_size, src_sha)
        if same:
            print(f"库里已有同内容的文件（只是文件名不同）：{same}，不重复收。确需再存一份请先改名。")
            return 0
        sub.mkdir(parents=True, exist_ok=True)
        if dst.exists():
            stem, suf = src.stem, src.suffix
            dst = sub / f"{stem}-{_dt.datetime.now().strftime('%H%M%S')}{suf}"
        shutil.copy2(src, dst)
        rel = kb.norm_rel(dst)
        sha = sha256_file(dst)
        row = {
            "相对路径": rel, "一级目录": kb.norm_rel(cdir), "文件日期": args.date or "",
            "产线": args.line or kb.cfg["line_codes"][0], "设备": args.machine or "",
            "密级": args.security or kb.cfg["security_levels"][0], "版本": args.version or "",
            "主题标签": args.tag or "", "可信度": args.credibility or kb.cfg["credibility_levels"][0],
            "关联结论页": args.page or "",
            "更新日期": _dt.datetime.now().strftime("%Y-%m-%d"),
            "状态": "现行", "复核日期": _dt.datetime.now().strftime("%Y-%m-%d"),
        }
        prop = _write_proposal(kb, args.proposer, args.basis or "入库验收", [{
            "type": "追加索引行", "row": row, "sha256": sha
        }], note=args.note or "")
    print(f"已复制副本：{rel}（{src_size} 字节，SHA256 {sha[:12]}…）")
    print(f"已生成入库提案：{prop.relative_to(kb.root)}")
    print(f"下一步：python kb.py merge --proposal \"{prop}\" --dry   → 拿校验码 → 带 --preview-code 正式合并")
    return 0


def cmd_propose_page(args) -> int:
    kb = _load_kb()
    src = Path(args.src).resolve()
    if not src.is_file():
        raise KBError(f"找不到草稿文件：{src}")
    name = (args.name or "").strip()
    if not name.endswith(".md") or "/" in name or "\\" in name or name.startswith("."):
        raise KBError("页面文件名只收一个不带路径的 .md 文件名，例如 摘要-烘箱要点-260101.md")
    _rel_dir, sub = kb.safe_rel(args.dir, base=kb.index_dir, label="页面目录")
    try:
        content = src.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        raise KBError(f"草稿不是 UTF-8 编码的文本：{src.name}。请用 UTF-8 另存后再提。")
    rel, target = kb.safe_rel(name, base=sub, label="页面路径")
    if target.exists() and not args.replace:
        raise KBError(f"目标页面已存在：{rel}。要替换请加 --replace。")
    if args.replace:
        if not target.exists():
            raise KBError(f"要替换但目标不存在：{rel}")
        act = {"type": "替换页面", "path": rel, "before_sha256": sha256_file(target), "content": content}
    else:
        act = {"type": "新页面", "path": rel, "content": content}
    with _locked(kb):
        sub.mkdir(parents=True, exist_ok=True)
        prop = _write_proposal(kb, args.proposer, args.basis or "", [act], note=args.note or "")
    print(f"已生成页面提案：{prop.relative_to(kb.root)}")
    print(f"下一步：python kb.py merge --proposal \"{prop}\" --dry")
    return 0


def cmd_propose_row(args) -> int:
    kb = _load_kb()
    _warn_enum(kb, "产线", args.line, kb.cfg["line_codes"])
    _warn_enum(kb, "密级", args.security, kb.cfg["security_levels"])
    _warn_enum(kb, "可信度", args.credibility, kb.cfg["credibility_levels"])
    rel, full = kb.safe_rel(args.relpath, label="库内相对路径")
    if not full.is_file():
        raise KBError(f"库里没有这个文件：{rel}")
    _, rows = load_index(kb)
    if any(r["relpath"] == rel for r in rows):
        raise KBError(f"索引里已经有这一行：{rel}，不用再补登记。")
    row = {
        "相对路径": rel, "一级目录": rel.split("/")[0], "文件日期": args.date or "",
        "产线": args.line or "", "设备": args.machine or "", "密级": args.security or kb.cfg["security_levels"][0],
        "版本": args.version or "", "主题标签": args.tag or "", "可信度": args.credibility or kb.cfg["credibility_levels"][0],
        "关联结论页": args.page or "", "更新日期": _dt.datetime.now().strftime("%Y-%m-%d"),
        "状态": "现行", "复核日期": _dt.datetime.now().strftime("%Y-%m-%d"),
    }
    with _locked(kb):
        prop = _write_proposal(kb, args.proposer, args.basis or "", [{"type": "追加索引行", "row": row}], note=args.note or "")
    print(f"已生成索引行提案：{prop.relative_to(kb.root)}")
    return 0


# ---------------------------------------------------------------------------
# 合并：预览 → 校验码 → 合并 → 日志 → 撤销快照；undo 还原
# ---------------------------------------------------------------------------
def _backup_file(kb: KB, path: Path, stamp: str) -> Path:
    rel = path.resolve().relative_to(kb.root.resolve()).as_posix()
    dst = kb.backup_dir / stamp / rel
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, dst)
    return dst


def _preview_code(prop: dict, targets: dict) -> str:
    payload = json.dumps({
        "id": prop.get("id"), "proposer": prop.get("proposer"),
        "basis": prop.get("basis", ""), "note": prop.get("note", ""),
        "actions": prop.get("actions"), "targets": targets,
    }, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:12]


def _validate_proposal(kb: KB, prop: dict) -> tuple[list[str], dict]:
    """检查提案能不能做，返回（改动说明列表，目标现状哈希表）。所有路径都锁在知识库里面。"""
    if not isinstance(prop, dict):
        raise KBError("提案格式不对：最外层应该是 {...} 这种对象。")
    pid = prop.get("id")
    if not isinstance(pid, str) or not pid.strip():
        raise KBError("提案缺 id（提案编号，例如 P-260101-01）。")
    actions = prop.get("actions")
    if not isinstance(actions, list) or not actions:
        raise KBError("提案缺 actions（要做的动作列表），或列表是空的。")
    msgs, targets = [], {}
    header, rows = load_index(kb)
    existing = {r["relpath"] for r in rows}
    for i, a in enumerate(actions):
        if not isinstance(a, dict):
            raise KBError(f"动作{i+1} 格式不对：应该是一个 {{...}} 对象。")
        t = a.get("type")
        tag = f"动作{i+1}【{t}】"
        if t == "追加索引行":
            row = a.get("row")
            if not isinstance(row, dict):
                raise KBError(f"{tag} 缺 row（一行台账内容），或格式不对。")
            raw_rel = str(row.get("相对路径", "") or "").strip()
            if not raw_rel:
                raise KBError(f"{tag} 缺少相对路径")
            rel, full = kb.safe_rel(raw_rel, label=f"{tag} 相对路径")
            if rel in existing:
                raise KBError(f"{tag} 索引里已经有这一行：{rel}")
            if not full.is_file():
                raise KBError(f"{tag} 文件不在库内：{rel}")
            row = dict(row)
            row["相对路径"] = rel
            st = str(row.get("状态", "") or "现行").strip()
            statuses = kb.cfg.get("index_statuses", ["现行", "作废", "待确认"])
            if st not in statuses:
                raise KBError(f"{tag} 状态「{st}」不合法；只认：{'、'.join(statuses)}")
            rd = str(row.get("复核日期", "") or _dt.datetime.now().strftime("%Y-%m-%d")).strip()
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", rd):
                raise KBError(f"{tag} 复核日期「{rd}」格式不对，须为 YYYY-MM-DD。")
            row["状态"], row["复核日期"] = st, rd
            a["row"] = row
            targets[f"index:{rel}"] = ""
            msgs.append(f"{tag} 索引追加 1 行：{rel}")
        elif t == "新页面":
            rel, p = kb.safe_rel(str(a.get("path", "") or ""), label=f"{tag} 页面路径")
            if not rel.endswith(".md"):
                raise KBError(f"{tag} 只收 .md 页面")
            if not isinstance(a.get("content"), str):
                raise KBError(f"{tag} 缺 content（页面正文），或不是文字。")
            if p.exists():
                raise KBError(f"{tag} 目标已存在，改用替换：{rel}")
            a["path"] = rel
            targets[rel] = ""
            msgs.append(f"{tag} 新建页面：{rel}（{len(a['content'])} 字）")
        elif t == "替换页面":
            rel, p = kb.safe_rel(str(a.get("path", "") or ""), label=f"{tag} 页面路径")
            if not rel.endswith(".md"):
                raise KBError(f"{tag} 只收 .md 页面")
            if not isinstance(a.get("content"), str):
                raise KBError(f"{tag} 缺 content（页面正文），或不是文字。")
            if not p.is_file():
                raise KBError(f"{tag} 目标不存在：{rel}")
            cur = sha256_file(p)
            if a.get("before_sha256") != cur:
                raise KBError(f"{tag} 改前指纹对不上（库里已被别人改过），拒收。请重新读文件后再生成提案。")
            a["path"] = rel
            targets[rel] = a["before_sha256"]
            msgs.append(f"{tag} 替换页面：{rel}（改前 {cur[:12]}…）")
        else:
            raise KBError(f"{tag} 不支持的动作类型。可用：追加索引行 / 新页面 / 替换页面")
    return msgs, targets


def _append_log(kb: KB, line: str) -> None:
    lg = kb.log_path
    if not lg.is_file():
        lg.write_text("# 写入日志 " + today_yymmdd() + "\n\n| 时间 | 提案编号 | 提出者 | 动作 | 目标 | 改前SHA256(前12) | 改后SHA256(前12) | 备份 |\n|---|---|---|---|---|---|---|---|\n", encoding="utf-8")
    with open(lg, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def _apply_one(kb: KB, prop: dict, a: dict, stamp: str, log_rows: list[str]) -> None:
    t = a["type"]
    if t == "追加索引行":
        header, rows = load_index(kb)
        row = dict(a["row"])
        row["更新日期"] = _dt.datetime.now().strftime("%Y-%m-%d")
        row.setdefault("状态", "现行")
        row.setdefault("复核日期", _dt.datetime.now().strftime("%Y-%m-%d"))
        try:
            bak_idx = _backup_file(kb, kb.index_path, stamp)
        except OSError as e:
            msg = _occupied_msg(e, kb.index_path.name)
            if msg:
                raise KBError(msg) from e
            raise
        rows.append({k: row.get(n, "") for k, n in zip(INDEX_KEYS, kb.cfg["index_columns"])})
        save_index(kb, rows)
        new_sha = sha256_file(kb.index_path)
        log_rows.append(f"| {now_str()} | {prop['id']} | {prop['proposer']} | 追加索引行 | {row['相对路径']} | {_sha_bak(bak_idx)[:12]} | {new_sha[:12]} | {bak_idx.relative_to(kb.root)} |")
    elif t in ("新页面", "替换页面"):
        p = kb.root / a["path"]
        bak = ""
        before = ""
        if p.exists():
            bakp = _backup_file(kb, p, stamp)
            before = sha256_file(p)
            bak = str(bakp.relative_to(kb.root))
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_suffix(p.suffix + ".tmp")
        tmp.write_text(a.get("content", ""), encoding="utf-8")
        os.replace(tmp, p)
        after = sha256_file(p)
        log_rows.append(f"| {now_str()} | {prop['id']} | {prop['proposer']} | {t} | {a['path']} | {before[:12]} | {after[:12]} | {bak} |")


def _sha_bak(bak: Path) -> str:
    """取备份文件的指纹（用于日志里的改前值）。"""
    try:
        return sha256_file(bak)
    except Exception:
        return ""


def _lock(kb: KB) -> Path:
    lock = kb.prop_box / ".lock"
    try:
        fd = os.open(str(lock), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"pid={os.getpid()} {now_str()}".encode())
        os.close(fd)
        return lock
    except FileExistsError:
        age = time.time() - lock.stat().st_mtime
        if age > 600:
            lock.unlink(missing_ok=True)
            return _lock(kb)
        raise KBError("提案箱被另一家占着锁（.lock）——后到的一家不会排队，直接拒收；稍等一会儿再试；超过 10 分钟的旧锁会自动失效。")


def _unlock(lock: Path) -> None:
    lock.unlink(missing_ok=True)


_HELD_LOCKS: set[str] = set()


@contextmanager
def _locked(kb: KB):
    lock_path = kb.prop_box / ".lock"
    key = str(lock_path.resolve())
    if key in _HELD_LOCKS:      # 同一进程里嵌套调用（如 settle 内部调 extract）不重复抢锁
        yield lock_path
        return
    lock = _lock(kb)
    _HELD_LOCKS.add(key)
    try:
        yield lock
    finally:
        _HELD_LOCKS.discard(key)
        _unlock(lock)


def cmd_merge(args) -> int:
    kb = _load_kb()
    if args.undo:
        return _do_undo(kb, args.undo, args.confirm_undo)
    path = Path(args.proposal)
    if not path.is_absolute() and not path.exists():
        path = kb.prop_box / path
    if not path.is_file():
        raise KBError(f"找不到提案：{path}")
    try:
        raw_text = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        raise KBError(f"提案文件不是 UTF-8 编码的文本：{path.name}。请用 UTF-8 另存后再试。")
    try:
        prop = json.loads(raw_text)
    except json.JSONDecodeError as e:
        raise KBError(f"提案不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列出错：{e.msg}）。检查括号、引号、逗号是否齐全。")
    if not isinstance(prop, dict):
        raise KBError("提案格式不对：最外层应该是 {...} 这种对象。")
    if args.actor and args.actor != prop.get("proposer"):
        raise KBError(f"--actor（{args.actor}）和提案的提出者（{prop.get('proposer')}）不一致，拒收。")
    msgs, targets = _validate_proposal(kb, prop)
    code = _preview_code(prop, targets)
    if args.dry:
        print(f"提案：{prop['id']}｜提出者：{prop.get('proposer')}｜依据：{prop.get('basis','')}")
        for m in msgs:
            print("  -", m)
        print("（预览无任何落盘）")
        print(f"校验码：{code}")
        return 0
    if not args.preview_code:
        raise KBError("正式合并必须带 --preview-code（先跑 --dry 拿校验码）。")
    if args.preview_code != code:
        raise KBError(f"校验码不符（现在算出来是 {code}），说明提案或目标文件在这期间变过，拒收。请重新 --dry。")
    lock = _lock(kb)
    try:
        stamp = _dt.datetime.now().strftime("%y%m%d-%H%M%S")
        log_rows: list[str] = []
        undo_snap = {"proposal": prop["id"], "time": now_str(), "backups": [], "new_files": [],
                     "index_added": [], "index_backup": ""}
        # 备份索引表
        if any(a["type"] == "追加索引行" for a in prop["actions"]):
            try:
                bak = _backup_file(kb, kb.index_path, stamp)
            except OSError as e:
                msg = _occupied_msg(e, kb.index_path.name)
                if msg:
                    raise KBError(msg) from e
                raise
            undo_snap["index_backup"] = str(bak.relative_to(kb.root))
        for a in prop["actions"]:
            if a["type"] == "新页面":
                undo_snap["new_files"].append(a["path"])
            elif a["type"] == "替换页面":
                undo_snap["backups"].append({"path": a["path"],
                                             "backup": str((kb.backup_dir / stamp / a["path"]).relative_to(kb.root))})
            elif a["type"] == "追加索引行":
                undo_snap["index_added"].append(a["row"]["相对路径"])
            _apply_one(kb, prop, a, stamp, log_rows)
        for l in log_rows:
            _append_log(kb, l)
        snap_dir = kb.prop_box / "预览"
        snap_dir.mkdir(exist_ok=True)
        (snap_dir / f"撤销快照-{prop['id']}-{code}.json").write_text(json.dumps(undo_snap, ensure_ascii=False, indent=2), encoding="utf-8")
        receipt = kb.prop_box / "_回执" / f"回执-{prop['id']}.md"
        receipt.write_text(f"# 回执 {prop['id']}\n\n- 提出者：{prop.get('proposer')}\n- 合并时间：{now_str()}\n- 依据：{prop.get('basis','')}\n- 校验码：{code}\n\n## 改动\n" + "\n".join(f"- {m}" for m in msgs) + "\n",
                           encoding="utf-8")
        done = kb.prop_box / "_已处理" / path.name
        if done.exists():
            done = kb.prop_box / "_已处理" / (path.stem + f"-{stamp}" + path.suffix)
        shutil.move(str(path), str(done))
        print(f"【成功】合并成功：{prop['id']}（{len(prop['actions'])} 个动作）")
        print(f"   回执：{receipt.relative_to(kb.root)}")
        print(f"   备份：{kb.backup_dir.relative_to(kb.root)}\\{stamp}")
        print(f"   撤销：python kb.py undo {prop['id']}")
        return 0
    finally:
        _unlock(lock)


def _find_snapshot(kb: KB, pid: str) -> Path:
    if not re.fullmatch(r"[A-Za-z0-9_\-]+", pid or ""):
        raise KBError(f"提案编号格式不对：{pid}")
    cands = sorted((kb.prop_box / "预览").glob(f"撤销快照-{pid}-*.json"))
    if not cands:
        raise KBError(f"没找到 {pid} 的撤销快照")
    return cands[-1]


def _do_undo(kb: KB, pid: str, confirm: bool) -> int:
    snap_path = _find_snapshot(kb, pid)
    try:
        snap = json.loads(snap_path.read_text(encoding="utf-8"))
    except Exception as e:
        raise KBError(f"撤销快照读不了：{snap_path.name}（{type(e).__name__}: {e}）")
    if snap.get("undone_at"):
        raise KBError(f"提案 {pid} 已经在 {snap['undone_at']} 撤销过了，不重复还原。")
    print(f"撤销预览｜提案 {pid}｜合并于 {snap['time']}")
    missing: list[str] = []
    for nf in snap.get("new_files", []):
        print("  - 撤掉新建页：", nf, "（先移进备份，不物理删）")
    for b in snap.get("backups", []):
        ok = (kb.root / b["backup"]).is_file()
        print("  - 还原页面：", b["path"], "←", b["backup"], "" if ok else "【缺备份！】")
        if not ok:
            missing.append(b["backup"])
    index_added = snap.get("index_added") or []
    if index_added:
        print("  - 从台账里删掉这次加的索引行（别的行不动）：", "、".join(index_added))
    elif snap.get("index_backup"):
        ok = (kb.root / snap["index_backup"]).is_file()
        print("  - 还原索引表 ←", snap["index_backup"], "" if ok else "【缺备份！】")
        print("    （注意：旧版快照是按整表回退，可能把之后合并的台账行也冲掉）")
        if not ok:
            missing.append(snap["index_backup"])
    if missing:
        raise KBError("备份文件不齐，没法还原（这次一个都没动）：" + "、".join(missing))
    if not confirm:
        print("（以上只是预览，加 --confirm-undo 才真正还原）")
        return 0
    stamp = _dt.datetime.now().strftime("%y%m%d-%H%M%S")
    with _locked(kb):
        for nf in snap.get("new_files", []):
            p = kb.root / nf
            if p.exists():
                bk = kb.backup_dir / stamp / nf
                bk.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(p, bk)
                p.unlink()
        for b in snap.get("backups", []):
            src = kb.root / b["backup"]
            shutil.copy2(src, kb.root / b["path"])
        note = ""
        if index_added:
            _, rows = load_index(kb)
            drop = set(index_added)
            kept = [r for r in rows if r["relpath"] not in drop]
            save_index(kb, kept)
            note = f"删台账行 {len(rows) - len(kept)} 条"
        elif snap.get("index_backup"):
            shutil.copy2(kb.root / snap["index_backup"], kb.index_path)
            note = "整表还原"
        snap["undone_at"] = now_str()
        snap_path.write_text(json.dumps(snap, ensure_ascii=False, indent=2), encoding="utf-8")
        _append_log(kb, f"| {now_str()} | {pid} | 撤销 | 撤销合并（{note or '还原'}） | {','.join(snap.get('new_files', [])) or pid} | — | — | {snap.get('index_backup', '')} |")
    print("【成功】已按快照还原；这个提案再撤无效。")
    return 0


# ---------------------------------------------------------------------------
# 统一沉淀出口：页面＋总索引＋首页＋检索别名/验证＋全文库，一次补齐五联
# ---------------------------------------------------------------------------
def _split_aliases(raw: str) -> list[str]:
    return [x.strip() for x in re.split(r"[;；,，|]+", str(raw or "")) if x.strip()]


def _resolve_settle_dir(kb: KB, raw: str) -> Path:
    raw = (raw or "").strip()
    if raw in ("摘要页", "综合页"):
        return kb.index_dir / raw
    if not raw:
        return kb.inbox_dir
    _rel, target = kb.safe_rel(raw, label="页面目录")
    return target


def _next_k_q(sheets: dict[str, list[list[str]]]) -> tuple[str, str]:
    arows = sheets.get("关键词别名") or [ALIAS_HEADER]
    vrows = sheets.get("检索验证") or [VERIFY_HEADER]
    kmax = 0
    for r in arows[1:]:
        v = str(r[0] if r else "").strip()
        m = re.fullmatch(r"K-(\d+)", v)
        if m:
            kmax = max(kmax, int(m.group(1)))
    qmax = 0
    for r in vrows[1:]:
        v = str(r[0] if r else "").strip()
        m = re.fullmatch(r"Q(\d+)", v)
        if m:
            qmax = max(qmax, int(m.group(1)))
    return f"K-{kmax + 1:02d}", f"Q{qmax + 1}"


def _insert_home_link(text: str, row: str, stem: str) -> tuple[str, bool]:
    if f"[[{stem}]]" in text:
        return text, False
    lines = text.splitlines()
    sec = next((i for i, l in enumerate(lines) if l.startswith("## 一、")), -1)
    if sec < 0:
        base = text.rstrip() + "\n\n" if text.strip() else ""
        return (base + "## 一、结论页\n\n| 主题 | 页面 | 摘要 |\n|---|---|---|\n" + row + "\n"), True
    ins = None
    for i in range(sec + 1, len(lines)):
        if lines[i].startswith("## "):
            break
        if lines[i].startswith("|"):
            ins = i + 1
    if ins is None:
        ins = sec + 1
    lines.insert(ins, row)
    return "\n".join(lines) + "\n", True


def _homepage_for_settle(kb: KB) -> tuple[Path, str]:
    dd = today_yymmdd()
    today_path = kb.index_dir / f"{kb.homepage_prefix}{dd}.md"
    if today_path.is_file():
        return today_path, today_path.read_text(encoding="utf-8", errors="ignore")
    cands = []
    if kb.index_dir.is_dir():
        pat = re.compile(re.escape(kb.homepage_prefix) + r"(\d{6})\.md$")
        for p in kb.index_dir.iterdir():
            if p.is_file() and pat.fullmatch(p.name):
                cands.append((pat.fullmatch(p.name).group(1), p))
    if cands:
        cands.sort()
        return today_path, cands[-1][1].read_text(encoding="utf-8", errors="ignore")
    return today_path, render_homepage(kb.cfg, dd)


def _build_settle_plan(kb: KB, args) -> dict:
    title = (args.title or "").strip()
    if not title:
        raise KBError("缺 --title（主题名，会用作页面文件名）。")
    if re.search(r'[\\/:*?"<>|\r\n\t]', title):
        raise KBError("主题名不能带 \\ / : * ? \" < > | 或换行这些字符。")
    src = Path(args.src).resolve()
    if not src.is_file():
        raise KBError(f"找不到正文草稿：{src}")
    try:
        body = src.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        raise KBError(f"草稿不是 UTF-8 编码的文本：{src.name}。请用 UTF-8 另存后再提。")
    if not body.strip():
        raise KBError("正文草稿是空的，没东西可沉淀。")
    als = _split_aliases(args.aliases)
    if not als:
        raise KBError("缺 --aliases；至少写一个标准词，或用分号分隔别名；确实没有就写「无别名—原因」。")
    if als[0].startswith("无别名") and not re.search(r"无别名\s*[—\-]\s*\S+", als[0]):
        raise KBError("无别名必须写具体原因，格式：无别名—原因")
    security = args.security or kb.cfg["security_levels"][0]
    credibility = args.credibility or kb.cfg["credibility_levels"][0]
    if security not in kb.cfg["security_levels"]:
        raise KBError(f"密级「{security}」不在配置的可选值中：{'、'.join(kb.cfg['security_levels'])}")
    if credibility not in kb.cfg["credibility_levels"]:
        raise KBError(f"可信度「{credibility}」不在配置的可选值中：{'、'.join(kb.cfg['credibility_levels'])}")
    line = args.line or kb.cfg["line_codes"][0]
    machine = args.machine or ""
    actor = args.actor or "本人"
    basis = args.basis or "统一沉淀出口"
    summary = args.summary or basis
    source = args.source or ""
    day = _dt.datetime.now().strftime("%Y-%m-%d")
    dd = today_yymmdd()
    raw_dir = (getattr(args, "dir", "") or "").strip()
    pp = kb.cfg.get("page_prefixes", {})
    if not raw_dir:
        # 标题前缀自动分流：摘要-… → 摘要页；综合-… → 综合页；其余仍落 99_回流
        if pp.get("综合") and title.startswith(pp["综合"]):
            raw_dir = "综合页"
        elif pp.get("摘要") and title.startswith(pp["摘要"]):
            raw_dir = "摘要页"
    sub = _resolve_settle_dir(kb, raw_dir)
    dir_name = sub.name
    key = {"摘要页": "摘要", "综合页": "综合"}.get(dir_name, "回流" if sub.resolve() == kb.inbox_dir.resolve() else "")
    prefix = kb.cfg.get("page_prefixes", {}).get(key, "")
    stem_base = title if (not prefix or title.startswith(prefix)) else prefix + title
    stem = stem_base if stem_base.endswith(f"-{dd}") else f"{stem_base}-{dd}"
    page_rel = (sub.resolve().relative_to(kb.root.resolve()).as_posix() + "/" + stem + ".md")
    page_path = kb.root / page_rel
    page_exists = page_path.is_file()
    existing_page = page_path.read_text(encoding="utf-8", errors="ignore") if page_exists else ""
    if page_exists:
        page_text = (existing_page.rstrip() + "\n\n---\n\n## 追加沉淀（" + now_str() + "）\n\n" + body.strip() + "\n")
    else:
        page_text = (f"# {stem}\n\n"
                     f"执行：{actor}｜{now_str()}｜依据：{basis}\n"
                     f"出处：{basis}\n"
                     f"库外原件留底：{source or '无（本次直接产出于库内）'}（仅引用，原件不动）\n"
                     f"检索别名：{als[0]}\n\n"
                     f"## 核心结论\n\n{body.strip()}\n")
    _header, rows = load_index(kb)
    index_exists = any(r.get("relpath") == page_rel for r in rows)
    index_row = {
        "相对路径": page_rel, "一级目录": page_rel.split("/")[0], "文件日期": day,
        "产线": line, "设备": machine or title, "密级": security, "版本": "v1.0",
        "主题标签": title, "可信度": credibility, "关联结论页": stem,
        "更新日期": day, "状态": "现行", "复核日期": day,
    }
    home_path, home_text = _homepage_for_settle(kb)
    safe_title = title.replace("|", "／").replace("\n", " ")
    safe_summary = (summary or "详见页面").replace("|", "／").replace("\n", " ")[:60]
    home_row = f"| {safe_title} | [[{stem}]] | {safe_summary} |"
    new_home_text, home_inserted = _insert_home_link(home_text, home_row, stem)
    if kb.alias_path.is_file():
        try:
            sheets = read_xlsx_sheets(kb.alias_path)
        except Exception as e:
            raise KBError(f"检索关键词别名表读不了：{kb.alias_path.name}（{type(e).__name__}: {e}）")
    else:
        sheets = {}
    if not sheets.get("关键词别名"):
        sheets["关键词别名"] = [list(ALIAS_HEADER)]
    if not sheets.get("检索验证"):
        sheets["检索验证"] = [list(VERIFY_HEADER)]
    k_no, q_no = _next_k_q(sheets)
    no_alias = als[0].startswith("无别名")
    std_word = title if no_alias else als[0]
    syn_text = "；".join(als[1:]) if als[1:] else (als[0] if no_alias else "—")
    verify_query = title if no_alias else " ".join(als[:2])
    k_row = [k_no, "问答沉淀", title, std_word, syn_text, "—", " ".join(als[:3]),
             f"{page_rel}；依据 {basis}", f"统一沉淀出口自动补；密级 {security}"]
    q_row = [q_no, verify_query, line, f"{stem} 第1段", "待实测", "待实测",
             f"统一沉淀出口自动补；依据 {page_rel}"]
    payload = {
        "title": stem, "page_rel": page_rel, "body": body.strip(),
        "page_exists": page_exists, "index_append": (not index_exists), "index_row": index_row,
        "home_path": home_path.name, "home_old": home_text, "home_new": new_home_text,
        "k_row": k_row, "q_row": q_row,
        "page_sha": sha256_text(existing_page),
        "index_sha": sha256_file(kb.index_path) if kb.index_path.is_file() else "",
        "alias_sha": sha256_file(kb.alias_path) if kb.alias_path.is_file() else "",
    }
    code = sha256_text(json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str))[:12]
    return {
        "code": code, "title": title, "stem": stem, "page_rel": page_rel, "page_path": page_path,
        "page_text": page_text, "page_exists": page_exists, "index_append": not index_exists,
        "index_row": index_row, "home_path": home_path, "home_text": new_home_text,
        "home_inserted": home_inserted, "home_row": home_row, "sheets": sheets,
        "k_no": k_no, "q_no": q_no, "k_row": k_row, "q_row": q_row,
        "verify_query": verify_query, "day": day, "security": security, "actor": actor,
    }


def _write_sheets_dict(path: Path, sheets: dict[str, list[list[str]]]) -> None:
    packed = []
    for name, rows in sheets.items():
        rows = [r for r in rows if any(str(x).strip() for x in r)] if rows else []
        header = rows[0] if rows else []
        packed.append((name, header, rows[1:] if rows else []))
    write_xlsx_sheets(path, packed)


def cmd_settle(args) -> int:
    kb = _load_kb()
    if not getattr(args, "dry", False) and not getattr(args, "confirm", False):
        raise KBError("fail-closed：正式沉淀必须显式带 --confirm（并带 --preview-code）；先跑 --dry 预览拿 12 位校验码。")
    plan = _build_settle_plan(kb, args)
    if args.dry:
        print(f"【统一沉淀出口】{plan['stem']}｜校验码：{plan['code']}｜零落盘预览")
        print(f"  ①页面：{plan['page_rel']}（{'追加沉淀' if plan['page_exists'] else '新建'}）")
        print(f"  ②总索引：{'追加 1 行（状态=现行，复核日期=' + plan['day'] + '）' if plan['index_append'] else '已有该行，不重复追加'}")
        print(f"  ③首页：{plan['home_path'].name}（{'拟挂入：' + plan['home_row'] if plan['home_inserted'] else '已挂链，不重复'}）")
        print(f"  ④别名：{plan['k_no']}／检索验证 {plan['q_no']}；建议查询：{plan['verify_query']}")
        print(f"  ⑤全文库：只抽新页并真搜验证（查“{plan['verify_query']}”）")
        print("正式执行：在原命令末尾加 --confirm --preview-code " + plan["code"])
        return 0
    if not args.preview_code:
        raise KBError("正式沉淀必须带 --preview-code（先跑 --dry 拿 12 位校验码）。")
    if args.preview_code.strip().lower() != plan["code"].lower():
        raise KBError(f"校验码不符（现在算出来是 {plan['code']}），说明预览后正文、别名或目标文件变过，拒收；请重新 --dry。")
    with _locked(kb):
        plan2 = _build_settle_plan(kb, args)
        if plan2["code"] != plan["code"]:
            raise KBError(f"校验码不符（锁内复核是 {plan2['code']}），拒收；请重新 --dry。")
        stamp = _dt.datetime.now().strftime("%y%m%d-%H%M%S")
        backups: list[tuple[Path, Path]] = []

        def backup(p: Path) -> None:
            if p.is_file():
                backups.append((p, _backup_file(kb, p, stamp)))

        page_path = plan2["page_path"]
        page_existed = plan2["page_exists"]
        try:
            for p in (page_path, kb.index_path, plan2["home_path"], kb.alias_path):
                backup(p)
            page_path.parent.mkdir(parents=True, exist_ok=True)
            tmp = page_path.with_name(page_path.name + ".tmp")
            tmp.write_text(plan2["page_text"], encoding="utf-8")
            os.replace(tmp, page_path)
            if plan2["index_append"]:
                _h, rows = load_index(kb)
                cols = kb.cfg["index_columns"]
                rows.append({k: plan2["index_row"].get(name, "") for k, name in zip(INDEX_KEYS, cols)})
                save_index(kb, rows)
            plan2["home_path"].parent.mkdir(parents=True, exist_ok=True)
            plan2["home_path"].write_text(plan2["home_text"], encoding="utf-8")
            sheets = plan2["sheets"]
            sheets["关键词别名"].append(plan2["k_row"])
            sheets["检索验证"].append(list(plan2["q_row"]))
            _write_sheets_dict(kb.alias_path, sheets)
            stats = cmd_extract(kb, rebuild=False, only=[plan2["stem"]])
            if stats.get("失败", 0) or stats.get("待抽", 0) or stats.get("跳过", 0):
                raise KBError(f"全文库增量没抽成：{stats}")
            res = search_pages(kb, plan2["verify_query"], limit=8)
            hit = any((plan2["page_rel"] in h["文件"]) or (plan2["stem"] in h["文件"]) for h in res["命中"])
            actual = (f"{len(res['命中'])}条；{res['命中'][0]['文件']} {res['命中'][0]['位置']}" if res["命中"] else "0条")
            for r in sheets["检索验证"]:
                if r and str(r[0]).strip() == plan2["q_no"]:
                    while len(r) < len(VERIFY_HEADER):
                        r.append("")
                    r[4] = actual[:180]
                    r[5] = "通过" if hit else "未通过"
                    r[6] = (str(r[6]) + "；统一沉淀出口真搜实测").strip("；")
            _write_sheets_dict(kb.alias_path, sheets)
            if not hit:
                raise KBError(f"检索验证未通过：用「{plan2['verify_query']}」没搜到新页面；已回滚，请换别名或查询词后重跑。")
            names = set()
            for d in (kb.index_dir / "摘要页", kb.index_dir / "综合页", kb.inbox_dir):
                if d.is_dir():
                    names |= {p.stem for p in d.glob("*.md") if not p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-"))}
            links = re.findall(r"\[\[([^\]|#]+)", plan2["home_text"])
            broken = [x.strip() for x in links if x.strip() not in names and not x.strip().startswith(kb.homepage_prefix) and x.strip() != "首页-知识库导航"]
            if broken:
                raise KBError(f"首页双链断链 {len(broken)} 条：{'、'.join(broken[:5])}；已回滚。")
            _append_log(kb, f"| {now_str()} | S-{stamp} | {plan2['actor']} | 统一沉淀 | {plan2['page_rel']}｜校验码 {plan2['code']}｜备份 {len(backups)} 件 | — | — | {kb.backup_dir.relative_to(kb.root)} |")
            receipt = kb.inbox_dir / f"沉淀回执-{stamp}.md"
            kb.inbox_dir.mkdir(parents=True, exist_ok=True)
            receipt.write_text(
                f"# 五联沉淀回执-{stamp}\n\n"
                f"- 状态：已沉淀｜校验码：{plan2['code']}｜执行者：{plan2['actor']}｜密级：{plan2['security']}\n"
                f"- ①页面：{plan2['page_rel']}\n"
                f"- ②总索引：{'追加 1 行' if plan2['index_append'] else '已有行，不重复追加'}\n"
                f"- ③首页：{plan2['home_path'].name}（{'挂入' if plan2['home_inserted'] else '已存在'}）\n"
                f"- ④别名：{plan2['k_no']}／验证 {plan2['q_no']}（{plan2['verify_query']}：{actual[:120]}）\n"
                f"- ⑤全文库：已抽 {plan2['stem']}，检索验证通过\n", encoding="utf-8")
            print(f"【成功】五联沉淀完成：{plan2['stem']}")
            print(f"   页面：{plan2['page_rel']}")
            print(f"   首页：{plan2['home_path'].relative_to(kb.root)}（{'挂入' if plan2['home_inserted'] else '已存在'}）")
            print(f"   别名：{plan2['k_no']}／验证 {plan2['q_no']}（通过）")
            print(f"   回执：{receipt.relative_to(kb.root)}")
            print(f"   备份：{kb.backup_dir.relative_to(kb.root)}\\{stamp}")
            return 0
        except Exception as e:
            # 尽量按备份还原文本/xlsx；新建页移入备份不物理删；全文库残留记录清掉
            for orig, bak in reversed(backups):
                try:
                    shutil.copy2(bak, orig)
                except Exception:
                    pass
            if not page_existed and page_path.exists():
                dst = kb.backup_dir / stamp / "回滚-新建页" / page_path.name
                try:
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(page_path, dst)
                    page_path.unlink()
                except Exception:
                    pass
            try:
                con = open_db(kb)
                for t, col in (("pages", "doc_id"), ("pages_fts", "doc_id"), ("cells", "doc_id"), ("docs", "relpath")):
                    con.execute(f"DELETE FROM {t} WHERE {col}=?", (plan2["page_rel"],))
                con.commit()
                con.close()
            except Exception:
                pass
            raise KBError(f"部分完成，已整件回滚：{type(e).__name__}: {e}")


# ---------------------------------------------------------------------------
# 旧页被替代：旧页首行加标注、新页写替代关系、总索引旧行状态改作废
# ---------------------------------------------------------------------------
def _find_supersede_page(kb: KB, raw: str, label: str) -> Path:
    """按页名（不带 .md）或库内相对路径找结论页；只认 摘要页 / 综合页 / 99_回流 三处。"""
    s = (raw or "").strip().replace("\\", "/")
    if not s:
        raise KBError(f"缺 {label}（页名或相对库根的路径）。")
    if s.startswith("/") or re.match(r"^[A-Za-z]:", s) or any(x == ".." for x in s.split("/")):
        raise KBError(f"{label}只认页名或库内相对路径，不能带盘符、开头斜杠或 ..：{raw}")
    if s.startswith("./"):
        s = s[2:]
    dirs = [kb.index_dir / "摘要页", kb.index_dir / "综合页", kb.inbox_dir]
    allowed = [d.resolve() for d in dirs]
    if "/" in s:
        cand = kb.root / s
        if not cand.is_file():
            first, rest = s.split("/", 1)
            if first in ("摘要页", "综合页"):
                cand = kb.index_dir / first / rest
            elif first == "99_回流":
                cand = kb.inbox_dir / rest
        p = cand.resolve()
    else:
        fname = s if s.lower().endswith(".md") else s + ".md"
        hits = [(d / fname).resolve() for d in dirs if (d / fname).is_file()]
        if not hits:
            raise KBError(f"找不到{label}：{raw}（只找了 摘要页 / 综合页 / 99_回流 三处）。")
        if len(hits) > 1:
            raise KBError(f"{label}「{raw}」在三处页面目录里有重名，请写相对库根的路径区分，例如：{kb.norm_rel(hits[0])}")
        p = hits[0]
    if p.suffix.lower() != ".md" or not p.is_file():
        raise KBError(f"{label}不是库里已有的 .md 页面：{raw}")
    if not any(kb.inside(a, p) for a in allowed):
        raise KBError(f"{label}不在 摘要页 / 综合页 / 99_回流 三处页面目录里：{raw}")
    if p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-")):
        raise KBError(f"{label}是报表或回执，不是结论页，不能做替代标注：{p.name}")
    return p


def _build_supersede_plan(kb: KB, args) -> dict:
    old_path = _find_supersede_page(kb, args.old, "旧页 --old ")
    new_path = _find_supersede_page(kb, args.new, "新页 --new ")
    if old_path == new_path:
        raise KBError("旧页和新页是同一个文件，不能自己替代自己。")
    old_rel = kb.norm_rel(old_path)
    new_rel = kb.norm_rel(new_path)
    old_stem, new_stem = old_path.stem, new_path.stem
    old_orig = old_path.read_text(encoding="utf-8")
    new_orig = new_path.read_text(encoding="utf-8")
    _h, rows = load_index(kb)
    old_rows = [r for r in rows if r.get("relpath") == old_rel]
    new_rows = [r for r in rows if r.get("relpath") == new_rel]
    if not old_rows:
        raise KBError(f"旧页在总索引里没有登记行：{old_rel}。请先核实台账，不擅自补行。")
    if not new_rows:
        raise KBError(f"新页在总索引里没有登记行：{new_rel}。请先走统一沉淀出口把新页正式落库，再回来标旧页作废。")
    if any(str(r.get("status", "")).strip() == "作废" for r in new_rows):
        raise KBError(f"新页在总索引里的状态已经是「作废」，不能拿它替代旧页：{new_rel}")
    old_marker = f"> ⚠️ 已被 [[{new_stem}]] 替代｜仅留痕，不作引用依据"
    new_marker = f"> 替代 [[{old_stem}]]：本页取代其结论，旧页仅留痕。"
    m_first = re.match(r"^> ⚠️ 已被 \[\[([^\]|#]+)", old_orig)
    if m_first and m_first.group(1).strip() != new_stem:
        raise KBError(f"旧页首行已经标注被 [[{m_first.group(1).strip()}]] 替代，不改成别的页；确需改由本页替代，请先人工确认。")
    old_already = old_orig.startswith(old_marker)
    old_new = old_orig if old_already else (old_marker + "\n\n" + old_orig)
    new_already = new_marker in new_orig
    new_new = new_orig if new_already else (new_orig.rstrip() + "\n\n" + new_marker + "\n")
    rows_new = [dict(r) for r in rows]
    index_changed = False
    for r in rows_new:
        if r.get("relpath") == old_rel and str(r.get("status", "")).strip() != "作废":
            r["status"] = "作废"
            index_changed = True
    old_status_before = "、".join(sorted({str(r.get("status", "")) or "（空）" for r in old_rows}))
    old_versions = "、".join(sorted({str(r.get("version", "")) or "（空）" for r in old_rows}))
    noop = old_already and new_already and not index_changed
    index_sha = sha256_file(kb.index_path) if kb.index_path.is_file() else ""
    payload = {
        "old_rel": old_rel, "new_rel": new_rel,
        "old_old_sha": sha256_text(old_orig), "old_new_sha": sha256_text(old_new),
        "new_old_sha": sha256_text(new_orig), "new_new_sha": sha256_text(new_new),
        "index_sha": index_sha,
        "statuses": [[r.get("relpath"), r.get("status", ""), r.get("version", "")] for r in rows_new],
    }
    code = sha256_text(json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str))[:12]
    return {
        "code": code, "old_rel": old_rel, "new_rel": new_rel, "old_path": old_path, "new_path": new_path,
        "old_stem": old_stem, "new_stem": new_stem, "old_orig": old_orig, "new_orig": new_orig,
        "old_new": old_new, "new_new": new_new, "rows_new": rows_new, "index_changed": index_changed,
        "old_already": old_already, "new_already": new_already, "noop": noop,
        "old_status_before": old_status_before, "old_versions": old_versions,
        "old_count": len(old_rows), "actor": args.actor or "本人",
    }


def cmd_supersede(args) -> int:
    kb = _load_kb()
    if not getattr(args, "dry", False) and not getattr(args, "confirm", False):
        raise KBError("fail-closed：正式替代标注必须显式带 --confirm（并带 --preview-code）；先跑 --dry 预览拿 12 位校验码。")
    plan = _build_supersede_plan(kb, args)
    if plan["noop"]:
        print(f"【无需改动】{plan['old_rel']} 已标注被 [[{plan['new_stem']}]] 替代，新页已写替代关系，总索引旧行状态已是「作废」；不重复写入。")
        return 0
    if args.dry:
        print(f"【替代标注】{plan['old_stem']} → {plan['new_stem']}｜校验码：{plan['code']}｜零落盘预览")
        print(f"  旧页：{plan['old_rel']}（{'首行已有同一条标注，不重复加' if plan['old_already'] else '首行加替代标注'}；正文不改不删）")
        print(f"  新页：{plan['new_rel']}（{'已写替代关系，不重复加' if plan['new_already'] else '末尾写替代关系'}）")
        print(f"  总索引：旧行 {plan['old_count']} 行，状态 {plan['old_status_before']} → 作废（版本列保持 {plan['old_versions']} 不动）")
        print("  全文库：只重抽这两页，真搜验证新页；回执与备份在正式执行时生成")
        print("正式执行：在原命令末尾加 --confirm --preview-code " + plan["code"])
        return 0
    if not args.preview_code:
        raise KBError("正式替代标注必须带 --preview-code（先跑 --dry 拿 12 位校验码）。")
    if args.preview_code.strip().lower() != plan["code"].lower():
        raise KBError(f"校验码不符（现在算出来是 {plan['code']}），说明预览后旧页、新页或总索引变过，拒收；请重新 --dry。")
    with _locked(kb):
        plan2 = _build_supersede_plan(kb, args)
        if plan2["noop"]:
            print("【无需改动】替代后的状态已就位，不重复写入。")
            return 0
        if plan2["code"] != plan["code"]:
            raise KBError(f"校验码不符（锁内复核是 {plan2['code']}），拒收；请重新 --dry。")
        stamp = _dt.datetime.now().strftime("%y%m%d-%H%M%S")
        backups: list[tuple[Path, Path]] = []

        def backup(p: Path) -> None:
            if p.is_file():
                backups.append((p, _backup_file(kb, p, stamp)))

        try:
            for p in (plan2["old_path"], plan2["new_path"], kb.index_path, kb.ft_db):
                backup(p)
            for p, text in ((plan2["old_path"], plan2["old_new"]), (plan2["new_path"], plan2["new_new"])):
                tmp = p.with_name(p.name + f".tmp-{os.getpid()}")
                tmp.write_text(text, encoding="utf-8")
                os.replace(tmp, p)
            if plan2["index_changed"]:
                save_index(kb, plan2["rows_new"])
            stats = cmd_extract(kb, rebuild=False, only=[plan2["old_stem"], plan2["new_stem"]])
            if stats.get("失败", 0) or stats.get("待抽", 0) or stats.get("跳过", 0):
                raise KBError(f"全文库增量没抽成：{stats}")
            res = search_pages(kb, plan2["new_stem"], limit=8)
            if not any(plan2["new_rel"] in h["文件"] for h in res["命中"]):
                raise KBError(f"重抽后真搜新页名「{plan2['new_stem']}」没命中，全文库可能没更新")
            _append_log(kb, f"| {now_str()} | P-{stamp} | {plan2['actor']} | 替代标注 | {plan2['old_rel']} → {plan2['new_rel']}｜校验码 {plan2['code']}｜备份 {len(backups)} 件 | — | — | {kb.backup_dir.relative_to(kb.root)} |")
            receipt = kb.inbox_dir / f"替代回执-{stamp}.md"
            kb.inbox_dir.mkdir(parents=True, exist_ok=True)
            receipt.write_text(
                f"# 替代标注回执-{stamp}\n\n"
                f"- 状态：已完成｜校验码：{plan2['code']}｜执行者：{plan2['actor']}\n"
                f"- 旧页：{plan2['old_rel']}（首行加“已被 [[{plan2['new_stem']}]] 替代”标注，正文不改不删）\n"
                f"- 新页：{plan2['new_rel']}（写“替代 [[{plan2['old_stem']}]]”）\n"
                f"- 总索引：旧行 {plan2['old_count']} 行状态改「作废」，版本列保持 {plan2['old_versions']} 不动\n"
                f"- 全文库：两页已重抽，新页检索验证通过\n", encoding="utf-8")
            print(f"【成功】替代标注完成：{plan2['old_stem']} → {plan2['new_stem']}")
            print(f"   旧页：{plan2['old_rel']}（首行已加标注，正文未改未删）")
            print(f"   新页：{plan2['new_rel']}（已写替代关系）")
            print(f"   总索引：旧行状态改「作废」，版本列保持 {plan2['old_versions']} 不动")
            print(f"   回执：{receipt.relative_to(kb.root)}")
            print(f"   备份：{kb.backup_dir.relative_to(kb.root)}\\{stamp}")
            return 0
        except Exception as e:
            for orig, bak in reversed(backups):
                try:
                    shutil.copy2(bak, orig)
                except Exception:
                    pass
            raise KBError(f"替代标注没做成，已按备份回滚：{type(e).__name__}: {e}")


# ---------------------------------------------------------------------------
# 体检 / 速读包 / 家底
# ---------------------------------------------------------------------------
def cmd_checkup(args) -> int:
    kb = _load_kb()
    _, rows = load_index(kb)
    files = [f for d in kb.business_dirs() for f in d.rglob("*") if f.is_file() and not f.name.startswith("~$")]
    total = len(files)
    rel_set = {kb.norm_rel(f) for f in files}
    indexed = {r["relpath"] for r in rows}
    # 总索引里也会登记 99_回流 / 摘要页 / 综合页 里的页面；算“索引行有效率”时这些都算库内已知文件
    known_set = set(rel_set)
    for extra in (kb.inbox_dir, kb.index_dir / "摘要页", kb.index_dir / "综合页"):
        if extra.is_dir():
            for f in extra.rglob("*"):
                if f.is_file() and not f.name.startswith("~$"):
                    try:
                        known_set.add(kb.norm_rel(f))
                    except KBError:
                        pass
    valid_business = indexed & rel_set
    valid = indexed & known_set
    md_pages = []
    for sub in ("摘要页", "综合页"):
        d = kb.index_dir / sub
        if d.is_dir():
            md_pages += [p for p in d.glob("*.md") if not p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-"))]
    md_pages += [p for p in kb.inbox_dir.glob("*.md") if not p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-"))] if kb.inbox_dir.is_dir() else []
    # 双链核对范围：三处结论页目录 + 业务类目里的 md（类目里放的 md 也算“库里有的页”）
    link_scope = list(md_pages)
    for d in kb.business_dirs():
        link_scope += list(d.rglob("*.md"))
    names = {p.stem for p in link_scope} | {"首页-知识库导航"}
    if kb.index_dir.is_dir():
        names |= {p.stem for p in kb.index_dir.glob(f"{kb.homepage_prefix}*.md")}
    broken = 0
    bad_links = []
    for p in md_pages:
        txt = p.read_text(encoding="utf-8", errors="ignore")
        for m in re.finditer(r"\[\[([^\]|#]+)", txt):
            if m.group(1).strip() not in names:
                broken += 1
                bad_links.append(f"{p.name} → [[{m.group(1)}]]")
    for r in rows:
        if r.get("page") and r["page"].strip().rstrip(".md") not in names:
            broken += 1
            bad_links.append(f"索引行 {r['relpath']} → {r['page']}")
    trace_kw = ("原文引用", "来源清单", "出处", "可信度", "依据")
    trace_ok = sum(1 for p in md_pages if any(k in p.read_text(encoding="utf-8", errors="ignore") for k in trace_kw))
    trace_pct = (trace_ok / len(md_pages) * 100) if md_pages else 0.0
    # 全文库
    con = open_db(kb)
    n_docs = con.execute("SELECT count(*) FROM docs").fetchone()[0]
    n_pages = con.execute("SELECT count(*) FROM pages").fetchone()[0]
    n_pend = con.execute("SELECT count(*) FROM docs WHERE status='待抽'").fetchone()[0]
    pend = con.execute("SELECT relpath, engine FROM docs WHERE status='待抽' LIMIT 30").fetchall()
    n_skip = con.execute("SELECT count(*) FROM docs WHERE status='超限跳过'").fetchone()[0]
    skip_list = con.execute("SELECT relpath, size FROM docs WHERE status='超限跳过' LIMIT 30").fetchall()
    n_fail = con.execute("SELECT count(*) FROM docs WHERE status='失败'").fetchone()[0]
    fail_list = con.execute("SELECT relpath, engine FROM docs WHERE status='失败' LIMIT 30").fetchall()
    con.close()
    missing = sorted(rel_set - indexed)
    lines = []
    lines.append(f"# 知识库体检-{today_yymmdd()}\n")
    lines.append(f"> 执行：kb.py checkup｜时间：{now_str()}｜可信度：实测（脚本扫描）\n")
    lines.append("## 指标\n")
    lines.append("| 指标 | 实测 | 目标 | 说明 |")
    lines.append("|---|---|---|---|")
    pct = (len(valid_business) / total * 100) if total else 0
    lines.append(f"| 索引完整率 | {pct:.1f}%（{len(valid_business)}/{total}） | ≥90% | 业务目录里有文件的、索引表里也有的比例 |")
    vpct = (len(valid) / len(indexed) * 100) if indexed else 0
    lines.append(f"| 索引行有效率 | {vpct:.1f}%（{len(valid)}/{len(indexed)}） | 100% | 索引表里的行都能在磁盘上找到文件 |")
    lines.append(f"| 断链数 | {broken} | 0 | 双链或“关联结论页”指向不存在的页 |")
    lines.append(f"| 可追溯率 | {trace_pct:.1f}%（{trace_ok}/{len(md_pages)}） | 100% | 结论页里带原文引用/出处/依据的比例 |")
    lines.append(f"| 结论页数 | {len(md_pages)} 份 | — | 摘要页＋综合页＋回流页（不含体检报告本身） |")
    lines.append(f"| 全文库 | {n_docs} 件 / {n_pages} 页（待抽 {n_pend} 件，超限跳过 {n_skip} 件，失败 {n_fail} 件） | — | 抽不出正文的（多为扫描件）另列 |")
    lines.append("")
    if missing:
        lines.append("## 还没登记索引的文件（前 30 条）\n")
        for m in missing[:30]:
            lines.append(f"- {m}")
        if len(missing) > 30:
            lines.append(f"- …共 {len(missing)} 条")
        lines.append("")
    if bad_links:
        lines.append("## 断链明细\n")
        for b in bad_links[:30]:
            lines.append(f"- {b}")
        lines.append("")
    if pend:
        lines.append("## 待抽正文的文件（装了 PDF 组件或 OCR 后重跑 extract 即可）\n")
        for p, e in pend:
            lines.append(f"- {p}")
        lines.append("")
    if skip_list or fail_list:
        lines.append("## 超限跳过 / 抽取失败的文件\n")
        for p, size in skip_list:
            lines.append(f"- 超限跳过：{p}（{size / 1024 / 1024:.1f} MB，超过配置 max_extract_mb；要抽就调大阈值后重跑 extract）")
        for p, ename in fail_list:
            lines.append(f"- 抽取失败：{p}（{ename}；文件可能损坏或不是真正的该格式，修好或导出后再放进来重抽）")
        lines.append("")
    lines.append("## 下一步\n")
    lines.append("1. 看“还没登记索引的文件”：该收的走 `kb.py add`，不收的挪走；")
    lines.append("2. 断链逐个修：改双链或补页；")
    lines.append("3. 待抽件：装了 PDF 组件（PyMuPDF/pypdf/pdftotext）后重跑 `kb.py extract`；扫描件另做识字；")
    lines.append("4. 超限跳过/失败件：按上面提示处理。")
    report = "\n".join(lines) + "\n"
    # 操作报表只留底、不算正件：默认写到库根同级的「<库名>-操作报表」，不往库里写
    raw_out = (getattr(args, "out", "") or "").strip()
    if raw_out:
        out_dir = Path(raw_out).expanduser()
        if not out_dir.is_absolute():
            out_dir = Path.cwd() / out_dir
        out_dir = out_dir.resolve()
    else:
        out_dir = (kb.root.parent / f"{kb.root.name}-操作报表").resolve()
    if kb.inside(kb.root, out_dir) or out_dir == kb.root.resolve():
        raise KBError(f"操作报表要放库外留底，不能写进知识库里：{out_dir}。请用 --out 指定库外目录。")
    out = out_dir / f"知识库体检-{today_yymmdd()}.md"
    out_dir.mkdir(parents=True, exist_ok=True)
    out.write_text(report, encoding="utf-8")
    print(report)
    print(f"报告已存（库外操作报表，只留底、不算知识库正件）：{out}")
    return 0


def cmd_brief(args) -> int:
    kb = _load_kb()
    raw_q = args.query
    q = (" ".join(raw_q) if isinstance(raw_q, list) else str(raw_q or "")).strip()
    if not q:
        raise KBError("主题不能为空。例：python kb.py brief 烘箱 风门")
    toks = q.split()
    # 速读包是给只读端 / 库外同事看的：只打包最宽密级（默认“可共享”）；受控、绝密和未登记密级的一律不进包
    shared = kb.cfg["security_levels"][0]
    meta = _index_meta(kb)
    # 1) 相关结论页
    pages = []
    for d in (kb.index_dir / "摘要页", kb.index_dir / "综合页", kb.inbox_dir):
        if d.is_dir():
            for p in d.glob("*.md"):
                if p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-")):
                    continue
                if (meta.get(kb.norm_rel(p), {}).get("security") or "").strip() != shared:
                    continue
                txt = p.read_text(encoding="utf-8", errors="ignore")
                if all(t in p.name or t in txt for t in toks):
                    pages.append((p, txt))
    # 2) 原文摘录
    res = search_pages(kb, q, limit=args.limit, security_max=shared)
    out = [f"# 速读资料包｜主题：{q}", f"> 生成时间：{now_str()}｜条数：结论页 {len(pages)} 份、原文摘录 {len(res['命中'])} 条", ""]
    out.append(f"## 一、相关结论页（{len(pages)} 份）\n")
    for p, txt in pages[:12]:
        out.append(f"### {p.stem}\n")
        body = txt.strip().splitlines()
        out.append("\n".join(body[:40]) + ("\n…" if len(body) > 40 else ""))
        out.append("")
    out.append(f"## 二、原文摘录（{len(res['命中'])} 条）\n")
    for h in res["命中"]:
        out.append(f"- **{h['文件']}**｜{h['位置']}：{h['摘录']}")
    out.append(f"\n## 三、怎么用\n这份包只含「{shared}」级内容，可发给只读端的 AI 或同事；速读端出的结论仅限「{shared}」级，由用户转交主引擎，经统一沉淀出口 `kb.py settle` 落库并补齐五联，不直接写库。")
    text = "\n".join(out)
    if args.out:
        outp = Path(args.out)
        try:
            outp.parent.mkdir(parents=True, exist_ok=True)
            outp.write_text(text, encoding="utf-8")
        except OSError as e:
            raise KBError(f"速读包写不进去：{args.out}（{e}）")
        print(f"速读包已写：{args.out}（结论页 {len(pages)} 份，原文摘录 {len(res['命中'])} 条）")
    else:
        print(text)
    return 0


def cmd_stats(args) -> int:
    kb = _load_kb()
    _, rows = load_index(kb)
    files = [f for d in kb.business_dirs() for f in d.rglob("*") if f.is_file() and not f.name.startswith("~$")]
    size_gb = sum(f.stat().st_size for f in files) / (1024 ** 3)
    con = open_db(kb)
    n_docs = con.execute("SELECT count(*) FROM docs").fetchone()[0]
    n_pages = con.execute("SELECT count(*) FROM pages").fetchone()[0]
    n_pend = con.execute("SELECT count(*) FROM docs WHERE status='待抽'").fetchone()[0]
    n_skip = con.execute("SELECT count(*) FROM docs WHERE status='超限跳过'").fetchone()[0]
    n_fail = con.execute("SELECT count(*) FROM docs WHERE status='失败'").fetchone()[0]
    con.close()
    summary = [p for p in (kb.index_dir / "摘要页").glob("*.md")]
    comp = [p for p in (kb.index_dir / "综合页").glob("*.md")]
    inbox_md = [p for p in kb.inbox_dir.glob("*.md") if not p.name.startswith(("知识库体检-", "沉淀回执-", "替代回执-"))] if kb.inbox_dir.is_dir() else []
    print(f"库名：{kb.cfg['kb_name']}｜根：{kb.root}")
    print(f"目录：{len(kb.cfg['categories'])} 个类目｜业务文件 {len(files)} 件 / {size_gb:.2f} GB")
    print(f"索引：{len(rows)} 行｜全文库：docs {n_docs} / pages {n_pages} / 待抽 {n_pend} / 超限跳过 {n_skip} / 失败 {n_fail}")
    print(f"结论页：摘要 {len(summary)}＋综合 {len(comp)}＋回流 {len(inbox_md)}")
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def _load_kb() -> KB:
    root = find_root()
    try:
        cfg = json.loads((root / "config.json").read_text(encoding="utf-8-sig"))
    except (json.JSONDecodeError, UnicodeDecodeError) as e:
        raise KBError(f"config.json 不是合法的 UTF-8 JSON（{e}）。可从 00_索引/_备份 里找旧配置恢复，或对照 kb/config.example.json 重写。")
    if not isinstance(cfg, dict):
        raise KBError("config.json 最外层必须是 {...} 这种对象。")
    merged = json.loads(json.dumps(DEFAULT_CONFIG, ensure_ascii=False))
    for k, v in cfg.items():
        merged[k] = v
    for k in ("categories", "line_codes", "security_levels", "credibility_levels", "index_columns", "fixed_name_files"):
        if not isinstance(merged.get(k), list) or not merged.get(k):
            raise KBError(f"config.json 里的 {k} 应该是一个非空列表。")
    if not isinstance(merged.get("paths"), dict) or not all(isinstance(merged["paths"].get(x), str) and merged["paths"].get(x) for x in ("index", "inbox", "archive", "backup")):
        raise KBError("config.json 里的 paths 要有 index / inbox / archive / backup 四项（都是非空文字）。")
    if not all(isinstance(c, dict) and c.get("code") and c.get("name") for c in merged["categories"]):
        raise KBError("config.json 里的 categories 每一项都要有 code 和 name。")
    return KB(root, merged)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="kb.py", description="个人/部门 AI 知识库小工具（零第三方依赖）")
    p.add_argument("--version", action="version", version=f"kb {APP_VERSION}")
    sub = p.add_subparsers(dest="cmd")

    q = sub.add_parser("init", help="向导式建库")
    q.add_argument("path", nargs="?", help="建在哪个目录（默认当前目录）")
    q.add_argument("--name", default="", help="库名（跳过向导时用）")
    q.add_argument("--yes", "-y", action="store_true", help="不问问题，全用默认")
    q.add_argument("--force", action="store_true", help="目录里已有知识库时也重新初始化（旧 config.json 会先备份）")
    q.set_defaults(func=cmd_init)

    q = sub.add_parser("demo", help="在临时演示目录里跑一遍整套流程（也可指定目录：demo 我的演示目录）")
    q.add_argument("path", nargs="?", default=None)
    q.set_defaults(func=cmd_demo)

    q = sub.add_parser("add", help="把一份文件收进库（复制副本 + 生成入库提案）")
    q.add_argument("file")
    q.add_argument("--category", "-c", default="", help="类目编号或名字，如 02 或 技术资料（不填默认第一个类目）")
    q.add_argument("--subpath", default="", help="类目下面的子目录（可选）")
    q.add_argument("--line", default="", help="产线/条线代号")
    q.add_argument("--machine", default="", help="设备名")
    q.add_argument("--security", default="", help="密级")
    q.add_argument("--version", default="", help="版本")
    q.add_argument("--tag", default="", help="主题标签")
    q.add_argument("--credibility", default="", help="可信度")
    q.add_argument("--page", default="", help="关联结论页（页面名，不带 .md）")
    q.add_argument("--date", default="", help="文件日期 YYYY-MM-DD")
    q.add_argument("--proposer", default="本人", help="提出者（署名）")
    q.add_argument("--basis", default="", help="依据")
    q.add_argument("--note", default="")
    q.add_argument("--allow-sensitive", action="store_true", help="命中敏感词仍入库（默认拒收；仅确认不含绝密信息时用）")
    q.set_defaults(func=cmd_add)

    q = sub.add_parser("propose-page", help="生成结论页提案（新页面或替换页面）")
    q.add_argument("--dir", default="摘要页", help="放哪个目录：摘要页 / 综合页，或相对索引目录的路径")
    q.add_argument("--name", required=True, help="页面文件名，如 摘要-xxx-260101.md")
    q.add_argument("--src", required=True, help="草稿文件（.md）")
    q.add_argument("--replace", action="store_true", help="替换已有页面（自动带上改前指纹）")
    q.add_argument("--proposer", default="本人")
    q.add_argument("--basis", default="")
    q.add_argument("--note", default="")
    q.set_defaults(func=cmd_propose_page)

    q = sub.add_parser("settle", help="统一沉淀出口：一次补齐页面/总索引/首页/别名/全文五联（先 --dry 再 --confirm）")
    q.add_argument("--title", required=True, help="主题名，如 烘箱点检要点（自动加 -YYMMDD）")
    q.add_argument("--src", required=True, help="正文草稿文件（UTF-8 的 .md）")
    q.add_argument("--aliases", required=True, help="标准词;别名;查询组合（分号或逗号分隔）；无别名写「无别名—原因」")
    q.add_argument("--basis", default="", help="依据/出处")
    q.add_argument("--summary", default="", help="首页摘要（60 字内）")
    q.add_argument("--source", default="", help="库外原件路径（只引用留底，不搬运）")
    q.add_argument("--dir", default="", help="页面放哪：不写时标题以 摘要-/综合- 开头自动进对应页目录，其余落 99_回流；也可显式写 摘要页 / 综合页 或相对库根目录")
    q.add_argument("--line", default="", help="产线/条线代号")
    q.add_argument("--machine", default="", help="设备名")
    q.add_argument("--security", default="", help="密级（默认配置里第一项）")
    q.add_argument("--credibility", default="", help="可信度（默认配置里第一项）")
    q.add_argument("--actor", default="本人", help="执行者署名")
    q.add_argument("--dry", action="store_true", help="零落盘预览，出 12 位校验码")
    q.add_argument("--confirm", action="store_true", help="正式落盘（必须和 --preview-code 同用）")
    q.add_argument("--preview-code", default="")
    q.set_defaults(func=cmd_settle)

    q = sub.add_parser("supersede", help="旧页被替代：旧页首行加标注、新页写替代关系、总索引旧行状态改作废（先 --dry 再 --confirm）")
    q.add_argument("--old", required=True, help="被替代的旧页：页名（可不带 .md）或相对库根的路径")
    q.add_argument("--new", required=True, help="新页：页名或相对库根的路径（须已登记在总索引且状态不是作废）")
    q.add_argument("--actor", default="", help="执行者署名")
    q.add_argument("--dry", action="store_true", help="零落盘预览，出 12 位校验码")
    q.add_argument("--confirm", action="store_true", help="正式落盘（必须和 --preview-code 同用）")
    q.add_argument("--preview-code", default="")
    q.set_defaults(func=cmd_supersede)

    q = sub.add_parser("propose-row", help="给库里已有文件补一行索引（追加索引行提案）")
    q.add_argument("relpath", help="相对库根的文件路径")
    q.add_argument("--line", default="")
    q.add_argument("--machine", default="")
    q.add_argument("--security", default="")
    q.add_argument("--version", default="")
    q.add_argument("--tag", default="")
    q.add_argument("--credibility", default="")
    q.add_argument("--page", default="")
    q.add_argument("--date", default="")
    q.add_argument("--proposer", default="本人")
    q.add_argument("--basis", default="")
    q.add_argument("--note", default="")
    q.set_defaults(func=cmd_propose_row)

    q = sub.add_parser("extract", help="抽全文（增量）")
    q.add_argument("--rebuild", action="store_true", help="强制重抽")
    q.add_argument("--only", nargs="*", default=None, help="只抽路径里含这些字样的文件")
    q.set_defaults(func=lambda a: (print(_fmt_stats(cmd_extract(_load_kb(), a.rebuild, a.only))), 0)[1])

    q = sub.add_parser("search", help="查全文")
    q.add_argument("query", nargs="?", default="")
    q.add_argument("--limit", "-k", type=int, default=8)
    q.add_argument("--index", action="store_true", help="查台账（索引表）而不是全文")
    q.add_argument("--line", default="")
    q.add_argument("--category", default="")
    q.add_argument("--security-max", default=None, help="只返回这个密级及以下的结果（按 config 的 security_levels 从宽到严；不写不限制，写 全量 也不限制）")
    q.set_defaults(func=cmd_search)

    q = sub.add_parser("merge", help="合并提案：--dry 预览 → --preview-code 正式合并")
    q.add_argument("--proposal", help="提案文件路径")
    q.add_argument("--dry", action="store_true")
    q.add_argument("--preview-code", default="")
    q.add_argument("--actor", default="")
    q.add_argument("--undo", default="", help="撤销某个提案编号")
    q.add_argument("--confirm-undo", action="store_true")
    q.set_defaults(func=cmd_merge)

    q = sub.add_parser("undo", help="撤销某次合并（先预览）")
    q.add_argument("pid")
    q.add_argument("--confirm-undo", action="store_true")
    q.set_defaults(func=lambda a: _do_undo(_load_kb(), a.pid, a.confirm_undo))

    q = sub.add_parser("checkup", help="体检出报告（默认写到库外同级的 <库名>-操作报表，只留底不算正件）")
    q.add_argument("--out", default="", help="操作报表放哪个库外目录（默认：库根同级的 <库名>-操作报表）")
    q.set_defaults(func=cmd_checkup)

    q = sub.add_parser("brief", help="打一个速读包")
    q.add_argument("query", nargs="+", help="主题词（多个词用空格隔开，可加引号写成一个串）")
    q.add_argument("--limit", type=int, default=12)
    q.add_argument("--out", default="")
    q.set_defaults(func=cmd_brief)

    q = sub.add_parser("stats", help="看一眼库的家底")
    q.set_defaults(func=cmd_stats)
    return p


def _fmt_stats(st: dict) -> str:
    return "抽全文完成：" + "，".join(f"{k} {v}" for k, v in st.items())


def cmd_search(args) -> int:
    kb = _load_kb()
    q = (args.query or "").strip()
    if args.index:
        rows = search_index(kb, q, args.line, args.category, args.limit)
        print(f"台账命中 {len(rows)} 行：")
        for r in rows:
            print(f"- {r['relpath']}｜{r['line']}｜{r['machine']}｜{r['security']}｜{r['tag']}｜结论页 {r['page']}")
        return 0
    if not q:
        print("查询词是空的。用法：python kb.py search 关键词；查台账加 --index。")
        return 0
    res = search_pages(kb, q, args.limit, security_max=getattr(args, "security_max", None))
    print(f"全文检索「{q}」：命中 {res['命中数']} 条（{res.get('方式','')}）")
    for h in res["命中"]:
        print(f"- {h['文件']}｜{h['位置']}\n  {h['摘录']}")
    if not res["命中"]:
        print("  没查到。换个词，或先跑 kb.py extract 看这份文件抽没抽出正文。")
    return 0


def main(argv=None) -> int:
    # 控制台编码不认某个字符时（如老 GBK 窗口），用 ? 代替，不要二次崩掉
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "func", None):
        parser.print_help()
        return 0
    try:
        return args.func(args) or 0
    except KBError as e:
        print("【失败】", e)
        return 2
    except BrokenPipeError:
        return 0
    except KeyboardInterrupt:
        print("\n【已中断】")
        return 130
    except Exception as e:
        if os.environ.get("KB_DEBUG"):
            raise
        print(f"【失败】操作没做成（{type(e).__name__}）：{e}")
        print("        如果看不懂这句，可设环境变量 KB_DEBUG=1 再跑一次看详细原因，或把报错发到仓库 Issues。")
        return 1


if __name__ == "__main__":
    sys.exit(main())
