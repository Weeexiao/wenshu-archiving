# -*- coding: utf-8 -*-
"""一条命令完成：待归档资料 → 规范成果目录 + 三表目录 + 归档报告。

用法：
    python scripts/archive_run.py --init --inbox 待归档            # 建投递骨架
    python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026 --dry-run
    python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026
    python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026 \
        --learn "往年管理类档案目录.xlsx" --confirm 待确认清单.csv

约定（详见 references/80-一键模式.md）：
    待归档/<部门>/<事项文件夹或散文件>
  事项文件夹内可放 `_说明.txt`，用「题名：」「期限：」「文号：」「日期：」「收发文：」「责任者：」覆盖自动识别。
"""
from pathlib import Path
import argparse
import csv
import datetime
import os
import re
import shutil
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_catalog  # noqa: E402
import classify  # noqa: E402

try:  # 与既有脚本共用同一套约定；上游没有时退回本地实现，保证一键模式可独立跑
    from archive_common import PERIODS, component, inside, sha  # noqa: E402
except ImportError:  # pragma: no cover
    PERIODS = ("永久", "长期", "短期")

    def component(name, limit=80):
        s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", str(name)).strip(" .")
        return s[:limit] or "未命名"

    def inside(child, parent):
        try:
            Path(child).resolve().relative_to(Path(parent).resolve())
            return True
        except ValueError:
            return False

    def sha(path, chunk=1 << 20):
        import hashlib
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for block in iter(lambda: f.read(chunk), b""):
                h.update(block)
        return h.hexdigest()

SKIP_NAMES = {"thumbs.db", "desktop.ini", ".ds_store"}
SKIP_SUFFIX = {".partial", ".tmp", ".bak", ".lnk"}
ATTACH = re.compile(r"^(附件|附表|附录|附件[0-9一二三四五六七八九十]|正文|审批单|扫描件|复印件|附件：)")
DOC_ORDER = {".pdf": 0, ".ofd": 1, ".docx": 2, ".doc": 3, ".mhtml": 4, ".mht": 5,
             ".wps": 6, ".xlsx": 7, ".xls": 8}
HINT_KEYS = ("题名", "期限", "文号", "日期", "收发文", "责任者")
NOTE_FILE = "_说明.txt"


def skipped(path: Path):
    name = path.name.lower()
    return (name in SKIP_NAMES or name.startswith("~$") or path.suffix.lower() in SKIP_SUFFIX)


def group_key(title: str):
    """把同一事项的散文件归到一起：去掉附件前缀、序号、副本标记。"""
    s = re.sub(r"^\d{3,4}[-－][ 　]*", "", title)
    s = re.sub(r"^(附件|附表|附录)[0-9一二三四五六七八九十]*[：:\.、]?", "", s)
    s = re.sub(r"(正文|审批单|扫描件|复印件|副本|扫描版|\s*\(\d+\))$", "", s)
    s = re.sub(r"[-_－—\s]*(附件|附表|附录|附件材料|附件资料)[0-9一二三四五六七八九十]*$", "", s)
    s = re.sub(r"[-_－—]?(v\d+|终版|定稿|修改稿|讨论稿)$", "", s)
    return re.sub(r"[\s\-_－—]+", "", s)


def read_hints(folder: Path):
    hints = {}
    note = folder / NOTE_FILE
    if not note.is_file():
        return hints
    for line in note.read_text("utf-8", errors="replace").splitlines():
        m = re.match(r"\s*([^:：]{1,6})\s*[:：]\s*(.+)", line)
        if m and m.group(1).strip() in HINT_KEYS:
            hints[m.group(1).strip()] = m.group(2).strip()
    return hints


class Unit:
    def __init__(self, dept, source, title, files):
        self.dept = dept
        self.source = source
        self.title = title
        self.files = files
        self.hints = {}
        self.period = ""
        self.reason = ""
        self.confidence = ""
        self.io = ""
        self.docno = ""
        self.owner = ""
        self.date = ""
        self.date_from = ""
        self.seq = 0
        self.dest = None
        self.notes = []

    def __repr__(self):
        return "<Unit %s/%s>" % (self.dept, self.title)


def collect(inbox: Path):
    units, unknown = [], []
    for top in sorted(inbox.iterdir()):
        if skipped(top) or top.name == "投递说明.txt":
            continue
        if top.is_dir():
            dept = classify.normalize_dept(top.name)
            if not dept:
                unknown.append(top.name)
                dept = top.name
            folders, loose = [], []
            for child in sorted(top.iterdir()):
                if skipped(child) or child.name == NOTE_FILE:
                    continue
                (folders if child.is_dir() else loose).append(child)
            for folder in folders:
                files = [p for p in folder.rglob("*") if p.is_file() and not skipped(p)]
                title = classify.clean_filename(folder.name, strip_seq=False) or folder.name
                u = Unit(dept, folder, title, files)
                u.hints = read_hints(folder)
                units.append(u)
            bucket = {}
            for f in loose:
                bucket.setdefault(group_key(classify.clean_filename(f.name)), []).append(f)
            for _key, files in bucket.items():
                files.sort(key=lambda p: (ATTACH.match(p.name) is not None,
                                          DOC_ORDER.get(p.suffix.lower(), 99)))
                units.append(Unit(dept, files[0], classify.clean_filename(files[0].name), files))
        else:
            title = classify.clean_filename(top.name)
            units.append(Unit("待判定部门", top, title, [top]))
    return units, unknown


def choose_main(files):
    def rank(p):
        return (ATTACH.match(p.name) is not None,
                0 if classify.DOCNO.match(classify.clean_filename(p.name)) else 1,
                DOC_ORDER.get(p.suffix.lower(), 99), len(p.name))
    return sorted(files, key=rank)[0] if files else None


def describe(u: Unit, learner=None, company="九建公司", upper="中交建筑"):
    """补齐题名、文号、收发文、责任者、日期、期限建议。"""
    main = choose_main(u.files)
    info = classify.parse_docname(main.name if main else u.title)
    title = u.hints.get("题名") or u.title or info["标题"]
    u.title = classify.clean_filename(title, strip_seq=True)
    u.docno = u.hints.get("文号", info["文号"])
    u.io = u.hints.get("收发文", info["收发文"])
    # 责任者惯例：收文记来文机关（上级），发文与内部材料记本单位（与2025年目录一致）
    if u.hints.get("责任者"):
        u.owner = u.hints["责任者"]
    elif u.io == "收文":
        u.owner = upper
    else:
        u.owner = info["责任者"] or company

    u.date = u.hints.get("日期", "") or classify.find_date(u.source.name) or classify.find_date(u.title)
    if u.date:
        u.date_from = "文件名"
    else:
        # 文件名没有日期：按正文优先顺序逐个试（正文 docx/mhtml/ofd，附件最后）
        for f in sorted(u.files, key=lambda p: (ATTACH.match(p.name) is not None,
                                                DOC_ORDER.get(p.suffix.lower(), 99)))[:5]:
            guess = classify.date_from_file(f)
            if guess:
                u.date, u.date_from = guess, f.suffix.lower().lstrip(".") or "正文"
                break

    if main is not None and not u.hints.get("题名"):
        main_title = classify.clean_filename(main.name, strip_seq=True)
        same = classify._lcs(u.title, main_title)
        shorter = max(1, min(len(u.title), len(main_title)))
        if u.source.is_dir() and same / shorter < 0.55:
            u.notes.append("文件夹名与主件题名差异较大，主件为《%s》，请核对题名" % main_title)

    if u.hints.get("期限"):
        u.period, u.confidence, u.reason = u.hints["期限"], "高", "投递方在 _说明.txt 中注明"
    else:
        s = classify.suggest_period(u.title, u.dept, learner)
        u.period, u.confidence, u.reason = s["期限"], s["置信"], s["依据"]
    u.period = classify.period_folder(u.period)
    if u.period not in PERIODS:
        u.period = ""
    return u


def load_confirm(path):
    over = {}
    if not path:
        return over
    with open(path, encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            dept = (r.get("部门") or "").strip()
            title = (r.get("题名") or "").strip()
            period = (r.get("确认期限") or "").strip()
            if title and period:
                over[(dept, title)] = period
    return over


def existing_max_seq(catalog):
    """读已有目录，返回 {(期限,部门): 已用最大序号}，用于续编。"""
    seq = {}
    if not catalog:
        return seq
    import openpyxl
    wb = openpyxl.load_workbook(catalog, read_only=True, data_only=True)
    try:
        for sheet in PERIODS:
            if sheet not in wb.sheetnames:
                continue
            for row in wb[sheet].iter_rows(min_row=4, max_col=9, values_only=True):
                if not row or not row[1]:
                    continue
                m = re.search(r"-(\d{4})$", str(row[1]))
                if m:
                    key = (sheet, str(row[8] or ""))
                    seq[key] = max(seq.get(key, 0), int(m.group(1)))
    finally:
        wb.close()
    return seq


def load_catalog_rows(catalog):
    """把已有目录表的行读回来，用于分次投递时合并（不丢已归档记录）。"""
    rows = []
    if not catalog or not Path(catalog).is_file():
        return rows
    import openpyxl
    wb = openpyxl.load_workbook(catalog, read_only=True, data_only=True)
    try:
        if not set(PERIODS).issubset(wb.sheetnames):
            raise ValueError("已有目录缺少永久、长期或短期工作表：%s" % catalog)
        for sheet in PERIODS:
            for r in wb[sheet].iter_rows(min_row=4, max_col=10, values_only=True):
                if not r or not any(v is not None for v in r):
                    continue
                if not r[1] or not r[5] or not r[8]:
                    raise ValueError("已有目录行缺档号、题名或部门：%s" % sheet)
                code = str(r[1])
                m = re.search(r"-(\d{4})$", code)
                date = r[6]
                if isinstance(date, (datetime.date, datetime.datetime)):
                    date = "%04d-%02d-%02d" % (date.year, date.month, date.day)
                note = str(r[9] or "") if sheet != "永久" else ""
                count = re.search(r"共(\d+)件", note)
                rows.append(dict(期限=sheet, 部门=str(r[8] or ""),
                                 序号=int(m.group(1)) if m else 0,
                                 题名=str(r[5] or ""), 收发文=str(r[2] or ""),
                                 文号=str(r[3] or ""), 责任者=str(r[4] or ""),
                                 日期=str(date or ""), 关联件数=int(count.group(1)) if count else 1, 档号=code,
                                 关联说明=note,
                                 归档路径=str(r[9] or "") if sheet == "永久" else ""))
    finally:
        wb.close()
    return rows


def self_check(root, rows):
    """目录与实体对账：缺失实体、空单元、编号重复、实体多出记录。"""
    issues, seen = [], {}
    for r in rows:
        seq = int(r["序号"])
        seen.setdefault((r["期限"], r["部门"], seq), []).append(r["题名"])
        path = Path(r["归档路径"]) if r.get("归档路径") else (
            root / r["期限"] / component(r["部门"])
            / component("%04d-%s" % (seq, classify.safe_title(r["题名"]))))
        if not path.exists():
            issues.append("目录有记录、实体缺失：%s %04d %s" % (r["部门"], seq, r["题名"]))
        elif not any(p.is_file() for p in path.rglob("*")):
            issues.append("空单元（里面没有文件）：%s %04d %s" % (r["部门"], seq, r["题名"]))
    for (period, dept, seq), titles in seen.items():
        if len(titles) > 1:
            issues.append("编号重复：%s %s %04d 共 %d 条记录" % (period, dept, seq, len(titles)))
    recorded = {(r["期限"], r["部门"], classify.safe_title(r["题名"])) for r in rows}
    if Path(root).is_dir():
        for period in PERIODS:
            pdir = Path(root) / period
            if not pdir.is_dir():
                continue
            for dept_dir in sorted(p for p in pdir.iterdir() if p.is_dir()):
                for unit in sorted(p for p in dept_dir.iterdir() if p.is_dir()):
                    title = unit.name.split("-", 1)[1] if "-" in unit.name else unit.name
                    if (period, dept_dir.name, title) not in recorded:
                        issues.append("实体有、目录无记录：%s／%s／%s" % (period, dept_dir.name, unit.name))
    return issues


def source_jobs(u, inbox):
    """散文件也必须复制完整关联组；禁止跨出投递根的链接。"""
    base = u.source if u.source.is_dir() else u.source.parent
    jobs = []
    for src in sorted(u.files):
        if not inside(src, inbox) or src.is_symlink() or any(
                p.is_symlink() or getattr(p, "is_junction", lambda: False)()
                for p in src.parents if p != inbox and inside(p, inbox)):
            raise ValueError("源资料含外部路径或链接：%s" % src)
        jobs.append((src, src.relative_to(base)))
    if not jobs or not any(src.stat().st_size > 0 for src, _ in jobs):
        raise ValueError("源单元为空：%s" % u.title)
    return jobs


def copy_jobs(jobs, target):
    for src, relative in jobs:
        dst = target / relative
        if dst.exists():
            if dst.is_file() and sha(dst) == sha(src):
                continue
            raise ValueError("目标存在同名异内容：%s" % dst)
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        if sha(dst) != sha(src):
            raise ValueError("复制后校验失败：%s" % dst)


def matter_key(dept, title):
    return (classify.normalize_dept(dept) or dept, classify.safe_title(title))


CONFIRM_FIELDS = ["部门", "题名", "建议期限", "依据", "置信", "确认期限"]


def confirm_rows(path):
    records = {}
    if not path:
        return records
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not {"部门", "题名", "确认期限"}.issubset(reader.fieldnames or []):
            raise ValueError("确认表缺少必要字段：%s" % path)
        for r in reader:
            dept, title = (r.get("部门") or "").strip(), (r.get("题名") or "").strip()
            if not dept or not title:
                raise ValueError("确认表存在空部门或题名")
            k = matter_key(dept, title)
            if k in records:
                raise ValueError("确认表事项重复：%s / %s" % k)
            r = {field: (r.get(field) or "").strip() for field in CONFIRM_FIELDS}
            value = r["确认期限"]
            if value and classify.period_folder(value) not in PERIODS:
                raise ValueError("无效确认期限：%s / %s" % (title, value))
            if value:
                r["确认期限"] = classify.period_folder(value)
            records[k] = r
    return records


def existing_records(root, catalog, extra_catalog):
    """先对账再改动：目录与实体必须一一对应，同事项跨期限重复不得自动合并。"""
    physical, numbers = {}, set()
    for period in PERIODS:
        parent = root / period
        if not parent.exists():
            continue
        if parent.is_symlink() or getattr(parent, "is_junction", lambda: False)():
            raise ValueError("成果目录含链接：%s" % parent)
        for dept_dir in sorted(parent.iterdir()):
            if skipped(dept_dir):
                continue
            if not dept_dir.is_dir() or dept_dir.is_symlink() or getattr(dept_dir, "is_junction", lambda: False)():
                raise ValueError("部门目录异常：%s" % dept_dir)
            for unit in sorted(dept_dir.iterdir()):
                if skipped(unit):
                    continue
                m = re.fullmatch(r"(\d{4})-(.+)", unit.name)
                if not m or not unit.is_dir() or unit.is_symlink() or getattr(unit, "is_junction", lambda: False)() or not inside(unit, root):
                    raise ValueError("归档实体目录异常：%s" % unit)
                seq = int(m.group(1))
                k = matter_key(dept_dir.name, m.group(2))
                nk = (period, k[0], seq)
                if k in physical:
                    raise ValueError("同一事项存在重复实体，先人工核对，不自动删除：%s / %s" % k)
                if nk in numbers:
                    raise ValueError("已有实体档号重复：%s" % (nk,))
                contents = list(unit.rglob("*"))
                if any(p.is_symlink() or getattr(p, "is_junction", lambda: False)() for p in contents):
                    raise ValueError("已有实体含链接，先核对：%s" % unit)
                if not any(p.is_file() for p in contents):
                    raise ValueError("已有实体为空：%s" % unit)
                physical[k] = (period, seq, unit)
                numbers.add(nk)

    rows = {}
    paths = []
    if catalog.is_file():
        paths.append(catalog)
    if extra_catalog:
        extra = Path(extra_catalog).resolve()
        if not extra.is_file():
            raise ValueError("指定旧目录不存在：%s" % extra)
        if extra != catalog.resolve():
            paths.append(extra)
    codes = {}
    for path in paths:
        seen = set()
        for r in load_catalog_rows(path):
            k = matter_key(r["部门"], r["题名"])
            if k in seen:
                raise ValueError("已有目录事项重复：%s / %s" % k)
            seen.add(k)
            if k in rows:
                if rows[k]["档号"] != r["档号"]:
                    raise ValueError("本地目录与指定目录档号冲突：%s / %s" % k)
                continue  # 本地目录更新，不用旧副本覆盖人工调整
            if r["档号"] in codes or k not in physical:
                raise ValueError("已有目录重复或实体缺失：%s / %s" % k)
            period, seq, path_on_disk = physical[k]
            if period != r["期限"] or seq != r["序号"] or r["部门"] != path_on_disk.parent.name:
                raise ValueError("已有目录与实体档号不一致：%s / %s" % k)
            r["归档路径"] = str(path_on_disk)
            if period == "永久":
                r["关联件数"] = sum(p.is_file() for p in path_on_disk.rglob("*"))
            rows[k] = r
            codes[r["档号"]] = k
    if set(physical) != set(rows):
        k = next(iter(set(physical) - set(rows)))
        raise ValueError("实体没有目录记录，先核对原成果；未改动：%s / %s" % k)
    return rows, physical


def path_for(root, period, dept, seq, title):
    if not 1 <= seq <= 9999:
        raise ValueError("档号超出四位编号：%s" % seq)
    path = root / period / component(dept) / component("%04d-%s" % (seq, title))
    if not inside(path, root):
        raise ValueError("成果路径超出归档根目录")
    return path


def plan_units(args, inbox, root, catalog, pending_csv):
    previous, physical = existing_records(root, catalog, args.catalog)
    confirmation = confirm_rows(pending_csv) if pending_csv.is_file() else {}
    if args.confirm:
        # 外部确认表覆盖其明确填写项；未填写不抹去已有选择。
        for k, r in confirm_rows(args.confirm).items():
            if k not in confirmation or r["确认期限"]:
                confirmation[k] = r
    learner = classify.Learner(args.learn) if args.learn else None
    units, unknown = collect(inbox)
    if not units:
        raise ValueError("待归档目录里没有可用文件")
    keys = set()
    log = []
    for u in units:
        describe(u, learner, args.company)
        k = matter_key(u.dept, u.title)
        if k in keys:
            raise ValueError("本批事项重复或截断后同名：%s / %s" % k)
        keys.add(k)
        u.key, u.jobs = k, source_jobs(u, inbox)
        u.confirmed = confirmation.get(k, {}).get("确认期限", "")
        u.suggested = u.period
        if u.confirmed:
            u.period, u.confidence, u.reason = u.confirmed, "高", "确认表指定"
        if k in physical:
            period, seq, old = physical[k]
            # 对已归档内容只复用原实体，防止同题名异内容被当成同一事项。
            for src, relative in u.jobs:
                dst = old / relative
                if not inside(dst, old) or not dst.is_file() or dst.is_symlink() or sha(dst) != sha(src):
                    raise ValueError("已归档同名事项与投递内容不一致，请人工核对：%s / %s" % k)
            if not u.confirmed:
                u.period = period
                u.reason = "已有归档期限（需修改请填确认期限）"
            u.old_path, u.old_period, u.old_seq = old, period, seq

    for k, r in confirmation.items():
        if k in previous and k not in keys and r["确认期限"] and r["确认期限"] != previous[k]["期限"]:
            raise ValueError("有需改期限的旧事项不在本次投递目录，请补齐原事项后重跑：%s / %s" % k)

    maxima = {}
    for (period, seq, disk) in physical.values():
        key = (period, disk.parent.name)
        maxima[key] = max(maxima.get(key, 0), seq)
    rows = dict(previous)
    operations = []
    ready = sorted([u for u in units if u.period in PERIODS],
                   key=lambda u: (PERIODS.index(u.period), u.dept, u.date or "9999-99-99", u.docno, u.title))
    for u in ready:
        prior = getattr(u, "old_path", None)
        if prior and u.old_period == u.period:
            u.seq, u.dest = u.old_seq, prior
            log.append("保留已有单元：%s" % prior.relative_to(root))
            continue
        nkey = (u.period, u.dept)
        u.seq = maxima.get(nkey, 0) + 1
        maxima[nkey] = u.seq
        u.dest = path_for(root, u.period, u.dept, u.seq, u.key[1])
        if u.dest.exists():
            raise ValueError("目标目录已存在：%s" % u.dest)
        code = classify.doc_code(args.unit_code, args.year, u.period, u.dept, u.seq)
        if prior:
            record = dict(previous[u.key])
            record.update(期限=u.period, 序号=u.seq, 档号=code, 归档路径=str(u.dest))
            # 转出永久时仅清除路径列的展示；其他编目字段、关联件数保留。
            log.append("确认改期限：%s → %s（%s → %s）" %
                       (prior.relative_to(root), u.dest.relative_to(root), previous[u.key]["档号"], code))
        else:
            record = dict(期限=u.period, 部门=u.dept, 序号=u.seq, 题名=u.key[1],
                          收发文=u.io, 文号=u.docno, 责任者=u.owner, 日期=u.date,
                          关联件数=len(u.files), 档号=code, 归档路径=str(u.dest))
            log.append("新增归档：%s（%d 个文件）" % (u.dest.relative_to(root), len(u.jobs)))
        rows[u.key] = record
        operations.append((u, prior))
    for u in units:
        confirmation[u.key] = dict(zip(CONFIRM_FIELDS,
            [u.dept, u.title, u.suggested or "待定", u.reason, u.confidence, u.confirmed]))
    log.append("本轮 %d 项；目录累计 %d 项；其中新建 %d 项、改期限 %d 项" %
               (len(ready), len(rows), sum(old is None for _, old in operations),
                sum(old is not None for _, old in operations)))
    return units, unknown, ready, list(rows.values()), confirmation, operations, log


def write_confirmation(path, records):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CONFIRM_FIELDS)
        writer.writeheader()
        writer.writerows(records.values())


class ArchiveRecoveryRequired(RuntimeError):
    pass


def install_batch(root, stage, operations, rows, output_files):
    """先暂存新实体与表格，后移动；任何普通异常都回退本批变更。"""
    moved, replaced = [], []
    try:
        for i, (u, old) in enumerate(operations):
            if old is None:
                target = stage / "new" / str(i)
                copy_jobs(u.jobs, target)
            else:
                target = old
            u.staged_source = target
        for u, _ in operations:
            if u.dest.exists():
                raise ValueError("目标在执行期间出现：%s" % u.dest)
            u.dest.parent.mkdir(parents=True, exist_ok=True)
            u.staged_source.rename(u.dest)
            moved.append((u.staged_source, u.dest))
        issues = self_check(root, rows)
        if issues:
            raise ValueError("结果对账失败：\n" + "\n".join(issues))
        for staged, final in output_files:
            backup = stage / ("backup-" + final.name)
            if final.exists():
                shutil.copy2(final, backup)
            os.replace(staged, final)
            replaced.append((final, backup))
    except BaseException:
        # 先恢复目录表，再恢复实体；回退失败保留事务目录以供人工恢复。
        try:
            for final, backup in reversed(replaced):
                if backup.exists():
                    os.replace(backup, final)
                else:
                    final.unlink()
            for old, new in reversed(moved):
                old.parent.mkdir(parents=True, exist_ok=True)
                new.rename(old)
        except BaseException as exc:
            try:
                (stage / "需人工恢复.txt").write_text(str(exc), encoding="utf-8")
            finally:
                raise ArchiveRecoveryRequired("事务回退未完成，保留暂存目录，禁止继续归档：%s" % stage) from exc
        raise


def write_report(path, year, company, units, skipped_units, log, issues, unknown, dry_run):
    by_period = {p: [u for u in units if u.period == p] for p in PERIODS}
    low = [u for u in units if u.confidence in ("低", "待判定")]
    nodate = [u for u in units if not u.date]
    noted = [u for u in units if u.notes]
    body = ["# %s%s年管理类档案归档报告" % (company, year), "",
            "生成时间：%s%s" % (datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                             "（试运行，未落地）" if dry_run else ""), ""]
    n = 0

    def section(title):
        nonlocal n
        n += 1
        if body[-1] != "":
            body.append("")
        body.extend(["## %s、%s" % ("一二三四五六七八九十"[n - 1], title), ""])

    section("总数")
    body += ["| 期限 | 归档单元 | 文件数 |", "|---|---|---|"]
    for p in PERIODS:
        group = by_period[p]
        body.append("| %s | %d | %d |" % (p, len(group), sum(len(u.files) for u in group)))
    body += ["| 合计 | %d | %d |" % (len(units), sum(len(u.files) for u in units)), ""]

    if unknown:
        section("未识别部门（按目录名直接建块，请核对）")
        body += ["- %s" % x for x in unknown] + [""]

    section("需要人工确认的期限（%d 项）" % len(low))
    body += ["| 部门 | 题名 | 建议期限 | 置信 | 依据 |", "|---|---|---|---|---|"]
    for u in low:
        body.append("| %s | %s | %s | %s | %s |" % (u.dept, u.title, u.period or "待定",
                                                    u.confidence, u.reason))
    if not low:
        body.append("（无，全部为规则直接命中或样例库高置信判定）")

    if noted:
        section("需要核对的事项（文件与文件夹名不一致等）")
        body += ["- %s／%s：%s" % (u.dept, u.title, "；".join(u.notes)) for u in noted]
    if nodate:
        section("缺成文日期（%d 项，目录日期留空，需补）" % len(nodate))
        body += ["- %s／%s" % (u.dept, u.title) for u in nodate]
    if skipped_units:
        section("未归档项（期限未判定，未复制）")
        body += ["- %s／%s（%s）" % (u.dept, u.title, u.reason) for u in skipped_units]
    if issues:
        section("自检与其他问题")
        body += ["- %s" % x for x in issues]
    section("操作日志")
    body += ["```", *log[-60:], "```", "",
             "> 期限、题名、日期均为规则与文内提取的建议值，最终以档案人员确认和交接单为准。"]
    Path(path).write_text("\n".join(body) + "\n", encoding="utf-8")


def run(args):
    inbox, out = Path(args.inbox).resolve(), Path(args.out).resolve()
    if not inbox.is_dir():
        raise SystemExit("待归档目录不存在：%s" % inbox)
    if inside(out, inbox) or inside(inbox, out):
        raise SystemExit("待归档目录与成果目录不能互相包含")
    year = str(args.year)
    if not re.fullmatch(r"\d{4}", year):
        raise SystemExit("归档年度必须是四位数字")
    root = out / ("%s年" % year)
    if not inside(root, out):
        raise SystemExit("年度成果目录不在指定成果根目录内")
    catalog = root / component("%s%s年管理类档案目录.xlsx" % (args.company, year))
    pending_csv = root / "待确认清单.csv"
    report = root / "归档报告.md"
    stage = root / "._archive_transaction"
    if stage.exists():
        raise SystemExit("有未结束的归档事务，请先核查并恢复：%s" % stage)
    recovery_required = False
    if not args.dry_run:
        root.mkdir(parents=True, exist_ok=True)
        stage.mkdir()  # 原子创建：阻止同时写入同一年度
    try:
        units, unknown, ready, rows, confirmation, operations, log = plan_units(
            args, inbox, root, catalog, pending_csv)
        skipped_units = [u for u in units if u.period not in PERIODS]
        if args.dry_run:
            out.mkdir(parents=True, exist_ok=True)
            target = out / "归档报告（试运行）.md"
            write_report(target, year, args.company, ready, skipped_units, log, [], unknown, True)
            print("试运行完成，未写入成果文件。报告：%s" % target)
        else:
            # 目录与确认记录先生成到隔离暂存；写入失败不触碰现有实体。
            build_catalog.build(rows, stage / catalog.name, year, args.company, args.unit_code)
            write_confirmation(stage / pending_csv.name, confirmation)
            write_report(stage / report.name, year, args.company, ready, skipped_units, log, [], unknown, False)
            log_path = root / "复制日志.txt"
            prior_log = log_path.read_text(encoding="utf-8") if log_path.is_file() else ""
            (stage / log_path.name).write_text(prior_log + "%s\n%s\n" %
                (datetime.datetime.now(), "\n".join(log)), encoding="utf-8")
            output_files = [(stage / f.name, f) for f in (catalog, pending_csv, report, log_path)]
            # 记录操作映射；进程异常中断时下次启动会拒绝重跑，便于恢复。
            (stage / "操作计划.txt").write_text("\n".join(log), encoding="utf-8")
            install_batch(root, stage, operations, rows, output_files)
            print("目录：%s\n报告：%s" % (catalog, report))
        print("本轮归档单元 %d 个，目录累计 %d 个，期限未判定 %d 个" %
              (len(ready), len(rows), len(skipped_units)))
        return 0
    except (ValueError, OSError, RuntimeError) as exc:
        recovery_required = isinstance(exc, ArchiveRecoveryRequired)
        print("归档未完成：%s" % exc, file=sys.stderr)
        return 1
    finally:
        if not args.dry_run and not recovery_required and stage.is_dir() and not (stage / "需人工恢复.txt").exists():
            shutil.rmtree(stage)


def init_inbox(inbox: Path):
    inbox.mkdir(parents=True, exist_ok=True)
    for full, _code, _std, _alias in classify.DEPARTMENTS:
        (inbox / full).mkdir(exist_ok=True)
        note = inbox / full / NOTE_FILE
        if not note.exists():
            note.write_text("题名：\n期限：\n文号：\n日期：\n收发文：\n责任者：\n"
                            "（可删。只在需要覆盖自动识别时填对应行，其余留空）\n", encoding="utf-8")
    (inbox / "投递说明.txt").write_text(
        "1. 按部门放资料：一级文件夹＝部门（写简称也认，如“财务部”）。\n"
        "2. 一个事项一个子文件夹；正文、附件、审批单、请示批复都放进去，\n"
        "   里面的子文件夹（如“审批单”“1-请示”）会原样保留。\n"
        "3. 散文件也可以直接放，脚本按文件名把同一事项合并。\n"
        "4. 要指定期限或题名，在事项文件夹里放 _说明.txt，填「期限：永久/长期/短期」。\n"
        "5. 放好后运行：python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026\n",
        encoding="utf-8")
    print("已建立投递目录：%s" % inbox)


def main():
    ap = argparse.ArgumentParser(description="文书档案一键归档")
    ap.add_argument("--inbox", required=True, help="待归档目录")
    ap.add_argument("--out", help="成果目录")
    ap.add_argument("--year", default=str(datetime.date.today().year))
    ap.add_argument("--company", default="九建公司")
    ap.add_argument("--unit-code", default="SIGJ09")
    ap.add_argument("--learn", help="往年目录表，用作期限建议样例（可选）")
    ap.add_argument("--confirm", help="已填好的待确认清单.csv（可选）")
    ap.add_argument("--catalog", help="已有目录表，用于续编档号（可选）")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--init", action="store_true", help="只建立投递目录骨架")
    a = ap.parse_args()
    if a.init:
        init_inbox(Path(a.inbox).resolve())
        return 0
    if not a.out:
        ap.error("需要 --out 成果目录")
    return run(a)


if __name__ == "__main__":
    sys.exit(main())
