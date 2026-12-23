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
        if skipped(top):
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
        for sheet in PERIODS:
            if sheet not in wb.sheetnames:
                continue
            for r in wb[sheet].iter_rows(min_row=4, max_col=10, values_only=True):
                if not r or not r[1]:
                    continue
                code = str(r[1])
                m = re.search(r"-(\d{4})$", code)
                date = r[6]
                if isinstance(date, (datetime.date, datetime.datetime)):
                    date = "%04d-%02d-%02d" % (date.year, date.month, date.day)
                rows.append(dict(期限=sheet, 部门=str(r[8] or ""),
                                 序号=int(m.group(1)) if m else 0,
                                 题名=str(r[5] or ""), 收发文=str(r[2] or ""),
                                 文号=str(r[3] or ""), 责任者=str(r[4] or ""),
                                 日期=str(date or ""), 关联件数=1, 档号=code,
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


def copy_unit(u: Unit, log, dry_run=False):
    target = u.dest
    jobs = []
    if u.source.is_file():
        jobs.append((u.source, target / u.source.name))
    else:
        for p in sorted(u.source.rglob("*")):
            if p.is_file() and not skipped(p):
                jobs.append((p, target / p.relative_to(u.source)))
    if not jobs:
        raise ValueError("没有可复制的文件")
    for src, dst in jobs:
        if dst.exists():
            if dst.is_file() and sha(dst) == sha(src):
                continue
            raise ValueError("目标已存在同名异内容文件：%s" % dst.name)
        if dry_run:
            continue
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        if sha(dst) != sha(src):
            raise ValueError("复制后校验失败：%s" % dst.name)
    log.append("%s复制 %d 个文件 → %s" % ("拟" if dry_run else "已",
                                        len(jobs), target.relative_to(target.parent.parent)))
    return len(jobs)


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
    root = out / ("%s年" % year)
    learner = classify.Learner(args.learn) if args.learn else None
    overrides = load_confirm(args.confirm)
    base_seq = existing_max_seq(args.catalog)

    units, unknown = collect(inbox)
    if not units:
        raise SystemExit("待归档目录里没有可用文件")
    for u in units:
        describe(u, learner, args.company)
        if (u.dept, u.title) in overrides:
            u.period = classify.period_folder(overrides[(u.dept, u.title)])
            u.confidence, u.reason = "高", "确认表指定"

    ready = [u for u in units if u.period in PERIODS]
    skipped_units = [u for u in units if u.period not in PERIODS]

    # 编号：按 期限+部门 各自续编，同部门内按日期、文号、题名排序
    for period in PERIODS:
        for dept in {u.dept for u in ready if u.period == period}:
            group = sorted([u for u in ready if u.period == period and u.dept == dept],
                           key=lambda u: (u.date or "9999-99-99", u.docno, u.title))
            start = base_seq.get((period, dept), 0)
            dept_dir = root / period / component(dept)
            existing = {}
            if dept_dir.is_dir():
                for p in dept_dir.iterdir():
                    if p.is_dir() and "-" in p.name:
                        existing[p.name.split("-", 1)[1]] = p
            for i, u in enumerate(group, 1):
                u.seq = start + i
                title = classify.safe_title(u.title)
                if title in existing:  # 重跑同一年：同题名单元已归档，跳过不重复占号
                    u.duplicate, u.dest = True, existing[title]
                    continue
                u.dest = dept_dir / component("%04d-%s" % (u.seq, title))

    log, errors = [], []
    dup = [u for u in ready if getattr(u, "duplicate", False)]
    if dup:
        log.append("同名单元已存在，跳过 %d 个（重跑不会重复归档）" % len(dup))
    for u in ready:
        if getattr(u, "duplicate", False):
            continue
        try:
            copy_unit(u, log, args.dry_run)
        except Exception as exc:  # noqa: BLE001
            errors.append("%s／%s：%s" % (u.dept, u.title, exc))
            u.failed = True

    done = [u for u in ready if not getattr(u, "failed", False) and not getattr(u, "duplicate", False)]
    rows = load_catalog_rows(args.catalog)
    rows += [dict(期限=u.period, 部门=u.dept, 序号=u.seq, 题名=classify.safe_title(u.title),
                 收发文=u.io, 文号=u.docno, 责任者=u.owner, 日期=u.date,
                 关联件数=len(u.files),
                 档号=classify.doc_code(args.unit_code, year, u.period, u.dept, u.seq),
                 归档路径=str(u.dest)) for u in done]

    catalog = root / ("%s%s年管理类档案目录.xlsx" % (args.company, year))
    pending_csv = root / "待确认清单.csv"
    report = root / "归档报告.md"
    if not args.dry_run:
        build_catalog.build(rows, catalog, year, args.company, args.unit_code)
        with pending_csv.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["部门", "题名", "建议期限", "依据", "置信", "确认期限"])
            for u in units:
                w.writerow([u.dept, u.title, u.period or "待定", u.reason, u.confidence, ""])
        with (root / "复制日志.txt").open("a", encoding="utf-8") as f:
            f.write("%s\n%s\n" % (datetime.datetime.now(), "\n".join(log[-200:])))

    issues = []
    if not args.dry_run:
        try:
            issues = self_check(root, rows)
        except Exception as exc:  # noqa: BLE001
            issues = ["自检未完成：%s" % exc]
        # 缺日期、内部材料无文号都会触发「必填项缺失」：缺日期已在报告单列，
        # 无文号的内部材料（2025年目录里也有）属正常，不重复计问题
        nodate_codes = {r["档号"] for r in rows if not r["日期"]}
        lenient = {r["档号"] for r in rows if r["日期"] and not r["收发文"]}
        issues = [i for i in issues
                  if not any(c and c in i for c in nodate_codes | lenient)]
    all_issues = issues + errors
    target = report if not args.dry_run else out / "归档报告（试运行）.md"
    if args.dry_run:
        out.mkdir(parents=True, exist_ok=True)
    write_report(target, year, args.company, done, skipped_units, log, all_issues, unknown, args.dry_run)

    print("归档单元 %d 个（%s），期限未判定 %d 个%s" % (
        len(done), "、".join("%s%d" % (p, len([u for u in done if u.period == p])) for p in PERIODS),
        len(skipped_units), "，已存在跳过 %d 个" % len(dup) if dup else ""))
    if args.dry_run:
        print("试运行完成，未写入成果文件。报告：%s" % target)
    else:
        print("目录：%s\n报告：%s" % (catalog, report))
    if all_issues:
        print("需处理 %d 条，见报告" % len(all_issues))
    return 0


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
