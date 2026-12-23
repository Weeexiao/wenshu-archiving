# -*- coding: utf-8 -*-
"""文书档案要素解析与保管期限建议。

只做“建议”：输出期限、依据（制度条目号或规则名）、置信度。
最终期限仍应由档案人员确认，脚本不代替判断。
"""
from pathlib import Path
import csv
import math
import re

ROOT = Path(__file__).resolve().parent.parent
RULE_CSV = ROOT / "assets" / "rules" / "归档范围与期限.csv"

# 部门顺序＝目录表部门块顺序（拼音序，与 2025 年成果一致）
DEPARTMENTS = [
    ("安全环保管理部", "AQB", "安全环保管理部（应急管理办公室）",
     ["安全环保管理部", "安全环保部", "安全环保", "安全部", "安环部", "应急管理办公室"]),
    ("办公室（党委办公室、党委工作部）", "BGS", "办公室（党委办公室、党委工作部）",
     ["办公室", "党委办公室", "党委工作部", "综合办公室", "董办", "战略发展部"]),
    ("财务资金部", "CWB", "财务资金部", ["财务资金部", "财务部", "资金部"]),
    ("技术质量部", "JSB", "技术质量部", ["技术质量部", "技术质量", "技质部", "技术部", "质量部"]),
    ("经营管理部（法律合约部）", "JYB", "经营管理部（法律合约部）",
     ["经营管理部", "经营部", "法律合约部", "法务部", "合约部", "法律合约"]),
    ("人力资源部（党委组织部）", "RLB", "人力资源部（党委组织部）",
     ["人力资源部", "人力资源", "人力部", "人事部", "党委组织部", "组织部"]),
    ("审计监督部（纪委办公室）", "SJB", "审计监督部(纪委办公室)",
     ["审计监督部", "审计部", "纪委办公室", "纪检监察", "纪委"]),
    ("生产管理部", "SCB", "生产管理部", ["生产管理部", "生产部", "工程管理部", "项目管理部"]),
    ("市场开发部", "KFB", "市场开发部", ["市场开发部", "市场部", "开发部", "投资开发部"]),
    ("物资设备部", "WZB", "物资装备部", ["物资设备部", "物资装备部", "物资部", "设备部", "物资装备"]),
]
DEPT_NAMES = [d[0] for d in DEPARTMENTS]
DEPT_CODE = {d[0]: d[1] for d in DEPARTMENTS}
DEPT_ALIAS = {d[2]: d[0] for d in DEPARTMENTS}

DOCNO = re.compile(r"^(?P<unit>[\u4e00-\u9fa5]{2,20})〔(?P<year>\d{4})〕\s*(?P<num>\d+)\s*号[-－—]?")
BAD_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def normalize_dept(name):
    """把文件夹名归一到标准部门全称；无法识别返回空串。"""
    raw = re.sub(r"\s+", "", name or "")
    if not raw:
        return ""
    if raw in DEPT_ALIAS:
        return DEPT_ALIAS[raw]
    if raw in DEPT_CODE:
        return raw
    for full, _code, _std, aliases in DEPARTMENTS:
        if raw == full:
            return full
        for a in aliases:
            if raw == a:
                return full
    for full, _code, _std, aliases in DEPARTMENTS:
        if full in raw or raw in full:
            return full
        for a in aliases:
            if len(a) >= 3 and a in raw:
                return full
    return ""


def clean_filename(name, strip_seq=True):
    """文件名→题名：去扩展名、去尾部导出码、去序号前缀。"""
    s = Path(name).name
    for ext in (".pdf", ".ofd", ".mht", ".mhtml", ".docx", ".doc", ".xlsx", ".xls", ".wps",
                ".et", ".zip", ".rar", ".7z", ".txt", ".jpg", ".png", ".jpeg", ".pptx"):
        if s.lower().endswith(ext):
            s = s[: -len(ext)]
            break
    s = re.sub(r"_\d{17}$", "", s)          # WPS 导出戳
    s = re.sub(r"_(?:\d{8,}){2}$", "", s)
    s = re.sub(r"\s*\(\d+\)$", "", s)
    s = re.sub(r"_\d$", "", s)
    if strip_seq:
        s = re.sub(r"^\d{3,4}[-－][ 　]*", "", s)
    s = re.sub(r"\s+", "", s)
    return s.strip()


def parse_docname(name):
    """从文件名解析文号、收发文、责任者、标题。"""
    title = clean_filename(name)
    info = dict(文号="", 收发文="", 责任者="", 标题=title, 年度="")
    m = DOCNO.match(title)
    if m:
        info["文号"] = m.group(0).rstrip("-－—")
        unit = m.group("unit")
        info["年度"] = m.group("year")
        if any(k in unit for k in ("九建", "第九工程")):
            info["责任者"] = "九建公司"
        elif "中交建筑" in unit or "中国交建" in unit or "中交集团" in unit:
            info["责任者"] = "中交建筑"
        else:
            info["责任者"] = unit
        info["收发文"] = "收文" if re.search(r"收字?$|收$", unit) else "发文"
        info["标题"] = re.sub(r"^" + re.escape(m.group(0)), "", title).strip()
        info["标题"] = re.sub(r"^[-－—]?", "", info["标题"])
    if not info["标题"]:
        info["标题"] = title
    return info


def find_date(text):
    """从文本里找疑似日期：2025-01-09 / 2025年1月9日 / 20250109。"""
    for pat in (r"(20\d{2})[-年.](\d{1,2})[-月.](\d{1,2})日?",
                r"(20\d{2})(\d{2})(\d{2})(?!\d)"):
        m = re.search(pat, text)
        if m:
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 1 <= mo <= 12 and 1 <= d <= 31:
                return "%04d-%02d-%02d" % (y, mo, d)
    return ""


CN_DIGIT = {"〇": 0, "零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
            "六": 6, "七": 7, "八": 8, "九": 9}


def _cn_number(s):
    """把中文数字（二〇二五 / 十二 / 二十一）转成整数。"""
    if not s:
        return 0
    if all(ch in CN_DIGIT for ch in s):
        return int("".join(str(CN_DIGIT[ch]) for ch in s))
    total, cur = 0, 0
    for ch in s:
        if ch in CN_DIGIT:
            cur = CN_DIGIT[ch]
        elif ch == "十":
            total += (cur or 1) * 10
            cur = 0
    return total + cur


def date_from_text(text):
    """正文里最后出现的日期（通常就是落款成文日期）。"""
    hits = []
    for m in re.finditer(r"(20\d{2})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?", text):
        hits.append((m.start(), int(m.group(1)), int(m.group(2)), int(m.group(3))))
    for m in re.finditer(r"([〇零一二三四五六七八九]{4})年([〇零一二三四五六七八九十]{1,3})月"
                         r"([〇零一二三四五六七八九十]{1,3})日", text):
        hits.append((m.start(), _cn_number(m.group(1)), _cn_number(m.group(2)),
                     _cn_number(m.group(3))))
    for _pos, y, mo, d in reversed(sorted(hits)):
        if 1990 <= y <= 2100 and 1 <= mo <= 12 and 1 <= d <= 31:
            return "%04d-%02d-%02d" % (y, mo, d)
    return ""


def text_of(path, limit=6 * 1024 * 1024):
    """尽力读取可解析文本：docx/ofd 解 XML，mhtml/txt/html 直读，其余返回空串。"""
    import zipfile
    p = Path(path)
    try:
        if p.suffix.lower() in (".docx", ".xlsx", ".pptx"):
            if p.stat().st_size > limit:
                return ""
            with zipfile.ZipFile(p) as z:
                names = [n for n in z.namelist() if n.endswith("document.xml")]
                if not names:
                    return ""
                xml = z.read(names[0]).decode("utf-8", "ignore")
            return re.sub(r"<[^>]+>", "", xml)
        if p.suffix.lower() == ".ofd":
            if p.stat().st_size > limit:
                return ""
            out = []
            with zipfile.ZipFile(p) as z:
                for n in z.namelist():
                    if n.lower().endswith("content.xml") or n.lower() == "ofd.xml":
                        xml = z.read(n).decode("utf-8", "ignore")
                        out.append(re.sub(r"<[^>]+>", "", xml))
            return "\n".join(out)
        if p.suffix.lower() in (".txt", ".mhtml", ".mht", ".html", ".htm", ".csv"):
            if p.stat().st_size > limit:
                return ""
            raw = p.read_bytes()
            for enc in ("utf-8", "gb18030"):
                try:
                    return raw.decode(enc)
                except UnicodeDecodeError:
                    continue
    except (OSError, zipfile.BadZipFile):
        return ""
    return ""


def date_from_file(path):
    return date_from_text(text_of(path))


def safe_title(title, limit=60):
    s = BAD_CHARS.sub("_", title or "")
    s = s.strip().rstrip(".")
    if len(s) > limit:
        s = s[:limit].rstrip("，。、的")
    return s or "未命名"


# ---------------------------------------------------------------- 期限规则
# 顺序敏感：命中即返回。规则来自附件1 与历年归档惯例，只作建议。
PERIOD_RULES = [
    (r"职务任免|任职|免职|任免|聘任|解聘|职责分工|领导小组成员|委员会成员|"
     r"机构设置|设立.*(公司|分公司|中心)|撤销.*(办公室|部门)|并入|部门名称调整|增补.*成员",
     "永久", "人事任免、机构设置（附件1 专用·人事/机构）"),
    (r"(印发|修订|制定|发布|转发).*(办法|规定|制度|规则|细则|条例|指引)",
     "永久", "制度办法印发（附件1 制度建设）"),
    (r"(暂行规定|管理办法|实施细则|议事规则|工作办法|管理规定|规章制度)",
     "永久", "制度正文（附件1 制度建设）"),
    (r"会议纪要|会议记录|纪要-|记录-|股东会|董事会|总办会|总经理办公会|职代会|双代会|工作会议文件",
     "永久", "重要会议成套材料（附件1 会议管理 1.1）"),
    (r"(年度|全年|半年度).*(工作计划|工作总结|工作报告|工作要点|工作思路)|年度工作报告",
     "永久", "年度计划总结（附件1 1.1.2）"),
    (r"登记簿|有效文件总清单|总清单|规章制度计划|大事记", "永久", "登记簿、总清单（附件1 1.1.3.2）"),
    (r"审计意见|审计报告|整改报告|绩效.*审计", "永久", "审计意见及整改（附件1 4.1.4）"),
    (r"应急预案|信访.*(总结|报告|分析)", "永久", "预案、信访总结（附件1 1.1.5.2）"),
    (r"请示|批复|复函|回函", "30年", "请示批复（附件1 3.2 一般事项）"),
    (r"培训|培训班|讲座|大讲堂|宣贯|取证|考试", "30年", "培训（附件1 业务培训）"),
    (r"检查|督查|督导|审计|考核|评价|评比|验收|巡查|述职", "30年", "检查考核（附件1 检查类）"),
    (r"通报|提示函|风险提示|督办|预警", "30年", "通报提示（附件1 通报类）"),
    (r"方案|计划|要点|总结|报告|申请|申报|统计|调查|调研|清单|台账",
     "30年", "一般业务材料（附件1 专用条目）"),
    (r"放假|节假日|元旦|春节|清明|劳动节|端午|中秋|国庆", "10年", "放假通知（事务性）"),
    (r"通讯录|通讯补助|保险|伙食|就餐|办公用品|出差人员|招待", "10年", "事务性材料（附件1 1.1.4.5）"),
    (r"简报|动态|信息报送|温馨提示", "10年", "简报动态（附件1 1.2 一般材料）"),
]
_PRI = [(re.compile(p), r, why) for p, r, why in PERIOD_RULES]

STOP = ["关于", "通知", "文件材料", "材料", "工作", "形成", "公司", "有关", "相关", "进行", "等",
        "的", "及", "和", "各类", "各项", "上级", "本", "级", "机关", "单位", "部门", "管理",
        "业务", "事项", "文件", "其他"]


def _lcs(a, b):
    if not a or not b:
        return 0
    best = 0
    prev = [0] * (len(b) + 1)
    for i in range(1, len(a) + 1):
        cur = [0] * (len(b) + 1)
        ai = a[i - 1]
        for j in range(1, len(b) + 1):
            if ai == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                if cur[j] > best:
                    best = cur[j]
        prev = cur
    return best


def _match_score(title, name):
    best = 0.0
    for part in re.split(r"[、，,；;/]", name):
        for w in STOP:
            part = part.replace(w, "|")
        for seg in part.split("|"):
            if len(seg) < 3:
                continue
            n = _lcs(title, seg)
            if n >= 3:
                best = max(best, n * n / len(seg))
    return best


class Rules:
    def __init__(self, csv_path=RULE_CSV):
        self.rows = []
        path = Path(csv_path)
        if not path.is_file():
            return
        with path.open(encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                if not r.get("保管期限"):
                    continue
                self.rows.append(dict(
                    dept=DEPT_ALIAS.get(r.get("部门", ""), ""),
                    no=r.get("序号", ""), func=r.get("业务职能", ""),
                    name=r.get("文件材料名称", ""), ret=r["保管期限"]))

    def best(self, title, dept=""):
        cands = [r for r in self.rows if not r["dept"] or not dept or r["dept"] == dept]
        best, hit = 0.0, None
        for r in cands:
            sc = _match_score(title, r["name"])
            if sc > best:
                best, hit = sc, r
        return best, hit


_RULES = None


def rules():
    global _RULES
    if _RULES is None:
        _RULES = Rules()
    return _RULES


def suggest_period(title, dept="", learner=None):
    """返回 dict(期限, 置信, 依据)。期限为空表示需要人工判定。"""
    t = re.sub(r"\s+", "", title or "")
    if learner is not None:
        got = learner.suggest(t)
        if got and got["置信"] != "低":
            return got
    for rx, ret, why in _PRI:
        if rx.search(t):
            return dict(期限=ret, 置信="高" if ret == "永久" else "中", 依据="规则：" + why)
    score, row = rules().best(t, dept)
    if row and score >= 6:
        return dict(期限=row["ret"], 置信="中",
                    依据="附件1 %s %s（%s）" % (row["no"], row["name"][:24], row["func"]))
    if row and score >= 3:
        return dict(期限=row["ret"], 置信="低",
                    依据="附件1 %s %s（近似匹配）" % (row["no"], row["name"][:24]))
    if learner is not None:
        got = learner.suggest(t)
        if got:
            return got
    return dict(期限="", 置信="低", 依据="未匹配到归档范围条目，请人工判定")


def _grams(text):
    s = re.sub(r"[^\u4e00-\u9fa5A-Za-z0-9]", "", text or "")
    return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}


class Learner:
    """用本单位往年目录学习题名用词与期限的关系，只在本地运行，不外传数据。"""

    CLASSES = ("永久", "30年", "10年")

    def __init__(self, catalog_path):
        self.docs = {c: {} for c in self.CLASSES}
        self.count = {c: 0 for c in self.CLASSES}
        path = Path(catalog_path)
        if not path.is_file():
            raise SystemExit("样例目录不存在：%s" % path)
        try:
            import openpyxl
        except ImportError as exc:  # pragma: no cover
            raise SystemExit("读取样例目录需要 openpyxl") from exc
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet, label in (("永久", "永久"), ("长期", "30年"), ("短期", "10年")):
                if sheet not in wb.sheetnames:
                    continue
                for row in wb[sheet].iter_rows(min_row=4, max_col=6, values_only=True):
                    if not row or not row[1] or not row[5]:
                        continue
                    self.count[label] += 1
                    for g in _grams(str(row[5])):
                        self.docs[label][g] = self.docs[label].get(g, 0) + 1
        finally:
            wb.close()

    def suggest(self, title):
        total = sum(self.count.values())
        if not total:
            return None
        scores, contrib = {}, {}
        for c in self.CLASSES:
            if not self.count[c]:
                continue
            lp = 0.8 * math.log(self.count[c] / total)
            hit = []
            for g in _grams(title):
                num = self.docs[c].get(g, 0) + 0.5
                lp += math.log(num / (self.count[c] + 1))
                if self.docs[c].get(g):
                    hit.append((g, self.docs[c][g]))
            scores[c] = lp
            contrib[c] = hit
        if not scores:
            return None
        ranked = sorted(scores.items(), key=lambda x: -x[1])
        top, second = ranked[0], (ranked[1] if len(ranked) > 1 else (None, ranked[0][1] - 1))
        margin = top[1] - second[1]
        conf = "高" if margin >= 2.0 else ("中" if margin >= 0.8 else "低")
        words = "、".join(g for g, _ in sorted(contrib[top[0]], key=lambda x: -x[1])[:5])
        return dict(期限=top[0], 置信=conf,
                    依据="往年同类题名用词（%s）" % (words or "无显著用词"))



def period_folder(period):
    return {"永久": "永久", "30年": "长期", "10年": "短期"}.get(period, period)


def period_code(period):
    return {"永久": "Y", "长期": "D30", "短期": "D10", "30年": "D30", "10年": "D10"}.get(period, "")


def doc_code(unit_code, year, folder_period, dept, seq):
    return "%s-GL-%s-%s-%s-%04d" % (unit_code, year, period_code(folder_period), DEPT_CODE.get(dept, "XXX"), int(seq))


if __name__ == "__main__":
    import argparse
    import json

    ap = argparse.ArgumentParser(description="解析文件名并给出期限建议")
    ap.add_argument("name", help="文件名或题名")
    ap.add_argument("--dept", default="")
    a = ap.parse_args()
    info = parse_docname(a.name)
    info["建议"] = suggest_period(info["标题"], a.dept)
    print(json.dumps(info, ensure_ascii=False, indent=2))

