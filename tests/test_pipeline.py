# -*- coding: utf-8 -*-
"""一键归档管线冒烟测试：不依赖真实公文，只用纯文本造样本。

运行：python -m unittest discover -s tests -v
"""
import csv
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import archive_run  # noqa: E402
import classify  # noqa: E402


def make_inbox(base: Path):
    """两个部门、三个单元：文件夹式、散文件式、带 _说明.txt 指定期限。"""
    aqb = base / "安全环保部" / "关于开展2025年安全生产月活动的通知"
    aqb.mkdir(parents=True)
    (aqb / "关于开展2025年安全生产月活动的通知.pdf").write_text("正文", encoding="utf-8")
    (aqb / "附件1：活动方案.pdf").write_text("附件", encoding="utf-8")
    (aqb / "审批单").mkdir()
    (aqb / "审批单" / "审批单.pdf").write_text("审批", encoding="utf-8")

    cwb = base / "财务资金部"
    cwb.mkdir()
    (cwb / "关于印发《费用报销管理办法》的通知.txt").write_text(
        "落款：2025年4月8日", encoding="utf-8")
    (cwb / "关于印发《费用报销管理办法》的通知-附件.txt").write_text("附件", encoding="utf-8")

    rl = base / "人力资源部" / "2025年员工培训计划"
    rl.mkdir(parents=True)
    (rl / "培训计划.docx.txt").write_text("正文", encoding="utf-8")
    (rl / "_说明.txt").write_text("期限：短期\n题名：2025年员工培训计划\n", encoding="utf-8")
    return base


class TestClassify(unittest.TestCase):
    def test_dept_alias(self):
        self.assertEqual(classify.normalize_dept("财务部"), "财务资金部")
        self.assertEqual(classify.normalize_dept("办公室（党委办公室）"), "办公室（党委办公室、党委工作部）")
        self.assertFalse(classify.normalize_dept("不存在的部门"))

    def test_docno(self):
        info = classify.parse_docname("九建公司收字〔2025〕276号-关于转发《某规定》的通知")
        self.assertEqual(info["收发文"], "收文")
        self.assertEqual(info["文号"], "九建公司收字〔2025〕276号")
        self.assertIn("关于转发", info["标题"])

    def test_date(self):
        self.assertEqual(classify.find_date("关于x的通知（2025年3月5日）"), "2025-03-05")
        self.assertEqual(classify.date_from_text("二〇二五年十二月三十一日"), "2025-12-31")

    def test_period_rule(self):
        s = classify.suggest_period("关于印发《费用报销管理办法》的通知", "财务资金部")
        self.assertEqual(s["期限"], "永久")

    def test_safe_title(self):
        self.assertNotIn("/", classify.safe_title("关于a/b:c的通知"))
        self.assertLessEqual(len(classify.safe_title("长" * 100)), 60)


class TestPipeline(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.base = Path(self.tmp.name)
        self.inbox = make_inbox(self.base / "待归档")
        self.out = self.base / "成果"

    def tearDown(self):
        self.tmp.cleanup()

    def dept_dir(self, dept):
        root = self.out / "2025年"
        for period in ("永久", "长期", "短期"):
            path = root / period / dept
            if path.is_dir():
                return path
        self.fail("没有找到部门目录：%s" % dept)

    def run_pipeline(self, *extra):
        cmd = [sys.executable, str(SCRIPTS / "archive_run.py"),
               "--inbox", str(self.inbox), "--out", str(self.out),
               "--year", "2025", *extra]
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(res.returncode, 0, res.stdout + res.stderr)
        return res

    def test_init_inbox(self):
        target = self.base / "新投递"
        archive_run.init_inbox(target)
        self.assertTrue((target / "投递说明.txt").is_file())
        for full, *_ in classify.DEPARTMENTS:
            self.assertTrue((target / full).is_dir(), full)

    def test_dry_run_writes_only_report(self):
        self.run_pipeline("--dry-run")
        self.assertFalse((self.out / "2025年" / "永久").exists())
        report = (self.out / "归档报告（试运行）.md").read_text(encoding="utf-8")
        self.assertIn("归档报告", report)
        self.assertIn("安全环保管理部", report)

    def test_full_run_structure_and_catalog(self):
        self.run_pipeline()
        root = self.out / "2025年"
        unit = list(self.dept_dir("安全环保管理部").iterdir())[0]
        self.assertRegex(unit.name, r"^\d{4}-")
        self.assertTrue((unit / "审批单").is_dir(), "单元内子目录应原样保留")
        self.assertIn("短期", [p.name for p in root.iterdir() if p.is_dir()])

        catalog = root / "九建公司2025年管理类档案目录.xlsx"
        self.assertTrue(catalog.is_file())
        import openpyxl
        wb = openpyxl.load_workbook(catalog)
        self.assertEqual(wb.sheetnames, ["永久", "长期", "短期"])
        ws = wb["永久"]
        self.assertEqual(ws["A1"].value, "九建公司2025年永久管理类档案目录")
        self.assertEqual([c.value for c in ws[3]][:4], ["序号", "档号", "收发文", "文号"])
        codes = [r[1] for sheet in wb.sheetnames for r in wb[sheet].iter_rows(min_row=4, max_col=2, values_only=True) if r[1]]
        self.assertTrue(any(re.match(r"^SIGJ09-GL-2025-[YD]\d*-AQB-\d{4}$", c) for c in codes), codes)
        wb.close()

        # 待确认清单可读，且「确认期限」列留空待填
        with (root / "待确认清单.csv").open(encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(rows[0]["确认期限"], "")
        self.assertTrue(all(r["部门"] for r in rows))

    def test_confirm_overrides_period(self):
        self.run_pipeline()
        pending = self.out / "2025年" / "待确认清单.csv"
        with pending.open(encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        for r in rows:
            r["确认期限"] = "短期"
        fixed = self.base / "已确认.csv"
        with fixed.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
        self.run_pipeline("--confirm", str(fixed))
        short = self.out / "2025年" / "短期"
        self.assertTrue(any(short.iterdir()))


    def test_same_directory_confirm_and_repeat_preserve_all(self):
        import openpyxl
        self.inbox = self.base / "两项"
        for title in ("甲测试事项", "乙测试事项"):
            matter = self.inbox / "财务部" / title
            matter.mkdir(parents=True)
            (matter / "正文.txt").write_text(title, encoding="utf-8")
            (matter / "_说明.txt").write_text("期限：长期\n", encoding="utf-8")
        self.run_pipeline()
        root = self.out / "2025年"
        pending = root / "待确认清单.csv"
        catalog = root / "九建公司2025年管理类档案目录.xlsx"
        with pending.open(encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        for r in rows:
            r["确认期限"] = "短期" if r["题名"] == "甲测试事项" else "长期"
        with pending.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)

        def snapshot():
            with pending.open(encoding="utf-8-sig") as f:
                choices = {r["题名"]: r["确认期限"] for r in csv.DictReader(f)}
            wb = openpyxl.load_workbook(catalog, read_only=True)
            records = {r[5]: (sheet, r[1], r[9]) for sheet in wb.sheetnames
                       for r in wb[sheet].iter_rows(min_row=4, max_col=10, values_only=True) if r[1]}
            wb.close()
            units = [(fn.parent.parent.parent.name, fn.parent.name.split("-", 1)[1],
                      fn.read_text(encoding="utf-8")) for fn in root.glob("*/*/*/正文.txt")]
            return choices, records, sorted(units)

        before_dry = snapshot()
        self.run_pipeline("--confirm", str(pending), "--dry-run")
        self.assertEqual(snapshot(), before_dry)
        self.run_pipeline("--confirm", str(pending))
        first = snapshot()
        self.assertEqual(first[0], {"甲测试事项": "短期", "乙测试事项": "长期"})
        self.assertEqual({k: v[0] for k, v in first[1].items()}, first[0])
        self.assertEqual(len(first[2]), 2)
        self.assertEqual({r[1]: r[0] for r in first[2]}, first[0])
        self.run_pipeline()
        self.assertEqual(snapshot(), first)
        # New batch without --catalog still retains prior rows and confirmed choices.
        self.inbox = self.base / "新批次"
        matter = self.inbox / "财务部" / "丙测试事项"
        matter.mkdir(parents=True)
        (matter / "正文.txt").write_text("丙", encoding="utf-8")
        (matter / "_说明.txt").write_text("期限：长期\n", encoding="utf-8")
        self.run_pipeline()
        after = snapshot()
        self.assertEqual(len(after[1]), 3)
        self.assertEqual(len(after[2]), 3)
        self.assertEqual({k: after[1][k] for k in first[1]}, first[1])
        self.assertEqual({k: after[0][k] for k in first[0]}, first[0])
        self.assertTrue(after[1]["丙测试事项"][1].endswith("-0002"))

    def test_reject_legacy_duplicate_without_touching_output(self):
        import shutil
        self.run_pipeline()
        root = self.out / "2025年"
        existing = next((root / "永久").glob("*/*"))
        target = root / "短期" / existing.parent.name / existing.name
        shutil.copytree(existing, target)
        catalog = root / "九建公司2025年管理类档案目录.xlsx"
        old = catalog.read_bytes()
        cmd = [sys.executable, str(SCRIPTS / "archive_run.py"), "--inbox", str(self.inbox),
               "--out", str(self.out), "--year", "2025"]
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("重复实体", res.stderr)
        self.assertEqual(catalog.read_bytes(), old)
        self.assertTrue(existing.is_dir() and target.is_dir())

    def test_different_source_conflict_keeps_previous_catalogue(self):
        self.run_pipeline()
        root = self.out / "2025年"
        catalog = root / "九建公司2025年管理类档案目录.xlsx"
        pending = root / "待确认清单.csv"
        before = (catalog.read_bytes(), pending.read_bytes())
        source = next(self.inbox.glob("安全环保部/*/*.pdf"))
        source.write_text("同名但内容已改变", encoding="utf-8")
        cmd = [sys.executable, str(SCRIPTS / "archive_run.py"), "--inbox", str(self.inbox),
               "--out", str(self.out), "--year", "2025"]
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("内容不一致", res.stderr)
        self.assertEqual((catalog.read_bytes(), pending.read_bytes()), before)

    def test_metadata_failure_rolls_back_reclassification(self):
        from argparse import Namespace
        from unittest.mock import patch
        self.run_pipeline()
        root = self.out / "2025年"
        catalog = root / "九建公司2025年管理类档案目录.xlsx"
        pending = root / "待确认清单.csv"
        with pending.open(encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        for r in rows:
            r["确认期限"] = "长期"
        with pending.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
        def snapshot():
            return {str(f.relative_to(root)): f.read_bytes() for f in root.rglob("*") if f.is_file()}
        before = snapshot()
        real_replace = archive_run.os.replace
        def fail_pending(src, dest):
            if Path(dest).resolve() == pending.resolve() and Path(src).name == pending.name:
                raise PermissionError("模拟确认清单被锁定")
            return real_replace(src, dest)
        args = Namespace(inbox=str(self.inbox), out=str(self.out), year="2025", company="九建公司",
                         unit_code="SIGJ09", learn=None, confirm=str(pending), catalog=None, dry_run=False)
        with patch.object(archive_run.os, "replace", side_effect=fail_pending):
            self.assertEqual(archive_run.run(args), 1)
        self.assertEqual(snapshot(), before)
        self.assertFalse((root / "._archive_transaction").exists())
        self.run_pipeline("--confirm", str(pending))

    def test_loose_related_files_all_copied(self):
        self.run_pipeline()
        root = self.out / "2025年"
        units = list(root.glob("永久/财务资金部/*"))
        self.assertEqual(len(units), 1)
        self.assertEqual(len(list(units[0].glob("*.txt"))), 2)

    def test_continue_numbering(self):
        self.run_pipeline()
        catalog = self.out / "2025年" / "九建公司2025年管理类档案目录.xlsx"
        seq = archive_run.existing_max_seq(catalog)
        self.assertTrue(seq, "应从已有目录读出已用序号")
        target = self.dept_dir("安全环保管理部")
        before = sorted(p.name for p in target.iterdir())
        self.run_pipeline("--catalog", str(catalog))
        after = sorted(p.name for p in target.iterdir())
        self.assertEqual(after, before, "重跑同一年不应重复归档或覆盖")


if __name__ == "__main__":
    unittest.main()
