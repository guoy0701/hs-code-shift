# -*- coding: utf-8 -*-
import csv, io, json, os, subprocess, sys, tempfile, unittest, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
import hs_code_shift as H


def make_xlsx(path, rows):
    sheet = ['<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>']
    for i, r in enumerate(rows, 1):
        cells = "".join('<c r="%s%d" t="inlineStr"><is><t>%s</t></is></c>' % (chr(65 + j), i, v) for j, v in enumerate(r))
        sheet.append('<row r="%d">%s</row>' % (i, cells))
    sheet.append("</sheetData></worksheet>")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("xl/worksheets/sheet1.xml", "".join(sheet))


class T(unittest.TestCase):
    def setUp(self):
        self.ck = H.Checker(eu=True)

    def test_eu_li_ion_split(self):
        r = self.ck.check("8507 60 00 00")["eu2027"]
        self.assertEqual(r["status"], "拆分-需人工选")
        self.assertEqual(r["new"], ["85076010", "85076090"])

    def test_eu_magnet_and_one_to_one(self):
        self.assertEqual(len(self.ck.check("85051110")["eu2027"]["new"]), 3)
        r = self.ck.check("8505119000")["eu2027"]
        self.assertEqual((r["status"], r["new"]), ("改码", ["85051180"]))

    def test_eu_new_code_and_untouched(self):
        self.assertEqual(self.ck.check("85076010")["eu2027"]["status"], "已是2027新码")
        self.assertEqual(self.ck.check("85183000")["eu2027"]["status"], "不受影响")

    def test_hs2028(self):
        r = self.ck.check("850811")["hs2028"]
        self.assertEqual(r["new"], ["850812", "850813"])
        self.assertIn("清洁机器人", r["note"])
        self.assertEqual(self.ck.check("7318.14")["hs2028"]["status"], "改码")
        self.assertEqual(self.ck.check("8518.30")["hs2028"]["status"], "不受影响")
        self.assertEqual(self.ck.check("85")["hs2028"]["status"], "编码不足6位")

    def test_hs2028_scope_only(self):
        # 3808.59 -> ex3808.59：码不变、范围变
        self.assertEqual(self.ck.check("380859")["hs2028"]["status"], "编码不变-范围变")

    def test_data_integrity(self):
        d = H.load_json("hs_2022_2028.json")
        self.assertGreater(len(d["map"]), 300)
        for k, v in d["map"].items():
            self.assertRegex(k, r"^\d{4}\.\d{2}$")
            self.assertTrue(v)
        for k in d["watch_zh"]:
            self.assertIn(k, d["map"])
        e = H.load_json("eu_cn_2026_2027.json")
        for r in e["rows"]:
            self.assertEqual(len(r["old"]), 8)
            for n in r["new"]:
                self.assertEqual(len(n), 8)

    def test_user_table(self):
        with tempfile.TemporaryDirectory() as td:
            t = os.path.join(td, "t.csv")
            open(t, "w", encoding="gb18030").write("旧编码,新编码,说明\n8508110000,8508111000,清洁机器人\n9999999999,,删除示例\n")
            ck = H.Checker(table=t)
            self.assertEqual(ck.check("8508110000")["table"]["status"], "改码")
            self.assertEqual(ck.check("9999999999")["table"]["status"], "删除")
            self.assertEqual(ck.check("1111111111")["table"]["status"], "不受影响")

    def test_cli_check_csv_and_xlsx(self):
        with tempfile.TemporaryDirectory() as td:
            x = os.path.join(td, "a.xlsx")
            make_xlsx(x, [["货号", "品名", "海关编码"], ["A1", "扫地机", "8508110000"], ["A2", "耳机", "8518300000"]])
            out = os.path.join(td, "o.csv")
            md = os.path.join(td, "r.md")
            rc = H.main(["check", x, "--out", out, "--md", md, "--fail-on-change"])
            self.assertEqual(rc, 1)
            rows = list(csv.DictReader(open(out, encoding="utf-8-sig")))
            self.assertEqual(rows[0]["要处理"], "是")
            self.assertEqual(rows[1]["要处理"], "")
            self.assertIn("A1", open(md, encoding="utf-8").read())
            c = os.path.join(td, "b.csv")
            open(c, "w", encoding="gb18030").write("SKU,CN Code\nB1,8507600000\n")
            self.assertEqual(H.main(["check", c, "--eu", "--out", out]), 0)
            rows = list(csv.DictReader(open(out, encoding="utf-8-sig")))
            self.assertEqual(rows[0]["欧盟CN2027_结论"], "拆分-需人工选")

    def test_example_runs(self):
        p = subprocess.run([sys.executable, "-I", os.path.join(ROOT, "hs_code_shift.py"), "show", "hs2028", "--watch"],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("8711.61", p.stdout)


if __name__ == "__main__":
    unittest.main()
