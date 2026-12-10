# -*- coding: utf-8 -*-
"""hs-code-shift：商品主数据里的 HS / 欧盟 CN 编码换版体检（纯标准库）。

检查三件事：
  1. 欧盟 CN 2027（2027-01-01 起，Regulation (EU) 2026/2163）：你的 8/10 位欧盟编码是不是被拆了、作废了；
  2. HS 2028（2028-01-01 起，WCO 第八版）：前 6 位是不是会变，提前一年列出要改的 SKU；
  3. 你自己给的对照表（例如中国 2027 年税目调整表、英国 HMRC 对照表）：old,new 两列。

用法：
  python hs_code_shift.py check 商品表.csv [--code-col 列名] [--sku-col 列名] [--eu] [--table 对照表.csv] [--out 结果.csv] [--md 报告.md]
  python hs_code_shift.py lookup 8507600000 [--eu]
  python hs_code_shift.py show eu2027 | hs2028 [--chapter 85]

本工具只做核对提示，不是归类决定；拆分后的新编码要按货物本身的特征人工选。
"""
import argparse, csv, io, json, os, re, sys, zipfile, html

HERE = os.path.dirname(os.path.abspath(__file__))
VERSION = "0.1.0"

CODE_COLS = ["hs_code", "hscode", "hs", "cn_code", "cn", "taric", "commodity_code", "tariff_code",
             "商品编码", "海关编码", "hs编码", "税号", "税则号", "编码", "commodity code", "hs code"]
SKU_COLS = ["sku", "item", "item_no", "product_id", "料号", "货号", "物料号", "商品编号", "型号"]
NAME_COLS = ["name", "description", "product_name", "品名", "商品名称", "名称", "描述"]


def load_json(name):
    with open(os.path.join(HERE, "data", name), encoding="utf-8") as f:
        return json.load(f)


def digits(s):
    return re.sub(r"\D", "", str(s or ""))


def fmt_hs6(d):
    return d[:4] + "." + d[4:6] if len(d) >= 6 else d


def fmt_cn8(d):
    return "%s %s %s" % (d[:4], d[4:6], d[6:8]) if len(d) >= 8 else d


# ---------------- 读表 ----------------

def read_xlsx(path):
    z = zipfile.ZipFile(path)
    ss = []
    if "xl/sharedStrings.xml" in z.namelist():
        x = z.read("xl/sharedStrings.xml").decode("utf-8")
        for si in re.findall(r"<si>(.*?)</si>", x, re.S):
            ss.append(html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
    sheets = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
    sh = z.read(sheets[0]).decode("utf-8")
    rows = []
    for row in re.findall(r"<row[^>]*>(.*?)</row>", sh, re.S):
        cells = {}
        for attrs, body in re.findall(r"<c ([^>]*?)(?:/>|>(.*?)</c>)", row, re.S):
            ref = re.search(r'r="([A-Z]+)\d+"', attrs)
            col = 0
            if ref:
                for ch in ref.group(1):
                    col = col * 26 + ord(ch) - 64
                col -= 1
            else:
                col = len(cells)
            v = re.search(r"<v>(.*?)</v>", body or "", re.S)
            if 't="s"' in attrs and v:
                val = ss[int(v.group(1))]
            elif 't="inlineStr"' in attrs:
                val = html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", body or "", re.S)))
            else:
                val = html.unescape(v.group(1)) if v else ""
                if re.fullmatch(r"\d+\.0", val):
                    val = val[:-2]
            cells[col] = val
        if cells:
            rows.append([cells.get(i, "") for i in range(max(cells) + 1)])
    return rows


def read_table(path):
    if path.lower().endswith(".xlsx"):
        rows = read_xlsx(path)
    else:
        with open(path, "rb") as fh:
            raw = fh.read()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t") if text.strip() else csv.excel
        rows = list(csv.reader(io.StringIO(text), dialect))
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        return [], []
    head = [str(h).strip() for h in rows[0]]
    return head, [dict(zip(head, r + [""] * (len(head) - len(r)))) for r in rows[1:]]


def pick_col(head, wanted, given=None, required=False):
    if given:
        if given not in head:
            sys.exit("找不到列：%s（表头有：%s）" % (given, "、".join(head)))
        return given
    low = {h.lower().replace(" ", "").replace("_", ""): h for h in head}
    for w in wanted:
        k = w.lower().replace(" ", "").replace("_", "")
        if k in low:
            return low[k]
    if required:
        sys.exit("认不出编码列，请用 --code-col 指定（表头有：%s）" % "、".join(head))
    return None


# ---------------- 核对 ----------------

class Checker:
    def __init__(self, eu=False, table=None):
        self.eu = eu
        e = load_json("eu_cn_2026_2027.json")
        self.eu_rows = {r["old"]: r for r in e["rows"]}
        self.eu_new = set(n for r in e["rows"] for n in r["new"])
        h = load_json("hs_2022_2028.json")
        self.hs_map = h["map"]
        self.hs_watch = h["watch_zh"]
        self.user = {}
        if table:
            head, rows = read_table(table)
            oc = pick_col(head, ["old", "旧编码", "原编码", "old_code", "2026", "原税号", "旧税号"]) or head[0]
            nc = pick_col(head, ["new", "新编码", "new_code", "2027", "新税号"]) or head[1]
            dc = pick_col(head, ["note", "说明", "desc", "description", "备注"])
            for r in rows:
                o, n = digits(r.get(oc)), digits(r.get(nc))
                if not o:
                    continue
                ent = self.user.setdefault(o, {"new": [], "note": []})
                if n and n not in ent["new"]:
                    ent["new"].append(n)
                if dc and r.get(dc):
                    ent["note"].append(r[dc])

    def check_eu(self, d):
        if len(d) < 8:
            return None
        cn8 = d[:8]
        r = self.eu_rows.get(cn8)
        if not r:
            if cn8 in self.eu_new:
                return {"status": "已是2027新码", "new": [], "note": "这是 CN 2027 新设编码，2026 年内申报会被拒"}
            return {"status": "不受影响", "new": [], "note": ""}
        news = r["new"]
        st = "改码" if len(news) == 1 else "拆分-需人工选"
        return {"status": st, "new": news, "note": r["zh"] + "；2026-12-31 后旧码不能再报，按旧码出的 BTI（欧盟预裁定）依欧盟海关法典第 34 条失效，要重新申请"}

    def check_hs(self, d):
        if len(d) < 6:
            return {"status": "编码不足6位", "new": [], "note": ""}
        h6 = fmt_hs6(d)
        if h6 not in self.hs_map:
            return {"status": "不受影响", "new": [], "note": ""}
        tg = self.hs_map[h6]
        plain = [digits(t) for t in tg]
        note = self.hs_watch.get(h6, "")
        if len(set(plain)) == 1:
            if plain[0] == d[:6]:
                st = "编码不变-范围变"
                note = note or "6 位码还在，但别的货并进来了（ex），子目注释要重看"
            else:
                st = "改码"
        else:
            st = "拆分-需人工选"
        return {"status": st, "new": plain, "note": note or "详见 WCO HS 2022-2028 对照表 Table II"}

    def check_user(self, d):
        if not self.user:
            return None
        for L in (len(d), 10, 8, 6):
            k = d[:L]
            if k in self.user:
                u = self.user[k]
                st = "改码" if len(u["new"]) == 1 else ("拆分-需人工选" if u["new"] else "删除")
                return {"status": st, "new": u["new"], "note": "；".join(u["note"])}
        return {"status": "不受影响", "new": [], "note": ""}

    def check(self, code):
        d = digits(code)
        out = {"code": d, "hs2028": self.check_hs(d)}
        if self.eu:
            out["eu2027"] = self.check_eu(d)
        u = self.check_user(d)
        if u is not None:
            out["table"] = u
        return out


def needs_action(res):
    for k in ("eu2027", "hs2028", "table"):
        v = res.get(k)
        if v and v["status"] not in ("不受影响", "已是2027新码"):
            return True
    return False


def run_check(a):
    head, rows = read_table(a.file)
    cc = pick_col(head, CODE_COLS, a.code_col, required=True)
    sc = pick_col(head, SKU_COLS, a.sku_col)
    nm = pick_col(head, NAME_COLS, a.name_col)
    ck = Checker(eu=a.eu, table=a.table)
    out_rows, stats = [], {}
    for i, r in enumerate(rows, 2):
        res = ck.check(r.get(cc, ""))
        row = {"行号": i, "SKU": r.get(sc, "") if sc else "", "品名": r.get(nm, "") if nm else "", "原编码": r.get(cc, "")}
        for key, label, f in (("eu2027", "欧盟CN2027", fmt_cn8), ("hs2028", "HS2028", fmt_hs6), ("table", "自带对照表", lambda x: x)):
            v = res.get(key)
            if v is None:
                continue
            row[label + "_结论"] = v["status"]
            row[label + "_候选新码"] = " / ".join(f(n) for n in v["new"])
            row[label + "_说明"] = v["note"]
            stats.setdefault(label, {}).setdefault(v["status"], 0)
            stats[label][v["status"]] += 1
        row["要处理"] = "是" if needs_action(res) else ""
        out_rows.append(row)
    cols = []
    for r in out_rows:
        for k in r:
            if k not in cols:
                cols.append(k)
    out = a.out or os.path.splitext(a.file)[0] + "_hs体检.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, cols)
        w.writeheader()
        w.writerows(out_rows)
    todo = [r for r in out_rows if r["要处理"]]
    print("共 %d 行，要处理 %d 行；结果：%s" % (len(out_rows), len(todo), out))
    for label, s in stats.items():
        print("  %s：%s" % (label, "，".join("%s %d" % kv for kv in sorted(s.items()))))
    if a.md:
        write_md(a.md, out_rows, stats, a)
        print("报告：%s" % a.md)
    return 1 if (a.fail_on_change and todo) else 0


def write_md(path, rows, stats, a):
    L = ["# 商品编码换版体检报告", "", "输入：`%s`；工具 hs-code-shift %s" % (os.path.basename(a.file), VERSION), ""]
    L.append("| 检查项 | 生效 | 统计 |")
    L.append("|---|---|---|")
    eff = {"欧盟CN2027": "2027-01-01", "HS2028": "2028-01-01", "自带对照表": "按表"}
    for label, s in stats.items():
        L.append("| %s | %s | %s |" % (label, eff.get(label, ""), "，".join("%s %d" % kv for kv in sorted(s.items()))))
    L += ["", "## 要处理的行", ""]
    todo = [r for r in rows if r["要处理"]]
    if not todo:
        L.append("没有要处理的行。")
    for r in todo:
        L.append("- 第 %s 行 %s %s，原编码 `%s`" % (r["行号"], r["SKU"], r["品名"], r["原编码"]))
        for label in ("欧盟CN2027", "HS2028", "自带对照表"):
            st = r.get(label + "_结论")
            if st and st not in ("不受影响", "已是2027新码"):
                L.append("  - %s：**%s** → %s。%s" % (label, st, r.get(label + "_候选新码") or "（无）", r.get(label + "_说明", "")))
    L += ["", "> 提示：拆分的要按货物特征人工选新码；对照表无法律效力，以官方税则文本为准。"]
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(L) + "\n")


def run_lookup(a):
    ck = Checker(eu=a.eu, table=a.table)
    rc = 0
    for code in a.codes:
        res = ck.check(code)
        print("编码 %s" % res["code"])
        for key, label, f in (("eu2027", "欧盟 CN 2027（2027-01-01）", fmt_cn8), ("hs2028", "HS 2028（2028-01-01）", fmt_hs6), ("table", "自带对照表", lambda x: x)):
            v = res.get(key)
            if v is None:
                continue
            news = " / ".join(f(n) for n in v["new"])
            print("  %s：%s%s%s" % (label, v["status"], ("  → " + news) if news else "", ("  " + v["note"]) if v["note"] else ""))
        if needs_action(res):
            rc = 1
    return rc if a.fail_on_change else 0


def run_show(a):
    if a.what == "eu2027":
        e = load_json("eu_cn_2026_2027.json")
        print("欧盟 CN 2026 → 2027（%s 起；%s）" % (e["effective"], e["source"]))
        for r in e["rows"]:
            if a.chapter and not r["old"].startswith(a.chapter):
                continue
            print("  %s → %s  %s" % (fmt_cn8(r["old"]), " / ".join(fmt_cn8(n) for n in r["new"]), r["zh"]))
    else:
        h = load_json("hs_2022_2028.json")
        n = 0
        print("HS 2022 → 2028（%s 起；%s）" % (h["effective"], h["source"]))
        for k, v in sorted(h["map"].items()):
            if a.chapter and not k.startswith(a.chapter):
                continue
            if a.watch and k not in h["watch_zh"]:
                continue
            n += 1
            print("  %s → %s  %s" % (k, " / ".join(v), h["watch_zh"].get(k, "")))
        print("共 %d 个 HS 2022 子目受影响" % n)
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="hs_code_shift", description="商品主数据 HS/CN 编码换版体检")
    p.add_argument("--version", action="version", version=VERSION)
    sp = p.add_subparsers(dest="cmd", required=True)
    c = sp.add_parser("check", help="体检一张商品表（csv/xlsx）")
    c.add_argument("file")
    c.add_argument("--code-col")
    c.add_argument("--sku-col")
    c.add_argument("--name-col")
    c.add_argument("--eu", action="store_true", help="编码列是欧盟 CN/TARIC 编码，加查 CN 2027")
    c.add_argument("--table", help="自带对照表 csv/xlsx（old,new[,note]），如中国 2027 年税目调整表")
    c.add_argument("--out")
    c.add_argument("--md")
    c.add_argument("--fail-on-change", action="store_true", help="有要处理的行时退出码 1（给 CI 用）")
    l = sp.add_parser("lookup", help="查单个或几个编码")
    l.add_argument("codes", nargs="+")
    l.add_argument("--eu", action="store_true")
    l.add_argument("--table")
    l.add_argument("--fail-on-change", action="store_true")
    s = sp.add_parser("show", help="列出换码清单")
    s.add_argument("what", choices=["eu2027", "hs2028"])
    s.add_argument("--chapter", help="只看某章/某品目，如 85、8508")
    s.add_argument("--watch", action="store_true", help="HS 2028 只列带中文说明的重点品类")
    a = p.parse_args(argv)
    return {"check": run_check, "lookup": run_lookup, "show": run_show}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
