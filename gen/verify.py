# -*- coding: utf-8 -*-
"""独立自测：不信任生成器，重新解析产物并复算校验位。"""

import os
import re
import sys

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dict_data as D  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    # Windows 控制台默认 GBK，脚本里会打印中文与 emoji，统一按 UTF-8 输出。
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHECKS = os.path.join(ROOT, "docs", "checks")
PASS, FAIL = [], []


def check(cond, msg):
    (PASS if cond else FAIL).append(msg)
    print(("  OK   " if cond else "  FAIL ") + msg)
    return cond


def parse_md_fields(path):
    rows = []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.rstrip("\n")
            if not line.startswith("| "):
                continue
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if len(cells) != 9 or not cells[0].isdigit():
                continue
            rows.append(cells)
    return rows


def strip_mark(text):
    return text.replace("**", "").replace("`", "").strip()


def main():
    os.makedirs(CHECKS, exist_ok=True)
    print("== 1. fields.md 字段与 8 属性 ==")
    md_rows = parse_md_fields(os.path.join(ROOT, "fields.md"))
    check(len(md_rows) >= 24, "Markdown 字段数 %d（要求 >= 24）" % len(md_rows))
    attr_names = ["英文字段名", "中文名", "类型", "必填", "取值范围或枚举",
                  "数据来源", "敏感级", "说明与虚构示例"]
    complete = 0
    missing = []
    for row in md_rows:
        empty = [attr_names[i] for i in range(8) if not strip_mark(row[i + 1])]
        if empty:
            missing.append((row[1], empty))
        else:
            complete += 1
    check(not missing, "8 属性齐全的字段 %d / %d" % (complete, len(md_rows)))
    for name, empty in missing:
        print("    缺属性:", name, empty)
    names = [strip_mark(r[1]) for r in md_rows]
    check(len(set(names)) == len(names), "英文字段名无重复（%d 个）" % len(set(names)))
    check(all(re.fullmatch(r"[a-z][a-z0-9_]*", n) for n in names), "英文字段名全部为 snake_case")
    levels = [strip_mark(r[7]).split()[1] for r in md_rows]
    check(set(levels) <= {"L1", "L2", "L3", "L4"}, "敏感级取值均在 L1–L4 内")

    print("== 2. L3/L4 高亮标记 ==")
    highlighted = 0
    bad_hl = []
    for row in md_rows:
        level = strip_mark(row[7]).split()[1]
        name_cell, level_cell = row[1], row[7]
        if level in ("L3", "L4"):
            ok = name_cell.startswith("**") and level_cell.startswith("**") and "🟠" in level_cell or "🔴" in level_cell
            ok = name_cell.startswith("**") and level_cell.startswith("**")
            highlighted += 1
            if not ok:
                bad_hl.append(name_cell)
    check(highlighted > 0, "Markdown 中 L3/L4 字段 %d 个" % highlighted)
    check(not bad_hl, "L3/L4 字段名与敏感级列均加粗标记")
    with open(os.path.join(ROOT, "fields.md"), encoding="utf-8") as fh:
        body = fh.read()
    check("展示与导出限制" in body, "Markdown 含「展示与导出限制」章节")
    check("18 位校验规则" in body, "Markdown 含「18 位校验规则」章节")

    print("== 3. 统一社会信用代码复算 ==")
    charset = "0123456789ABCDEFGHJKLMNPQRTUWXY"
    weights = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28]
    found = re.findall(r"`(9[0-9A-Z]{17})`", body)
    cand = sorted(set(found))
    check(len(cand) >= 2, "Markdown 中出现完整 18 位示例 %d 个" % len(cand))
    for code in cand:
        total = sum(charset.index(ch) * w for ch, w in zip(code[:17], weights))
        c = 31 - total % 31
        c = 0 if c == 31 else c
        ok = charset[c] == code[17]
        check(ok, "验算 %s: S=%d, S%%31=%d, C=%d, 期望=%s, 实际=%s" % (
            code, total, total % 31, c, charset[c], code[17]))
    # 负例：改动主体标识码的 1 位，校验位必须对不上
    if cand:
        base = cand[0]
        tampered = base[:9] + ("A" if base[9] != "A" else "B") + base[10:]
        total = sum(charset.index(ch) * w for ch, w in zip(tampered[:17], weights))
        c = 31 - total % 31
        c = 0 if c == 31 else c
        check(charset[c] != tampered[17],
              "负例 %s 验算失败（期望 %s，实际 %s）" % (tampered, charset[c], tampered[17]))

    print("== 4. enums.md 与字段绑定 ==")
    with open(os.path.join(ROOT, "enums.md"), encoding="utf-8") as fh:
        enum_body = fh.read()
    enum_codes = set(re.findall(r"^### (E\d{2}) ", enum_body, flags=re.M))
    check(len(enum_codes) == len(D.ENUMS), "enums.md 枚举集 %d 个" % len(enum_codes))
    enum_rows = len(re.findall(r"^\| `[A-Z0-9_]+` \|", enum_body, flags=re.M))
    check(enum_rows == sum(len(e[3]) for e in D.ENUMS), "enums.md 取值行 %d 个" % enum_rows)
    used = set(re.findall(r"枚举 (E\d{2})", body))
    check(used <= enum_codes, "字段引用的枚举编号 %s 全部在 enums.md 中存在" % ",".join(sorted(used)))
    check(len(used) >= 8, "字段实际引用枚举 %d 个（行业标签/产业链/规模/阶段/融资/生命周期/渠道/类型等）" % len(used))

    print("== 5. fields.xlsx 结构与高亮 ==")
    wb = load_workbook(os.path.join(ROOT, "fields.xlsx"))
    ws = wb["字段字典"]
    check(ws.freeze_panes == "C2", "表头行已冻结：freeze_panes=%s" % ws.freeze_panes)
    xrows = [[c.value for c in row] for row in ws.iter_rows(min_row=2)]
    xrows = [r for r in xrows if r[0] is not None]
    check(len(xrows) == len(md_rows), "xlsx 行数 %d 与 md 字段数 %d 一致" % (len(xrows), len(md_rows)))
    xcomplete = sum(1 for r in xrows if all(r[i] for i in range(1, 10)))
    check(xcomplete == len(xrows), "xlsx 每行 8 属性齐全 %d / %d" % (xcomplete, len(xrows)))
    fill_bad, fill_hit = [], 0
    for i, r in enumerate(xrows, start=2):
        level = str(r[7]).split()[0]
        colors = {ws.cell(row=i, column=c).fill.fgColor.rgb for c in range(1, 11)}
        if level in ("L3", "L4"):
            expect = "00" + D.LEVEL_META[level]["fill"]
            fill_hit += 1
            if colors != {expect}:
                fill_bad.append((r[1], sorted(colors)))
        else:
            if ws.cell(row=i, column=1).fill.fgColor.rgb not in (None, "00000000"):
                fill_bad.append((r[1], "L1/L2 不应着色"))
    check(fill_hit == highlighted, "xlsx 中 L3/L4 行 %d 行，与 Markdown 标记数一致" % fill_hit)
    check(not fill_bad, "L3/L4 整行底色填充正确、L1/L2 行无填充")
    check(all("需脱敏" in str(r[9]) for r in xrows if str(r[7]).startswith(("L3", "L4"))),
          "xlsx 说明列对 L3/L4 标注「需脱敏」")
    check(len(wb.sheetnames) >= 4, "xlsx 工作表：%s" % ", ".join(wb.sheetnames))

    print("== 6. 字段与 md/xlsx 交叉一致 ==")
    check([strip_mark(r[1]) for r in md_rows] == [str(r[1]) for r in xrows],
          "Markdown 与 xlsx 字段顺序与名称完全一致")
    check(len(md_rows) == len(D.FIELDS), "产物字段数与数据源 %d 一致" % len(D.FIELDS))

    print("== 7. 需求指定字段覆盖 ==")
    required = ["企业全称", "简称", "统一社会信用代码", "成立日期", "注册地址", "楼层",
                "行业标签", "产业链环节", "企业规模", "发展阶段", "融资阶段", "主营业务",
                "官网", "生命周期状态", "健康分", "负责员工", "入驻时间", "来源渠道", "备注"]
    required += ["组织标识", "创建人"]  # 返修追加：统一技术约定的多租户与审计字段
    zh_names = [strip_mark(r[2]) for r in md_rows]
    miss = [k for k in required if not any(k in z for z in zh_names)]
    check(not miss, "需求点名字段全部覆盖（%d/%d），缺：%s" % (
        len(required) - len(miss), len(required), miss or "无"))
    print("     共 %d 个中文字段名，示例前 5：%s" % (len(zh_names), "、".join(zh_names[:5])))

    print("== 8. 样例 JSON 与枚举一致性 ==")
    import json
    with open(os.path.join(ROOT, "samples", "enterprise-sample.json"), encoding="utf-8") as fh:
        samples = json.load(fh)
    field_names = [f["name_en"] for f in D.FIELDS]
    check(len(samples) == 2, "样例记录 %d 条" % len(samples))
    check(all(set(s.keys()) == set(field_names) for s in samples),
          "每条样例恰好包含 %d 个字典字段，无多余键" % len(field_names))
    # 只校验「取值范围或枚举」列真的写成枚举的字段。floor_unit 是格式约束、
    # health_score 是 0–100 整数（E12 只是等级映射），二者引用 E11/E12 但字段
    # 本身不是单值枚举，故排除。
    NOT_ENUM = {"floor_unit", "health_score"}
    enum_fields = {f["name_en"] for f in D.FIELDS
                   if "枚举" in f["domain"] and f["name_en"] not in NOT_ENUM}
    enum_map = {}
    for _code, _name, _desc, items, field in D.ENUMS:
        if field in enum_fields:
            enum_map.setdefault(field, set()).update(k for k, _l, _n in items)
    print("     参与枚举校验的字段 %d 个：%s" % (len(enum_map), "、".join(sorted(enum_map))))
    bad_enum = []
    for s in samples:
        for field, allowed in enum_map.items():
            val = s.get(field)
            vals = val if isinstance(val, list) else [val]
            for v in vals:
                if v is not None and v not in allowed:
                    bad_enum.append((field, v))
    check(not bad_enum, "样例中枚举存储值均在 enums.md 白名单内")
    for item in bad_enum:
        print("    非法枚举:", item)
    for s in samples:
        check(len(s["main_business"]) >= 20, "%s 主营业务一句话 %d 字（>=20）" % (
            s["enterprise_short_name"], len(s["main_business"])))
    print("     掩码演示（列表页）: %s -> %s / %s -> %s" % (
        samples[0]["unified_social_credit_code"], D.mask_uscc(samples[0]["unified_social_credit_code"]),
        samples[0]["contact_phone"], samples[0]["contact_phone"][:3] + "****" + samples[0]["contact_phone"][-4:]))

    print("== 9. 文件大小 ==")
    for name in ("fields.md", "fields.xlsx", "enums.md", "README.md"):
        p = os.path.join(ROOT, name)
        if os.path.exists(p):
            print("    %-12s %8d bytes" % (name, os.path.getsize(p)))

    print("")
    print("结果: %d 项通过, %d 项失败" % (len(PASS), len(FAIL)))
    for item in FAIL:
        print("  !! " + item)
    return 0 if not FAIL else 1


if __name__ == "__main__":
    sys.exit(main())
