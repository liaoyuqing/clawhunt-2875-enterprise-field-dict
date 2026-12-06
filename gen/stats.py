# -*- coding: utf-8 -*-
"""打印字段/枚举/文件统计，供 docs/checks 存证。"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dict_data as D  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    # Windows 控制台默认 GBK，脚本里会打印中文与 emoji，统一按 UTF-8 输出。
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main():
    print("字段总数: %d" % len(D.FIELDS))
    print("必填字段: %d" % sum(1 for f in D.FIELDS if f["required"] == "是"))
    print("每个字段属性槽位: 8（英文字段名/中文名/类型/必填/取值域/来源/敏感级/说明）")
    empty = [f["name_en"] for f in D.FIELDS
             if not all(str(f[k]).strip() for k in D.KEYS)]
    print("8 属性齐全字段: %d / %d" % (len(D.FIELDS) - len(empty), len(D.FIELDS)))
    if empty:
        print("缺属性字段:", empty)
    print("")
    print("敏感级分布:")
    for level in ("L1", "L2", "L3", "L4"):
        meta = D.LEVEL_META[level]
        print("  %s %s %s: %d 个" % (level, meta["name"], meta["emoji"], D.level_counts().get(level, 0)))
    print("")
    print("数据来源分布:")
    for name, count in D.source_counts().items():
        print("  %s: %d" % (name, count))
    print("")
    print("枚举集: %d 个，取值合计 %d 个" % (len(D.ENUMS), sum(len(e[3]) for e in D.ENUMS)))
    for code, name, _desc, items, field in D.ENUMS:
        print("  %s %-8s %2d 个取值 -> %s" % (code, name, len(items), field))
    print("")
    print("统一社会信用代码示例（校验位现算）:")
    for tag, prefix, memo in D.USCC_PREFIXES:
        trace = D.uscc_trace(prefix)
        full = D.uscc_full(prefix)
        print("  %s 前17位=%s S=%d S%%31=%d C=%d 校验位=%s 完整=%s 掩码=%s" % (
            tag, prefix, trace["total"], trace["mod"], trace["value"],
            trace["check"], full, D.mask_uscc(full)))
    print("")
    print("文件大小（字节）:")
    total = 0
    for name in ("fields.md", "fields.xlsx", "enums.md", "README.md",
                 os.path.join("samples", "enterprise-sample.json")):
        path = os.path.join(ROOT, name)
        if os.path.exists(path):
            size = os.path.getsize(path)
            total += size
            print("  %-40s %8d" % (name.replace(os.sep, "/"), size))
    print("  %-40s %8d" % ("合计（不含 docs 与 gen）", total))
    print("")
    print("Python: %s" % sys.version.split()[0])
    import openpyxl
    print("openpyxl: %s" % openpyxl.__version__)


if __name__ == "__main__":
    main()
