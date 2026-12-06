# -*- coding: utf-8 -*-
"""统一社会信用代码校验位验算演示：逐位明细 + 正例 + 负例。"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dict_data as D  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    # Windows 控制台默认 GBK，脚本里会打印中文与 emoji，统一按 UTF-8 输出。
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

def show(prefix17):
    trace = D.uscc_trace(prefix17)
    full = D.uscc_full(prefix17)
    print("前 17 位: %s" % prefix17)
    print("位序  字符  码值  权重   乘积")
    for row in trace["rows"]:
        print("%4d  %4s  %4d  %4d  %6d" % (
            row["pos"], row["char"], row["code"], row["weight"], row["product"]))
    print("加权和 S = %d" % trace["total"])
    print("S mod 31 = %d" % trace["mod"])
    print("C = 31 - %d = %d" % (trace["mod"], trace["value"]))
    print("字符集下标 %d -> %s" % (trace["value"], trace["check"]))
    print("完整 18 位 = %s" % full)
    ok, expected, actual = D.uscc_verify(full)
    print("重新验算: 期望 %s / 实际 %s -> %s" % (expected, actual, "通过" if ok else "不通过"))
    print("展示掩码 = %s" % D.mask_uscc(full))
    return full


def main():
    print("字符集: %s (共 %d 个字符)" % (D.USCC_CHARSET, len(D.USCC_CHARSET)))
    print("权重  : %s" % ", ".join(str(w) for w in D.USCC_WEIGHTS))
    print("")
    for tag, prefix, memo in D.USCC_PREFIXES:
        print("=" * 60)
        print("%s（%s）" % (tag, memo))
        print("=" * 60)
        show(prefix)
        print("")
    print("=" * 60)
    print("负例：篡改示例 A 第 10 位后校验位应失配")
    print("=" * 60)
    base = D.uscc_full(D.USCC_PREFIXES[0][1])
    tampered = base[:9] + ("A" if base[9] != "A" else "B") + base[10:]
    ok, expected, actual = D.uscc_verify(tampered)
    print("篡改后代码 = %s" % tampered)
    print("原始校验位 = %s，期望校验位 = %s -> %s" % (actual, expected, "通过" if ok else "不通过（符合预期）"))
    print("")
    print("结论：两个示例的校验位均由本脚本现算，正向验算通过，篡改后验算失败。")


if __name__ == "__main__":
    main()
