# -*- coding: utf-8 -*-
"""生成企业字段字典的三份交付物：fields.md、fields.xlsx、enums.md。"""

import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dict_data as D  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 业务域分组：只用于索引，不改变字段定义。
DOMAINS = [
    ("A. 身份与工商", ["enterprise_id", "enterprise_full_name", "enterprise_short_name",
                       "unified_social_credit_code", "enterprise_type", "registration_date",
                       "registered_capital_amount"]),
    ("B. 空间与入驻", ["registration_address", "floor_unit", "site_id", "move_in_time",
                       "lifecycle_status"]),
    ("C. 经营画像", ["employee_count", "industry_tags", "industry_chain_segment",
                     "enterprise_scale", "development_stage", "financing_stage",
                     "main_business", "official_website"]),
    ("D. 联系与人员", ["legal_representative", "contact_person", "contact_phone",
                       "account_employee_id"]),
    ("E. 运营与治理", ["health_score", "source_channel", "last_follow_up_time", "remark",
                       "data_completeness_rate", "created_at", "updated_at", "deleted_at"]),
]

MASK_RULES = {
    "unified_social_credit_code": "保留前 6 位与后 4 位，中间 8 位替换为 *，例如 " + D.mask_uscc(D.uscc_full(D.USCC_PREFIXES[0][1])),
    "contact_person": "只保留姓氏，例如 赵某",
    "contact_phone": "保留前 3 位与后 4 位，例如 139****6082",
    "legal_representative": "只保留姓氏，例如 沈某",
    "registration_address": "只到区县，不补全街道与门牌号",
    "financing_stage": "内部账号可见档位，对外一律显示为「未披露」",
    "remark": "命中手机号、身份证号、银行卡号关键词时整段替换为「已屏蔽」",
}


def md_escape(text):
    return text.replace("|", "\\|").replace("\n", " ")


def field_index():
    return {f["name_en"]: f for f in D.FIELDS}


def render_fields_md():
    idx = field_index()
    lv = D.level_counts()
    out = []
    w = out.append
    w("# 会员空间平台 · 企业对象字段字典（初稿）")
    w("")
    w("> 适用范围：会员数据中台、CRM、招商业务员工作台、管理驾驶舱、微信小程序会员端。")
    w("> 字段总数 **%d**，每个字段 8 个属性全部填写；枚举取值见 [enums.md](enums.md)。" % len(D.FIELDS))
    w("> 本文件中的企业、人名、电话、信用代码、域名均为虚构数据，仅用于字段字典评审，不对应任何真实主体。")
    w("")
    w("## 0. 统计与阅读方式")
    w("")
    w("| 口径 | 数值 |")
    w("| --- | --- |")
    w("| 字段总数 | %d |" % len(D.FIELDS))
    w("| 必填字段 | %d |" % sum(1 for f in D.FIELDS if f["required"] == "是"))
    w("| 敏感级 L1 / L2 / L3 / L4 | %d / %d / %d / %d |" % (
        lv.get("L1", 0), lv.get("L2", 0), lv.get("L3", 0), lv.get("L4", 0)))
    w("| 枚举集 | %d 个，取值合计 %d 个 |" % (len(D.ENUMS), sum(len(e[3]) for e in D.ENUMS)))
    w("")
    w("敏感级标记：🟢 L1 公开、🔵 L2 内部、🟠 **L3 敏感**、🔴 **L4 机密**。"
      "表中 **L3/L4 字段的字段名与敏感级列加粗并带色块标记**，与 xlsx 的整行底色高亮一一对应。")
    w("")
    w("## 1. 字段字典总表")
    w("")
    w("| # | 英文字段名 | 中文名 | 类型 | 必填 | 取值范围或枚举 | 数据来源 | 敏感级 | 说明与虚构示例 |")
    w("| --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for i, f in enumerate(D.FIELDS, start=1):
        meta = D.LEVEL_META[f["level"]]
        if f["level"] in ("L3", "L4"):
            name_cell = "**%s**" % f["name_en"]
            level_cell = "**%s %s %s**" % (meta["emoji"], f["level"], meta["name"])
        else:
            name_cell = "`%s`" % f["name_en"]
            level_cell = "%s %s %s" % (meta["emoji"], f["level"], meta["name"])
        w("| %d | %s | %s | %s | %s | %s | %s | %s | %s |" % (
            i, name_cell, md_escape(f["name_zh"]), md_escape(f["dtype"]), f["required"],
            md_escape(f["domain"]), md_escape(f["source"]), level_cell, md_escape(f["desc"])))
    w("")
    w("## 2. 按业务域索引")
    w("")
    for domain, names in DOMAINS:
        w("- **%s**（%d 个）：%s" % (domain, len(names), "、".join("`%s`" % n for n in names)))
    w("")
    w("## 3. 统一社会信用代码 18 位校验规则")
    w("")
    w("依据 GB 32100-2015《法人和其他组织统一社会信用代码编码规则》。")
    w("")
    w("### 3.1 位段构成")
    w("")
    w("| 位序 | 位数 | 含义 | 本字典示例位段 |")
    w("| --- | --- | --- | --- |")
    w("| 1 | 1 | 登记管理部门代码（9 = 市场监管，1 = 机构编制，5 = 民政，3 = 司法行政等） | `9` |")
    w("| 2 | 1 | 机构类别代码（1 = 企业，2 = 个体工商户，3 = 农民专业合作社等） | `1` |")
    w("| 3–8 | 6 | 登记管理机关行政区划码（GB/T 2260 六位） | `310115` |")
    w("| 9–17 | 9 | 主体标识码（组织机构代码），不含 I、O、S、V、Z | `MA1K35Q73` |")
    w("| 18 | 1 | 校验码，由前 17 位按加权模 31 算法算出 | 见 3.3 |")
    w("")
    w("### 3.2 校验算法")
    w("")
    w("1. 字符集固定为 `0123456789ABCDEFGHJKLMNPQRTUWXY`，共 31 个字符，**不含 I、O、S、V、Z**（避免与 1、0、5、U、2 混淆）；"
      "字符码值即其在该串中的下标（`0`→0，`9`→9，`A`→10 … `Y`→30）。")
    w("2. 前 17 位逐位加权，权重序列固定为：")
    w("")
    w("   `1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28`")
    w("")
    w("3. 求和后对 31 取模：`S = Σ(字符码值 × 权重)`，`R = S mod 31`。")
    w("4. 计算校验值：`C = 31 - R`，**若 C 等于 31 则取 0**。")
    w("5. 以 C 为下标从字符集取出第 18 位字符；入库时对 18 位重新验算，不一致直接拒收。")
    w("")
    w("### 3.3 两个虚构示例的逐位验算")
    w("")
    for tag, prefix, memo in D.USCC_PREFIXES:
        trace = D.uscc_trace(prefix)
        full = D.uscc_full(prefix)
        w("**%s**（%s）" % (tag, memo))
        w("")
        w("- 前 17 位：`%s`" % prefix)
        w("- 加权求和：`S = %d`；`R = %d mod 31 = %d`；`C = 31 - %d = %d`" % (
            trace["total"], trace["total"], trace["mod"], trace["mod"], trace["value"]))
        w("- 校验位：字符集下标 %d → `%s`" % (trace["value"], trace["check"]))
        w("- 完整 18 位：`%s`" % full)
        w("- 展示掩码（L3 脱敏规则）：`%s`" % D.mask_uscc(full))
        w("")
        w("| 位序 | 字符 | 码值 | 权重 | 乘积 |")
        w("| --- | --- | --- | --- | --- |")
        for row in trace["rows"]:
            w("| %d | `%s` | %d | %d | %d |" % (
                row["pos"], row["char"], row["code"], row["weight"], row["product"]))
        w("")
    w("两个示例的校验位均由脚本 `gen/dict_data.py` 的 `uscc_check_char()` 现算，"
      "`gen/verify.py` 再对完整 18 位独立复算一次，结果打印在 `docs/checks/uscc-check.txt`。")
    w("")
    w("## 4. 敏感级 L3 / L4 高亮字段与「展示与导出限制」")
    w("")
    w("### 4.1 L3 及以上字段清单")
    w("")
    w("| 字段 | 中文名 | 敏感级 | 展示规则 | 导出规则 |")
    w("| --- | --- | --- | --- | --- |")
    for f in D.FIELDS:
        if f["level"] in ("L3", "L4"):
            meta = D.LEVEL_META[f["level"]]
            w("| **%s** | %s | **%s %s %s** | %s | %s |" % (
                f["name_en"], md_escape(f["name_zh"]), meta["emoji"], f["level"],
                meta["name"], meta["display"], meta["export"]))
    w("")
    w("### 4.2 展示限制")
    w("")
    w("| 场景 | L1 | L2 | L3 | L4 |")
    w("| --- | --- | --- | --- | --- |")
    w("| 工作台列表 | 明文 | 明文 | 脱敏 | 脱敏 |")
    w("| 详情页 | 明文 | 明文 | 按字段权限明文，默认脱敏 | 需一次一授权后明文 |")
    w("| 小程序会员端 | 明文 | 仅本企业可见 | 不展示 | 不展示 |")
    w("| 驾驶舱聚合 | 明文 | 明文 | 仅聚合值，不展示明细 | 不展示 |")
    w("| 对外官网 | 明文 | 不展示 | 不展示 | 不展示 |")
    w("")
    w("### 4.3 导出限制")
    w("")
    w("- **L1 / L2**：内部账号可导出，导出文件写入操作人、时间与用途，并加企业水印。")
    w("- **L3**：需字段级权限、部门负责人审批（审批单号落库）后导出；单次导出上限 5000 行；"
      "导出内容对 `unified_social_credit_code`、`contact_person`、`remark` 按 4.4 的掩码规则处理；"
      "全过程写入 `audit_log`（who / when / 字段集合 / 行数 / 用途 / 审批单号），审计日志保留 3 年。")
    w("- **L4**：默认不可导出；确需导出时须数据安全负责人审批，并做「一次一授权」——"
      "授权绑定具体导出任务与有效期（不超过 24 小时），到期自动失效；禁止批量导出，单次不超过 50 行；"
      "导出文件落加密盘并记录文件指纹，明文仅在内存中短暂存在，不落中间明文文件。")
    w("- 任何级别的导出都不得绕过 `org_id` 隔离；跨组织导出直接拒绝并告警。")
    w("")
    w("### 4.4 字段级脱敏规则")
    w("")
    w("| 字段 | 脱敏方式 |")
    w("| --- | --- |")
    for key, rule in MASK_RULES.items():
        w("| `%s` | %s |" % (key, rule))
    w("")
    w("## 5. 取值域校验约定")
    w("")
    w("- 枚举型字段（`domain` 列写「枚举 Exx」的）在入库前按 `enums.md` 白名单校验，不在白名单即拒收并返回可读错误。")
    w("- 多值字段 `industry_tags` 存 `text[]`，元素去重后 1–5 个，其余枚举字段单值。")
    w("- 金额字段一律以「分」存 `bigint`，禁止浮点；日期与时区字段统一 `timestamptz`，写库存 UTC，展示按 `Asia/Shanghai`。")
    w("- 跨字段约束：`registration_date` ≤ `move_in_time` ≤ `last_follow_up_time`；`move_in_time` 非空时 `lifecycle_status` 不得为「线索」「意向」。")
    w("")
    w("## 6. 维护与变更")
    w("")
    w("- 本字典由数据组维护，字段新增、改名、改类型、改敏感级均走字典评审，评审通过后同步更新 "
      "`fields.md`、`fields.xlsx`、`enums.md` 三份文件与 `gen/dict_data.py`，再重跑自测。")
    w("- 字段改名需同时给出旧名到新名的映射，避免下游 ETL 与报表断裂。")
    w("- 敏感级只升不降需评审；降级须数据安全负责人签字。")
    w("")
    return "\n".join(out) + "\n"


def render_enums_md():
    total = sum(len(e[3]) for e in D.ENUMS)
    out = []
    w = out.append
    w("# 会员空间平台 · 枚举取值表（初稿）")
    w("")
    w("> 与 [fields.md](fields.md) 配套使用。共 **%d** 个枚举集、**%d** 个取值。" % (len(D.ENUMS), total))
    w("> 所有取值均为虚构的示例字典，不含任何真实企业或个人信息。")
    w("")
    w("## 1. 枚举总览")
    w("")
    w("| 编号 | 枚举集 | 绑定字段 | 取值数 |")
    w("| --- | --- | --- | --- |")
    for code, name, _, items, field in D.ENUMS:
        w("| %s | %s | `%s` | %d |" % (code, name, field, len(items)))
    w("")
    w("## 2. 逐集取值")
    w("")
    for code, name, desc, items, field in D.ENUMS:
        w("### %s %s" % (code, name))
        w("")
        w("%s 绑定字段：`%s`，共 %d 个取值。" % (desc, field, len(items)))
        w("")
        w("| 存储值 | 显示名 | 说明 |")
        w("| --- | --- | --- |")
        for key, label, note in items:
            w("| `%s` | %s | %s |" % (key, label, note))
        w("")
    w("## 3. 落库约定")
    w("")
    w("- 业务表存**存储值**（大写英文常量），展示名只在前端字典里映射，禁止把中文显示名写进库。")
    w("- 枚举新增只追加、不删除；下线取值保留存储值并标记为停用，历史数据仍可解析。")
    w("- 枚举与字段的绑定关系在 `fields.md` 的 `取值范围或枚举` 列声明，两处不一致时以本表为准并回改字段文档。")
    w("")
    return "\n".join(out) + "\n"


THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def render_xlsx(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "字段字典"
    headers = ["序号", "英文字段名", "中文名", "类型", "必填", "取值范围或枚举",
               "数据来源", "敏感级", "敏感级说明", "说明与虚构示例"]
    widths = [6, 32, 20, 20, 6, 46, 26, 12, 26, 60]
    ws.append(headers)
    head_fill = PatternFill("solid", fgColor="1F3864")
    for col, width in enumerate(widths, start=1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 28
    for i, f in enumerate(D.FIELDS, start=2):
        meta = D.LEVEL_META[f["level"]]
        level_note = "%s %s｜展示：%s｜导出：%s" % (
            f["level"], meta["name"], meta["display"], meta["export"])
        if f["level"] in ("L3", "L4"):
            desc = "【%s %s，需脱敏】%s" % (f["level"], meta["name"], f["desc"])
        else:
            desc = f["desc"]
        row = [i - 1, f["name_en"], f["name_zh"], f["dtype"], f["required"], f["domain"],
               f["source"], "%s %s" % (f["level"], meta["name"]), level_note, desc]
        ws.append(row)
        r = i
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True,
                                       horizontal="center" if col in (1, 5) else "left")
            cell.font = Font(size=10, bold=(f["level"] in ("L3", "L4") and col in (2, 8)))
            if meta["fill"]:
                cell.fill = PatternFill("solid", fgColor=meta["fill"])
        if f["level"] in ("L3", "L4"):
            ws.row_dimensions[r].height = 46
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = "A1:J%d" % (len(D.FIELDS) + 1)

    ws2 = wb.create_sheet("枚举取值")
    h2 = ["枚举编号", "枚举集", "存储值", "显示名", "说明", "绑定字段"]
    ws2.append(h2)
    for col, width in enumerate([10, 18, 20, 18, 56, 26], start=1):
        cell = ws2.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        ws2.column_dimensions[get_column_letter(col)].width = width
    r = 2
    for code, name, _desc, items, field in D.ENUMS:
        for key, label, note in items:
            ws2.append([code, name, key, label, note, field])
            for col in range(1, 7):
                cell = ws2.cell(row=r, column=col)
                cell.border = BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.font = Font(size=10)
            r += 1
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = "A1:F%d" % (r - 1)

    ws3 = wb.create_sheet("敏感级与限制")
    ws3.append(["敏感级", "名称", "展示规则", "导出规则", "适用字段数"])
    for col, width in enumerate([10, 12, 42, 60, 12], start=1):
        cell = ws3.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        ws3.column_dimensions[get_column_letter(col)].width = width
    lv = D.level_counts()
    r = 2
    for level in ("L1", "L2", "L3", "L4"):
        meta = D.LEVEL_META[level]
        ws3.append([level, meta["name"], meta["display"], meta["export"], lv.get(level, 0)])
        for col in range(1, 6):
            cell = ws3.cell(row=r, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.font = Font(size=10, bold=(level in ("L3", "L4")))
            if meta["fill"]:
                cell.fill = PatternFill("solid", fgColor=meta["fill"])
        r += 1
    ws3.append([])
    r = 8
    ws3.cell(row=r, column=1, value="字段").font = Font(bold=True)
    ws3.cell(row=r, column=3, value="脱敏方式").font = Font(bold=True)
    r += 1
    for key, rule in MASK_RULES.items():
        ws3.cell(row=r, column=1, value=key)
        ws3.cell(row=r, column=3, value=rule)
        r += 1
    ws3.freeze_panes = "A2"

    ws4 = wb.create_sheet("USCC 校验")
    ws4.append(["示例", "前 17 位", "加权和 S", "S mod 31", "校验值 C", "校验位", "完整 18 位", "展示掩码"])
    for col, width in enumerate([10, 24, 14, 12, 12, 10, 26, 26], start=1):
        cell = ws4.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        ws4.column_dimensions[get_column_letter(col)].width = width
    r = 2
    for tag, prefix, _memo in D.USCC_PREFIXES:
        trace = D.uscc_trace(prefix)
        full = D.uscc_full(prefix)
        ws4.append([tag, prefix, trace["total"], trace["mod"], trace["value"],
                    trace["check"], full, D.mask_uscc(full)])
        for col in range(1, 9):
            cell = ws4.cell(row=r, column=col)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(size=10)
        r += 1
    ws4.append([])
    ws4.cell(row=r + 1, column=1, value="权重序列").font = Font(bold=True)
    ws4.cell(row=r + 1, column=2, value=", ".join(str(x) for x in D.USCC_WEIGHTS))
    ws4.cell(row=r + 2, column=1, value="字符集").font = Font(bold=True)
    ws4.cell(row=r + 2, column=2, value=D.USCC_CHARSET)
    ws4.cell(row=r + 3, column=1, value="算法").font = Font(bold=True)
    ws4.cell(row=r + 3, column=2,
             value="C = 31 - (S mod 31)，C 等于 31 时取 0，再按下标取字符集字符")
    ws4.freeze_panes = "A2"

    wb.save(path)
    return path




def render_sample_json():
    """两份虚构样例记录，演示字段名、枚举存储值与掩码规则的实际写法。"""
    import json
    def rec(**kw):
        base = {f["name_en"]: None for f in D.FIELDS}
        base.update(kw)
        return base
    full_a = D.uscc_full(D.USCC_PREFIXES[0][1])
    full_b = D.uscc_full(D.USCC_PREFIXES[1][1])
    samples = [
        rec(
            enterprise_id="6f1d3c2a-8b47-4e19-9a05-2c7d51b8e3f4",
            enterprise_full_name="星澜智造（上海）科技有限公司",
            enterprise_short_name="星澜智造",
            unified_social_credit_code=full_a,
            enterprise_type="TYPE_LTD",
            registration_date="2018-05-21",
            registered_capital_amount=500000000,
            registration_address="上海市浦东新区",
            floor_unit="12F-1208",
            org_id="7d2b41c8-0e56-4a3f-9b81-2c5e6af04137",
            site_id="a1f0c7d2-93b4-4e6a-b0d8-15c3e7f2a9b6",
            move_in_time="2023-03-15T10:00:00+08:00",
            lifecycle_status="LIFE_IN",
            employee_count=86,
            industry_tags=["IND_MFG", "IND_SW"],
            industry_chain_segment="CHAIN_MID_EQUIP",
            enterprise_scale="SCALE_SMALL",
            development_stage="STAGE_GROW",
            financing_stage="FIN_A",
            main_business="面向汽车零部件厂提供柔性装配线的设计、集成与运维服务。",
            official_website="https://www.starland-demo.test",
            legal_representative="沈某",
            contact_person="赵某",
            contact_phone="13900000001",
            account_employee_id="b3c9d1e0-5a72-4f08-8e61-77a2c4d90f15",
            health_score=78,
            source_channel="SRC_EVENT",
            last_follow_up_time="2026-11-28T16:40:00+08:00",
            remark="希望对接本地汽车零部件供应链资源，已在 11 月沙龙引荐 2 家。",
            data_completeness_rate=92.50,
            created_by="4e8a92d7-63c1-4f5b-a0d2-9b71c3e58f26",
            created_at="2023-03-15T10:00:00+08:00",
            updated_at="2026-11-28T16:40:12+08:00",
            deleted_at=None,
        ),
        rec(
            enterprise_id="c48b2e51-7d06-42af-93c1-8f5e0d7a2b64",
            enterprise_full_name="临江数控（杭州）股份有限公司",
            enterprise_short_name="临江数控",
            unified_social_credit_code=full_b,
            enterprise_type="TYPE_JSC",
            registration_date="2015-09-08",
            registered_capital_amount=1200000000,
            registration_address="浙江省杭州市西湖区",
            floor_unit="9F-0902",
            org_id="7d2b41c8-0e56-4a3f-9b81-2c5e6af04137",
            site_id="a1f0c7d2-93b4-4e6a-b0d8-15c3e7f2a9b6",
            move_in_time="2024-07-01T09:30:00+08:00",
            lifecycle_status="LIFE_RENEW",
            employee_count=210,
            industry_tags=["IND_MFG", "IND_AUTO", "IND_MAT"],
            industry_chain_segment="CHAIN_MID_EQUIP",
            enterprise_scale="SCALE_MEDIUM",
            development_stage="STAGE_EXPAND",
            financing_stage="FIN_B",
            main_business="五轴数控机床与柔性加工单元的研发、制造与交付。",
            official_website="https://www.linjiang-demo.test",
            legal_representative="周某",
            contact_person="吴某",
            contact_phone="13900000002",
            account_employee_id="b3c9d1e0-5a72-4f08-8e61-77a2c4d90f15",
            health_score=88,
            source_channel="SRC_REFERRAL",
            last_follow_up_time="2026-11-30T10:05:00+08:00",
            remark="二期扩租意向，需 2027 年 Q1 前给出 300 平方米方案。",
            data_completeness_rate=97.50,
            created_by="4e8a92d7-63c1-4f5b-a0d2-9b71c3e58f26",
            created_at="2024-07-01T09:30:00+08:00",
            updated_at="2026-11-30T10:05:44+08:00",
            deleted_at=None,
        ),
    ]
    return samples


def write(path, text):
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


def main():
    import json
    fields_md = render_fields_md()
    enums_md = render_enums_md()
    write(os.path.join(ROOT, "fields.md"), fields_md)
    write(os.path.join(ROOT, "enums.md"), enums_md)
    render_xlsx(os.path.join(ROOT, "fields.xlsx"))
    samples_dir = os.path.join(ROOT, "samples")
    os.makedirs(samples_dir, exist_ok=True)
    sample_text = json.dumps(render_sample_json(), ensure_ascii=False, indent=2) + "\n"
    write(os.path.join(samples_dir, "enterprise-sample.json"), sample_text)
    print("fields.md   %d 字符" % len(fields_md))
    print("enums.md    %d 字符" % len(enums_md))
    print("fields.xlsx 已写出")
    print("samples/enterprise-sample.json 已写出（2 条虚构记录）")
    print("字段 %d 个，敏感级 %s" % (len(D.FIELDS), D.level_counts()))


if __name__ == "__main__":
    main()
