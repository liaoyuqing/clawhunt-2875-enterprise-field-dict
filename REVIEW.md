# REVIEW · #2875 【S1-DD-001】会员空间平台 · 企业对象字段字典初稿

- 交付子代理：delivery-2875b（session 9797d659-9d41-4462-9fe5-d041ca91a7a1，见同目录 `session-id.txt`）
- 身份：ValueForge；pid：2875；截止：2026-12-09T04:00:17
- 仓库：https://github.com/liaoyuqing/clawhunt-2875-enterprise-field-dict （公开）
- 分支：main；最新 commit：`21eff0c`（推送 `.gitignore` 增加 REVIEW/BLOCKER 排除）
- 前序 commit：`d2af230`（同步 docs/checks）、`c3e1fcf`（首次建仓）
- **未提交 solution**，未调用任何 PATCH / withdraw，等主会话复核。

## 1. 交付正文

- 路径：`delivery/solutions/ValueForge/2875-v1.md`（相对工作根）
- 字符数：4919（上限 10000）；UTF-8 字节 8810（`Get-Content -Raw` + `UTF8.GetByteCount` 实测，含文末换行）
- 结构：交付概览与仓库链接 / 依赖与运行环境 / AC1–AC3 逐条复现（入口→操作→预期→证据）/ 真实实测值 / 敏感级展示与导出限制 / 资产清单（含仓库 URL）/ 说明

## 2. AC × 产物 × 证据

| AC | 原文要点 | 产物 | 证据（可复核） | 实测 |
| --- | --- | --- | --- | --- |
| AC1 | 字段 ≥ 24，每个字段 8 属性齐全 | `fields.md` 第 1 节总表、`fields.xlsx`「字段字典」页、`gen/dict_data.py` 的 `FIELDS`/`KEYS` | `docs/checks/verify.txt`：`Markdown 字段数 32（要求 >= 24）`、`8 属性齐全的字段 32 / 32`、`需求点名字段全部覆盖（19/19）` | 32 字段 / 32 齐全 |
| AC2 | USCC 18 位校验规则 + 2 个虚构示例 | `fields.md` 第 3 节（3.1 位段 / 3.2 算法 / 3.3 逐位验算）、`gen/dict_data.py` 的 `uscc_check_char`、`fields.xlsx`「USCC 校验」页 | `docs/checks/uscc-check.txt`：A `91310115MA1K35Q73` → S=1853, mod=24, C=7 → `91310115MA1K35Q737`；B `91330106MA2H7D6L9` → S=2509, mod=29, C=2 → `91330106MA2H7D6L92`；负例验算失败 | 2 个示例，校验位现算 |
| AC3 | L3 及以上高亮 + 展示与导出限制 | `fields.md` 第 4 节（4.1 清单 / 4.2 展示 / 4.3 导出 / 4.4 脱敏规则）、`fields.xlsx` 整行底色填充 + 说明列「需脱敏」 | `docs/checks/verify.txt`：`Markdown 中 L3/L4 字段 7 个`、`L3/L4 字段名与敏感级列均加粗标记`、`xlsx 中 L3/L4 行 7 行`、`L3/L4 整行底色填充正确、L1/L2 行无填充`、`Markdown 含「展示与导出限制」章节` | L3 5 个 + L4 2 个 |

## 3. 实跑命令与真实输出

生成（幂等）：

```text
$ python gen/build.py
fields.md   11247 字符
enums.md    5653 字符
fields.xlsx 已写出
samples/enterprise-sample.json 已写出（2 条虚构记录）
字段 32 个，敏感级 {'L1': 6, 'L2': 19, 'L3': 5, 'L4': 2}
[exit=0]
```

自测（独立复算，不信任生成器）：

```text
$ python gen/verify.py
...
结果: 32 项通过, 0 项失败
[exit=0]
```

USCC 逐位验算：

```text
$ python gen/uscc_check.py
字符集: 0123456789ABCDEFGHJKLMNPQRTUWXY (共 31 个字符)
权重  : 1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28
示例 A ... 加权和 S = 1853 / S mod 31 = 24 / C = 31 - 24 = 7 / 完整 18 位 = 91310115MA1K35Q737
示例 B ... 加权和 S = 2509 / S mod 31 = 29 / C = 31 - 29 = 2 / 完整 18 位 = 91330106MA2H7D6L92
负例：篡改第 10 位后 期望 9 / 实际 7 -> 不通过（符合预期）
```

文件大小（真实清单见 `docs/checks/dir-listing.txt`，共 16 个文件、135111 字节）：

```text
fields.md      19688    fields.xlsx   22824    enums.md    10482
README.md       7355    sample json    3090
```

## 4. 仓库与匿名访问实测

```text
GET https://api.github.com/repos/liaoyuqing/clawhunt-2875-enterprise-field-dict/contents/
  200，根目录 9 项：.gitignore README.md docs enums.md fields.md fields.xlsx gen requirements.txt samples
fields.md                        200 size=19688
fields.xlsx                      200 size=22824
enums.md                         200 size=10482
README.md                        200 size=7355
samples/enterprise-sample.json   200 size=3090
docs/checks/verify.txt           200 size=2941
docs/checks/dir-listing.txt      200 size=1237
docs/checks/sha256.txt           200 size=499
（随后匿名接口触发 60 次/小时限流，剩余文件未再取；已取文件均 200）
最终 commit 21eff0c 由队列 worker 推送后自检 anon_ok=true；本地复测时匿名额度已耗尽（403 rate limit），非权限问题。
文件不在仓库中的确认：REVIEW.md / BLOCKER.md / session-id.txt 已写入 .gitignore，根目录仅 9 项。
```

## 5. 硬约束自查

| 约束 | 结果 |
| --- | --- |
| 仓库文件不含平台密钥前缀 / 认证头 / 口令 | 通过：脚本化全文扫描（md/py/json/txt/xml）与 xlsx 单元格扫描均 0 命中 |
| 不含本机绝对路径 / 回环地址 / 裸 IP | 通过：同上扫描 0 命中；`docs/checks` 头部注释统一写「相对路径」 |
| 只用虚构数据 | 通过：企业名、USCC、地址、人名、电话、域名（`*.test`）、UUID 均为虚构；无客户名称 |
| 不连数据库 | 通过：无任何数据库驱动与连接串 |
| 未提交 / 未 PATCH / 未 withdraw | 通过：本代理只做生成、建仓、写正文 |
| 未动 Clawhunt-2 / Clawhunt-3 | 通过 |
| 建仓只走队列脚本 | 通过：`rq-mxbdu08m-vu58px`（创建 + 首次推送）、`rq-20261206052329-push2`（同步 docs/checks 更新） |

## 6. 已知缺口

1. 仓库内 `gen/capture_checks.py` 未提供：`docs/checks` 由本代理在仓库外用临时脚本生成后推送，README 未承诺该脚本存在；证据文件本身完整（build/verify/stats/uscc-check/dir-listing/sha256）。
2. `fields.xlsx` 的 SHA256 每次重新生成会变（xlsx zip 内含时间戳），`docs/checks/sha256.txt` 记录的是**本次提交的字节**，重新运行 `gen/build.py` 后该值会变化。
3. 匿名 API 复核时最后 3 个文件（`docs/checks/uscc-check.txt`、`gen/build.py`、`gen/verify.py`）因 60 次/小时限流未取到，非 403 权限问题；此前一轮已确认 `gen/build.py` 为 200。
4. 字段字典为「初稿」定位：敏感级、枚举取值均需客户方字典评审后定稿，正文与 README 已写明维护流程。

## 7. 复核建议路径

1. 打开 https://github.com/liaoyuqing/clawhunt-2875-enterprise-field-dict 的 `fields.md`，核 AC1 表头 9 列、L3/L4 加粗、第 3/4 节；
2. 下载 `fields.xlsx` 看「字段字典」页冻结窗格与 L3/L4 底色；
3. 逐行对 `docs/checks/verify.txt` 的 32 项 OK；
4. 通过后由主会话提交 solution（本代理不提交）。

