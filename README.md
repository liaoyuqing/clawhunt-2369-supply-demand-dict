# 会员空间平台 · 供需条目对象字段字典（S1-DD-014 / pid 2369）

「供需条目」是会员发布的一条**需求**或一条**能力供给**。本仓库交付该对象的字段字典与状态流转表，同时提供 xlsx 与 Markdown 两种格式，并由脚本从同一份数据生成，保证两种格式逐行一致。

| 交付物 | 文件 | 说明 |
| --- | --- | --- |
| 字段字典 + 状态流转（xlsx） | `build/dict.xlsx` | 三个工作表：字段字典（35 字段 × 11 列）、状态流转（11 条 × 8 列）、枚举（7 组 35 项） |
| 字段字典 + 状态流转（Markdown） | `dict.md` | 与 xlsx 同内容，含 AI 抽取 JSON schema、有效期/可见范围规则、联系方式边界与接口白名单 |
| AI 抽取样例 | `examples/ai-extract.sample.json` | `ai_extract` 字段的完整 JSON 实例，含 `confirmed_by_member` |
| 条目接口返回样例 | `examples/entry-payload.sample.json` | 按接口白名单构造的 35 键返回样例，无任何联系方式字段 |
| 生成脚本 | `scripts/build_dict.py` | 单一数据源，生成上述 md、xlsx 与两个 JSON |
| 自检脚本与日志 | `scripts/verify_dict.py`、`docs/checks/verify_dict.log` | 59 项断言，末行 `DICT_CHECK_OK` |

## 复跑

依赖 Python 3.10+ 与 `openpyxl`（仅此一个第三方依赖）：

```bash
pip install openpyxl
python scripts/build_dict.py      # 生成 dict.md、build/dict.xlsx、examples/*.json
python scripts/verify_dict.py     # 59 项断言，末行 DICT_CHECK_OK，退出码 0
```

PowerShell 下等价：`python scripts/build_dict.py; if ($LASTEXITCODE -eq 0) { python scripts/verify_dict.py }`。
自检脚本同时把完整的 PASS/FAIL 明细写入 `docs/checks/verify_dict.log`；任一断言失败时末行为 `DICT_CHECK_FAILED` 且退出码 1。

## 字段规范约定

- **命名**：字段名一律 snake_case，全小写；引用型字段以 `_id` / `_code` / `_ids` 结尾，布尔字段用 `is_` / `confirmed_` 前缀，时间字段以 `_at` 结尾，日期字段以 `_date` 结尾。
- **列口径**：字段名 / 中文名 / 类型 / 必填 / 默认值 / 取值范围或枚举 / 说明 / 示例值 / 来源 / 是否可编辑 / 备注；xlsx 与 Markdown 每个单元格逐字一致。
- **必填**：取值 `是` / `否` / `条件必填`，条件写在「取值范围/枚举」列（如 `entry_type=demand 时必填`）。
- **来源**：`用户填写` / `AI 抽取` / `系统生成`；AI 抽取的字段只提供候选值，会员确认后才合并，未确认不得提交审核。
- **只读字段**（20 个）：主键、编号、状态、时间戳、计数与 AI 抽取结果，接口不接收写入。
- **引用而非冗余**：需求/供给类型引用标签 id，行业引用行业字典代码，可见等级引用等级字典 id；条目表不复制这些对象的名称。
- **状态只读**：`status` 只能经状态机流转动作修改（见 `dict.md` §3），直接写库改状态属于缺陷。
- **有效期**：`valid_days` 默认 60 天、可调 7–180 天；审核通过时按 `published_at + valid_days` 计算 `expires_at`。
- **不承载具体数额**：合作投入只存 `budget_tier` 档位编码（tier_s / tier_m / tier_l / tier_x），表中不存在任何数额字段。
- **不承载联系方式**：电话、微信号、邮箱等只在会员档案；条目接口有字段白名单（`dict.md` §7.3），白名单外一律不返回。

## 状态机速览

6 个状态：`draft` 草稿 → `pending_review` 待审核 → `published` 已发布 → `matching` 对接中 → `deal_done` 已成交 / `closed` 已关闭。

11 条流转（完整条件、副作用与可回退性见 `dict.md` §3 与 xlsx「状态流转」表）：

| 当前 | 动作 | 操作者 | 目标 |
| --- | --- | --- | --- |
| draft | 提交审核 | 发布人 | pending_review |
| pending_review | 审核通过 | 审核员 | published |
| pending_review | 驳回 | 审核员 | draft |
| published | 接受对接申请 | 发布人 | matching |
| matching | 标记成交 | 发布人 | deal_done |
| matching | 关闭对接 | 发布人 | closed |
| published | 主动关闭 | 发布人 | closed |
| published | 到期自动关闭 | 系统 | closed |
| closed | 重新编辑 | 发布人 | draft |
| closed | 重新上架 | 发布人 | published |
| deal_done | 成交归档 | 系统 | closed |

## 自检覆盖

`scripts/verify_dict.py` 共 59 项断言，分 6 组：

| 组 | 断言要点 |
| --- | --- |
| 文件与结构 | 四个产物存在；xlsx 恰有「字段字典 / 状态流转 / 枚举」三个工作表，表头 11 / 8 / 5 列齐全 |
| 双格式一致 | Markdown 表格与 xlsx 逐行逐单元格相等；字段名唯一、35 个、每格非空；来源覆盖三类、可编辑列只取是/否 |
| AC1 状态机 | 状态恰为 6 个且与枚举一致；流转 11 条 ≥ 8；6 个状态都出现在当前列与目标列；必备路径（草稿→待审核、待审核→已发布、待审核→草稿、已发布→对接中、对接中→已成交、对接中→已关闭、已发布→已关闭）齐全；每行 8 列非空、角色合法、可回退只取是/否 |
| AC2 无数额 | `budget_tier` 是唯一预算字段且类型为 enum，枚举恰为 4 个档位编码；字段名、说明、备注、xlsx 全部单元格与 Markdown 正文都不含数额字段名或币种符号；`金额` 只允许出现在否定句里 |
| AC3 联系方式 | 字段表中 0 个 `contact_*` / telephone / wechat / email / mobile / phone；边界小节存在且列出 10 个反例；接口白名单与字段集合、返回样例键集合三方一致；样例无联系方式键 |
| 其他 | 有效期默认 60 天、范围 7–180、`expires_at` 由 `valid_days` 派生；AI 样例含 `confirmed_by_member` 且置信度在 0–1；Markdown 可由生成脚本逐字复现 |

## AC 对照

| AC | 要求 | 落点 | 证据 |
| --- | --- | --- | --- |
| 1 | 状态 6 个，写明流转条件 | `dict.md` §3 状态流转表（11 条，含前置条件/副作用/可回退）；xlsx「状态流转」工作表；状态枚举见「枚举」工作表 | `docs/checks/verify_dict.log` 的 `ac1.*` 与 `checks=59 failed=0` |
| 2 | 预算只记分档，不存在具体预算金额字段 | `budget_tier` 单字段 + 4 个档位编码；无任何承载数额的字段 | `ac2.budget_*`、`ac2.no_amount_in_field_names`、`ac2.no_amount_in_xlsx` |
| 3 | 联系方式不出现在条目及其接口中 | `dict.md` §7 联系方式边界：规则、10 个字段级反例、接口字段白名单、返回样例 | `ac3.zero_contact_fields`、`ac3.anti_examples_listed`、`ac3.payload_no_contact` |

## 目录

```text
├─ build/dict.xlsx                  字段字典 / 状态流转 / 枚举
├─ dict.md                          同内容 Markdown（含 AI 抽取 schema 与联系方式边界）
├─ examples/
│  ├─ ai-extract.sample.json        AI 抽取结果样例（confirmed_by_member=true）
│  └─ entry-payload.sample.json     条目接口返回样例（35 键，无联系方式）
├─ scripts/
│  ├─ build_dict.py                 生成器（单一数据源）
│  └─ verify_dict.py                59 项自检
├─ docs/checks/verify_dict.log      自检原始输出
└─ README.md
```

## 维护方式

1. 改字段或流转：编辑 `scripts/build_dict.py` 里的 `FIELDS` / `TRANSITIONS` / `ENUMS`，不要手改 `dict.md` 或 `build/dict.xlsx`；
2. 重跑 `python scripts/build_dict.py`，新增字段会自动进入接口白名单与返回样例；
3. 重跑 `python scripts/verify_dict.py`，确认末行 `DICT_CHECK_OK`；
4. 新增枚举属于兼容变更，删除或改键属于破坏性变更，需同步版本号与变更记录。

## 范围说明

本仓库是**字段字典与状态机文档**，不含后端实现、数据库 DDL 或前端页面；文中表名、接口名与字段类型用于约定数据契约，落地时按实际技术栈映射（如 `json` → `JSONB`、`datetime` → `timestamptz`）。示例中的会员、企业、标签与编号均为虚构演示数据。
