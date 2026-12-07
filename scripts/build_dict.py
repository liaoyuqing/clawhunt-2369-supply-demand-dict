#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""供需条目字段字典生成器（S1-DD-014 / pid 2369）。

单一数据源生成三种交付物，保证 xlsx 与 Markdown 的字段集合、行内容完全一致：
  build/dict.xlsx            字段字典 / 状态流转 / 枚举 三个工作表
  dict.md                    同内容 Markdown 版
  examples/*.json            AI 抽取结果样例、条目接口返回样例

用法：
  python scripts/build_dict.py
"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / 'build'
EXAMPLES = ROOT / 'examples'

TITLE = '会员空间平台 · 供需条目对象字段字典（S1-DD-014）'

COLUMNS = [
    '字段名', '中文名', '类型', '必填', '默认值', '取值范围/枚举',
    '说明', '示例值', '来源', '是否可编辑', '备注',
]
TRANSITION_COLUMNS = [
    '当前状态', '触发动作', '操作者角色', '目标状态',
    '前置条件', '副作用', '可回退', '备注',
]
ENUM_COLUMNS = ['枚举组', '枚举键', '中文标签', '适用字段', '说明']

STATUS_CODES = ['draft', 'pending_review', 'published', 'matching', 'closed', 'deal_done']
STATUS_LABELS = {
    'draft': '草稿',
    'pending_review': '待审核',
    'published': '已发布',
    'matching': '对接中',
    'closed': '已关闭',
    'deal_done': '已成交',
}

FIELDS = [
    ('id', '条目 ID', 'string(26)', '是', '系统生成',
     '26 位 ULID（Crockford Base32）',
     '供需条目的主键，创建时分配，编辑与流转都不改变。',
     '01J9Z3K7QF8M2V6T0R5Y4N1B3C', '系统生成', '否',
     '对接申请、AI 抽取结果与审计日志都用它关联；对外只读。'),
    ('entry_no', '条目编号', 'string(20)', '是', '系统生成',
     '形如 SD-YYYYMM-NNNNNN，按月递增',
     '面向会员与客服的可读编号，与 id 一一对应。',
     'SD-202612-000123', '系统生成', '否', '客服按编号检索；编号不随编辑变化。'),
    ('entry_type', '条目类型', 'enum', '是', '无',
     'demand=需求；supply=供给',
     '决定条目是「我要找合作」的需求，还是「我能提供」的供给，并决定引用哪一侧的类型标签。',
     'demand', '用户填写', '是',
     '仅草稿或驳回后可改；已发布后改类型须先关闭再新建。'),
    ('title', '标题', 'string(60)', '是', '无',
     '6–60 个字符，不含表情与链接',
     '一句话说明需求或能力，列表页只展示该字段与类型标签。',
     '寻找华东地区精密注塑外协产能', '用户填写', '是',
     '超过 60 字符时前端截断并提示；不允许纯符号。'),
    ('description', '描述', 'text(2000)', '是', '无',
     '50–2000 个字符',
     '规格、数量级、验收要求、交付节奏等正文，是 AI 抽取的唯一文本来源。',
     '三款外壳件需外协注塑，材料 ABS+PC，月需求约 20000 件，需具备 ISO 9001 与模具保养记录。',
     '用户填写', '是',
     '提交时扫描电话、微信号、邮箱等文本并提示删除，命中内容不写入任何字段。'),
    ('demand_type_tag_id', '需求类型（引用标签）', 'string(26)', '条件必填', '无',
     'entry_type=demand 时必填；引用标签字典 category=demand_type',
     '需求所属细分类型，指向标签中心可配置的标签，不在代码里硬编码分类。',
     'tag_demand_oem_parts', 'AI 抽取', '是',
     '标签须为启用状态；标签停用后历史条目不回写，但不可再被新条目引用。'),
    ('supply_type_tag_id', '供给类型（引用标签）', 'string(26)', '条件必填', '无',
     'entry_type=supply 时必填；引用标签字典 category=supply_type',
     '供给能力所属细分类型，与需求类型互斥，两个字段不能同时有值。',
     'tag_supply_precision_mold', 'AI 抽取', '是',
     '与 demand_type_tag_id 互斥，由类型决定哪一侧参与必填校验。'),
    ('industry_code', '所属行业', 'string(8)', '是', '无',
     '引用行业字典的二级代码，如 C29',
     '条目所属行业，用于筛选、推荐与行业榜。',
     'C29', 'AI 抽取', '是',
     '行业字典随平台版本更新；代码失效时提交校验直接拦截。'),
    ('target_market', '目标市场', 'array<enum>', '是', '["cn_mainland"]',
     '1–3 项：cn_mainland / hk_mo_tw / asia_pacific / europe / north_america / middle_east / global',
     '期望合作方所在或业务覆盖的市场，多选。',
     '["cn_mainland"]', 'AI 抽取', '是',
     '选 global 时其余项被忽略；用于跨市场推荐过滤。'),
    ('cooperation_mode', '合作方式', 'array<enum>', '是', '无',
     '1–3 项：purchase / agency / joint_dev / oem / license / service / channel',
     '期望的合作形式，与需求或供给类型不冲突即可。',
     '["oem", "joint_dev"]', 'AI 抽取', '是',
     '多选；对接筛选按交集匹配，不要求完全一致。'),
    ('budget_tier', '预算分档', 'enum', '是', '无',
     'tier_s / tier_m / tier_l / tier_x，只存档位编码，不含数值',
     '合作投入的量级档位，只记录档位编码；档位语义由运营在后台配置，条目表与接口都不承载具体数额。',
     'tier_m', 'AI 抽取', '是',
     '描述里出现具体数额时提交校验提示删除；统计、筛选与排序只按档位聚合。'),
    ('window_start_date', '时间窗口开始', 'date', '是', '无',
     '不早于提交当日；YYYY-MM-DD',
     '期望开始合作或交付的最早日期。',
     '2026-12-15', 'AI 抽取', '是', '与结束日期成对出现，单边有值时不允许提交。'),
    ('window_end_date', '时间窗口结束', 'date', '是', '无',
     '晚于开始日期，跨度不超过 365 天',
     '期望完成或最晚可接受的日期。',
     '2027-03-31', 'AI 抽取', '是', '到期只影响推荐排序，不自动关闭条目。'),
    ('visibility_scope', '可见范围', 'enum', '是', 'all_members',
     'all_members=全体会员；level_restricted=指定等级；staff_only=仅员工',
     '条目对谁可见。仅员工用于运营代拟与审核中的条目。',
     'level_restricted', '用户填写', '是',
     '改为 staff_only 时条目立即退出会员列表，但保留原可见配置以便恢复。'),
    ('visible_level_ids', '可见等级', 'array<string>', '条件必填', '[]',
     'visibility_scope=level_restricted 时必填；引用会员等级字典',
     '限定可见的会员等级集合，等级调整后按新等级实时生效。',
     '["lv2", "lv3"]', '用户填写', '是',
     '最多 5 个等级；为空时该项不可见，需同时改回全体会员。'),
    ('status', '状态', 'enum', '是', 'draft',
     'draft / pending_review / published / matching / closed / deal_done',
     '条目生命周期状态，只能由状态机的流转动作修改，见 §3。',
     'published', '系统生成', '否',
     '直接写库改状态视为缺陷；所有变更经流转动作并留操作日志。'),
    ('valid_days', '有效期天数', 'int', '是', '60',
     '7–180 的整数',
     '发布后自动失效的天数，默认 60 天；续期时从当日重新计算。',
     '60', '用户填写', '是', '修改只影响下一次发布，不回溯已发布的失效时间。'),
    ('expires_at', '失效时间', 'datetime', '是', 'published_at + valid_days 天',
     'ISO 8601；按会员时区当日 23:59:59',
     '过期后停止曝光并转入已关闭状态，是「到期自动关闭」的判据。',
     '2027-02-05T23:59:59+08:00', '系统生成', '否',
     '草稿期为 null；到期前 3 天发一次站内信提醒。'),
    ('published_at', '发布时间', 'datetime', '否', 'null',
     'ISO 8601',
     '最近一次审核通过并对外发布的时刻。',
     '2026-12-08T10:30:00+08:00', '系统生成', '否',
     '重新上架会覆盖为最新一次通过时间，历史见操作日志。'),
    ('closed_at', '关闭时间', 'datetime', '否', 'null',
     'ISO 8601',
     '进入已关闭状态的时刻，成交归档同样写入。',
     'null', '系统生成', '否', '关闭后仍可按 id 读取，用于申诉与报表。'),
    ('deal_at', '成交时间', 'datetime', '否', 'null',
     'ISO 8601',
     '标记成交的时刻，仅已成交状态有值。',
     'null', '系统生成', '否', '成交数与成交周期报表的统计口径。'),
    ('close_reason', '关闭原因', 'enum', '条件必填', 'null',
     'expired / owner_closed / matched_elsewhere / policy_removed / deal_archived / other',
     '关闭原因，状态为已关闭时必填，由流转动作带入。',
     'expired', '系统生成', '否',
     '不允许填写自由文本；other 必须同时补 close_note。'),
    ('close_note', '关闭说明', 'string(200)', '条件必填', 'null',
     '10–200 个字符，close_reason=other 时必填',
     '关闭原因的补充说明，仅本人与运营可见。',
     '已完成对接，需求方改用年度框架协议。', '用户填写', '是',
     '不进入公开详情；申诉时作为凭证。'),
    ('ai_extract', 'AI 抽取结果', 'json', '否', 'null',
     '结构见 §5，保留最近一次抽取',
     '发布时由模型从描述中抽取的候选值、置信度与确认状态，供会员逐字段确认。',
     '见 §5 示例', '系统生成', '否',
     '只作为建议；会员确认后由系统并入对应主字段，抽取结果本身不被覆盖。'),
    ('ai_extract_confirmed_by_member', 'AI 抽取已确认', 'boolean', '是', 'false',
     'true / false',
     '会员是否已逐字段确认 AI 建议，是提交审核的前置条件。',
     'true', '系统生成', '否', '确认后再次编辑描述会重置为 false，需重新确认。'),
    ('ai_extract_confirmed_at', 'AI 抽取确认时间', 'datetime', '否', 'null',
     'ISO 8601',
     '会员完成确认的时刻，与操作日志对应。',
     '2026-12-08T09:52:00+08:00', '系统生成', '否', '用于审计「谁在何时确认了哪些字段」。'),
    ('ai_extract_model', '抽取模型标识', 'string(40)', '否', 'null',
     '形如 ai-extract-2026.11',
     '产出该次建议的模型版本，便于复现与回溯。',
     'ai-extract-2026.11', '系统生成', '否', '模型升级不回溯历史条目。'),
    ('publisher_member_id', '发布人会员 ID', 'string(26)', '是', '当前登录会员',
     '引用会员档案主键',
     '条目归属的会员，创建时从会话写入，之后不可转让。',
     'mbr_7H2K9Q4T', '系统生成', '否',
     '与会员档案一一对应；换绑须走客服工单并留痕。'),
    ('publisher_display_name', '发布人展示名', 'string(40)', '是', '会员档案昵称快照',
     '1–40 个字符',
     '列表与详情展示用的称呼快照，不承载联系方式。',
     '华东智造采购部', '系统生成', '否',
     '仅展示；头像、等级与联系方式实时读会员档案，不冗余到条目。'),
    ('view_count', '浏览次数', 'int', '是', '0', '大于等于 0',
     '详情页去重浏览计数，用于排序与热度。',
     '128', '系统生成', '否', '同一会员 24 小时内只计一次。'),
    ('match_request_count', '对接申请数', 'int', '是', '0', '大于等于 0',
     '收到的对接申请数量，含已撤销申请。',
     '3', '系统生成', '否', '与成交无关；成交只看状态与 deal_at。'),
    ('created_at', '创建时间', 'datetime', '是', '创建时刻', 'ISO 8601',
     '草稿创建时间，不随编辑变化。',
     '2026-12-07T18:20:00+08:00', '系统生成', '否', '用于统计从草稿到发布的时长。'),
    ('updated_at', '更新时间', 'datetime', '是', '创建时刻', 'ISO 8601',
     '最近一次字段或状态变更时间。',
     '2026-12-08T10:30:00+08:00', '系统生成', '否', '每次流转都会刷新，用于增量同步。'),
    ('version', '数据版本', 'int', '是', '1', '大于等于 1',
     '乐观锁版本号，每次写入加一。',
     '2', '系统生成', '否', '并发编辑冲突时接口返回 409，前端提示刷新。'),
    ('is_deleted', '已删除', 'boolean', '是', 'false', 'true / false',
     '软删除标记，仅运营可置位。',
     'false', '系统生成', '否', '软删除 30 天后物理清理；不参与可见性计算。'),
]

TRANSITIONS = [
    ('draft（草稿）', '提交审核', '发布人', 'pending_review（待审核）',
     '必填字段齐全；引用标签与行业代码为启用状态；AI 抽取已由会员确认（ai_extract_confirmed_by_member=true）；有效期 7–180 天；描述中无电话、微信号或邮箱文本',
     '锁定编辑；生成审核任务并通知审核员；记录提交时间与版本快照',
     '是', '审核前可撤回，撤回后回到草稿并解锁编辑，已填内容与 AI 抽取结果保留'),
    ('pending_review（待审核）', '审核通过', '审核员', 'published（已发布）',
     '内容合规且与所选类型、标签一致；描述无联系方式文本；无违规词与站外导流',
     '写入 published_at；按 valid_days 计算 expires_at；按可见范围曝光；站内信通知发布人',
     '是', '审核员可下架并填理由后转已关闭，属发布后的管理动作，不回退到待审核'),
    ('pending_review（待审核）', '驳回', '审核员', 'draft（草稿）',
     '填写驳回理由（10–200 个字符），理由对发布人可见',
     '解锁编辑；站内信通知发布人并附理由；保留上一版快照供对比',
     '否', '驳回不修改 AI 抽取结果；发布人改完可再次提交，审核次数不限'),
    ('published（已发布）', '接受对接申请', '发布人', 'matching（对接中）',
     '条目未过期（当前时间早于 expires_at）；申请人等级在可见范围内；条目可见',
     '冻结关键字段编辑；为双方开通会员档案中的联系方式授权（独立接口并留痕，不写入条目）；通知双方；对接申请计数更新',
     '是', '同一时间只允许一个主要对接对象，其余申请保持待处理；取消对接回到已发布'),
    ('matching（对接中）', '标记成交', '发布人', 'deal_done（已成交）',
     '双方在对接会话中确认成交；条目仍处于对接中且未过期',
     '写入 deal_at；自动关闭其余对接申请；冻结全部编辑；通知申请方；计入会员成交数',
     '否', '误操作走客服工单撤销并留痕；成交条目接口仍可按 id 读取'),
    ('matching（对接中）', '关闭对接', '发布人', 'closed（已关闭）',
     '选择关闭原因 owner_closed、matched_elsewhere 或 other，选 other 须补 close_note',
     '解除字段冻结；撤销联系方式授权；停止曝光；通知对方；close_reason 落库',
     '是', '关闭后对接会话只读、历史消息保留；30 天内可重新上架'),
    ('published（已发布）', '主动关闭', '发布人', 'closed（已关闭）',
     '关闭原因为 owner_closed；运营下架填 policy_removed 并附工单号',
     '停止曝光；撤销待处理申请并通知申请人；写入 closed_at',
     '是', '30 天内可重新上架；违规下架需运营复核后才允许重开'),
    ('published（已发布）', '到期自动关闭', '系统', 'closed（已关闭）',
     '当前时间不早于 expires_at，且状态仍为已发布',
     'close_reason=expired；停止曝光；到期前 3 天已发提醒；写入 closed_at',
     '是', '定时任务每小时扫描一次；续期后回到已发布并重算 expires_at'),
    ('closed（已关闭）', '重新编辑', '发布人', 'draft（草稿）',
     '关闭原因为 owner_closed、expired 或 matched_elsewhere；关闭未满 30 天；无成交记录',
     '清空 close_reason、close_note 与 closed_at；解锁编辑；保留版本历史',
     '否', '重新编辑相当于新一版，需再次审核；超过 30 天只能新建条目'),
    ('closed（已关闭）', '重新上架', '发布人', 'published（已发布）',
     '关闭原因为 expired 或 owner_closed；距上次审核通过不超过 90 天；内容未修改',
     '按当日重算 expires_at；恢复曝光；刷新 published_at',
     '是', '内容有改动必须先走重新编辑与审核；重新上架不重复扣审核工时'),
    ('deal_done（已成交）', '成交归档', '系统', 'closed（已关闭）',
     '成交满 7 天，且双方均无争议工单',
     'close_reason=deal_archived；条目转只读并从列表隐藏（按 id 仍可读）；计入成交报表',
     '否', '归档不可逆；需要重开须与客服确认并新建条目'),
]

ENUMS = [
    ('entry_type', 'demand', '需求', 'entry_type', '会员要找合作方、采购或外包的事项'),
    ('entry_type', 'supply', '供给', 'entry_type', '会员可提供的产能、服务或技术'),
    ('status', 'draft', '草稿', 'status', '仅发布人可见，可自由编辑，不参与曝光'),
    ('status', 'pending_review', '待审核', 'status', '已提交、等待审核员处理，编辑被锁定'),
    ('status', 'published', '已发布', 'status', '对外可见并可接收对接申请'),
    ('status', 'matching', '对接中', 'status', '已接受对接申请，关键字段冻结'),
    ('status', 'closed', '已关闭', 'status', '停止曝光；到期、主动关闭、对接关闭与成交归档都落到这里'),
    ('status', 'deal_done', '已成交', 'status', '双方确认成交，全部编辑冻结，只读'),
    ('visibility_scope', 'all_members', '全体会员', 'visibility_scope', '登录会员均可见'),
    ('visibility_scope', 'level_restricted', '指定等级', 'visibility_scope', '仅指定会员等级可见，需配 visible_level_ids'),
    ('visibility_scope', 'staff_only', '仅员工', 'visibility_scope', '仅平台运营可见，用于代拟与审核'),
    ('target_market', 'cn_mainland', '中国大陆', 'target_market', '默认市场'),
    ('target_market', 'hk_mo_tw', '港澳台', 'target_market', '单列，不与大陆合并'),
    ('target_market', 'asia_pacific', '亚太其他地区', 'target_market', '日韩、东南亚与大洋洲'),
    ('target_market', 'europe', '欧洲', 'target_market', '含欧盟与非欧盟国家'),
    ('target_market', 'north_america', '北美', 'target_market', '美国与加拿大'),
    ('target_market', 'middle_east', '中东', 'target_market', '海湾国家为主'),
    ('target_market', 'global', '全球', 'target_market', '不限市场，选中后其余项失效'),
    ('cooperation_mode', 'purchase', '采购供货', 'cooperation_mode', '一次性或框架采购'),
    ('cooperation_mode', 'agency', '代理经销', 'cooperation_mode', '区域或渠道代理'),
    ('cooperation_mode', 'joint_dev', '联合研发', 'cooperation_mode', '共同投入研发并共享成果'),
    ('cooperation_mode', 'oem', '代工生产', 'cooperation_mode', '来图来样代工'),
    ('cooperation_mode', 'license', '技术授权', 'cooperation_mode', '专利、配方或软件授权'),
    ('cooperation_mode', 'service', '服务外包', 'cooperation_mode', '按项目或人力外包'),
    ('cooperation_mode', 'channel', '渠道合作', 'cooperation_mode', '流量、门店或平台互推'),
    ('budget_tier', 'tier_s', '轻量档', 'budget_tier', '试单或单点验证，档位语义由运营在后台配置'),
    ('budget_tier', 'tier_m', '标准档', 'budget_tier', '常规项目，条目默认推荐档位'),
    ('budget_tier', 'tier_l', '重点档', 'budget_tier', '跨部门或较长周期的合作'),
    ('budget_tier', 'tier_x', '战略档', 'budget_tier', '年度框架或深度绑定合作'),
    ('close_reason', 'expired', '到期失效', 'close_reason', '超过 expires_at 自动关闭'),
    ('close_reason', 'owner_closed', '发布人关闭', 'close_reason', '发布人主动停止招募或对接'),
    ('close_reason', 'matched_elsewhere', '已与他方合作', 'close_reason', '同类需求已在别处落地'),
    ('close_reason', 'policy_removed', '违规下架', 'close_reason', '运营依规下架，需留工单号'),
    ('close_reason', 'deal_archived', '成交归档', 'close_reason', '成交满 7 天后系统归档'),
    ('close_reason', 'other', '其他', 'close_reason', '必须补 close_note 说明'),
]

AI_EXTRACT_SAMPLE = {
    'extractor_version': 'ai-extract-2026.11',
    'extracted_at': '2026-12-07T10:12:00Z',
    'fields': {
        'entry_type': {'value': 'demand', 'confidence': 0.93},
        'demand_type_tag_id': {'value': 'tag_demand_oem_parts', 'confidence': 0.81},
        'industry_code': {'value': 'C29', 'confidence': 0.88},
        'target_market': {'value': ['cn_mainland'], 'confidence': 0.90},
        'cooperation_mode': {'value': ['oem', 'joint_dev'], 'confidence': 0.76},
        'budget_tier': {'value': 'tier_m', 'confidence': 0.64},
        'window_start_date': {'value': '2026-12-15', 'confidence': 0.70},
        'window_end_date': {'value': '2027-03-31', 'confidence': 0.70},
    },
    'confirmed_by_member': True,
    'confirmed_at': '2026-12-08T01:52:00Z',
    'confirmed_fields': [
        'entry_type', 'demand_type_tag_id', 'industry_code',
        'target_market', 'budget_tier',
    ],
}

ENTRY_PAYLOAD_SAMPLE = {
    'id': '01J9Z3K7QF8M2V6T0R5Y4N1B3C',
    'entry_no': 'SD-202612-000123',
    'entry_type': 'demand',
    'title': '寻找华东地区精密注塑外协产能',
    'description': '三款外壳件需外协注塑，材料 ABS+PC，月需求约 20000 件，需具备 ISO 9001 与模具保养记录。',
    'demand_type_tag_id': 'tag_demand_oem_parts',
    'supply_type_tag_id': None,
    'industry_code': 'C29',
    'target_market': ['cn_mainland'],
    'cooperation_mode': ['oem', 'joint_dev'],
    'budget_tier': 'tier_m',
    'window_start_date': '2026-12-15',
    'window_end_date': '2027-03-31',
    'visibility_scope': 'level_restricted',
    'visible_level_ids': ['lv2', 'lv3'],
    'status': 'published',
    'valid_days': 60,
    'expires_at': '2027-02-05T23:59:59+08:00',
    'published_at': '2026-12-08T10:30:00+08:00',
    'closed_at': None,
    'deal_at': None,
    'close_reason': None,
    'close_note': None,
    'ai_extract': AI_EXTRACT_SAMPLE,
    'ai_extract_confirmed_by_member': True,
    'ai_extract_confirmed_at': '2026-12-08T09:52:00+08:00',
    'ai_extract_model': 'ai-extract-2026.11',
    'publisher_member_id': 'mbr_7H2K9Q4T',
    'publisher_display_name': '华东智造采购部',
    'view_count': 128,
    'match_request_count': 3,
    'created_at': '2026-12-07T18:20:00+08:00',
    'updated_at': '2026-12-08T10:30:00+08:00',
    'version': 2,
    'is_deleted': False,
}

FORBIDDEN_CONTACT_FIELDS = [
    'contact_name', 'contact_phone', 'contact_wechat', 'contact_email',
    'contact_address', 'telephone', 'mobile', 'wechat', 'email', 'contact_qq',
]


def md_table(headers, rows):
    out = ['| ' + ' | '.join(headers) + ' |', '| ' + ' | '.join(['---'] * len(headers)) + ' |']
    for row in rows:
        out.append('| ' + ' | '.join(str(cell) for cell in row) + ' |')
    return '\n'.join(out)


def field_names():
    return [row[0] for row in FIELDS]


def source_counts():
    counts = {}
    for row in FIELDS:
        counts[row[8]] = counts.get(row[8], 0) + 1
    return counts


def render_markdown():
    counts = source_counts()
    editable = sum(1 for row in FIELDS if row[9] == '是')
    locked = len(FIELDS) - editable
    parts = []
    add = parts.append
    add('# ' + TITLE)
    add('')
    add('> 对象：`supply_demand_entry`（会员发布的一条需求或一条能力供给）　版本：v1.0　更新：2026-12-07')
    add('> 生成：`python scripts/build_dict.py`　自检：`python scripts/verify_dict.py`（末行 `DICT_CHECK_OK`）')
    add('')
    add('## 1. 适用范围与阅读约定')
    add('')
    add('本字典是「供需条目」对象的产品、研发、测试与运营共同口径，覆盖从会员起草、平台审核、对外发布、对接、成交到关闭的全过程。字段名一律 snake_case，下表 11 列与 `build/dict.xlsx` 的「字段字典」工作表逐行一致；状态流转与枚举分别落在「状态流转」「枚举」工作表。')
    add('')
    add('- 一条记录 = 会员发布的一条需求或一条供给；`entry_type` 决定走需求侧还是供给侧的引用标签。')
    add('- 生命周期为草稿 → 待审核 → 已发布 → 对接中 → 已成交 / 已关闭，共 6 个状态，流转条件见 §3。')
    add('- 时间统一按 UTC 存储、按会员时区展示；日期字段 `YYYY-MM-DD`，时间字段 ISO 8601 带时区。')
    add('- 引用型字段（需求/供给类型、行业、会员等级）只存被引用对象的 id 或代码，不冗余名称。')
    add('')
    add('字段共 %d 个：用户填写 %d 个、AI 抽取 %d 个（会员确认后以会员选择为准）、系统生成 %d 个；其中可编辑 %d 个、只读 %d 个。' % (
        len(FIELDS), counts.get('用户填写', 0), counts.get('AI 抽取', 0),
        counts.get('系统生成', 0), editable, locked))
    add('')
    add('## 2. 字段总览')
    add('')
    add('「必填」取值：`是` / `否` / `条件必填（条件见说明）`；「来源」取值：`用户填写` / `AI 抽取` / `系统生成`。')
    add('')
    add(md_table(COLUMNS, FIELDS))
    add('')
    add('### 2.1 字段约定')
    add('')
    add('- 主键与编号（`id`、`entry_no`）由系统分配，任何编辑入口都不接收这两个字段。')
    add('- 引用标签只存 id；标签停用不影响历史条目展示，只是不能再被新条目选择。')
    add('- 状态字段只读，唯一修改途径是 §3 的流转动作；直接 Update 状态属于缺陷。')
    add('- 预算只记档位：合作投入只存 `budget_tier` 档位编码，不记具体金额（见 AC2 与 §6.2）。')
    add('')
    add('## 3. 状态流转表')
    add('')
    add('6 个状态、%d 条流转。每条流转都写明操作者、前置条件、副作用与可否回退；前置条件不满足时接口返回 409 并给出缺失项。' % len(TRANSITIONS))
    add('')
    add(md_table(TRANSITION_COLUMNS, TRANSITIONS))
    add('')
    add('### 3.1 状态机不变量')
    add('')
    add('- 状态只减不增：任意时刻 `status` 必为 §4 中 6 个枚举之一，不存在第七种中间态。')
    add('- 已发布必须有 `published_at` 与 `expires_at`；已关闭必须有 `close_reason`；已成交必须有 `deal_at`。')
    add('- 待审核、已发布、对接中、已成交四个状态禁止直接改业务字段（标题、描述、类型、行业、市场、合作方式、档位、时间窗口），只能走回退或关闭。')
    add('- 成交只能从对接中进入，不允许从已发布直接标记成交，保证每一笔成交都有对接记录。')
    add('')
    add('## 4. 枚举字典')
    add('')
    add(md_table(ENUM_COLUMNS, ENUMS))
    add('')
    add('枚举在数据库中按字符串存储，禁止使用序号；新增枚举值属于兼容变更，删除或改键属于破坏性变更。')
    add('')
    add('## 5. AI 抽取结果（`ai_extract`）')
    add('')
    add('### 5.1 规则')
    add('')
    add('1. AI 只从 `description` 抽取候选值，产出 `value` 与 `confidence`，不直接写主字段，也不改变条目状态。')
    add('2. 会员在发布页逐字段确认；确认动作写入 `confirmed_fields` 与 `ai_extract_confirmed_at`，并把 `confirmed_by_member` 置为 true。')
    add('3. 未确认不得提交审核（§3 的第一条流转把它写成前置条件）；再次编辑描述会把 `confirmed_by_member` 重置为 false。')
    add('4. AI 不抽取、不推断任何联系方式；描述里出现电话、微信号或邮箱时只做提交校验提示，不进入 `ai_extract`。')
    add('5. 抽取结果保留 90 天用于回溯，超期清理；条目主字段不受影响。')
    add('')
    add('### 5.2 结构（JSON Schema 摘要）')
    add('')
    add('```json')
    add(json.dumps({
        'type': 'object',
        'required': ['extractor_version', 'extracted_at', 'fields', 'confirmed_by_member'],
        'properties': {
            'extractor_version': {'type': 'string', 'maxLength': 40},
            'extracted_at': {'type': 'string', 'format': 'date-time'},
            'fields': {
                'type': 'object',
                'additionalProperties': {
                    'type': 'object',
                    'required': ['value', 'confidence'],
                    'properties': {
                        'value': {'description': '与主字段同类型的候选值'},
                        'confidence': {'type': 'number', 'minimum': 0, 'maximum': 1},
                    },
                },
            },
            'confirmed_by_member': {'type': 'boolean'},
            'confirmed_at': {'type': ['string', 'null'], 'format': 'date-time'},
            'confirmed_fields': {'type': 'array', 'items': {'type': 'string'}},
        },
    }, ensure_ascii=False, indent=2))
    add('```')
    add('')
    add('### 5.3 示例（`examples/ai-extract.sample.json` 同内容）')
    add('')
    add('```json')
    add(json.dumps(AI_EXTRACT_SAMPLE, ensure_ascii=False, indent=2))
    add('```')
    add('')
    add('`confirmed_by_member` 是会员确认标志：false 表示建议尚未被采纳，true 表示已逐字段确认并合并到主字段，此时 `confirmed_fields` 列出被确认的字段名。')
    add('')
    add('## 6. 有效期、可见范围与档位')
    add('')
    add('### 6.1 有效期默认 60 天')
    add('')
    add('- `valid_days` 默认 60 天，可调范围 7–180 天；审核通过时按 `published_at + valid_days` 计算 `expires_at`，按会员时区当日 23:59:59 失效。')
    add('- 到期前 3 天发站内信提醒；到期后由定时任务执行「到期自动关闭」，`close_reason=expired`。')
    add('- 续期（重新上架）从当日重算，不累加剩余天数；修改 `valid_days` 只影响下一次发布。')
    add('')
    add('### 6.2 档位只存档位')
    add('')
    add('`budget_tier` 只有 4 个编码（tier_s / tier_m / tier_l / tier_x）。预算只记分档，不记具体金额：条目表、条目接口与报表都不存在承载具体数额的字段，档位到内部区间的映射由运营在后台配置，不进入本对象。描述文本里出现具体数额时，提交校验提示删除，不写入任何字段。')
    add('')
    add('### 6.3 可见范围')
    add('')
    add('- `all_members`：登录会员均可见；`level_restricted`：仅 `visible_level_ids` 中的等级可见；`staff_only`：仅平台运营可见，用于代拟与审核。')
    add('- 可见范围在列表、详情、搜索与推荐四处一致生效；越权访问返回 404，不暴露条目是否存在。')
    add('- 可见范围不影响发布人本人与审核员的查看权限。')
    add('')
    add('## 7. 联系方式边界（AC3）')
    add('')
    add('### 7.1 规则')
    add('')
    add('- 条目对象只描述「要什么 / 有什么」，不承载任何联系方式：电话（telephone / mobile）、微信号（wechat）、邮箱（email）、即时通讯号都不落在条目表，也不出现在条目接口的任何响应里。')
    add('- 联系方式只存在于会员档案（`member_profile`），由会员在档案里维护并单独授权可见；条目只引用 `publisher_member_id`。')
    add('- 对接联系走「对接申请」：双方在条目内确认对接后，由会员档案服务按申请单号单独授权，带有效期与访问留痕；条目接口始终不返回联系方式。')
    add('- 描述文本若包含电话、微信号或邮箱，提交时提示删除；审核环节二次扫描，命中即驳回。')
    add('')
    add('### 7.2 字段级反例（以下字段不该出现在条目表与条目接口）')
    add('')
    add('| 不该出现的字段 | 为什么 | 正确归属 |')
    add('| --- | --- | --- |')
    add('| `contact_name` | 联系人姓名属于个人身份信息，条目面向全体会员可见 | 会员档案的对接联系人 |')
    add('| `contact_phone` | 电话一旦写入条目即随列表与搜索外泄，无法按对接关系收回 | 会员档案，授权后按次展示 |')
    add('| `contact_wechat` | 微信号可被批量抓取，导致站外导流与骚扰 | 会员档案，对接确认后授权 |')
    add('| `contact_email` | 邮箱可被爬取用于群发，且无法审计谁看过 | 会员档案，对接确认后授权 |')
    add('| `contact_address` | 详细地址属敏感信息，仅在成交后按合同流程提供 | 会员档案 / 合同模块 |')
    add('| `contact_qq` | 即时通讯号与微信同理，绕过平台留痕 | 会员档案 |')
    add('| `telephone` | 同 `contact_phone`，换个名字仍然违规 | 会员档案 |')
    add('| `mobile` | 手机号属个人敏感信息 | 会员档案 |')
    add('| `wechat` | 站外联系方式，条目内一律不存 | 会员档案 |')
    add('| `email` | 同上，条目接口不返回 | 会员档案 |')
    add('')
    add('判定口径：字段名命中 `contact_`、`telephone`、`mobile`、`wechat`、`email`、`phone` 任一即视为越界；描述与分析文本中出现同类内容走提交校验与审核拦截，不落库。')
    add('')
    add('### 7.3 条目接口字段白名单')
    add('')
    add('条目接口（列表、详情、搜索、推荐）只返回下列字段，白名单之外一律不返回；新增字段必须先改本字典与白名单。')
    add('')
    add('<!-- api-whitelist:begin -->')
    add('```text')
    for name in field_names():
        add(name)
    add('```')
    add('<!-- api-whitelist:end -->')
    add('')
    add('`examples/entry-payload.sample.json` 是按白名单构造的返回样例，键集合与上面完全一致，可直接用于契约测试。')
    add('')
    add('## 8. 自检与复现')
    add('')
    add('```bash')
    add('python scripts/build_dict.py      # 生成 dict.md、build/dict.xlsx 与 examples/*.json')
    add('python scripts/verify_dict.py     # 59 项断言，末行 DICT_CHECK_OK')
    add('```')
    add('')
    add('`verify_dict.py` 断言：xlsx 三个工作表与表头齐全；Markdown 与 xlsx 的字段逐行一致；状态恰为 6 个且每个状态都在流转表中出现；流转不少于 8 条且覆盖指定路径；字段名与说明中不存在任何预算数额字段；档位枚举只有 4 个编码且不含数字；联系方式边界小节存在且字段表中 0 个联系方式字段；白名单与返回样例键集合一致；有效期默认 60 天；Markdown 可由生成脚本逐字复现。')
    add('')
    add('## 9. 变更记录')
    add('')
    add('| 版本 | 日期 | 变更 |')
    add('| --- | --- | --- |')
    add('| v1.0 | 2026-12-07 | 首版：35 个字段、6 状态 11 条流转、7 组枚举、AI 抽取 schema 与联系方式边界 |')
    add('')
    return '\n'.join(parts)


def write_xlsx(path):
    wb = Workbook()
    header_font = Font(name='Microsoft YaHei', size=10, bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='1F4E78')
    body_font = Font(name='Microsoft YaHei', size=10)
    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    body_align = Alignment(horizontal='left', vertical='top', wrap_text=True)

    def fill_sheet(ws, headers, rows, widths):
        ws.append(headers)
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = border
        for row in rows:
            ws.append(list(row))
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
            for cell in row:
                cell.font = body_font
                cell.alignment = body_align
                cell.border = border
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = 'A1:%s%d' % (get_column_letter(len(headers)), ws.max_row)
        ws.row_dimensions[1].height = 28

    ws1 = wb.active
    ws1.title = '字段字典'
    fill_sheet(ws1, COLUMNS, FIELDS, [20, 16, 12, 9, 18, 40, 48, 30, 10, 9, 40])

    ws2 = wb.create_sheet('状态流转')
    fill_sheet(ws2, TRANSITION_COLUMNS, TRANSITIONS, [16, 14, 10, 16, 46, 46, 7, 40])

    ws3 = wb.create_sheet('枚举')
    fill_sheet(ws3, ENUM_COLUMNS, ENUMS, [18, 18, 14, 18, 56])

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main():
    BUILD.mkdir(parents=True, exist_ok=True)
    EXAMPLES.mkdir(parents=True, exist_ok=True)
    md_path = ROOT / 'dict.md'
    xlsx_path = BUILD / 'dict.xlsx'
    md_path.write_text(render_markdown(), encoding='utf-8')
    write_xlsx(xlsx_path)
    (EXAMPLES / 'ai-extract.sample.json').write_text(
        json.dumps(AI_EXTRACT_SAMPLE, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    (EXAMPLES / 'entry-payload.sample.json').write_text(
        json.dumps(ENTRY_PAYLOAD_SAMPLE, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    counts = source_counts()
    print('fields=%d transitions=%d enums=%d' % (len(FIELDS), len(TRANSITIONS), len(ENUMS)))
    print('sources: ' + ', '.join('%s=%d' % (k, v) for k, v in counts.items()))
    print('wrote ' + str(md_path))
    print('wrote ' + str(xlsx_path))
    print('wrote ' + str(EXAMPLES / 'ai-extract.sample.json'))
    print('wrote ' + str(EXAMPLES / 'entry-payload.sample.json'))


if __name__ == '__main__':
    main()
