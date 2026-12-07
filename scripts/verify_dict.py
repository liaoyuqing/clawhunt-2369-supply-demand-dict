#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""供需条目字段字典自检（S1-DD-014 / pid 2369）。

断言 xlsx 与 Markdown 两种格式内容一致、状态机覆盖完整、表中不存在任何数额字段、
联系方式边界齐全，并把过程写入 docs/checks/verify_dict.log。

用法：python scripts/verify_dict.py
通过时末行输出 DICT_CHECK_OK（退出码 0），否则 DICT_CHECK_FAILED（退出码 1）。
"""

from __future__ import annotations

import json
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / 'build'
EXAMPLES = ROOT / 'examples'
LOG = ROOT / 'docs' / 'checks' / 'verify_dict.log'

sys.path.insert(0, str(ROOT / 'scripts'))
import build_dict  # noqa: E402  生成器的数据结构与渲染函数

STATUS_CODES = build_dict.STATUS_CODES
STATUS_LABELS = build_dict.STATUS_LABELS
AMOUNT_PATTERN = re.compile(
    r'(金额|budget_amount|cny_amount|price|amount|cost|fee|currency|¥|￥|人民币|元)',
    re.IGNORECASE,
)
CONTACT_PATTERN = re.compile(r'contact_|telephone|wechat|email|mobile|phone', re.IGNORECASE)
ROLE_CHOICES = {'发布人', '审核员', '系统'}

lines = []
failures = []


def log(text=''):
    lines.append(text)
    print(text)


def check(name, ok, detail=''):
    tag = 'PASS' if ok else 'FAIL'
    line = '[%s] %s' % (tag, name)
    if detail:
        line += ' | ' + str(detail)
    log(line)
    if not ok:
        failures.append(name)
    return ok


def read_md_table(text, first_header):
    src = text.splitlines()
    for index, line in enumerate(src):
        if line.startswith('| ' + first_header + ' |'):
            headers = [cell.strip() for cell in line.strip().strip('|').split('|')]
            rows = []
            cursor = index + 2
            while cursor < len(src) and src[cursor].startswith('|'):
                cells = [cell.strip() for cell in src[cursor].strip().strip('|').split('|')]
                rows.append(tuple(cells))
                cursor += 1
            return headers, rows
    return None, []


def cell_text(value):
    if value is None:
        return ''
    return str(value)


def xlsx_rows(path):
    wb = load_workbook(path)
    sheets = {}
    for name in wb.sheetnames:
        ws = wb[name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(tuple(cell_text(cell) for cell in row))
        sheets[name] = rows
    return sheets


def status_code(cell):
    return cell.split('（')[0].strip()


def main():
    log('verify_dict.py  ' + datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    log('root=' + str(ROOT))
    log('')

    dict_md = ROOT / 'dict.md'
    xlsx_path = BUILD / 'dict.xlsx'
    ai_json = EXAMPLES / 'ai-extract.sample.json'
    payload_json = EXAMPLES / 'entry-payload.sample.json'

    missing = [str(p.relative_to(ROOT)) for p in (dict_md, xlsx_path, ai_json, payload_json) if not p.exists()]
    check('files.exist', not missing, 'missing=' + (', '.join(missing) or 'none'))
    if missing:
        return finish()

    text = dict_md.read_text(encoding='utf-8')
    sheets = xlsx_rows(xlsx_path)
    check('xlsx.sheets', list(sheets.keys()) == ['字段字典', '状态流转', '枚举'],
          'sheets=' + ','.join(sheets.keys()))

    field_headers = list(sheets['字段字典'][0])
    field_rows = list(sheets['字段字典'][1:])
    trans_headers = list(sheets['状态流转'][0])
    trans_rows = list(sheets['状态流转'][1:])
    enum_headers = list(sheets['枚举'][0])
    enum_rows = list(sheets['枚举'][1:])

    check('xlsx.headers.fields', field_headers == build_dict.COLUMNS,
          'cols=%d' % len(field_headers))
    check('xlsx.headers.transitions', trans_headers == build_dict.TRANSITION_COLUMNS,
          'cols=%d' % len(trans_headers))
    check('xlsx.headers.enums', enum_headers == build_dict.ENUM_COLUMNS,
          'cols=%d' % len(enum_headers))

    md_field_headers, md_field_rows = read_md_table(text, '字段名')
    md_trans_headers, md_trans_rows = read_md_table(text, '当前状态')
    md_enum_headers, md_enum_rows = read_md_table(text, '枚举组')

    check('md.headers.fields', md_field_headers == build_dict.COLUMNS,
          'cols=%d' % len(md_field_headers or []))
    check('md.headers.transitions', md_trans_headers == build_dict.TRANSITION_COLUMNS,
          'cols=%d' % len(md_trans_headers or []))
    check('md.headers.enums', md_enum_headers == build_dict.ENUM_COLUMNS,
          'cols=%d' % len(md_enum_headers or []))

    check('fields.xlsx_md_rows_equal', field_rows == md_field_rows,
          'xlsx=%d md=%d' % (len(field_rows), len(md_field_rows)))
    check('fields.unique', len({row[0] for row in field_rows}) == len(field_rows),
          'count=%d' % len(field_rows))
    check('fields.count_ge_20', len(field_rows) >= 20, 'count=%d' % len(field_rows))

    empty_cells = []
    for row in field_rows:
        for index, cell in enumerate(row):
            if not cell:
                empty_cells.append('%s[%d]' % (row[0], index))
    check('fields.cells_non_empty', not empty_cells,
          'empty=' + (','.join(empty_cells[:6]) or 'none'))

    sources = {row[8] for row in field_rows}
    check('fields.sources', sources == {'用户填写', 'AI 抽取', '系统生成'},
          'sources=' + ','.join(sorted(sources)))
    check('fields.editable_flag', all(row[9] in {'是', '否'} for row in field_rows),
          'checked=%d' % len(field_rows))

    # ---- AC1：6 个状态 + 写明流转条件 ----
    status_row = next((row for row in field_rows if row[0] == 'status'), None)
    status_values = [item.strip() for item in status_row[5].split(' / ')] if status_row else []
    check('ac1.status_field_enum', status_values == STATUS_CODES,
          'enum=' + ','.join(status_values))
    check('ac1.status_field_readonly', bool(status_row) and status_row[9] == '否',
          'editable=' + (status_row[9] if status_row else 'n/a'))

    status_enum_rows = [row for row in enum_rows if row[0] == 'status']
    status_enum_keys = [row[1] for row in status_enum_rows]
    check('ac1.status_enum_six', status_enum_keys == STATUS_CODES,
          'keys=' + ','.join(status_enum_keys))
    check('ac1.status_enum_labels',
          all(row[2] == STATUS_LABELS.get(row[1]) for row in status_enum_rows),
          'checked=%d' % len(status_enum_rows))

    check('ac1.transitions_rows_equal', trans_rows == md_trans_rows,
          'xlsx=%d md=%d' % (len(trans_rows), len(md_trans_rows)))
    check('ac1.transitions_ge_8', len(trans_rows) >= 8, 'count=%d' % len(trans_rows))

    current_states = [status_code(row[0]) for row in trans_rows]
    target_states = [status_code(row[3]) for row in trans_rows]
    bad_states = [code for code in current_states + target_states if code not in STATUS_CODES]
    check('ac1.transitions_states_valid', not bad_states,
          'bad=' + (','.join(bad_states) or 'none'))
    check('ac1.transitions_cover_all_sources', set(current_states) == set(STATUS_CODES),
          'covered=' + ','.join(sorted(set(current_states))))
    check('ac1.transitions_cover_all_targets', set(target_states) == set(STATUS_CODES),
          'covered=' + ','.join(sorted(set(target_states))))

    required_edges = [
        ('draft', 'pending_review'),
        ('pending_review', 'published'),
        ('pending_review', 'draft'),
        ('published', 'matching'),
        ('matching', 'deal_done'),
        ('matching', 'closed'),
        ('published', 'closed'),
    ]
    edges = {(status_code(row[0]), status_code(row[3])) for row in trans_rows}
    missing_edges = [pair[0] + '->' + pair[1] for pair in required_edges if pair not in edges]
    check('ac1.transitions_required_edges', not missing_edges,
          'missing=' + (','.join(missing_edges) or 'none'))

    empty_trans = []
    bad_roles = []
    bad_revert = []
    for row in trans_rows:
        for index, cell in enumerate(row):
            if not cell:
                empty_trans.append('%s->%s[%d]' % (status_code(row[0]), status_code(row[3]), index))
        if row[2] not in ROLE_CHOICES:
            bad_roles.append(row[2])
        if not (row[6].startswith('是') or row[6].startswith('否')):
            bad_revert.append(row[6])
    check('ac1.transitions_cells_non_empty', not empty_trans,
          'empty=' + (','.join(empty_trans[:5]) or 'none'))
    check('ac1.transitions_roles', not bad_roles, 'bad=' + (','.join(bad_roles) or 'none'))
    check('ac1.transitions_revert_flag', not bad_revert,
          'bad=' + (','.join(bad_revert) or 'none'))
    check('ac1.transitions_contact_precondition',
          any('联系方式' in row[4] for row in trans_rows),
          'draft->pending_review 与 review 前置条件写明联系方式拦截')
    check('ac1.transitions_contact_side_effect',
          any('联系方式' in row[5] for row in trans_rows),
          'published->matching 副作用写明档案授权')

    # ---- AC2：预算只记分档，表中不存在具体数额字段 ----
    budget_rows = [row for row in field_rows if 'budget' in row[0].lower() or '预算' in row[1]]
    check('ac2.budget_field_single', len(budget_rows) == 1,
          'fields=' + ','.join(row[0] for row in budget_rows))
    budget = budget_rows[0] if budget_rows else ('', '', '', '', '', '', '', '', '', '', '')
    tier_values = re.findall(r'tier_[a-z]+', budget[5])
    check('ac2.budget_type_enum', budget[2] == 'enum', 'type=' + budget[2])
    check('ac2.budget_tiers_four', tier_values == ['tier_s', 'tier_m', 'tier_l', 'tier_x'],
          'tiers=' + ','.join(tier_values))
    tier_enum = [row[1] for row in enum_rows if row[0] == 'budget_tier']
    check('ac2.budget_enum_sheet', tier_enum == ['tier_s', 'tier_m', 'tier_l', 'tier_x'],
          'keys=' + ','.join(tier_enum))
    check('ac2.budget_enum_no_digits',
          all(not re.search(r'\d', row[1] + row[2] + row[4]) for row in enum_rows if row[0] == 'budget_tier'),
          'tier_labels_and_notes_contain_no_number')

    name_hits = [row[0] for row in field_rows if AMOUNT_PATTERN.search(row[0])]
    check('ac2.no_amount_in_field_names', not name_hits,
          'fields=' + (','.join(name_hits) or 'none'))
    cell_hits = []
    for row in field_rows:
        for index in (1, 5, 6, 10):  # 中文名 / 取值范围 / 说明 / 备注
            if AMOUNT_PATTERN.search(row[index]):
                cell_hits.append(row[0] + '[' + str(index) + ']')
    check('ac2.no_amount_in_field_text', not cell_hits,
          'cells=' + (','.join(cell_hits[:6]) or 'none'))

    xlsx_hits = []
    for sheet_name, rows in sheets.items():
        for row in rows:
            for cell in row:
                if AMOUNT_PATTERN.search(cell):
                    xlsx_hits.append(sheet_name + ':' + cell[:24])
    check('ac2.no_amount_in_xlsx', not xlsx_hits,
          'hits=' + (','.join(xlsx_hits[:5]) or 'none'))

    positive_amount_lines = []
    for line in text.splitlines():
        if '金额' in line and not any(word in line for word in ('不', '无', '只')):
            positive_amount_lines.append(line[:40])
    check('ac2.amount_only_in_negative_context', not positive_amount_lines,
          'lines=' + (','.join(positive_amount_lines[:3]) or 'none'))
    check('ac2.md_states_budget_tier_only', '预算只记分档' in text,
          'text=预算只记分档，不记具体金额')

    # ---- AC3：联系方式边界 ----
    contact_fields = [row[0] for row in field_rows if CONTACT_PATTERN.search(row[0])]
    check('ac3.zero_contact_fields', not contact_fields,
          'fields=' + (','.join(contact_fields) or 'none'))
    check('ac3.section_exists',
          '## 7. 联系方式边界' in text and '7.3 条目接口字段白名单' in text,
          'heading=7. 联系方式边界')

    border_start = text.find('## 7. 联系方式边界')
    border_end = text.find('## 8. 自检与复现')
    border = text[border_start:border_end] if 0 <= border_start < border_end else ''
    missing_forbidden = [name for name in build_dict.FORBIDDEN_CONTACT_FIELDS if name not in border]
    listed = len(build_dict.FORBIDDEN_CONTACT_FIELDS) - len(missing_forbidden)
    check('ac3.anti_examples_listed', not missing_forbidden,
          'listed=%d/%d missing=%s' % (listed, len(build_dict.FORBIDDEN_CONTACT_FIELDS),
                                       ','.join(missing_forbidden) or 'none'))
    check('ac3.member_profile_rule',
          all(word in border for word in ('会员档案', 'telephone', 'wechat', 'email', '条目表')),
          'rule=contact_lives_in_member_profile_only')

    whitelist_match = re.search(r'<!-- api-whitelist:begin -->(.*?)<!-- api-whitelist:end -->', text, re.S)
    whitelist = []
    if whitelist_match:
        for line in whitelist_match.group(1).splitlines():
            name = line.strip()
            if name and not name.startswith('```') and not name.startswith('<!--'):
                whitelist.append(name)
    field_name_set = {row[0] for row in field_rows}
    check('ac3.whitelist_present', len(whitelist) == len(field_rows),
          'whitelist=%d fields=%d' % (len(whitelist), len(field_rows)))
    whitelist_diff = sorted(set(whitelist) ^ field_name_set)
    check('ac3.whitelist_matches_fields', not whitelist_diff,
          'diff=' + (','.join(whitelist_diff) or 'none'))

    payload = json.loads(payload_json.read_text(encoding='utf-8'))
    payload_keys = set(payload.keys())
    payload_diff = sorted(payload_keys ^ set(whitelist))
    check('ac3.payload_matches_whitelist', not payload_diff,
          'keys=%d whitelist=%d diff=%s' % (len(payload_keys), len(whitelist),
                                           ','.join(payload_diff) or 'none'))
    payload_contact = [key for key in payload_keys if CONTACT_PATTERN.search(key)]
    check('ac3.payload_no_contact', not payload_contact,
          'keys=' + (','.join(sorted(payload_contact)) or 'none'))
    check('ac3.payload_status_valid', payload.get('status') in STATUS_CODES,
          'status=' + str(payload.get('status')))

    # ---- 有效期默认 60 天 ----
    valid_row = next((row for row in field_rows if row[0] == 'valid_days'), None)
    check('validity.default_60', bool(valid_row) and valid_row[4] == '60',
          'default=' + (valid_row[4] if valid_row else 'n/a'))
    check('validity.range_7_180', bool(valid_row) and '7–180' in valid_row[5],
          'range=' + (valid_row[5] if valid_row else 'n/a'))
    expires_row = next((row for row in field_rows if row[0] == 'expires_at'), None)
    check('validity.expires_derived', bool(expires_row) and 'valid_days' in expires_row[4],
          'default=' + (expires_row[4] if expires_row else 'n/a'))
    check('validity.md_mentions_60', '默认 60 天' in text, 'text=默认 60 天')

    # ---- AI 抽取 JSON ----
    ai = json.loads(ai_json.read_text(encoding='utf-8'))
    ai_fields = ai.get('fields', {})
    check('ai.confirmed_flag', isinstance(ai.get('confirmed_by_member'), bool),
          'confirmed_by_member=' + str(ai.get('confirmed_by_member')))
    ai_diff = sorted(set(ai_fields) - field_name_set)
    check('ai.field_keys_subset', not ai_diff,
          'fields=%d diff=%s' % (len(ai_fields), ','.join(ai_diff) or 'none'))
    conf_ok = all(
        isinstance(entry.get('confidence'), (int, float)) and 0 <= entry['confidence'] <= 1
        for entry in ai_fields.values()
    )
    check('ai.confidence_range', conf_ok, 'checked=%d' % len(ai_fields))
    ai_contact = [key for key in ai_fields if CONTACT_PATTERN.search(key)]
    check('ai.no_contact_keys', not ai_contact,
          'keys=' + (','.join(ai_contact) or 'none'))
    ai_md = json.dumps(ai, ensure_ascii=False, indent=2)
    check('ai.md_example_matches', ai_md in text, 'example=embedded_in_md')
    check('ai.schema_documents_confirmed', 'confirmed_by_member' in text and 'confirmed_fields' in text,
          'schema_keys=confirmed_by_member,confirmed_fields')

    # ---- 可复现：Markdown 可由生成脚本逐字复现 ----
    regenerated = build_dict.render_markdown()
    check('md.reproducible', regenerated == text,
          'chars=%d/%d' % (len(regenerated), len(text)))

    return finish()


def finish():
    log('')
    total = len([line for line in lines if line.startswith('[PASS]') or line.startswith('[FAIL]')])
    log('checks=%d failed=%d' % (total, len(failures)))
    if failures:
        log('DICT_CHECK_FAILED')
        code = 1
    else:
        log('DICT_CHECK_OK')
        code = 0
    LOG.parent.mkdir(parents=True, exist_ok=True)
    LOG.write_text('\n'.join(lines) + '\n', encoding='utf-8')
    return code


if __name__ == '__main__':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    sys.exit(main())
