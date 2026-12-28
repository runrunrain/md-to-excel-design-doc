"""Reference-owned sheet boundaries for explicitly requested design profiles.

This validates tab membership, not semantic content. Content reorganization and
discard decisions remain the author's job; see ../../gameplay-design-writing/references/document-structure.md.
"""

PROFILES = {
    'designer-200': {
        'required': ['日志', '①设计概要', '②数据设计', '③配置表设计（回填）',
                     '④编辑功能设计', '⑤GM指令&日志需求'],
        'optional': ['草稿资料', '草稿资料2'],
    },
    'designer-300': {
        'required': ['日志', '文档验收check list', '①idea-点子&印象',
                     '②Concept-概念（文本&关键字设定）',
                     '③-2Framework（主流程）',
                     '④Detail-1细节设计（数值、表现、交互）', '⑤Detail-4配置',
                     '⑥Detail-3文本&包装汇总', '⑧资产需求模板', '⑨运营I 数据需求'],
        'optional': ['★过程&辅助・・・', '◯策划自审问答', '配表指南'],
    },
}


def validate_profile(spec):
    profile = spec.get('structure_profile')
    if not profile:
        return []
    if profile not in PROFILES:
        return [f'未知标准框架：{profile}']
    config = PROFILES[profile]
    sheets = spec.get('sheets', [])
    names = [s.get('name') for s in sheets]
    errors = []
    duplicates = sorted({n for n in names if names.count(n) > 1})
    if duplicates:
        errors.append('重复标准子表：' + '、'.join(duplicates))
    allowed = set(config['required'] + config['optional'])
    extra = [s.get('name') for s in sheets
             if s.get('name') not in allowed and s.get('layout') != 'config-table']
    missing = [n for n in config['required'] if n not in names]
    if extra:
        errors.append('框架外子表：' + '、'.join(extra) + '；先重组到既有职责，无法归位的冗余应删除，不能新增支持页兜底')
    if missing:
        errors.append('缺少标准子表：' + '、'.join(missing))
    if spec.get('toc', False):
        errors.append('标准框架不包含独立目录页；设置 toc=false，在既有表内提供必要导航')
    return errors
