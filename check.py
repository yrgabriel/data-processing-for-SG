import os
import sys 
import time
import pandas as pd
import re
import numpy as np
import sys
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


daily_data = pd.read_excel('站班会列表数据.xlsx')
table      = pd.read_excel('输变电工程作业层班组分级动态管理台账（2025年8月份）.xlsx', header=1)
score      = pd.read_excel('输变电工程施工作业层班组骨干考试成绩合并(总)2025.8.25-8.31.xls',header=1)

selected_projects = []

print("实际的列名：")
print(daily_data.columns.tolist())

NAME_COL = '姓名'
PASS_COL = '合格'
ROLE_COL = '工种'


def norm_pass(x):
    if x is None:
        return None
    s = str(x).strip()
    yes_set = {"合格", "优秀"}
    no_set  = {"不合格"}
    if s in yes_set:
        return True
    if s in no_set:
        return False
    return None

RESP_RE = re.compile(r'负责人[\s）)]*$', re.U)
TECH_RE   = re.compile(r'技术员[\s）)]*$', re.U)
SAFETY_RE = re.compile(r'安全员[\s）)]*$', re.U)

def role_match_tail(role_text: str, which: str) -> bool:
    if not role_text:
        return False
    s = str(role_text).strip()
    if which == '负责人':
        return bool(RESP_RE.search(s))
    if which == '技术员':
        return bool(TECH_RE.search(s))
    if which == '安全员':
        return bool(SAFETY_RE.search(s))
    return False

def has_pass_on_role(name: str, tail: str):

    records = person_roles.get(name, [])
    found = False
    for role, ps in records:
        if role_match_tail(role, tail):
            found = True
            if ps is True:
                return True
    if found:
        return False
    return None


def has_pass_on_any_role(name: str, tails: list[str]):
    records = person_roles.get(name, [])
    found = False
    for role, ps in records:
        for tail in tails:
            if role_match_tail(role, tail):
                found = True
                if ps is True:
                    return True
    if found:
        return False
    return None



person_roles = {}


for _, row in score.iterrows():
    nm   = str(row.get(NAME_COL)).strip()
    role = str(row.get(ROLE_COL)).strip()
    ps   = norm_pass(row.get(PASS_COL))
    person_roles.setdefault(nm, []).append((role, ps))




leader_col  = '班组负责人'
project_col = '单项名称'

tech_col    = '班组技术员' 
safe_col    = '班组安全员'

for _, row in daily_data.iterrows():
    project_name = str(row.get(project_col, '')).strip()

    # 1) 班组负责人：必须“负责人岗位合格”
    leader = str(row.get(leader_col, '')).strip()
    if leader:
        ok = has_pass_on_role(leader, '负责人')   # 负责人仍然只认负责人岗位
        if ok is True:
            pass
        elif ok is False:
            selected_projects.append({'单项名称': project_name, '人员角色': '班组负责人', '姓名': leader, '判定': '未通过负责人要求'})
        else:  # None
            selected_projects.append({'单项名称': project_name, '人员角色': '班组负责人', '姓名': leader, '判定': '未找到负责人岗位成绩'})

    # 2) 班组技术员：技术员合格 或 负责人合格 任一满足即可
    if tech_col:
        tech_name = str(row.get(tech_col, '')).strip()
        if tech_name:
            ok = has_pass_on_any_role(tech_name, ['技术员', '负责人'])
            if ok is True:
                pass
            elif ok is False:
                selected_projects.append({'单项名称': project_name, '人员角色': '班组技术员', '姓名': tech_name, '判定': '技术员/负责人均不合格'})
            else:
                selected_projects.append({'单项名称': project_name, '人员角色': '班组技术员', '姓名': tech_name, '判定': '未找到技术员或负责人岗位成绩'})

    # 3) 班组安全员：安全员合格 或 负责人合格 任一满足即可
    if safe_col:
        safety_name = str(row.get(safe_col, '')).strip()
        if safety_name:
            ok = has_pass_on_any_role(safety_name, ['安全员', '负责人'])
            if ok is True:
                pass
            elif ok is False:
                selected_projects.append({'单项名称': project_name, '人员角色': '班组安全员', '姓名': safety_name, '判定': '安全员/负责人均不合格'})
            else:
                selected_projects.append({'单项名称': project_name, '人员角色': '班组安全员', '姓名': safety_name, '判定': '未找到安全员或负责人岗位成绩'})


# 输出：只保留未满足要求的记录
results = pd.DataFrame(selected_projects)
results.to_excel('selected_projects.xlsx', index=False)
print("Selected projects saved to 'selected_projects.xlsx'")



'''unpass_projects = []
for index, row in daily_data.iterrows():
    master = str(row['班组负责人']).strip()
    project_name = str(row['单项名称']).strip()
    tech = str(row['技术员']).strip()
    safety_officer = str(row['安全员']).strip()

    if master.startswith('李'):
        unpass_projects.append({'单项名称': project_name, '班组负责人': master})

results = pd.DataFrame(unpass_projects)
results.to_excel('selected_projects.xlsx', index=False)
print("Selected projects saved to 'selected_projects.xlsx'")'''




# ====== 从 daily_data 取负责人，到 table 匹配所有角色和工程名称 ======

def find_col(df, keywords):
    for c in df.columns:
        sc = str(c).strip()
        if all(k in sc for k in keywords):
            return c
    return None

# 1) 定位台账的列
name_col_tbl = '姓名' if '姓名' in table.columns else find_col(table, ['姓','名'])
role_col_tbl = '人员岗位（1个班组只能有一个班组负责人）'
if role_col_tbl not in table.columns:
    role_col_tbl = find_col(table, ['人员岗位'])
proj_col_tbl = find_col(table, ['工程名称'])  # 自动寻找工程/单项名称列

if not name_col_tbl or not role_col_tbl or not proj_col_tbl:
    raise ValueError(f"台账中缺少必要列。实际列：{table.columns.tolist()}")

# 2) 清洗台账
table_clean = table[[name_col_tbl, role_col_tbl, proj_col_tbl]].copy()
table_clean = table_clean.rename(columns={
    name_col_tbl: '姓名',
    role_col_tbl: '人员岗位',
    proj_col_tbl: '工程名称'
})
table_clean['姓名'] = table_clean['姓名'].astype(str).str.strip()
table_clean['人员岗位'] = table_clean['人员岗位'].astype(str).str.strip()
table_clean['工程名称'] = table_clean['工程名称'].astype(str).str.strip()
table_clean = table_clean[table_clean['姓名']!='']

# 3) 取 daily_data 的负责人名单
leader_col = '班组负责人' if '班组负责人' in daily_data.columns else find_col(daily_data, ['班组','负责人'])
leaders_raw = daily_data[leader_col].astype(str).fillna('').str.strip()
split_pat = r'[、，,\s;/]+'
leaders = (leaders_raw[leaders_raw!='']
           .str.split(split_pat)
           .explode()
           .str.strip())
leaders = leaders[leaders!=''].drop_duplicates().to_frame(name='姓名')

# 4) 匹配，保留所有角色和工程名称
leader_roles = leaders.merge(table_clean, on='姓名', how='left')

# 5) 导出
out_cols = ['姓名','人员岗位','工程名称']
leader_roles[out_cols].to_excel('负责人角色工程映射.xlsx', index=False)
print("已生成：负责人角色工程映射.xlsx")










