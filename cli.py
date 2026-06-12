#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""学生考试成绩分析系统 CLI 版本"""
import os, re, json, zipfile, shutil, time, subprocess
from collections import OrderedDict
from pathlib import Path
import openpyxl

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / 'data'
EXAM_CONFIGS_DIR = APP_DIR / 'exam_configs'
MUNICIPAL_CONFIGS_DIR = APP_DIR / 'municipal_configs'
EXPORTS_DIR = APP_DIR / 'exports'
UPLOADS_DIR = APP_DIR / 'uploads'
EXAMS_IMPORT_DIR = APP_DIR / 'exams_import'

DATA_DIR.mkdir(exist_ok=True)
EXAM_CONFIGS_DIR.mkdir(exist_ok=True)
MUNICIPAL_CONFIGS_DIR.mkdir(exist_ok=True)
EXPORTS_DIR.mkdir(exist_ok=True)
UPLOADS_DIR.mkdir(exist_ok=True)
EXAMS_IMPORT_DIR.mkdir(exist_ok=True)

# 普通数据文件
STUDENTS_FILE = DATA_DIR / 'students.json'
EXAMS_FILE = DATA_DIR / 'exams.json'
MODULES_FILE = DATA_DIR / 'exam_modules.json'
EXAM_MATCH_FILE = DATA_DIR / 'exam_match.json'

# 市级数据文件（独立存储）
MUNICIPAL_DIR = DATA_DIR / 'municipal'
MUNICIPAL_STUDENTS_FILE = MUNICIPAL_DIR / 'students.json'
MUNICIPAL_EXAMS_FILE = MUNICIPAL_DIR / 'exams.json'
MUNICIPAL_MODULES_FILE = MUNICIPAL_DIR / 'exam_modules.json'
MUNICIPAL_MATCH_FILE = MUNICIPAL_DIR / 'exam_match.json'

MUNICIPAL_DIR.mkdir(parents=True, exist_ok=True)

# ============================================================
# 知识树配置
# ============================================================
# 注意：
# 1. 知识树可以为空（用于不按章节分类的学科，如英语、语文等）
# 2. 支持动态添加新模块（自动导入和配置时可以添加）
# 3. 可以通过修改 exam_configs/zhishu_tree.json 来自定义知识树
# 4. 空知识树示例: KNOWLEDGE_TREE = {}


def load_knowledge_tree():
    """动态加载知识树配置，支持自定义或空知识树"""
    tree_file = APP_DIR / 'exam_configs' / 'zhishu_tree.json'
    if tree_file.exists():
        try:
            with open(tree_file, encoding='utf-8') as f:
                data = json.load(f)
                # 如果配置为空或不是字典，返回空字典
                if not data or not isinstance(data, dict):
                    return {}
                return data
        except Exception as e:
            print(f"  [警告] 加载自定义知识树失败: {e}，使用默认知识树")
    return DEFAULT_KNOWLEDGE_TREE


# 默认知识树（物理学科）
DEFAULT_KNOWLEDGE_TREE = {
    "第一章 运动的描述": {
        "实验一 科学测量：做直线运动物体的瞬时速度": [],
        "描述运动的基本概念": [], "匀变速直线运动": [], "自由落体运动和竖直上抛运动": [],
        "运动学图像问题": [], "追及相遇问题": []
    },
    "第二章 相互作用": {
        "实验三 探究两个互成角度的力的合成规律": [],
        "重力": [], "弹力": [], "摩擦力": [], "力的合成与分解": [],
        "受力分析和平衡条件的应用": [], "动态平衡问题": [],
        "实验二 探究弹簧弹力的大小与伸长量的关系": []
    },
    "第三章 牛顿运动定律": {
        "牛顿运动定律": [], "动力学的两类基本问题": [], "瞬时问题": [],
        "超重和失重": [], "等时圆模型": [],
        "动力学图像": [], "传送带模型问题": [],
        "滑块-木板模型": [],
        "实验四 科学探究：加速度与力、质量的关系": []
    },
    "第四章 功和机械能": {
        "机械功": [], "功率": [], "动能和动能定理": [], "机械能守恒定律": [],
        "功能关系 动力学和能量观点的应用": [],
        "传送带模型和板块模型": [],
        "实验五 验证机械能守恒定律": []
    },
    "第五章 曲线运动": {
        "运动的合成与分解": [], "抛体运动": [], "圆周运动": [], "万有引力及航天": [],
        "天体运动的三类问题": [],
        "实验六 科学探究：平抛运动的特点": [],
        "实验七 探究影响向心力大小的因素": []
    },
    "第六章 动量及其守恒定律": {
        "动量和动量定理": [], "动量守恒定律及基本应用": [],
        "三大观点分析板块与碰撞类问题": [],
        "实验八 科学验证：动量守恒定律": []
    },
    "第七章 机械振动和机械波": {"机械振动": [], "机械波": [], "实验九 科学测量：用单摆测量重力加速度": []},
    "第八章 静电场": {
        "电场力的性质": [], "电场能的性质": [], "电容器": [], "带电粒子在电场中的运动": [],
        "静电场中的图像问题": [],
        "电场中的力电综合问题": [],
        "实验十 观察电容器的充、放电现象": []
    },
    "第九章 恒定电流": {
        "电路的基本概念和规律": [], "闭合电路欧姆定律": [], "电学实验基础": [],
        "电阻的测量": [],
        "实验十一 科学测量：金属丝的电阻率": [],
        "实验十二 科学测量：电源的电动势和内阻": [],
        "实验十三 科学测量：用多用电表测量电学量": []
    },
    "第十章 磁场": {
        "磁场的描述": [], "安培力及其应用": [],
        "洛伦兹力及带电粒子在磁场中的运动": [],
        "带电粒子在复合/组合场中的运动": []
    },
    "第十一章 电磁感应": {
        "电磁感应现象": [], "楞次定律": [], "法拉第电磁感应定律": [], "自感现象与涡流": [],
        "电磁感应的电路和图像问题": [],
        "电磁感应中的动力学和能量问题": [],
        "电磁感应中的动量问题": [],
        "实验十四 探究影响感应电流方向的因素": []
    },
    "第十二章 交变电流": {
        "交变电流的产生和描述": [], "变压器": [], "远距离输电": [], "电磁振荡与电磁波": [],
        "实验十五 探究变压器电压与线圈匝数的关系": [],
        "实验十六 科学制作：简单的自动控制装置": []
    },
    "第十三章 光学": {
        "光的折射": [], "全反射": [],
        "光的干涉、衍射和偏振 激光": [],
        "实验十七 科学测量：玻璃的折射率": [],
        "实验十八 科学测量：用双缝干涉测光的波长": []
    },
    "第十四章 热学": {
        "分子动理论": [], "内能": [], "固体、液体和气体": [],
        "热力学定律与能量守恒定律": [], "热学规律的综合应用": [],
        "实验十九 科学测量：用油膜法估测油酸分子的大小": [],
        "实验二十 探究气体压强与体积的关系": []
    },
    "第十五章 近代物理初步": {"光电效应": [], "波粒二象性": [], "原子结构与原子核": []}
}

# 知识树变量（动态加载）
KNOWLEDGE_TREE = load_knowledge_tree()

def load_json(fp, default=None):
    if default is None: default = {}
    p = Path(fp)
    if p.exists():
        try:
            with open(p, encoding='utf-8') as f: return json.load(f)
        except: return default
    return default

def save_json(fp, data):
    p = Path(fp); p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, 'w', encoding='utf-8') as f: json.dump(data, f, ensure_ascii=False, indent=2)

def extract_date(s):
    m = re.search(r'(\d{6})$', s)
    if m: return int(m.group(1))
    m = re.search(r'(\d{4})$', s)
    if m: return int(m.group(1))
    return 0

def sort_exams(lst, reverse=True):
    return sorted(lst, key=extract_date, reverse=reverse)

def get_mod_list(cfg):
    if isinstance(cfg, str): return [cfg]
    elif isinstance(cfg, list): return cfg
    return []

def get_chapter(module, knowledge_tree=None):
    """获取模块所属章节

    Args:
        module: 模块名称
        knowledge_tree: 知识树字典，如果为None则使用KNOWLEDGE_TREE

    Returns:
        str: 章节名称，如果找不到则返回"其他"或模块本身
    """
    if knowledge_tree is None:
        knowledge_tree = KNOWLEDGE_TREE

    # 如果知识树为空，返回模块本身作为章节
    if not knowledge_tree:
        return module if module else "其他"

    for ch, secs in knowledge_tree.items():
        if module in secs:
            return ch
    # 如果模块不在知识树中，返回"其他"
    return "其他"


def get_all_modules_from_tree(knowledge_tree=None):
    """获取知识树中的所有模块列表

    Args:
        knowledge_tree: 知识树字典

    Returns:
        list: 所有模块的列表，按章节分组 [(章节, 模块), ...]
    """
    if knowledge_tree is None:
        knowledge_tree = KNOWLEDGE_TREE

    modules = []
    for ch, secs in knowledge_tree.items():
        for module in secs:
            modules.append((ch, module))
    return modules


def get_all_modules_flat(knowledge_tree=None):
    """获取知识树中的所有模块列表（扁平化）

    Args:
        knowledge_tree: 知识树字典

    Returns:
        list: 所有模块名称的列表
    """
    if knowledge_tree is None:
        knowledge_tree = KNOWLEDGE_TREE

    modules = []
    for ch, secs in knowledge_tree.items():
        for module in secs:
            modules.append(module)
    return modules

def get_matched(exam_name, cfg):
    """将考试名转换为模块配置名（处理 full->short 映射）

    逻辑：
    1. exam_name 本身就在 mods 里（如"高三物理周测260329"）→ 直接用
    2. exam_match 中 full->short 映射（如 26届高三物理周测260329 -> 高三物理周测260329）→ 用 short
    3. exam_name 是 short name，且 exam_match 中存在 short->full 反向映射 → 直接用 short（因为 mods 的 key 是 short）
    """
    if exam_name in cfg:
        # full name -> short name (forward mapping)
        return cfg[exam_name]
    # 检查 exam_name 是否是 exam_match 的 value（short name）
    for k, v in cfg.items():
        if v == exam_name:
            # 是 short name，直接返回（不要返回 full name，因为 mods 的 key 是 short）
            return exam_name
    # 没有匹配规则，直接返回原名
    return exam_name

    #多学科
def find_score_file(folder):
    subjects = ['语文', '数学', '英语', '物理', '化学', '生物', '政治', '历史', '地理']
    folder_path = Path(folder)
    
    # 先找根目录/任意子目录下的 学科-小分表.xlsx
    for s in subjects:
        files = list(folder_path.glob(f'**/{s}-小分表.xlsx'))
        if files: return str(files[0])
    
    # 再找 学科/学科-小分表.xlsx 这种特定子目录
    for s in subjects:
        files = list(folder_path.glob(f'**/{s}/{s}-小分表.xlsx'))
        if files: return str(files[0])
    
    return None


"""
只找物理
def find_score_file(folder):
    for pat in ['**/物理-小分表.xlsx', '**/物理/物理-小分表.xlsx', '**/*小分表*.xlsx', '**/*.xlsx']:
        files = list(Path(folder).glob(pat))
        if files: return str(files[0])
    return None
"""


def ensure_files():
    for f in [STUDENTS_FILE, EXAMS_FILE, MODULES_FILE, EXAM_MATCH_FILE]:
        if not f.exists(): save_json(f, {})

def ensure_municipal_files():
    for f in [MUNICIPAL_STUDENTS_FILE, MUNICIPAL_EXAMS_FILE, MUNICIPAL_MODULES_FILE, MUNICIPAL_MATCH_FILE]:
        if not f.exists(): save_json(f, {})

def parse_exam(file_path, is_excel=False):
    wb = openpyxl.load_workbook(file_path)
    sheet = None
    for n in wb.sheetnames:
        if '得分' in n: sheet = wb[n]; break
    if not sheet: sheet = wb.active
    rows = list(sheet.iter_rows(values_only=True))
    if len(rows) < 4: return None, {}
    headers, max_scores = rows[1], rows[2]
    qms = {}
    for i, (qn, ms) in enumerate(zip(headers, max_scores)):
        if i < 9: continue
        if qn and ms:
            try:
                if isinstance(ms, str) and '得分[' in ms:
                    qms[str(qn)] = float(ms.split('[')[1].split(']')[0])
                else:
                    qms[str(qn)] = float(ms)
            except: pass
    students = {}
    all_students = load_json(STUDENTS_FILE)
    for row in rows[3:]:
        if not row or not row[1]: continue
        eid = str(row[1]); name = row[2] or ''
        cid = str(row[3]) if row[3] and not is_excel else ''
        if is_excel and eid in all_students: cid = all_students[eid].get('class', '')
        try: cr = int(float(row[4])) if row[4] and row[4] != '-' else 0
        except: cr = 0
        try: gr = int(float(row[5])) if row[5] and row[5] != '-' else 0
        except: gr = 0
        if gr == 0: continue
        total = row[6] if row[7] is not None else 0
        qscores = {}
        for i, qn in enumerate(headers):
            if i < 9: continue
            if qn and i < len(row):
                try: qscores[str(qn)] = float(row[i]) if row[i] is not None else 0
                except: pass
        students[eid] = {'name': name, 'class': cid, 'class_rank': cr, 'grade_rank': gr,
                          'total_score': total, 'question_scores': qscores}
    return students, qms

def parse_municipal_excel(file_path):
    """解析市级数据Excel

    市级数据格式：
    - 行0: 标题
    - 行1: 列名（准考证号、自定义考号、身份证号、学校、班级、姓名、学生属性、总分、单选题、解答题、1、2、3...）
    - 第4列：学校
    - 第5列：班级
    - 第6列：姓名
    - 第7列：学生属性
    - 第8列：总分
    - 第9列：单选题
    - 第10列：解答题
    - 第11列及之后：题目得分（1, 2, 3...）
    """
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.active
    rows = list(sheet.iter_rows(values_only=True))
    if len(rows) < 3: return None, {}

    headers = rows[1]
    # 找到题目列的索引范围
    first_q_col = None
    for i, h in enumerate(headers):
        if isinstance(h, str) and h.isdigit():
            first_q_col = i
            break

    if first_q_col is None:
        print("  [错误] 无法找到题目列")
        return None, {}

    # 提取题目号和对应的最大分（从行2的单选题和解答题推断）
    row2 = rows[2]
    max_scores = {}
    for i in range(first_q_col, len(headers)):
        if i < len(row2) and row2[i] is not None:
            try:
                max_scores[str(headers[i])] = float(row2[i])
            except: pass

    students = {}
    for row in rows[2:]:
        if not row or not row[0]: continue
        eid = str(row[0])  # 准考证号
        school = str(row[3]) if row[3] else ''
        class_name = str(row[4]) if row[4] else ''
        name = str(row[5]) if row[5] else ''
        total = float(row[7]) if row[7] else 0

        # 提取题目得分
        qscores = {}
        for i in range(first_q_col, len(headers)):
            if i < len(row) and row[i] is not None:
                try:
                    qscores[str(headers[i])] = float(row[i])
                except: pass

        students[eid] = {'name': name, 'class': class_name, 'school': school,
                         'total_score': total, 'question_scores': qscores}

    return students, max_scores

def auto_import_modules():
    mods = {}
    # 读取普通配置目录
    if EXAM_CONFIGS_DIR.exists():
        for jf in EXAM_CONFIGS_DIR.glob('知识模块配置_*.json'):
            try:
                with open(jf, encoding='utf-8') as f: data = json.load(f)
                m = re.search(r'知识模块配置_(.+)\.json$', jf.name)
                if m: mods[m.group(1)] = data
            except: pass
    # 读取市级配置目录
    if MUNICIPAL_CONFIGS_DIR.exists():
        for jf in MUNICIPAL_CONFIGS_DIR.glob('知识模块配置_*.json'):
            try:
                with open(jf, encoding='utf-8') as f: data = json.load(f)
                m = re.search(r'知识模块配置_(.+)\.json$', jf.name)
                if m: mods[m.group(1)] = data
            except: pass
    return mods

def _do_import(en, aen, students, qms):
    exams = load_json(EXAMS_FILE)
    if aen in exams:
        eq = exams[aen].get('question_max_scores', {})
        for q, s in qms.items():
            if q not in eq: eq[q] = s
        qms = eq
    exams[aen] = {'name': aen, 'question_count': len(qms), 'question_max_scores': qms,
                   'student_count': len(students), 'upload_time': time.strftime('%Y-%m-%d %H:%M:%S')}
    save_json(EXAMS_FILE, exams)
    all_s = load_json(STUDENTS_FILE)
    for eid, sd in students.items():
        if eid not in all_s: all_s[eid] = {'name': sd['name'], 'class': sd['class'], 'exams': {}}
        all_s[eid]['name'] = sd['name']; all_s[eid]['class'] = sd['class']
        all_s[eid]['exams'][aen] = {'grade_rank': sd['grade_rank'], 'class_rank': sd['class_rank'],
                                      'total_score': sd['total_score'], 'question_scores': sd['question_scores']}
    save_json(STUDENTS_FILE, all_s)

def import_single_file(fp):
    fp = Path(fp)
    if not fp.exists(): print("  [错误] 文件不存在"); return False
    cfg = load_json(EXAM_MATCH_FILE, {})
    is_excel = str(fp).endswith('.xlsx') and not str(fp).endswith('.zip')
    en = fp.stem.replace('.zip','').replace('.xlsx','')
    aen = get_matched(en, cfg)
    if is_excel:
        st, qms = parse_exam(str(fp), is_excel=True)
        if not st: print("  [错误] 解析失败"); return False
        _do_import(en, aen, st, qms)
        print(f"  [成功] {aen}: {len(st)} 学生, {len(qms)} 题目"); return True
    else:
        if str(fp).endswith('.zip'):
            ud = UPLOADS_DIR / f'temp_{en}'; ud.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(fp, 'r') as zf: zf.extractall(ud)
            f2p = find_score_file(ud)
        else:
            ud = fp; f2p = find_score_file(fp)
        if not f2p:
            print("  [错误] 未找到小分表")
            if str(fp).endswith('.zip'): shutil.rmtree(ud, ignore_errors=True)
            return False
        st, qms = parse_exam(f2p)
        if not st:
            print("  [错误] 解析失败")
            if str(fp).endswith('.zip'): shutil.rmtree(ud, ignore_errors=True)
            return False
        _do_import(en, aen, st, qms)
        if str(fp).endswith('.zip'): shutil.rmtree(ud, ignore_errors=True)
        print(f"  [成功] {aen}: {len(st)} 学生, {len(qms)} 题目"); return True

def _do_municipal_import(en, aen, students, qms):
    """导入市级数据到独立的市级数据文件"""
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    if aen in exams:
        eq = exams[aen].get('question_max_scores', {})
        for q, s in qms.items():
            if q not in eq: eq[q] = s
        qms = eq
    exams[aen] = {'name': aen, 'question_count': len(qms), 'question_max_scores': qms,
                   'student_count': len(students), 'upload_time': time.strftime('%Y-%m-%d %H:%M:%S')}
    save_json(MUNICIPAL_EXAMS_FILE, exams)
    all_s = load_json(MUNICIPAL_STUDENTS_FILE)
    for eid, sd in students.items():
        if eid not in all_s: all_s[eid] = {'name': sd['name'], 'class': sd['class'], 'school': sd.get('school', ''), 'exams': {}}
        all_s[eid]['name'] = sd['name']; all_s[eid]['class'] = sd['class']
        all_s[eid]['school'] = sd.get('school', '')
        all_s[eid]['exams'][aen] = {'total_score': sd['total_score'], 'question_scores': sd['question_scores']}
    save_json(MUNICIPAL_STUDENTS_FILE, all_s)

def import_municipal_file(fp):
    """导入单个市级数据Excel文件"""
    fp = Path(fp)
    if not fp.exists(): print("  [错误] 文件不存在"); return False
    if not str(fp).endswith('.xlsx'):
        print("  [错误] 只支持Excel文件")
        return False

    # 提取考试名（文件名）
    en = fp.stem
    # 市级数据使用\"市级-\"前缀
    aen = '市级-' + en

    try:
        st, qms = parse_municipal_excel(str(fp))
        if not st:
            print("  [错误] 解析失败")
            return False
        _do_municipal_import(en, aen, st, qms)
        print(f"  [成功] {aen}: {len(st)} 学生, {len(qms)} 题目"); return True
    except Exception as e:
        print(f"  [错误] {e}")
        return False

def import_batch():
    """批量导入普通考试数据（从 exams_import 目录，排除市级数据目录）"""
    if not EXAMS_IMPORT_DIR.exists(): print("  [错误] 目录不存在"); return
    folders = [f for f in EXAMS_IMPORT_DIR.iterdir() if f.is_dir() and f.name != '市级数据']
    if not folders: print("  [提示] 目录为空"); return
    cfg = load_json(EXAM_MATCH_FILE, {}); sc = ec = 0
    for folder in folders:
        en = folder.name; sf = find_score_file(folder)
        if not sf: print(f"  [跳过] {en}: 未找到小分表"); ec += 1; continue
        try:
            st, qms = parse_exam(sf, is_excel=False)
            if not st: print(f"  [跳过] {en}: 解析失败"); ec += 1; continue
            aen = get_matched(en, cfg); _do_import(en, aen, st, qms)
            print(f"  [成功] {en} -> {aen}: {len(st)} 学生"); sc += 1
        except Exception as e:
            print(f"  [错误] {en}: {e}"); ec += 1
    print(f"\n完成: 成功 {sc}, 失败 {ec}")

def import_municipal_batch():
    """批量导入市级数据（从市级数据目录）"""
    municipal_dir = EXAMS_IMPORT_DIR / '市级数据'
    if not municipal_dir.exists(): print("  [错误] 目录不存在"); return
    excel_files = list(municipal_dir.glob('*.xlsx'))
    if not excel_files: print("  [提示] 目录为空"); return

    sc = ec = 0
    for excel_file in excel_files:
        try:
            en = excel_file.stem
            aen = '市级-' + en
            st, qms = parse_municipal_excel(str(excel_file))
            if not st:
                print(f"  [跳过] {en}: 解析失败"); ec += 1; continue
            _do_municipal_import(en, aen, st, qms)
            print(f"  [成功] {en}: {len(st)} 学生, {len(qms)} 题目"); sc += 1
        except Exception as e:
            print(f"  [错误] {en}: {e}"); ec += 1
    print(f"\n完成: 成功 {sc}, 失败 {ec}")

def auto_import_configs():
    mods = load_json(MODULES_FILE); auto = auto_import_modules(); cnt = 0
    for nm, cfg in auto.items():
        if nm not in mods: mods[nm] = cfg; cnt += 1; print(f"  [导入] {nm}")
    mcfg = load_json(EXAM_MATCH_FILE, {})
    for o, m in mcfg.items():
        if m in mods and o not in mods: mods[o] = mods[m]; cnt += 1; print(f"  [映射] {o} -> {m}")

    # 尝试加载知识树配置
    tree_auto = load_knowledge_tree()
    if tree_auto and tree_auto != DEFAULT_KNOWLEDGE_TREE:
        tree_file = EXAM_CONFIGS_DIR / 'zhishu_tree.json'
        if tree_file.exists():
            print(f"  [提示] 已加载自定义知识树: {tree_file.name}")

    save_json(MODULES_FILE, mods)
    print(f"\n  共导入 {cnt} 个"); return cnt

def get_schools():
    """获取所有学校列表（从市级数据）"""
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    schools = set()
    for st in students.values():
        school = st.get('school', '')
        if school:
            schools.add(school)
    return sorted(schools)

def get_students_by_school(school):
    """按学校获取学生列表（从市级数据）"""
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    return {sid: st for sid, st in students.items() if st.get('school', '') == school}

# ============================================================
# 计算函数
# ============================================================

def get_grade_module_rates(exam_name, students, exams, modules, exam_match_config=None, use_v2=True):
    """计算年级某模块的平均得分率

    Args:
        exam_name: 考试名称
        students: 学生数据
        exams: 考试数据
        modules: 模块配置
        exam_match_config: 考试匹配配置
        use_v2: 是否使用v2算法（每题得分率平均）

    Returns:
        dict: 每个模块的年级平均得分率
    """
    if exam_match_config is None: exam_match_config = load_json(EXAM_MATCH_FILE, {})
    mk = get_matched(exam_name, exam_match_config)
    if mk not in modules:
        if exam_name in modules: mk = exam_name
        else: return {}
    em = modules[mk]; eq = exams[exam_name].get('question_max_scores', {})

    if use_v2:
        # v2算法：计算每个学生的每题平均得分率，然后对所有学生求平均
        student_module_rates = {}  # sid -> {module: rate}
        for sid, st in students.items():
            if exam_name not in st.get('exams', {}): continue
            ed = st['exams'][exam_name]
            sms = get_student_exam_module_rates_v2(ed, em, eq)
            if sms:
                student_module_rates[sid] = sms

        # 返回每个模块的年级平均得分率（所有学生该模块得分率的平均）
        module_rates = {}
        for m in em.values():
            for mod in get_mod_list(m):
                if mod not in module_rates:
                    module_rates[mod] = []
        for sid, rates in student_module_rates.items():
            for mod, rate in rates.items():
                if mod in module_rates:
                    module_rates[mod].append(rate)

        return {m: sum(rates)/len(rates) if rates else 0 for m, rates in module_rates.items()}
    else:
        # v1算法：总得分/总满分
        ms = {}  # m -> {'score_sum': 0, 'max_sum': 0}
        for sid, st in students.items():
            if exam_name not in st.get('exams', {}): continue
            ed = st['exams'][exam_name]
            for qn, mod in em.items():
                if qn not in ed.get('question_scores', {}): continue
                sc = ed['question_scores'][qn]; mx = eq.get(qn, 1)
                for m in get_mod_list(mod):
                    if m not in ms: ms[m] = {'score_sum': 0, 'max_sum': 0}
                    ms[m]['score_sum'] += sc
                    ms[m]['max_sum'] += mx
        # 返回每个模块的平均得分率（总得分/总满分）
        return {m: ms[m]['score_sum']/ms[m]['max_sum'] if ms[m]['max_sum'] > 0 else 0 for m in ms}

def get_student_exam_module_rates(exam_data, exam_modules, exam_max_scores):
    """计算学生某次考试各模块的得分率（按题目累加得分/累加满分）"""
    if not exam_data or not exam_modules: return {}
    sms = {}
    for qn, mod in exam_modules.items():
        if qn not in exam_data.get('question_scores', {}): continue
        sc = exam_data['question_scores'][qn]; mx = exam_max_scores.get(qn, 1)
        for m in get_mod_list(mod):
            if m not in sms: sms[m] = {'total_score': 0, 'total_max': 0}
            sms[m]['total_score'] += sc; sms[m]['total_max'] += mx
    return {m: d['total_score']/d['total_max'] if d['total_max'] > 0 else 0 for m, d in sms.items()}

def get_student_exam_module_rates_v2(exam_data, exam_modules, exam_max_scores):
    """计算学生某次考试各模块的得分率（每个题目的得分率平均）"""
    if not exam_data or not exam_modules: return {}
    sms = {}
    for qn, mod in exam_modules.items():
        if qn not in exam_data.get('question_scores', {}): continue
        sc = exam_data['question_scores'][qn]; mx = exam_max_scores.get(qn, 1)
        item_rate = sc / mx if mx > 0 else 0
        for m in get_mod_list(mod):
            if m not in sms: sms[m] = {'rate_sum': 0, 'count': 0}
            sms[m]['rate_sum'] += item_rate; sms[m]['count'] += 1
    return {m: d['rate_sum']/d['count'] if d['count'] > 0 else 0 for m, d in sms.items()}

# ============================================================
# 配对功能
# ============================================================

def show_match_status():
    exams = load_json(EXAMS_FILE); mods = load_json(MODULES_FILE)
    auto = auto_import_modules(); all_mods = dict(mods)
    for nm, cfg in auto.items():
        if nm not in all_mods: all_mods[nm] = cfg
    exam_match = load_json(EXAM_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys())); mns = sort_exams(list(all_mods.keys()))
    # 使用 get_matched 检查匹配状态
    matched = [e for e in ens if get_matched(e, exam_match) in all_mods or e in all_mods]
    unmatched_e = [e for e in ens if get_matched(e, exam_match) not in all_mods and e not in all_mods]
    unmatched_m = [m for m in mns if m not in exams]
    sep = "="*60
    print(f"\n{sep}")
    print(f"考试匹配状态")
    print(f"{sep}")
    print(f"已匹配 ({len(matched)}):")
    for e in matched: print(f"  [OK] {e}")
    print(f"\n有考试无配置 ({len(unmatched_e)}):")
    for e in unmatched_e: print(f"  [--] {e}")
    print(f"\n有配置无考试 ({len(unmatched_m)}):")
    for m in unmatched_m: print(f"  [??] {m}")
    return matched, unmatched_e, unmatched_m

def configure_match():
    cfg = load_json(EXAM_MATCH_FILE, {}); exams = load_json(EXAMS_FILE); mods = load_json(MODULES_FILE)
    auto = auto_import_modules(); all_mods = dict(mods)
    for nm, c in auto.items():
        if nm not in all_mods: all_mods[nm] = c
    exam_match = load_json(EXAM_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys())); mns = sort_exams(list(all_mods.keys()))
    # 使用 get_matched 检查是否已匹配
    unmatched_e = [e for e in ens if get_matched(e, exam_match) not in all_mods and e not in all_mods]
    if not unmatched_e:
        print("\n  所有考试都已匹配"); return
    print(f"\n未匹配 ({len(unmatched_e)}):")
    for i, e in enumerate(unmatched_e, 1): print(f"  {i}. {e}")
    print(f"\n可用的模块配置 ({len(mns)}):")
    for i, m in enumerate(mns, 1): print(f"  {i}. {m}")
    print("\n  输入: 考试序号 模块配置序号 (如 1 2)，q退出")
    while True:
        ui = input("\n请输入: ").strip()
        if ui.lower() == 'q': break
        parts = ui.split()
        if len(parts) != 2: print("  [错误] 格式: 考试序号 模块配置序号"); continue
        try:
            ei = int(parts[0]) - 1; mi = int(parts[1]) - 1
            if 0 <= ei < len(unmatched_e) and 0 <= mi < len(mns):
                cfg[unmatched_e[ei]] = mns[mi]; print(f"  [成功] {unmatched_e[ei]} -> {mns[mi]}")
            else: print("  [错误] 序号超出范围")
        except ValueError: print("  [错误] 请输入数字")
    save_json(EXAM_MATCH_FILE, cfg); print(f"\n  已保存 {len(cfg)} 条")

def remove_match():
    cfg = load_json(EXAM_MATCH_FILE, {})
    if not cfg: print("\n  没有匹配规则"); return
    print(f"\n当前规则 ({len(cfg)}):")
    for i, (k, v) in enumerate(cfg.items(), 1): print(f"  {i}. {k} -> {v}")
    print("  q 退出")
    ui = input("\n输入要删除的序号: ").strip()
    if ui.lower() == 'q': return
    try:
        idx = int(ui) - 1; keys = list(cfg.keys())
        if 0 <= idx < len(keys):
            k = keys[idx]; del cfg[k]; save_json(EXAM_MATCH_FILE, cfg)
            print(f"  [删除] {k}，剩余 {len(cfg)} 条")
    except ValueError: print("  [错误]")

# ============================================================
# 模块配置管理
# ============================================================

def show_modules_overview():
    exams = load_json(EXAMS_FILE); mods = load_json(MODULES_FILE)
    auto = auto_import_modules(); all_mods = dict(mods)
    for nm, c in auto.items():
        if nm not in all_mods: all_mods[nm] = c
    ens = sort_exams(list(exams.keys())); mcfg = load_json(EXAM_MATCH_FILE, {})
    configured = sum(1 for e in ens if get_matched(e, mcfg) in all_mods or e in all_mods)
    not_cfg = [e for e in ens if get_matched(e, mcfg) not in all_mods and e not in all_mods]
    sep = "="*60
    print(f"\n{sep}")
    print(f"知识模块配置概览")
    print(f"{sep}")
    print(f"已配置: {configured} / {len(ens)}")
    if not_cfg:
        print("未配置:")
        for e in not_cfg: print(f"  [--] {e}")
    return all_mods

def configure_exam_modules(exam_name=None):
    exams = load_json(EXAMS_FILE); mods = load_json(MODULES_FILE)
    exam_match = load_json(EXAM_MATCH_FILE, {})
    if exam_name is None:
        ens = sort_exams(list(exams.keys()))
        print("\n选择考试:")
        for i, e in enumerate(ens, 1):
            # 使用 get_matched 检查是否已配置
            mkey = get_matched(e, exam_match)
            is_configured = mkey in mods or e in mods
            print(f"  {i}. {e} {'[已配置]' if is_configured else '[未配置]'}")
        print("  0. 返回")
        try:
            ch = int(input("\n请选择: ").strip())
            if ch == 0: return
            exam_name = ens[ch - 1]
        except ValueError: print("  [错误]"); return
    if exam_name not in exams: print(f"  [错误] 考试不存在"); return
    mkey = get_matched(exam_name, exam_match)
    emods = dict(mods.get(mkey, mods.get(exam_name, {}))); qms = exams[exam_name].get('question_max_scores', {})
    sep = "="*60
    print(f"\n{sep}")
    print(f"配置: {exam_name}")
    print(f"{sep}")
    print(f"题目 ({len(qms)} 道):")
    for q in sorted(qms.keys(), key=lambda x: (len(x), x)):
        cur = emods.get(q, '')
        if isinstance(cur, list): cur = ', '.join(cur)
        print(f"  {q:>3}: {cur or '(未配置)'}")

    # 获取所有可用模块
    available = get_all_modules_flat(KNOWLEDGE_TREE)

    print(f"\n可用模块 ({len(available)} 个)。")
    if not available:
        print("  注意: 知识树为空，您可以:")
        print("    1. 在 exam_configs 目录下创建 zhishu_tree.json 配置知识树")
        print("    2. 直接输入模块名称进行配置")
    print("操作: 1 题目号 模块名/关键字 - 设置模块 | del 题目号 - 删除题目 | save - 保存并更新JSON")
    print("       用 'del 题目号' 删除题目（从数据和配置中删除）")
    while True:
        ui = input("\n> ").strip()
        if ui == 'q' or ui == '0': return
        elif ui == 'save':
            mods[exam_name] = emods; save_json(MODULES_FILE, mods)
            # 保存到 exam_configs 目录
            config_path = EXAM_CONFIGS_DIR / f'知识模块配置_{exam_name}.json'
            # 转换为简单的数字键格式
            config_data = {}
            for qn, mods_list in emods.items():
                if isinstance(mods_list, list):
                    config_data[qn] = mods_list if len(mods_list) > 1 else mods_list[0]
                else:
                    config_data[qn] = mods_list
            save_json(config_path, config_data)
            print(f"  已保存 {len(emods)} 条到 exam_modules.json 和 exam_configs/")
            return
        elif ui.startswith('del '):
            qn = ui[4:].strip()
            if qn in emods: del emods[qn]; print(f"  [删除] {qn} 的模块配置")
            else: print(f"  [错误] 题目 {qn} 不存在")
        elif ui.startswith('del-all '):
            qn = ui[8:].strip()
            if qn in emods:
                del emods[qn]
                if qn in qms:
                    del qms[qn]
                    exams[exam_name]['question_max_scores'] = qms
                    save_json(EXAMS_FILE, exams)
                print(f"  [删除] 题目 {qn} 及其配置")
            elif qn in qms:
                del qms[qn]
                exams[exam_name]['question_max_scores'] = qms
                save_json(EXAMS_FILE, exams)
                print(f"  [删除] 题目 {qn}（题目已不在配置中）")
            else:
                print(f"  [错误] 题目 {qn} 不存在")
        elif ui.startswith('add '):
            parts = ui[4:].split(' ', 1)
            if len(parts) != 2: print("  [错误] 格式: add 题目号 模块关键字"); continue
            qn, kw = parts[0].strip(), parts[1].strip()
            if qn not in qms:
                print(f"  [错误] 题目 {qn} 不存在。题目只能从Excel数据中删除，不能添加。")
                continue

            # 如果知识树为空，直接使用输入的模块名
            if not available:
                current = emods.get(qn, [])
                if isinstance(current, str): current = [current]
                if kw in current:
                    print(f"  [已存在] {qn} 已有 {kw}")
                else:
                    current.append(kw)
                    emods[qn] = current
                    print(f"  [设置] {qn} -> {kw} (知识树为空，直接使用输入名称)")
                continue

            # 按字拆分关键字，搜索包含任一字的模块
            kw_chars = list(kw)
            matched_modules = [m for m in available if any(c in m for c in kw_chars)]
            if not matched_modules:
                print(f"  [未找到匹配模块: {kw}]")
                continue
            elif len(matched_modules) == 1:
                # 只有一个匹配，直接添加
                current = emods.get(qn, [])
                if isinstance(current, str): current = [current]
                if matched_modules[0] in current:
                    print(f"  [已存在] {qn} 已有 {matched_modules[0]}")
                else:
                    current.append(matched_modules[0])
                    emods[qn] = current
                    print(f"  [追加] {qn} -> {current}")
            else:
                # 多个匹配，显示选项让用户选择（支持多选）
                print(f"  找到 {len(matched_modules)} 个匹配的模块:")
                for i, m in enumerate(matched_modules, 1):
                    print(f"    {i}. {m}")
                print(f"    0. 取消")
                print("  输入多个数字用空格分隔")
                try:
                    sel_input = input("  请选择: ").strip()
                    if sel_input == '0': continue
                    sel_indices = [int(x.strip()) for x in sel_input.split() if x.strip().isdigit()]
                    current = emods.get(qn, [])
                    if isinstance(current, str): current = [current]
                    selected = []
                    for idx in sel_indices:
                        if 1 <= idx <= len(matched_modules):
                            m = matched_modules[idx - 1]
                            if m not in current:
                                current.append(m)
                                selected.append(m)
                            else:
                                print(f"  [已存在] {m} 已在配置中")
                        else:
                            print(f"  [错误] 无效选择: {idx}")
                    if selected:
                        emods[qn] = current
                        print(f"  [追加] {qn} -> {', '.join(selected)}")
                except ValueError:
                    print("  [错误] 请输入有效的数字")
        elif ui.startswith('1 '):
            parts = ui[2:].split(' ', 1)
            if len(parts) != 2: print("  [错误] 格式: 1 题目号 关键字"); continue
            qn, kw = parts[0].strip(), parts[1].strip()
            if qn not in qms: print(f"  [错误] 题目号不存在"); continue

            # 如果知识树为空，直接使用输入的模块名
            if not available:
                emods[qn] = [kw]
                print(f"  [设置] {qn} -> {kw} (知识树为空，直接使用输入名称)")
                continue

            # 按字拆分关键字，搜索包含任一字的模块
            kw_chars = list(kw)
            matched_modules = [m for m in available if any(c in m for c in kw_chars)]
            if not matched_modules:
                print(f"  [未找到匹配模块: {kw}]")
                continue
            elif len(matched_modules) == 1:
                # 只有一个匹配，直接设置
                emods[qn] = [matched_modules[0]]
                print(f"  [设置] {qn} -> {matched_modules[0]}")
            else:
                # 多个匹配，显示选项让用户选择（支持多选）
                print(f"  找到 {len(matched_modules)} 个匹配的模块:")
                for i, m in enumerate(matched_modules, 1):
                    print(f"    {i}. {m}")
                print(f"    0. 取消")
                print("  输入多个数字用空格分隔")
                try:
                    sel_input = input("  请选择: ").strip()
                    if sel_input == '0': continue
                    sel_indices = [int(x.strip()) for x in sel_input.split() if x.strip().isdigit()]
                    selected = []
                    for idx in sel_indices:
                        if 1 <= idx <= len(matched_modules):
                            m = matched_modules[idx - 1]
                            selected.append(m)
                        else:
                            print(f"  [错误] 无效选择: {idx}")
                    if selected:
                        emods[qn] = selected
                        print(f"  [设置] {qn} -> {', '.join(selected)}")
                except ValueError:
                    print("  [错误] 请输入有效的数字")


def config_modules_by_number(exam_name=None, is_municipal=False):
    """通过数字选择方式配置考试模块（更直观的交互方式）"""
    if is_municipal:
        exams = load_json(MUNICIPAL_EXAMS_FILE)
        mods = load_json(MUNICIPAL_MODULES_FILE)
        match_file = MUNICIPAL_MATCH_FILE
        modules_file = MUNICIPAL_MODULES_FILE
    else:
        exams = load_json(EXAMS_FILE)
        mods = load_json(MODULES_FILE)
        match_file = EXAM_MATCH_FILE
        modules_file = MODULES_FILE

    # 获取已配置的模块
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods:
            mods[nm] = c

    # 如果没有指定考试，显示考试列表
    if exam_name is None:
        ens = sort_exams(list(exams.keys()))
        # 过滤掉已完全配置的
        print("\n选择考试:")
        for i, e in enumerate(ens, 1):
            emods = mods.get(e, {})
            qms = exams[e].get('question_max_scores', {})
            configured = len([q for q in qms if q in emods or any(q in str(v) for v in emods.values()) if emods.get(q)])
            print(f"  {i}. {e} ({configured}/{len(qms)} 题已配置)")
        print("  0. 返回")
        try:
            ch = int(input("\n请选择: ").strip())
            if ch == 0:
                return
            exam_name = ens[ch - 1]
        except (ValueError, IndexError):
            print("  [错误] 请选择有效序号")
            return
    else:
        # 检查考试是否存在
        if exam_name not in exams:
            print(f"  [错误] 考试不存在")
            return

    # 获取考试的题目列表
    emods = dict(mods.get(exam_name, {}))
    qms = exams[exam_name].get('question_max_scores', {})

    # 获取所有可用模块（按章节分组）
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)

    # 显示题目和当前配置
    print(f"\n{'='*60}")
    print(f"配置考试: {exam_name}")
    print(f"{'='*60}")
    print(f"题目数: {len(qms)}")

    # 如果知识树为空，提示用户
    if not available_modules:
        print("  注意: 知识树为空，无法显示模块列表。")
        print("  您可以在 exam_configs/zhishu_tree.json 中配置知识树。")
        print("  当前模式: 直接输入模块名称进行配置")

    # 按顺序显示题目配置菜单
    question_list = sorted(qms.keys(), key=lambda x: (len(x), x))

    while True:
        print(f"\n{'='*60}")
        print("题目模块配置")
        print(f"{'='*60}")
        print("输入 序号 题目号 选择题目（如输入 1 或 12）")
        print("  （序号是显示的编号，题目号是实际题目编号）")

        for idx, qn in enumerate(question_list, 1):
            current = emods.get(qn, '')
            if isinstance(current, list):
                current_str = ', '.join(current)
            elif current:
                current_str = str(current)
            else:
                current_str = '(未配置)'
            print(f"  {idx:>2} ({qn:>2}): {current_str}")

        print(f"\n  {len(question_list)+1}. 全部题目配置同一模块")
        print(f"  {len(question_list)+2}. 删除题目（输入题目号，多个空格分隔）")
        print(f"  {len(question_list)+3}. 完成配置并保存")
        print(f"  0. 返回上一级")
        print("\n提示: 题目只能删除，不能添加。添加题目需要在Excel源文件中操作。")

        try:
            choice_input = input("\n请选择: ").strip()
            choice = int(choice_input)
        except ValueError:
            print("  [错误] 请输入数字")
            continue

        if choice == 0:
            break
        elif choice == len(question_list) + 1:
            # 全部配置同一模块
            print("\n选择模块:")
            for i, (ch, mod) in enumerate(available_modules, 1):
                print(f"  {i}. {ch} -> {mod}")
            print(f"  0. 返回")
            try:
                mod_choice = int(input("\n请选择模块: ").strip())
                if mod_choice == 0:
                    continue
                selected_mod = available_modules[mod_choice - 1][1]
                for qn in question_list:
                    emods[qn] = [selected_mod]
                print(f"  已将 {len(question_list)} 道题配置为模块: {selected_mod}")
            except (ValueError, IndexError):
                print("  [错误] 请选择有效序号")
        elif choice == len(question_list) + 2:
            # 删除题目
            print(f"\n删除题目（将从Excel数据和配置中删除）")
            print("请输入要删除的题目号，多个用空格分隔")
            print("输入 'cancel' 取消")
            qn_input = input("\n> ").strip()
            if qn_input.lower() == 'cancel':
                continue
            qns_to_delete = qn_input.split()
            deleted_count = 0
            for qn in qns_to_delete:
                if qn in emods:
                    del emods[qn]
                if qn in qms:
                    del qms[qn]
                deleted_count += 1
            # 更新题目列表
            question_list = sorted(qms.keys(), key=lambda x: (len(x), x))
            # 更新考试数据（保存删除的题目）
            exams[exam_name]['question_count'] = len(qms)
            exams[exam_name]['question_max_scores'] = qms
            save_json(EXAMS_FILE, exams)
            # 重新显示菜单
            print(f"\n题目数已更新为 {len(question_list)}")
            continue
        elif choice == len(question_list) + 3:
            # 保存
            mods[exam_name] = emods
            save_json(modules_file, mods)

            # 保存到 configs 目录（普通数据和市级数据）
            if is_municipal:
                config_path = MUNICIPAL_CONFIGS_DIR / f'知识模块配置_{exam_name}.json'
            else:
                config_path = EXAM_CONFIGS_DIR / f'知识模块配置_{exam_name}.json'

            config_data = {}
            for qn, mods_list in emods.items():
                if isinstance(mods_list, list):
                    config_data[qn] = mods_list if len(mods_list) > 1 else mods_list[0]
                else:
                    config_data[qn] = mods_list
            save_json(config_path, config_data)
            print(f"  已保存到 {config_path.parent.name}/{config_path.name}")

            # 检查是否有匹配规则
            mcfg = load_json(match_file, {})
            if exam_name in mcfg and mcfg[exam_name] not in mods:
                # 自动复制到短名称
                mods[mcfg[exam_name]] = emods
                save_json(modules_file, mods)

            print(f"  [完成] 已保存 {len(emods)} 条配置")
            break
        elif 1 <= choice <= len(question_list):
            # 配置单个题目
            qn = question_list[choice - 1]
            print(f"\n配置题目: {qn}")
            print("选择模块方式:")
            print("  1. 输入关键字搜索模块")
            print("  2. 查看完整模块列表并输入数字选择")
            print("  0. 返回")
            choice_method = input("\n请选择方式: ").strip()

            if choice_method == '0':
                continue
            elif choice_method == '1':
                # 关键字搜索方式
                kw = input("请输入关键字: ").strip()
                if not kw: continue

                # 按字拆分关键字，搜索包含任一字的模块
                kw_chars = list(kw)
                matched_modules = [(ch, m) for ch, m in available_modules if any(c in m for c in kw_chars)]
                if not matched_modules:
                    print(f"  [未找到匹配模块: {kw}]")
                    continue
                elif len(matched_modules) == 1:
                    emods[qn] = [matched_modules[0][1]]
                    print(f"  [设置] {qn} -> {matched_modules[0][1]}")
                else:
                    print(f"  找到 {len(matched_modules)} 个匹配的模块:")
                    for i, (ch, m) in enumerate(matched_modules, 1):
                        print(f"    {i}. {ch} -> {m}")
                    print(f"    0. 取消")
                    print("  输入多个数字用空格分隔")
                    try:
                        sel_input = input("  请选择: ").strip()
                        if sel_input == '0': continue
                        sel_indices = [int(x.strip()) for x in sel_input.split() if x.strip().isdigit()]
                        selected = []
                        for idx in sel_indices:
                            if 1 <= idx <= len(matched_modules):
                                m = matched_modules[idx - 1][1]
                                selected.append(m)
                            else:
                                print(f"  [错误] 无效选择: {idx}")
                        if selected:
                            emods[qn] = selected
                            print(f"  [设置] {qn} -> {', '.join(selected)}")
                    except ValueError:
                        print("  [错误] 请输入有效的数字")
            elif choice_method == '2':
                # 完整列表方式
                print("选择模块 (输入数字，多个用空格分隔):")
                for i, (ch, mod) in enumerate(available_modules, 1):
                    print(f"  {i}. {ch} -> {mod}")
                print(f"  0. 返回")

                try:
                    mod_choices = input("\n请选择: ").strip()
                    if mod_choices == '0':
                        continue
                    mod_indices = [int(x.strip()) for x in mod_choices.split() if x.strip().isdigit()]
                    selected_mods = [available_modules[i - 1][1] for i in mod_indices if 1 <= i <= len(available_modules)]

                    if selected_mods:
                        emods[qn] = selected_mods
                        print(f"  [设置] {qn} -> {', '.join(selected_mods)}")
                    else:
                        print("  [错误] 未选择任何模块")
                except ValueError:
                    print("  [错误] 请输入数字")
            else:
                print("  [错误] 无效选择")


# ============================================================
# Excel 生成
# ============================================================

def _rate_fill(rate):
    from openpyxl.styles import PatternFill
    if rate > 1.1: return PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    elif rate < 0.9: return PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    else: return PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')

def _rate_font(rate):
    from openpyxl.styles import Font
    if rate > 1.1: return Font(color='006100')
    elif rate < 0.9: return Font(color='9C0006')
    else: return Font(color='9C6500')

def _apply_rate_style(cell, rate):
    if rate is not None and rate != '':
        try:
            v = float(rate)
            cell.fill = _rate_fill(v)
            cell.font = _rate_font(v)
        except: pass

def _sorted_modules_for_exam(exam_name):
    """返回某次考试涉及的模块（按知识树章节顺序）"""
    mods = load_json(MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(EXAM_MATCH_FILE, {})
    mkey = get_matched(exam_name, exam_match)
    em = mods.get(mkey, {})
    if not em: return []

    involved = set()
    for ml in em.values():
        for m in get_mod_list(ml): involved.add(m)

    sorted_list = []

    # 获取知识树中的模块列表
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)

    # 按知识树章节顺序添加模块
    for ch, module in available_modules:
        if module in involved:
            sorted_list.append(module)

    # 添加不在知识树中的新模块（保持原有顺序）
    for m in involved:
        if m not in sorted_list:
            sorted_list.append(m)

    return sorted_list

def auto_generate_student_modules_excel():
    """生成学生模块相对得分率Excel"""
    from openpyxl.styles import PatternFill, Font, Alignment
    students = load_json(STUDENTS_FILE)
    exams = load_json(EXAMS_FILE)
    mods = load_json(MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(EXAM_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)

    print("  计算年级模块得分率...")
    exam_grade_rates = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            exam_grade_rates[mkey] = get_grade_module_rates(en, students, exams, mods, exam_match)

    wb = openpyxl.Workbook()

    # ===== 综合平均 Sheet =====
    print("  生成综合平均 Sheet...")
    all_inv_mods = set()
    for sid, st in students.items():
        for en in ens:
            if en not in st.get('exams', {}): continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            em = mods[mkey]; ed = st['exams'][en]
            for qn, mlist in em.items():
                if qn in ed.get('question_scores', {}):
                    for m in get_mod_list(mlist): all_inv_mods.add(m)

    sorted_mods = []

    # 按知识树顺序添加模块
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)
    for ch, module in available_modules:
        if module in all_inv_mods:
            sorted_mods.append(module)

    # 添加不在知识树中的新模块
    for m in all_inv_mods:
        if m not in sorted_mods:
            sorted_mods.append(m)

    ws = wb.active
    ws.title = '综合平均'
    chapter_row = ['', '', ''] + [''] * len(sorted_mods)
    ws.append(chapter_row)
    headers = ['考号', '姓名', '班级'] + sorted_mods
    ws.append(headers)

    prev_ch = None; ch_start = 4
    for i, m in enumerate(sorted_mods):
        ch = get_chapter(m)
        if ch != prev_ch:
            if prev_ch is not None and i > ch_start - 4:
                ws.merge_cells(start_row=1, start_column=ch_start, end_row=1, end_column=3+i)
                ws.cell(row=1, column=ch_start).value = prev_ch
                ws.cell(row=1, column=ch_start).alignment = Alignment(horizontal='center')
            prev_ch = ch; ch_start = 4 + i
    if prev_ch and len(sorted_mods) > 0:
        ws.merge_cells(start_row=1, start_column=ch_start, end_row=1, end_column=3+len(sorted_mods))
        ws.cell(row=1, column=ch_start).value = prev_ch
        ws.cell(row=1, column=ch_start).alignment = Alignment(horizontal='center')

    for sid, st in students.items():
        st_exams = st.get('exams', {})
        if not st_exams: continue
        mod_rate_sum = {}; mod_cnt = {}
        for en in ens:
            if en not in st_exams: continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            ed = st_exams[en]; em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = exam_grade_rates.get(mkey, {})
            # 使用v2算法：计算每个题目的得分率
            item_rates = get_student_exam_module_rates_v2(ed, em, eq)
            for m, item_rate in item_rates.items():
                # 计算该题目的相对得分率 = 题目得分率 / 年级该模块平均得分率
                if gr.get(m, 0) > 0:
                    relative_rate = item_rate / gr[m]
                    mod_rate_sum[m] = mod_rate_sum.get(m, 0) + relative_rate
                    mod_cnt[m] = mod_cnt.get(m, 0) + 1
        row = [sid, st.get('name', ''), st.get('class', '')]
        for m in sorted_mods:
            if mod_cnt.get(m, 0) > 0:
                # 每题相对得分率的平均值
                avg = round(mod_rate_sum[m] / mod_cnt[m], 2)
                row.append(avg)
            else:
                row.append('')
        ws.append(row)

    for r in range(3, ws.max_row + 1):
        for c in range(4, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value not in (None, ''):
                try: _apply_rate_style(cell, float(cell.value))
                except: pass

    # ===== 每次考试 Sheet =====
    print("  生成各次考试 Sheet...")
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey not in mods: continue
        em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
        gr = exam_grade_rates.get(mkey, {})
        ex_sorted = _sorted_modules_for_exam(en)
        if not ex_sorted: continue

        ws2 = wb.create_sheet(title=en[:20])
        chapter_row2 = ['', '', ''] + [''] * len(ex_sorted)
        ws2.append(chapter_row2)
        headers2 = ['考号', '姓名', '班级'] + ex_sorted
        ws2.append(headers2)

        prev_ch2 = None; ch_start2 = 4
        for i, m in enumerate(ex_sorted):
            ch = get_chapter(m)
            if ch != prev_ch2:
                if prev_ch2 is not None and i > ch_start2 - 4:
                    ws2.merge_cells(start_row=1, start_column=ch_start2, end_row=1, end_column=3+i)
                    ws2.cell(row=1, column=ch_start2).value = prev_ch2
                    ws2.cell(row=1, column=ch_start2).alignment = Alignment(horizontal='center')
                prev_ch2 = ch; ch_start2 = 4 + i
        if prev_ch2 and len(ex_sorted) > 0:
            ws2.merge_cells(start_row=1, start_column=ch_start2, end_row=1, end_column=3+len(ex_sorted))
            ws2.cell(row=1, column=ch_start2).value = prev_ch2
            ws2.cell(row=1, column=ch_start2).alignment = Alignment(horizontal='center')

        for sid, st in students.items():
            if en not in st.get('exams', {}): continue
            ed = st['exams'][en]
            # 使用v2算法：计算每个题目的得分率
            item_rates = get_student_exam_module_rates_v2(ed, em, eq)
            row = [sid, st.get('name', ''), st.get('class', '')]
            for m in ex_sorted:
                item_rate = item_rates.get(m, 0)
                # 计算该题目的相对得分率 = 题目得分率 / 年级该模块平均得分率
                grr = item_rate / gr[m] if gr.get(m, 0) > 0 else 0
                row.append(round(grr, 2) if grr > 0 else '')
            ws2.append(row)

        for r in range(3, ws2.max_row + 1):
            for c in range(4, len(headers2) + 1):
                cell = ws2.cell(row=r, column=c)
                if cell.value not in (None, ''):
                    try: _apply_rate_style(cell, float(cell.value))
                    except: pass

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '学生模块相对得分率_全部考试.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def auto_generate_rank_trend_excel():
    from openpyxl.styles import PatternFill, Font
    students = load_json(STUDENTS_FILE); exams = load_json(EXAMS_FILE)
    ens = sort_exams(list(exams.keys()), reverse=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '学生排名趋势'
    headers = ['考号', '姓名', '班级', '平均排名'] + ens
    ws.append(headers)

    for sid, st in students.items():
        st_exams = st.get('exams', {})
        if not st_exams: continue
        total_r = 0; cnt = 0
        for en in ens:
            if en in st_exams:
                r = st_exams[en].get('grade_rank', 0)
                if r > 0: total_r += r; cnt += 1
        avg_r = round(total_r / cnt, 1) if cnt > 0 else 0
        row = [sid, st.get('name', ''), st.get('class', ''), avg_r]
        for en in ens:
            if en in st_exams:
                r = st_exams[en].get('grade_rank', 0)
                diff = round(avg_r - r, 1) if r > 0 and avg_r > 0 else ''
                row.append(f'{r}({int(diff):+d})' if diff != '' else '')
            else:
                row.append('')
        ws.append(row)

    green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    green_font = Font(color='006100'); red_font = Font(color='9C0006'); yellow_font = Font(color='9C6500')
    for r in range(2, ws.max_row + 1):
        for c in range(5, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            if not cell.value: continue
            try:
                import re
                m = re.search(r'\(([+-]?\d+)\)', str(cell.value))
                if m:
                    diff = int(m.group(1))
                    if diff > 0: cell.fill = green_fill; cell.font = green_font
                    elif diff < 0: cell.fill = red_fill; cell.font = red_font
                    else: cell.fill = yellow_fill; cell.font = yellow_font
            except: pass

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '学生排名趋势.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def auto_generate_analysis_excel():
    """生成班级模块对比Excel"""
    from openpyxl.styles import PatternFill, Font, Alignment
    students = load_json(STUDENTS_FILE); exams = load_json(EXAMS_FILE)
    mods = load_json(MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(EXAM_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)
    cls = sorted(set(st.get('class', '') for st in students.values() if st.get('class')),
                 key=lambda x: (int(x) if x.isdigit() else 999999, x))

    # 计算年级每个模块的每题平均得分率
    all_gmr = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            all_gmr[mkey] = get_grade_module_rates(en, students, exams, mods, exam_match, use_v2=True)

    all_mod_names = set()
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            for ml in mods[mkey].values():
                for m in get_mod_list(ml): all_mod_names.add(m)

    sorted_mods = []

    # 按知识树顺序添加模块
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)
    for ch, module in available_modules:
        if module in all_mod_names:
            sorted_mods.append(module)

    # 添加不在知识树中的新模块
    for m in all_mod_names:
        if m not in sorted_mods:
            sorted_mods.append(m)

    cls_mod_rel = {}
    for cid in cls:
        csts = {sid: s for sid, s in students.items() if str(s.get('class', '')) == str(cid)}
        c_exam_rel_rates = {}  # mkey -> {module: relative_rate}
        for en in ens:
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = all_gmr.get(mkey, {})
            # 班级该考试每个模块的相对得分率 = 每题（题目得分率/年级得分率）的平均值
            cls_item_rates = {}  # module -> [relative_rates]
            for sid, s in csts.items():
                if en not in s.get('exams', {}): continue
                ed = s['exams'][en]
                # 计算每个题目的得分率
                item_rates = get_student_exam_module_rates_v2(ed, em, eq)
                for m, item_rate in item_rates.items():
                    if m not in cls_item_rates:
                        cls_item_rates[m] = []
                    # 计算该题目的相对得分率
                    if gr.get(m, 0) > 0:
                        relative_rate = item_rate / gr[m]
                        cls_item_rates[m].append(relative_rate)
            # 计算该考试班级每个模块的平均相对得分率
            c_exam_rates = {}
            for m, rates in cls_item_rates.items():
                if rates:
                    c_exam_rates[m] = sum(rates) / len(rates)
            c_exam_rel_rates[mkey] = c_exam_rates
        # 计算综合平均：所有考试的相对得分率平均值
        ms = {}; mc = {}
        for mkey, mr in c_exam_rel_rates.items():
            for m, v in mr.items():
                ms[m] = ms.get(m, 0) + v; mc[m] = mc.get(m, 0) + 1
        cls_mod_rel[cid] = {m: ms[m]/mc[m] if mc[m] > 0 else 0 for m in ms}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '班级模块对比'
    ws.append(['', '模块'] + [f'{c}班' for c in cls])

    prev_ch = None
    for m in sorted_mods:
        ch = get_chapter(m)
        ch_disp = ch.split()[0] if ch else ''
        if ch != prev_ch: ch_disp_row = ch_disp; prev_ch = ch
        else: ch_disp_row = ''
        row = [ch_disp_row, m]
        for cid in cls:
            v = cls_mod_rel.get(cid, {}).get(m, 0)
            row.append(round(v, 2) if v > 0 else '')
        ws.append(row)

    row_idx = 2; ch_ranges = []; cur_ch_start = None; cur_ch = None
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v:
            if cur_ch is not None and cur_ch_start is not None:
                ch_ranges.append((cur_ch_start, r-1, cur_ch))
            cur_ch = v; cur_ch_start = r
    if cur_ch_start is not None:
        ch_ranges.append((cur_ch_start, ws.max_row, cur_ch))
    for s, e, c in ch_ranges:
        if e > s:
            ws.merge_cells(start_row=s, start_column=1, end_row=e, end_column=1)
            ws.cell(row=s, column=1).alignment = Alignment(vertical='center')

    for r in range(2, ws.max_row + 1):
        for c_idx in range(3, len(cls) + 3):
            cell = ws.cell(row=r, column=c_idx)
            if cell.value not in (None, ''):
                try: _apply_rate_style(cell, float(cell.value))
                except: pass

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '数据分析_班级模块对比.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def generate_student_cards_pdf(class_id=''):
    """生成学生模块卡片PDF

    Args:
        class_id: 班级ID，空字符串表示全部班级
    """
    students = load_json(STUDENTS_FILE); exams = load_json(EXAMS_FILE)
    mods = load_json(MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(EXAM_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)
    if class_id:
        csts = {sid: s for sid, s in students.items() if str(s.get('class', '')) == str(class_id)}
    else:
        csts = students

    all_gmr = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods: all_gmr[mkey] = get_grade_module_rates(en, students, exams, mods, exam_match)

    latex = r'''\documentclass[8pt,a4paper]{ctexart}
\usepackage{geometry}
\geometry{left=0.4cm,right=0.4cm,top=0.4cm,bottom=0.4cm}
\usepackage{array}
\usepackage{booktabs}
\usepackage{longtable}
\thispagestyle{empty}
\begin{document}
'''
    for sid, st in csts.items():
        name = st.get('name', sid); cls_nm = st.get('class', '')
        st_exams = st.get('exams', {})
        if not st_exams: continue
        mod_info = {}  # m -> {'personal_rates': [], 'grade_rates': [], 'question_count': 0}
        for en in ens:
            if en not in st_exams: continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            ed = st_exams[en]; em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = all_gmr.get(mkey, {})
            sms = get_student_exam_module_rates_v2(ed, em, eq)
            for m, sr in sms.items():
                if m not in mod_info: mod_info[m] = {'personal_rates': [], 'grade_rates': [], 'question_count': 0}
                mod_info[m]['personal_rates'].append(sr)
                mod_info[m]['grade_rates'].append(gr.get(m, 0))
                # 统计该模块的题目数量（每个题目只计数一次）
                if ' counted_questions' not in mod_info[m]:
                    mod_info[m][' counted_questions'] = set()
                for qn, mlist in em.items():
                    if isinstance(mlist, list):
                        if m in mlist and qn not in mod_info[m][' counted_questions']:
                            mod_info[m]['question_count'] += 1
                            mod_info[m][' counted_questions'].add(qn)
                    elif mlist == m and qn not in mod_info[m][' counted_questions']:
                        mod_info[m]['question_count'] += 1
                        mod_info[m][' counted_questions'].add(qn)
        # 计算平均：个人得分率是多次考试得分率的平均，相对得分率是平均后的值
        avg_data = {}
        for m, v in mod_info.items():
            if v['personal_rates'] and v['grade_rates']:
                avg_personal = sum(v['personal_rates']) / len(v['personal_rates'])
                avg_grade = sum(v['grade_rates']) / len(v['grade_rates'])
                avg_relative = avg_personal / avg_grade if avg_grade > 0 else 0
                # 难度等级：根据年级得分率
                if avg_grade < 0.40: difficulty = "难"
                elif avg_grade < 0.60: difficulty = "中"
                elif avg_grade < 0.85: difficulty = "较易"
                else: difficulty = "简单"
                avg_data[m] = (avg_personal, avg_relative, difficulty, v['question_count'])
        sorted_m = sorted(avg_data.items(), key=lambda x: x[1][1], reverse=True)

        # 添加学生信息标题行
        latex += r'\multicolumn{6}{l}{\textbf{' + name + r'}（' + cls_nm + r'班）} \\[1ex]' + '\n'

        latex += r'\begin{longtable}{p{5cm}ccccc}' + '\n'
        latex += r'\toprule' + '\n'
        latex += r'模块名称 & 个人得分率 & 年级得分率 & 相对得分率 & 难度等级 & 题目数量 \\' + '\n'
        latex += r'\midrule' + '\n'
        latex += r'\endhead' + '\n'
        for m, (pavg, ravg, difficulty, qcount) in sorted_m:
            if ravg > 0:
                pstr = f'{pavg*100:.0f}\\%'
                gstr = f'{pavg/ravg*100:.0f}\\%'
                latex += f'{m} & {pstr} & {gstr} & {ravg:.2f} & {difficulty} & {qcount} \\\\' + '\n'
        latex += r'\bottomrule' + '\n'
        latex += r'\end{longtable}' + '\n\n'
        latex += r'\clearpage' + '\n\n'

    latex += r'\end{document}' + '\n'

    EXPORTS_DIR.mkdir(exist_ok=True)
    tex_file = EXPORTS_DIR / '学生模块卡片.tex'
    pdf_file = EXPORTS_DIR / '学生模块卡片.pdf'
    with open(tex_file, 'w', encoding='utf-8') as f: f.write(latex)

    try:
        xelatex_paths = [
            '/usr/local/texlive/2026/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2025/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2024/bin/universal-darwin/xelatex',
            '/usr/bin/xelatex', '/usr/bin/pdflatex'
        ]
        xelatex_cmd = None
        for p in xelatex_paths:
            if Path(p).exists(): xelatex_cmd = p; break
        if xelatex_cmd:
            result = subprocess.run(
                [xelatex_cmd, '-interaction=nonstopmode', str(tex_file)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, cwd=str(EXPORTS_DIR), timeout=60
            )
            if pdf_file.exists():
                print(f"  PDF 已生成: {pdf_file}"); return pdf_file
            else:
                print(f"  PDF 生成失败（请检查 LaTeX 日志）"); return tex_file
        else:
            print("  未找到 xelatex，LaTeX 文件已保存"); return tex_file
    except Exception as e:
        print(f"  PDF 生成出错: {e}"); return tex_file

def show_data_status():
    students = load_json(STUDENTS_FILE); exams = load_json(EXAMS_FILE)
    mods = load_json(MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    ens = sort_exams(list(exams.keys()), reverse=True)
    cls = sorted(set(st.get('class', '') for st in students.values() if st.get('class')),
                 key=lambda x: (int(x) if x.isdigit() else 999999, x))
    mcfg = load_json(EXAM_MATCH_FILE, {})
    configured = sum(1 for e in ens if get_matched(e, mcfg) in mods or e in mods)
    sep = "="*60
    print(f"\n{sep}")
    print(f"数据概览")
    print(f"{sep}")
    print(f"  学生总数: {len(students)}")
    print(f"  考试次数: {len(ens)}")
    print(f"  班级数量: {len(cls)}")
    print(f"  模块配置: {configured}/{len(ens)} 场考试已配置")
    print(f"  匹配规则: {len(mcfg)} 条")
    if ens: print(f"\n  最新考试: {ens[0]}")
    if cls: print(f"  班级列表: {', '.join(str(c)+'班' for c in cls)}")
    print(f"\n  数据目录: {DATA_DIR}")
    print(f"  配置目录: {EXAM_CONFIGS_DIR}")
    print(f"  导出目录: {EXPORTS_DIR}")

def export_all_excel():
    """生成所有Excel报告"""
    print("\n生成 Excel 报告...")
    try:
        f1 = auto_generate_student_modules_excel()
        f2 = auto_generate_rank_trend_excel()
        f3 = auto_generate_analysis_excel()
        sep = "="*60
        print(f"\n{sep}")
        print(f"全部完成！")
        print(f"{sep}")
        print(f"文件保存在: {EXPORTS_DIR}")
        print(f"  1. {f1.name}")
        print(f"  2. {f2.name}")
        print(f"  3. {f3.name}")
    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  [错误] {e}")

def search_and_show_student(name_or_id):
    """搜索考生并显示其模块情况（包括市级数据）"""
    from openpyxl.styles import PatternFill, Font, Alignment

    print(f"\n{'='*60}")
    print(f"搜索考生: {name_or_id}")
    print(f"{'='*60}")

    # 搜索普通数据
    students = load_json(STUDENTS_FILE)
    municipal_students = load_json(MUNICIPAL_STUDENTS_FILE)

    found_student = None
    is_municipal = False

    # 在普通数据中搜索
    for sid, st in students.items():
        if name_or_id in sid or name_or_id in st.get('name', ''):
            found_student = {'sid': sid, 'data': st, 'exam_type': '普通'}
            break

    # 在市级数据中搜索
    if not found_student:
        for sid, st in municipal_students.items():
            if name_or_id in sid or name_or_id in st.get('name', ''):
                found_student = {'sid': sid, 'data': st, 'exam_type': '市级', 'school': st.get('school', '')}
                is_municipal = True
                break

    if not found_student:
        print(f"  未找到匹配的考生: {name_or_id}")
        return False

    st = found_student['data']
    sid = found_student['sid']
    name = st.get('name', sid)
    cls = st.get('class', '')
    school = st.get('school', '') if is_municipal else ''

    print(f"\n考生信息:")
    print(f"  考号: {sid}")
    print(f"  姓名: {name}")
    print(f"  班级: {cls}")
    if school:
        print(f"  学校: {school}")

    # 显示普通考试数据
    if not is_municipal:
        exams = load_json(EXAMS_FILE)
        mods = load_json(MODULES_FILE)
        exam_match = load_json(EXAM_MATCH_FILE)
        auto = auto_import_modules()
        for nm, c in auto.items():
            if nm not in mods: mods[nm] = c

        ens = sort_exams(list(exams.keys()), reverse=True)
        print(f"\n考试次数: {len(ens)}")
        if ens:
            print(f"  最新考试: {ens[0]}")

    # 显示市级考试数据
    if is_municipal:
        municipal_exams = load_json(MUNICIPAL_EXAMS_FILE)
        municipal_mods = load_json(MUNICIPAL_MODULES_FILE)
        municipal_match = load_json(MUNICIPAL_MATCH_FILE)

        municipal_ens = sort_exams(list(municipal_exams.keys()), reverse=True)
        print(f"\n市级考试次数: {len(municipal_ens)}")
        if municipal_ens:
            print(f"  最新考试: {municipal_ens[0]}")

    # 生成LaTeX卡片
    latex = generate_student_card_latex(sid, name, cls, school, is_municipal)
    if not latex:
        print("  生成LaTeX失败")
        return False

    # 保存LaTeX文件
    EXPORTS_DIR.mkdir(exist_ok=True)
    tex_file = EXPORTS_DIR / f'学生_{name}_{sid}.tex'
    with open(tex_file, 'w', encoding='utf-8') as f:
        f.write(latex)
    print(f"\n  LaTeX 文件已保存: {tex_file}")

    # 尝试编译PDF
    pdf_file = EXPORTS_DIR / f'学生_{name}_{sid}.pdf'
    try:
        xelatex_paths = [
            '/usr/local/texlive/2026/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2025/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2024/bin/universal-darwin/xelatex',
            '/usr/bin/xelatex'
        ]
        xelatex_cmd = None
        for p in xelatex_paths:
            if Path(p).exists():
                xelatex_cmd = p
                break

        if xelatex_cmd:
            result = subprocess.run(
                [xelatex_cmd, '-interaction=nonstopmode', str(tex_file)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, cwd=str(EXPORTS_DIR), timeout=60
            )
            if pdf_file.exists():
                print(f"  PDF 已生成: {pdf_file}")
                return True
            else:
                print(f"  PDF 生成失败（请检查 LaTeX 日志）")
                return False
        else:
            print("  未找到 xelatex，LaTeX 文件已保存")
            return False
    except Exception as e:
        print(f"  PDF 生成出错: {e}")
        return False

def generate_student_card_latex(sid, name, cls, school, is_municipal):
    """生成单个学生的LaTeX卡片"""
    if is_municipal:
        students = load_json(MUNICIPAL_STUDENTS_FILE)
        exams = load_json(MUNICIPAL_EXAMS_FILE)
        mods = load_json(MUNICIPAL_MODULES_FILE)
        exam_match = load_json(MUNICIPAL_MATCH_FILE)
    else:
        students = load_json(STUDENTS_FILE)
        exams = load_json(EXAMS_FILE)
        mods = load_json(MODULES_FILE)
        exam_match = load_json(EXAM_MATCH_FILE)
        auto = auto_import_modules()
        for nm, c in auto.items():
            if nm not in mods: mods[nm] = c

    if sid not in students:
        return None

    st = students[sid]
    st_exams = st.get('exams', {})
    if not st_exams:
        return None

    ens = sort_exams(list(exams.keys()), reverse=True)

    # 如果是普通数据，需要准备年级得分率
    if not is_municipal:
        exam_grade_rates = {}
        for en in ens:
            mkey = get_matched(en, exam_match)
            if mkey in mods:
                exam_grade_rates[mkey] = get_grade_module_rates(en, students, exams, mods, exam_match)

    latex = r'''\documentclass[8pt,a4paper]{ctexart}
\usepackage{geometry}
\geometry{left=0.4cm,right=0.4cm,top=0.4cm,bottom=0.4cm}
\usepackage{array}
\usepackage{booktabs}
\usepackage{longtable}
\usepackage{multicol}
\thispagestyle{empty}
\begin{document}
'''
    # 学生信息标题
    info_line = name
    if cls:
        info_line += r'（' + cls + r'班）'
    if school:
        info_line += r' - ' + school
    latex += r'\begin{center}' + '\n'
    latex += r'\textbf{' + info_line + r'} \\[1ex]' + '\n'
    latex += r'\end{center}' + '\n\n'

    # 按考试分组显示
    for en in ens:
        if en not in st_exams:
            continue

        mkey = get_matched(en, exam_match)
        if mkey not in mods:
            continue

        em = mods[mkey]
        eq = exams[en].get('question_max_scores', {})

        # 获取年级得分率
        if is_municipal:
            grade_rates = get_municipal_grade_module_rates(en, students, exams, mods, exam_match)
        else:
            grade_rates = exam_grade_rates.get(mkey, {})

        # 计算学生该次考试的模块得分率
        sms = get_student_exam_module_rates(st_exams[en], em, eq)

        # 计算相对得分率
        mod_data = []
        for m, sr in sms.items():
            if m in grade_rates and grade_rates[m] > 0:
                relative = sr / grade_rates[m]
                # 难度等级
                if grade_rates[m] < 0.40:
                    difficulty = "难"
                elif grade_rates[m] < 0.60:
                    difficulty = "中"
                elif grade_rates[m] < 0.85:
                    difficulty = "较易"
                else:
                    difficulty = "简单"
                mod_data.append((m, sr, grade_rates[m], relative, difficulty))

        if not mod_data:
            continue

        # 按相对得分率排序
        mod_data.sort(key=lambda x: x[3], reverse=True)

        latex += r'\begin{center}' + '\n'
        latex += r'\textbf{' + en + r'} \\[0.5ex]' + '\n'
        latex += r'\end{center}' + '\n\n'

        latex += r'\begin{longtable}{p{4cm}ccc}' + '\n'
        latex += r'\toprule' + '\n'
        latex += r'模块名称 & 个人得分率 & 年级得分率 & 相对得分率 \\' + '\n'
        latex += r'\midrule' + '\n'
        latex += r'\endhead' + '\n'

        for m, sr, gr, rel, diff in mod_data:
            pstr = f'{sr*100:.0f}\\%'
            gstr = f'{gr*100:.0f}\\%'
            latex += f'{m} & {pstr} & {gstr} & {rel:.2f} \\\\' + '\n'

        latex += r'\bottomrule' + '\n'
        latex += r'\end{longtable}' + '\n\n'
        latex += r'\vspace{1cm}' + '\n\n'

    latex += r'\end{document}' + '\n'
    return latex

def get_municipal_grade_module_rates(exam_name, students, exams, modules, exam_match_config=None, use_v2=True):
    """计算市级数据年级某模块的平均得分率

    Args:
        exam_name: 考试名称
        students: 学生数据
        exams: 考试数据
        modules: 模块配置
        exam_match_config: 考试匹配配置
        use_v2: 是否使用v2算法（每题得分率平均）
    """
    if exam_match_config is None:
        exam_match_config = load_json(MUNICIPAL_MATCH_FILE, {})
    mk = get_matched(exam_name, exam_match_config)
    if mk not in modules:
        if exam_name in modules:
            mk = exam_name
        else:
            return {}
    em = modules[mk]
    eq = exams[exam_name].get('question_max_scores', {})

    if use_v2:
        # v2算法：计算每个学生的每题平均得分率，然后对所有学生求平均
        student_module_rates = {}
        for sid, st in students.items():
            if exam_name not in st.get('exams', {}):
                continue
            ed = st['exams'][exam_name]
            sms = get_student_exam_module_rates_v2(ed, em, eq)
            if sms:
                student_module_rates[sid] = sms

        # 返回每个模块的年级平均得分率（所有学生该模块得分率的平均）
        module_rates = {}
        for m in em.values():
            for mod in get_mod_list(m):
                if mod not in module_rates:
                    module_rates[mod] = []

        for sid, rates in student_module_rates.items():
            for mod, rate in rates.items():
                if mod in module_rates:
                    module_rates[mod].append(rate)

        return {m: sum(rates)/len(rates) if rates else 0 for m, rates in module_rates.items()}
    else:
        # v1算法：总得分/总满分
        ms = {}
        for sid, st in students.items():
            if exam_name not in st.get('exams', {}):
                continue
            ed = st['exams'][exam_name]
            for qn, mod in em.items():
                if qn not in ed.get('question_scores', {}):
                    continue
                sc = ed['question_scores'][qn]
                mx = eq.get(qn, 1)
                for m in get_mod_list(mod):
                    if m not in ms:
                        ms[m] = {'score_sum': 0, 'max_sum': 0}
                    ms[m]['score_sum'] += sc
                    ms[m]['max_sum'] += mx
        return {m: ms[m]['score_sum']/ms[m]['max_sum'] if ms[m]['max_sum'] > 0 else 0 for m in ms}

# ============================================================
# 主菜单
# ============================================================

def main():
    ensure_files()
    while True:
        sep = "="*60
        print(f"""
╔{sep}╗
║  学生考试成绩分析系统  CLI 版本                       ║
║  1. 导入数据                                        ║
║  2. 配对管理（考试 <-> 模块配置）                    ║
║  3. 模块配置（题目 -> 知识模块）                     ║
║  4. 知识树配置（按章节分类模块）                     ║
║  5. 生成 Excel                                      ║
║  6. 生成学生卡片 PDF                                ║
║  7. 市级数据管理                                    ║
║  0. 退出                                           ║
╚{sep}╝""")
        ui = input("\n请选择: ").strip()
        if ui == '0':
            print("再见！"); break
        elif ui == '1':
            while True:
                print(f"\n{sep}\n导入\n{sep}")
                print("  1. 导入考试数据（单个文件）")
                print("  2. 批量导入（从 exams_import 目录）")
                print("  3. 自动导入 exam_configs 目录下的模块配置")
                print("  0. 返回")
                u = input("\n请选择: ").strip()
                if u == '0': break
                elif u == '1':
                    fp = input("  输入文件/文件夹路径: ").strip().strip('"')
                    if fp: import_single_file(fp)
                    else: print("  [错误] 路径不能为空")
                elif u == '2': import_batch()
                elif u == '3': auto_import_configs()
        elif ui == '2':
            while True:
                print(f"\n{sep}\n配对管理\n{sep}")
                print("  1. 查看匹配状态")
                print("  2. 添加/修改匹配")
                print("  3. 删除匹配规则")
                print("  0. 返回")
                u = input("\n请选择: ").strip()
                if u == '0': break
                elif u == '1': show_match_status()
                elif u == '2': configure_match()
                elif u == '3': remove_match()
        elif ui == '3':
            show_modules_overview()
            print("  1. 配置某次考试的题目模块（传统方式）")
            print("  2. 配置某次考试的题目模块（数字选择方式）")
            print("  0. 返回")
            u = input("\n请选择: ").strip()
            if u == '1': configure_exam_modules()
            elif u == '2': config_modules_by_number()
        elif ui == '4':
            configure_knowledge_tree()
        elif ui == '5':
            export_all_excel()
        elif ui == '6':
            students = load_json(STUDENTS_FILE)
            cls = sorted(set(st.get('class', '') for st in students.values() if st.get('class')),
                         key=lambda x: (int(x) if x.isdigit() else 999999, x))
            if cls:
                print(f"\n选择班级（直接回车=全部）:")
                for i, c in enumerate(cls, 1): print(f"  {i}. {c}班")
                u = input("请选择: ").strip()
                cid = cls[int(u)-1] if u.isdigit() and 1 <= int(u) <= len(cls) else ''
            else:
                cid = ''
            generate_student_cards_pdf(cid)
        elif ui == '7': show_data_status()
        elif ui == '8':
            # 市级数据菜单
            while True:
                print(f"\n{sep}\n市级数据管理\n{sep}")
                print("  1. 导入市级数据（单个文件）")
                print("  2. 批量导入市级数据")
                print("  3. 查看市级数据状态")
                print("  4. 市级数据考试匹配")
                print("  5. 配置市级考试模块（数字选择方式）")
                print("  6. 生成市级数据 Excel")
                print("  7. 生成市级学生卡片 PDF")
                print("  8. 按学校查看学生")
                print("  9. 搜索考生并查看模块情况")
                print("  0. 返回")
                u = input("\n请选择: ").strip()
                if u == '0': break
                elif u == '1':
                    fp = input("  输入市级数据Excel文件路径: ").strip().strip('"')
                    if fp: import_municipal_file(fp)
                    else: print("  [错误] 路径不能为空")
                elif u == '2': import_municipal_batch()
                elif u == '3': show_municipal_status()
                elif u == '4': configure_municipal_match()
                elif u == '5': config_modules_by_number(is_municipal=True)
                elif u == '6': export_municipal_excel()
                elif u == '7':
                    students = load_json(MUNICIPAL_STUDENTS_FILE)
                    schools = get_schools()
                    if schools:
                        print(f"\n选择学校:")
                        for i, s in enumerate(schools, 1): print(f"  {i}. {s}")
                        print(f"  0. 返回")
                        u = input("\n请选择: ").strip()
                        if u == '0': pass
                        elif u.isdigit() and 1 <= int(u) <= len(schools):
                            school = schools[int(u)-1]
                            # 选择学校后，询问是否按班级筛选
                            classes = sorted(set(s.get('class', '') for s in students.values() if s.get('school', '') == school and s.get('class')),
                                             key=lambda x: (int(x) if x.isdigit() else 999999, x))
                            if classes:
                                print(f"\n选择班级（直接回车=全部班级）:")
                                for i, c in enumerate(classes, 1): print(f"  {i}. {c}班")
                                print(f"  0. 全部班级")
                                u2 = input("\n请选择: ").strip()
                                if u2 == '0':
                                    generate_municipal_cards_pdf(school, '')
                                elif u2.isdigit() and 1 <= int(u2) <= len(classes):
                                    generate_municipal_cards_pdf(school, classes[int(u2)-1])
                            else:
                                generate_municipal_cards_pdf(school, '')
                    else:
                        print("  未找到学校数据")
                elif u == '8':
                    schools = get_schools()
                    if schools:
                        print(f"\n选择学校:")
                        for i, s in enumerate(schools, 1): print(f"  {i}. {s}")
                        u = input("请选择: ").strip()
                        if u.isdigit() and 1 <= int(u) <= len(schools):
                            school = schools[int(u)-1]
                            show_municipal_students_by_school(school)
                    else:
                        print("  未找到学校数据")
                elif u == '9':
                    name = input("  输入考生姓名或考号: ").strip()
                    if name:
                        search_and_show_student(name)

def show_municipal_status():
    """查看市级数据状态"""
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    mods = load_json(MUNICIPAL_MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    ens = sort_exams(list(exams.keys()), reverse=True)
    mcfg = load_json(MUNICIPAL_MATCH_FILE, {})
    configured = sum(1 for e in ens if get_matched(e, mcfg) in mods or e in mods)

    # 获取学校列表
    schools = get_schools()

    sep = "="*60
    print(f"\n{sep}")
    print(f"市级数据概览")
    print(f"{sep}")
    print(f"  学生总数: {len(students)}")
    print(f"  考试次数: {len(ens)}")
    print(f"  学校数量: {len(schools)}")
    if schools:
        print(f"  学校列表:")
        for s in schools[:5]:
            print(f"    - {s}")
        if len(schools) > 5:
            print(f"    ... 共{len(schools)}所")
    print(f"  模块配置: {configured}/{len(ens)} 场考试已配置")
    print(f"  匹配规则: {len(mcfg)} 条")
    if ens:
        print(f"\n  最新考试: {ens[0]}")
    print(f"\n  数据目录: {MUNICIPAL_DIR}")

def configure_municipal_match():
    """配置市级数据考试匹配"""
    cfg = load_json(MUNICIPAL_MATCH_FILE, {})
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    mods = load_json(MUNICIPAL_MODULES_FILE)
    auto = auto_import_modules()
    all_mods = dict(mods)
    for nm, c in auto.items():
        if nm not in all_mods: all_mods[nm] = c
    ens = sort_exams(list(exams.keys())); mns = sort_exams(list(all_mods.keys()))
    unmatched_e = [e for e in ens if e not in all_mods]
    if not unmatched_e:
        print("\n  所有考试都已匹配"); return
    print(f"\n未匹配 ({len(unmatched_e)}):")
    for i, e in enumerate(unmatched_e, 1): print(f"  {i}. {e}")
    print(f"\n可用的模块配置 ({len(mns)}):")
    for i, m in enumerate(mns, 1): print(f"  {i}. {m}")
    print("\n  输入: 考试序号 模块配置序号 (如 1 2)，q退出")
    while True:
        ui = input("\n请输入: ").strip()
        if ui.lower() == 'q': break
        parts = ui.split()
        if len(parts) != 2: print("  [错误] 格式: 考试序号 模块配置序号"); continue
        try:
            ei = int(parts[0]) - 1; mi = int(parts[1]) - 1
            if 0 <= ei < len(unmatched_e) and 0 <= mi < len(mns):
                cfg[unmatched_e[ei]] = mns[mi]; print(f"  [成功] {unmatched_e[ei]} -> {mns[mi]}")
            else: print("  [错误] 序号超出范围")
        except ValueError: print("  [错误] 请输入数字")
    save_json(MUNICIPAL_MATCH_FILE, cfg); print(f"\n  已保存 {len(cfg)} 条")

def auto_generate_municipal_student_modules_excel():
    """生成市级数据学生模块相对得分率Excel"""
    from openpyxl.styles import PatternFill, Font, Alignment

    students = load_json(MUNICIPAL_STUDENTS_FILE)
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    mods = load_json(MUNICIPAL_MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(MUNICIPAL_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)

    if not ens:
        print("  没有市级考试数据")
        return None

    # 计算年级模块得分率
    print("  计算年级模块得分率...")
    exam_grade_rates = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            exam_grade_rates[mkey] = get_municipal_grade_module_rates(en, students, exams, mods, exam_match)

    # 获取所有涉及的模块
    all_inv_mods = set()
    for sid, st in students.items():
        for en in ens:
            if en not in st.get('exams', {}): continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            em = mods[mkey]; ed = st['exams'][en]
            for qn, mlist in em.items():
                if qn in ed.get('question_scores', {}):
                    for m in get_mod_list(mlist): all_inv_mods.add(m)

    sorted_mods = []

    # 按知识树顺序添加模块
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)
    for ch, module in available_modules:
        if module in all_inv_mods:
            sorted_mods.append(module)

    # 添加不在知识树中的新模块
    for m in all_inv_mods:
        if m not in sorted_mods:
            sorted_mods.append(m)

    if not sorted_mods:
        print("  没有模块数据")
        return None

    wb = openpyxl.Workbook()

    # ===== 综合平均 Sheet =====
    print("  生成市级综合平均 Sheet...")
    ws = wb.active
    ws.title = '综合平均'
    headers = ['考号', '姓名', '学校', '班级'] + sorted_mods
    ws.append(headers)

    for sid, st in students.items():
        st_exams = st.get('exams', {})
        if not st_exams: continue
        mod_rate_sum = {}; mod_cnt = {}
        for en in ens:
            if en not in st_exams: continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            ed = st_exams[en]; em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = exam_grade_rates.get(mkey, {})
            item_rates = get_student_exam_module_rates_v2(ed, em, eq)
            for m, item_rate in item_rates.items():
                if gr.get(m, 0) > 0:
                    relative_rate = item_rate / gr[m]
                    mod_rate_sum[m] = mod_rate_sum.get(m, 0) + relative_rate
                    mod_cnt[m] = mod_cnt.get(m, 0) + 1
        row = [sid, st.get('name', ''), st.get('school', ''), st.get('class', '')]
        for m in sorted_mods:
            if mod_cnt.get(m, 0) > 0:
                avg = round(mod_rate_sum[m] / mod_cnt[m], 2)
                row.append(avg)
            else:
                row.append('')
        ws.append(row)

    # ===== 每次考试 Sheet =====
    print("  生成市级各次考试 Sheet...")
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey not in mods: continue
        em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
        gr = exam_grade_rates.get(mkey, {})
        ex_sorted = _sorted_modules_for_exam(en)
        if not ex_sorted: continue

        ws2 = wb.create_sheet(title=en[:30])
        headers2 = ['考号', '姓名', '学校', '班级'] + ex_sorted
        ws2.append(headers2)

        for sid, st in students.items():
            st_exams = st.get('exams', {})
            if en not in st_exams: continue
            ed = st_exams[en]
            row = [sid, st.get('name', ''), st.get('school', ''), st.get('class', '')]
            for m in ex_sorted:
                item_rate = get_student_exam_module_rates_v2(ed, em, eq).get(m, 0)
                relative_rate = item_rate / gr.get(m, 0) if gr.get(m, 0) > 0 else ''
                if relative_rate != '':
                    row.append(round(relative_rate, 2))
                else:
                    row.append('')
            ws2.append(row)

    for r in range(2, ws.max_row + 1):
        for c in range(5, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value not in (None, ''):
                try:
                    v = float(cell.value)
                    if v > 1.1:
                        cell.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
                        cell.font = Font(color='006100')
                    elif v < 0.9:
                        cell.fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                        cell.font = Font(color='9C0006')
                    else:
                        cell.fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
                        cell.font = Font(color='9C6500')
                except: pass

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '市级数据_学生模块相对得分率.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def generate_municipal_cards_pdf(school='', class_id=''):
    """生成市级学生卡片PDF

    Args:
        school: 学校名称，空字符串表示全部学校
        class_id: 班级ID，空字符串表示该学校全部班级
    """
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    mods = load_json(MUNICIPAL_MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(MUNICIPAL_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)

    # 先按学校筛选
    if school:
        csts = {sid: s for sid, s in students.items() if s.get('school', '') == school}
    else:
        csts = students

    # 再按班级筛选
    if class_id:
        csts = {sid: s for sid, s in csts.items() if s.get('class', '') == class_id}

    if not csts:
        print("  没有学生数据")
        return

    # 计算年级模块得分率
    all_gmr = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            all_gmr[mkey] = get_municipal_grade_module_rates(en, students, exams, mods, exam_match)

    latex = r'''\documentclass[8pt,a4paper]{ctexart}
\usepackage{geometry}
\geometry{left=0.4cm,right=0.4cm,top=0.4cm,bottom=0.4cm}
\usepackage{array}
\usepackage{booktabs}
\usepackage{longtable}
\thispagestyle{empty}
\begin{document}
'''
    for sid, st in csts.items():
        name = st.get('name', sid); cls_nm = st.get('class', ''); school_nm = st.get('school', '')
        st_exams = st.get('exams', {})
        if not st_exams: continue
        mod_info = {}
        for en in ens:
            if en not in st_exams: continue
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            ed = st_exams[en]; em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = all_gmr.get(mkey, {})
            sms = get_student_exam_module_rates_v2(ed, em, eq)
            for m, sr in sms.items():
                if m not in mod_info: mod_info[m] = {'personal_rates': [], 'grade_rates': []}
                mod_info[m]['personal_rates'].append(sr)
                mod_info[m]['grade_rates'].append(gr.get(m, 0))
        avg_data = {}
        for m, v in mod_info.items():
            if v['personal_rates'] and v['grade_rates']:
                avg_personal = sum(v['personal_rates']) / len(v['personal_rates'])
                avg_grade = sum(v['grade_rates']) / len(v['grade_rates'])
                avg_relative = avg_personal / avg_grade if avg_grade > 0 else 0
                if avg_grade < 0.40: difficulty = "难"
                elif avg_grade < 0.60: difficulty = "中"
                elif avg_grade < 0.85: difficulty = "较易"
                else: difficulty = "简单"
                avg_data[m] = (avg_personal, avg_relative, difficulty)
        sorted_m = sorted(avg_data.items(), key=lambda x: x[1][1], reverse=True)

        latex += r'\multicolumn{4}{l}{\textbf{' + name + r'}（' + cls_nm + r'班' + (r' - ' + school_nm if school_nm else '') + r'）} \\[1ex]' + '\n'

        latex += r'\begin{longtable}{p{5cm}cccc}' + '\n'
        latex += r'\toprule' + '\n'
        latex += r'模块名称 & 个人得分率 & 年级得分率 & 相对得分率 & 难度等级 \\' + '\n'
        latex += r'\midrule' + '\n'
        latex += r'\endhead' + '\n'
        for m, (pavg, ravg, difficulty) in sorted_m:
            if ravg > 0:
                pstr = f'{pavg*100:.0f}\\%'
                gstr = f'{pavg/ravg*100:.0f}\\%'
                latex += f'{m} & {pstr} & {gstr} & {ravg:.2f} & {difficulty} \\\\' + '\n'
        latex += r'\bottomrule' + '\n'
        latex += r'\end{longtable}' + '\n\n'
        latex += r'\clearpage' + '\n\n'

    latex += r'\end{document}' + '\n'

    EXPORTS_DIR.mkdir(exist_ok=True)
    if school and class_id:
        # 班级名称可能已经包含"班"字
        class_name = class_id if class_id.endswith('班') else f'{class_id}班'
        file_name = f'{school}_{class_name}'
    elif school:
        file_name = school
    else:
        file_name = '全部学校'
    tex_file = EXPORTS_DIR / f'市级学生卡片_{file_name}.tex'
    pdf_file = EXPORTS_DIR / f'市级学生卡片_{file_name}.pdf'
    with open(tex_file, 'w', encoding='utf-8') as f: f.write(latex)

    try:
        xelatex_paths = [
            '/usr/local/texlive/2026/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2025/bin/universal-darwin/xelatex',
            '/usr/local/texlive/2024/bin/universal-darwin/xelatex',
            '/usr/bin/xelatex', '/usr/bin/pdflatex'
        ]
        xelatex_cmd = None
        for p in xelatex_paths:
            if Path(p).exists(): xelatex_cmd = p; break
        if xelatex_cmd:
            result = subprocess.run(
                [xelatex_cmd, '-interaction=nonstopmode', str(tex_file)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, cwd=str(EXPORTS_DIR), timeout=60
            )
            if pdf_file.exists():
                print(f"  PDF 已生成: {pdf_file}"); return pdf_file
            else:
                print(f"  PDF 生成失败（请检查 LaTeX 日志）"); return tex_file
        else:
            print("  未找到 xelatex，LaTeX 文件已保存"); return tex_file
    except Exception as e:
        print(f"  PDF 生成出错: {e}"); return tex_file

def show_municipal_students_by_school(school):
    """按学校显示学生列表"""
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    csts = {sid: s for sid, s in students.items() if s.get('school', '') == school}

    print(f"\n{'='*60}")
    print(f"学校: {school}")
    print(f"{'='*60}")
    print(f"学生数: {len(csts)}\n")

    for sid, st in sorted(csts.items(), key=lambda x: (x[1].get('class', ''), x[1].get('name', ''))):
        print(f"  {sid} {st.get('name', '')} {st.get('class', '')}")

def auto_generate_municipal_rank_trend_excel():
    """生成市级数据学生排名趋势Excel"""
    from openpyxl.styles import PatternFill, Font
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    ens = sort_exams(list(exams.keys()), reverse=True)

    if not ens:
        print("  没有市级考试数据")
        return None

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '排名趋势'
    # 市级数据没有class_rank字段，只显示学生基本信息和总分
    headers = ['考号', '姓名', '学校', '班级'] + ens
    ws.append(headers)

    for sid, st in students.items():
        st_exams = st.get('exams', {})
        if not st_exams: continue
        row = [sid, st.get('name', ''), st.get('school', ''), st.get('class', '')]
        for en in ens:
            if en in st_exams:
                score = st_exams[en].get('total_score', '')
                row.append(score if score else '')
            else:
                row.append('')
        ws.append(row)

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '市级数据_排名趋势.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def auto_generate_municipal_analysis_excel():
    """生成市级数据学校模块对比Excel（每个学校一列）"""
    from openpyxl.styles import PatternFill, Font, Alignment
    students = load_json(MUNICIPAL_STUDENTS_FILE)
    exams = load_json(MUNICIPAL_EXAMS_FILE)
    mods = load_json(MUNICIPAL_MODULES_FILE)
    auto = auto_import_modules()
    for nm, c in auto.items():
        if nm not in mods: mods[nm] = c
    exam_match = load_json(MUNICIPAL_MATCH_FILE, {})
    ens = sort_exams(list(exams.keys()), reverse=True)

    # 计算年级每个模块的每题平均得分率
    all_gmr = {}
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            all_gmr[mkey] = get_municipal_grade_module_rates(en, students, exams, mods, exam_match, use_v2=True)

    all_mod_names = set()
    for en in ens:
        mkey = get_matched(en, exam_match)
        if mkey in mods:
            for ml in mods[mkey].values():
                for m in get_mod_list(ml): all_mod_names.add(m)

    sorted_mods = []

    # 按知识树顺序添加模块
    available_modules = get_all_modules_from_tree(KNOWLEDGE_TREE)
    for ch, module in available_modules:
        if module in all_mod_names:
            sorted_mods.append(module)

    # 添加不在知识树中的新模块
    for m in all_mod_names:
        if m not in sorted_mods:
            sorted_mods.append(m)

    # 获取学校列表
    schools = get_schools()

    # 第一次遍历计算每个学校每个模块的平均相对得分率
    school_mod_rel = {}  # school -> {module: relative_rate}
    school_avg_scores = {}  # school -> average total score
    for school in schools:
        csts = {sid: s for sid, s in students.items() if str(s.get('school', '')) == str(school)}

        # 计算学校平均总分（从exams中计算所有考试的平均分）
        all_scores = []
        for sid, s in csts.items():
            exams_data = s.get('exams', {})
            for en, ed in exams_data.items():
                score = ed.get('total_score', 0)
                if score > 0:
                    all_scores.append(score)
        school_avg_scores[school] = sum(all_scores) / len(all_scores) if all_scores else 0

        school_exam_rel_rates = {}  # mkey -> {module: relative_rate}
        for en in ens:
            mkey = get_matched(en, exam_match)
            if mkey not in mods: continue
            em = mods[mkey]; eq = exams[en].get('question_max_scores', {})
            gr = all_gmr.get(mkey, {})
            school_item_rates = {}  # module -> [relative_rates]
            for sid, s in csts.items():
                if en not in s.get('exams', {}): continue
                ed = s['exams'][en]
                item_rates = get_student_exam_module_rates_v2(ed, em, eq)
                for m, item_rate in item_rates.items():
                    if m not in school_item_rates:
                        school_item_rates[m] = []
                    if gr.get(m, 0) > 0:
                        relative_rate = item_rate / gr[m]
                        school_item_rates[m].append(relative_rate)
            school_exam_rates = {}
            for m, rates in school_item_rates.items():
                if rates:
                    school_exam_rates[m] = sum(rates) / len(rates)
            school_exam_rel_rates[mkey] = school_exam_rates
        # 综合所有考试的相对得分率
        ms = {}; mc = {}
        for mkey, mr in school_exam_rel_rates.items():
            for m, v in mr.items():
                ms[m] = ms.get(m, 0) + v; mc[m] = mc.get(m, 0) + 1
        school_mod_rel[school] = {m: ms[m]/mc[m] if mc[m] > 0 else 0 for m in ms}

    # 按平均总分从高到低排序学校
    schools = sorted(schools, key=lambda s: school_avg_scores[s], reverse=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '学校模块对比'
    headers = ['', '模块'] + schools
    ws.append(headers)

    # 添加数据行 - 第一列显示章节（相同章节只显示一次），第二列显示模块名称
    prev_ch = None
    for m in sorted_mods:
        ch = get_chapter(m)
        ch_disp = ch.split()[0] if ch else ''
        if ch != prev_ch:
            ch_disp_row = ch_disp
            prev_ch = ch
        else:
            ch_disp_row = ''
        row = [ch_disp_row, m]
        for school in schools:
            v = school_mod_rel.get(school, {}).get(m, 0)
            row.append(round(v, 2) if v > 0 else '')
        ws.append(row)

    # 合并同章节的行
    ch_ranges = []
    cur_ch_start = None
    cur_ch = None
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v:
            if cur_ch is not None and cur_ch_start is not None:
                ch_ranges.append((cur_ch_start, r-1, cur_ch))
            cur_ch = v
            cur_ch_start = r
    if cur_ch_start is not None:
        ch_ranges.append((cur_ch_start, ws.max_row, cur_ch))
    for s, e, c in ch_ranges:
        if e > s:
            ws.merge_cells(start_row=s, start_column=1, end_row=e, end_column=1)
            ws.cell(row=s, column=1).alignment = Alignment(vertical='center')

    # 应用样式
    for r in range(2, ws.max_row + 1):
        for c_idx in range(2, len(schools) + 2):
            cell = ws.cell(row=r, column=c_idx)
            if cell.value not in (None, ''):
                try:
                    v = float(cell.value)
                    if v > 1.1:
                        cell.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
                        cell.font = Font(color='006100')
                    elif v < 0.9:
                        cell.fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                        cell.font = Font(color='9C0006')
                    else:
                        cell.fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
                        cell.font = Font(color='9C6500')
                except: pass

    EXPORTS_DIR.mkdir(exist_ok=True)
    out = EXPORTS_DIR / '市级数据_学校模块对比.xlsx'
    wb.save(out)
    print(f"  已保存: {out}")
    return out

def export_municipal_excel():
    """生成市级数据Excel报告（三个文件）"""
    print("\n生成市级数据 Excel 报告...")
    try:
        f1 = auto_generate_municipal_student_modules_excel()
        f2 = auto_generate_municipal_rank_trend_excel()
        f3 = auto_generate_municipal_analysis_excel()
        sep = "="*60
        print(f"\n{sep}")
        print(f"全部完成！")
        print(f"{sep}")
        print(f"文件保存在: {EXPORTS_DIR}")
        print(f"  1. {f1.name if f1 else '学生模块相对得分率.xlsx'}")
        print(f"  2. {f2.name if f2 else '排名趋势.xlsx'}")
        print(f"  3. {f3.name if f3 else '班级模块对比.xlsx'}")
    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  [错误] {e}")

def configure_knowledge_tree():
    """配置知识树（章节 -> 模块）"""
    tree_file = EXAM_CONFIGS_DIR / 'zhishu_tree.json'

    # 加载当前知识树
    current_tree = load_knowledge_tree()

    print(f"\n{'='*60}")
    print(f"知识树配置")
    print(f"{'='*60}")
    print(f"当前知识树包含 {len(current_tree)} 个章节")
    print(f"配置文件: {tree_file}")

    # 显示当前知识树结构
    if current_tree:
        print("\n当前知识树结构:")
        for i, (ch, modules) in enumerate(current_tree.items(), 1):
            mod_count = len(modules) if isinstance(modules, dict) else len(modules)
            print(f"  {i}. {ch} ({mod_count} 个模块)")
    else:
        print("\n  [提示] 当前知识树为空，支持不按章节分类的学科")

    print(f"\n{'='*60}")
    print(f"操作说明")
    print(f"{'='*60}")
    print("  1. 编辑知识树文件")
    print("     直接编辑 exam_configs/zhishu_tree.json 文件")
    print("     JSON 格式: \"章节名称\": [\"模块1\", \"模块2\", ...]")
    print("")
    print("  2. 查看示例配置")
    print("     参考 exam_configs/zhishu_tree.json 文件中的注释")
    print("")
    print("  3. 使用默认物理知识树")
    print("     删除 zhishu_tree.json 文件，系统将使用内置物理知识树")
    print("")
    print("  0. 返回")

    while True:
        u = input("\n请选择: ").strip()
        if u == '0':
            break
        elif u == '1':
            print(f"\n正在打开知识树文件: {tree_file}")
            print("提示: 请用文本编辑器编辑该文件，保存后重新选择此菜单刷新")
            print("      JSON 格式示例:")
            print('      {')
            print('        "第一章 运动的描述": ["实验一", "描述运动的基本概念", "匀变速直线运动"],')
            print('        "第二章 相互作用": ["重力", "弹力", "摩擦力"]')
            print('      }')
            try:
                # Windows 和 macOS 都支持的打开方式
                import os
                if os.name == 'nt':  # Windows
                    os.system(f'start notepad.exe "{tree_file}"')
                else:  # macOS / Linux
                    os.system(f'open "{tree_file}"')
            except Exception as e:
                print(f"  [错误] 无法打开文件: {e}")
        elif u == '2':
            print("\n示例配置:")
            print("  物理 (按章节):")
            print('    {')
            print('      "第一章 运动的描述": ["实验一", "描述运动的基本概念", "匀变速直线运动"],')
            print('      "第二章 相互作用": ["重力", "弹力", "摩擦力"]')
            print('    }')
            print("")
            print("  数学 (按章节):")
            print('    {')
            print('      "必修一": ["集合", "函数的概念与性质", "指数函数"],')
            print('      "必修二": ["复数", "立体几何初步", "统计"]')
            print('    }')
            print("")
            print("  英语/语文 (不按章节):")
            print('    {}')
        elif u == '3':
            if tree_file.exists():
                try:
                    tree_file.unlink()
                    print(f"  [成功] 已删除 {tree_file.name}，将使用默认物理知识树")
                    global KNOWLEDGE_TREE
                    KNOWLEDGE_TREE = load_knowledge_tree()
                except Exception as e:
                    print(f"  [错误] 删除文件失败: {e}")
            else:
                print("  [提示] 文件不存在，已使用默认知识树")

if __name__ == '__main__':
    main()
