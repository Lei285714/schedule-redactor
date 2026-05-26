# -*- coding: utf-8 -*-
"""
课表内容处理工具 v1.0
Schedule Content Processing Tool v1.0

基于 PyQt6 + PyQt-Fluent-Widgets 构建，提供 Windows 11 风格的桌面界面。

功能概述：
    - 批量去除课表中的教师姓名
    - 按课程类型保留或剔除特定课程
    - 支持 .xlsx / .xls 两种格式，可保持原格式输出
    - 提供保护词机制，避免长课程名被关键词意外截断
    - 中英双语界面，主题与强调色可跟随 Windows 系统

依赖安装：
    pip install PyQt6 PyQt-Fluent-Widgets openpyxl pandas xlrd==2.0.1 xlwt

运行：
    python schedule_processor_v1.0.py
"""

import os
import re
import sys
import json
import tempfile

# 重量级依赖采用可选导入：缺失时设为 None，由启动后的依赖检查弹出友好提示，
# 而不是在 import 阶段就抛出未捕获的异常导致窗口完全无法启动。
try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    import pandas as pd
except ImportError:
    pd = None

# --- Windows 注册表与 DPI 相关 ---
import ctypes
try:
    import winreg
except ImportError:
    winreg = None

# --- Qt / qfluentwidgets ---
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QSize
from PyQt6.QtGui import QColor, QIcon
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QFileDialog, QButtonGroup, QFrame,
)

from qfluentwidgets import (
    FluentWindow, NavigationItemPosition, FluentIcon,
    PushButton, PrimaryPushButton, TransparentToolButton,
    LineEdit, TextEdit,
    CheckBox, SwitchButton, RadioButton,
    ComboBox,
    BodyLabel, StrongBodyLabel, SubtitleLabel, TitleLabel, CaptionLabel,
    CardWidget,
    SingleDirectionScrollArea,
    InfoBar, InfoBarPosition,
    MessageBox, MessageBoxBase,
    IndeterminateProgressBar,
    setTheme, Theme, setThemeColor,
    IndicatorPosition,
)

# --- 配置文件路径 ---
CONFIG_FILE = 'config.json'
TEACHERS_FILE = 'teachers.txt'
COURSE_RULES_FILE = 'course_rules.json'

# 默认教师名单——示例数据，首次运行时写入 teachers.txt，可在「设置」页中修改
DEFAULT_TEACHER_LIST = [
    "张三", "李四", "王二麻子",
]

# 默认课程识别规则——示例数据，首次运行时写入 course_rules.json，可在「设置」页中修改
# 每个课程类型独立维护：
#     keywords          用于匹配该类型课程的关键词
#     protected_words   不应被关键词截断的完整短语，匹配时整段保留
DEFAULT_COURSE_RULES = {
    "course_types": [
        {
            "id": "1",
            "name": "语数英",
            "keywords": ["语文", "数学", "英语"],
            "protected_words": ["英语角", "数学社"]
        },
        {
            "id": "2",
            "name": "美术音乐",
            "keywords": ["美术", "音乐"],
            "protected_words": ["音乐剧", "美术鉴赏"]
        }
    ]
}

# --- 语言包 ---
LANG = {
    'zh': {
        'app_title': '课表处理工具',
        'main_title': '课表内容处理工具',
        'home_nav': '首页',
        'settings_nav': '设置',
        'back': '返回',
        'settings': '设置',
        'browse': '浏览',
        'start_process': '开始处理',
        'save_settings': '保存设置',
        'reset_default': '恢复默认',
        'select_file': '选择文件',
        'file_placeholder': '请选择 Excel 文件...',
        'process_options': '处理选项',
        'options_col_type_name': '课程类型',
        'options_col_action_none': '不处理',
        'options_col_action_keep': '仅保留此类',
        'options_col_action_remove': '去除此类',
        'options_no_types': '暂无课程类型，请在设置中添加',
        'options_click_hint': '提示：点击类型名称可查看该类型的关键词与示例',
        'options_select_all_none': '全部不处理',
        'options_select_all_keep': '全部保留',
        'options_select_all_remove': '全部去除',
        'remove_teachers': '去除教师姓名',
        'keep_evening': '保留晚自习的教师名单',
        'keep_format': '保持原文件格式',
        'settings_title': '设置',
        'appearance': '外观',
        'theme_mode': '主题模式',
        'system': '跟随系统',
        'light': '浅色',
        'dark': '深色',
        'use_accent': '跟随系统主题色',
        'current_accent': '当前系统主题色',
        'language_setting': '语言',
        'teacher_list': '教师名单',
        'teacher_hint': '每行输入一个教师姓名',
        'course_rules': '课程识别规则',
        'course_rules_hint': '可自由添加任意多个课程类型，每个类型独立维护关键词',
        'add_course_type': '新建课程类型',
        'rename_type': '重命名',
        'delete_type': '删除',
        'rename_dialog_title': '重命名课程类型',
        'rename_dialog_prompt': '请输入新名称',
        'delete_confirm_title': '确认删除',
        'delete_confirm_message': '确定要删除“{name}”吗？',
        'default_type_name_template': '课程类型 {n}',
        'type_keywords_hint': '每行一个关键词，用于识别该类型的课程',
        'type_protected_label': '保护词',
        'type_protected_hint': '每行一个，列在此处的文本会被原样保留；其中出现的关键词不会触发匹配。例如把「英语角」加进语数英类的保护词，可避免「英语」关键词把整段课程名截掉。',
        'no_types_in_settings': '当前没有课程类型，点击下方按钮新建一个',
        'usage_title': '使用说明',
        'usage_text': (
            '【快速上手】\n\n'
            '1. 点击「浏览」选择课表文件，支持 .xlsx 和 .xls\n\n'
            '2. 在「处理选项」中为每个课程类型选择动作\n\n'
            '3. 按需勾选下方三个开关\n\n'
            '4. 点击「开始处理」，处理后的文件会保存在原文件同目录，'
            '文件名后追加「_已处理」\n\n'
            '【三种课程动作】\n\n'
            '• 不处理：保留该类型全部内容\n\n'
            '• 仅保留此类：白名单模式，只输出此类型的行；'
            '多个类型同时勾选时取并集\n\n'
            '• 去除此类：从单元格中将该类型关键词及其右侧文字一并截除\n\n'
            '【晚自习处理】\n\n'
            '• 晚自习单元格指只包含教师姓名、无任何课程信息的单元格\n\n'
            '• 勾选「保留晚自习的教师名单」后，这类单元格不会被处理\n\n'
            '【设置页可调整】\n\n'
            '• 教师名单：每行一个姓名，决定哪些字符串视为教师名\n\n'
            '• 课程类型：可新建/重命名/删除，自由维护关键词\n\n'
            '• 保护词：列在此处的短语永远整段保留，'
            '内部即便含有关键词也不会触发匹配，'
            '可避免「英语角」被「英语」截断之类的误伤\n\n'
            '【外观】\n\n'
            '• 支持浅色/深色/跟随系统三种主题\n\n'
            '• 可跟随 Windows 系统强调色\n\n'
            '• 中英双语随时切换'
        ),
        'ready': '准备就绪',
        'processing': '正在处理...',
        'file_selected': '已选择文件',
        'converting': '正在转换 .xls 文件格式...',
        'complete': '处理完成',
        'failed': '处理失败',
        'settings_saved': '设置已保存',
        'rules_reset': '规则已恢复默认',
        'success': '成功',
        'error': '错误',
        'warning': '警告',
        'select_file_warning': '请先选择一个 Excel 文件',
        'complete_message': '处理完成！文件已保存至：\n',
        'failed_message': '处理失败：\n',
        'missing_libs': '缺少必要的库，请安装：\n\npip install ',
        'xlrd_missing_error': '需要安装 xlrd 库来读取 .xls 文件。请运行：pip install xlrd==2.0.1',
        'xls_convert_error': '转换 .xls 文件时出错：',
        'xlwt_missing_error': '未安装 xlwt 库，无法保存为 .xls 格式。文件已自动保存为 .xlsx。',
        'reset_confirm': '确定要恢复默认课程识别规则吗？',
        'select_file_title': '选择课表文件',
        'excel_files': 'Excel 文件 (*.xlsx *.xls)',
        'all_files': '所有文件 (*)',
        'ok': '确定',
        'cancel': '取消',
        'version': 'Version 1.0',
    },
    'en': {
        'app_title': 'Schedule Processor',
        'main_title': 'Schedule Content Processing Tool',
        'home_nav': 'Home',
        'settings_nav': 'Settings',
        'back': 'Back',
        'settings': 'Settings',
        'browse': 'Browse',
        'start_process': 'Start Processing',
        'save_settings': 'Save Settings',
        'reset_default': 'Reset to Default',
        'select_file': 'Select File',
        'file_placeholder': 'Please select an Excel file...',
        'process_options': 'Processing Options',
        'options_col_type_name': 'Course Type',
        'options_col_action_none': 'No Action',
        'options_col_action_keep': 'Keep Only',
        'options_col_action_remove': 'Remove',
        'options_no_types': 'No course types defined. Add some in Settings.',
        'options_click_hint': 'Tip: click a type name to see its keywords and an example',
        'options_select_all_none': 'No Action for All',
        'options_select_all_keep': 'Keep All',
        'options_select_all_remove': 'Remove All',
        'remove_teachers': 'Remove teacher names',
        'keep_evening': 'Keep teacher names in evening study',
        'keep_format': 'Keep original file format',
        'settings_title': 'Settings',
        'appearance': 'Appearance',
        'theme_mode': 'Theme Mode',
        'system': 'System',
        'light': 'Light',
        'dark': 'Dark',
        'use_accent': 'Follow system accent color',
        'current_accent': 'Current system accent color',
        'language_setting': 'Language',
        'teacher_list': 'Teacher List',
        'teacher_hint': 'Enter one teacher name per line',
        'course_rules': 'Course Recognition Rules',
        'course_rules_hint': 'You can add as many course types as you like; each has its own keyword list',
        'add_course_type': '+ New Course Type',
        'rename_type': 'Rename',
        'delete_type': 'Delete',
        'rename_dialog_title': 'Rename Course Type',
        'rename_dialog_prompt': 'Enter new name',
        'delete_confirm_title': 'Confirm Delete',
        'delete_confirm_message': 'Are you sure you want to delete "{name}"?',
        'default_type_name_template': 'Course Type {n}',
        'type_keywords_hint': 'One keyword per line, used to identify courses of this type',
        'type_protected_label': 'Protected Words',
        'type_protected_hint': 'One per line. Text listed here is kept as-is; keywords matched within these spans are ignored. For example, adding "英语角" to the 语数英 type prevents the "英语" keyword from cutting off the whole course name.',
        'no_types_in_settings': 'No course types yet. Click the button below to create one.',
        'usage_title': 'Instructions',
        'usage_text': (
            '[Quick Start]\n\n'
            '1. Click "Browse" to pick a schedule file. Both .xlsx and .xls are supported.\n\n'
            '2. Choose an action for each course type in "Processing Options".\n\n'
            '3. Toggle the three checkboxes below as needed.\n\n'
            '4. Click "Start Processing". The output is saved next to the original file '
            'with a "_processed" suffix.\n\n'
            '[Three Course Actions]\n\n'
            '• No Action: keep this type untouched.\n\n'
            '• Keep Only: whitelist mode, output only lines belonging to this type. '
            'Selecting Keep on multiple types takes the union.\n\n'
            '• Remove: cut the keyword and everything to its right out of the cell.\n\n'
            '[Evening Study]\n\n'
            '• An evening-study cell is one that contains only teacher names and no course info.\n\n'
            '• When "Keep teacher names in evening study" is on, these cells are left alone.\n\n'
            '[Settings]\n\n'
            '• Teacher List: one name per line, controls which strings count as teachers.\n\n'
            '• Course Types: add / rename / delete freely, maintain keyword lists per type.\n\n'
            '• Protected Words: phrases listed here are always kept intact, '
            'and keywords found inside them do not trigger a match. '
            'For example, adding "英语角" prevents the keyword "英语" from cutting off the whole course name.\n\n'
            '[Appearance]\n\n'
            '• Light / Dark / System theme modes.\n\n'
            '• Optionally follow the Windows accent color.\n\n'
            '• Switch between Chinese and English at any time.'
        ),
        'ready': 'Ready',
        'processing': 'Processing...',
        'file_selected': 'File selected',
        'converting': 'Converting .xls file format...',
        'complete': 'Complete',
        'failed': 'Failed',
        'settings_saved': 'Settings saved',
        'rules_reset': 'Rules reset to default',
        'success': 'Success',
        'error': 'Error',
        'warning': 'Warning',
        'select_file_warning': 'Please select an Excel file first',
        'complete_message': 'Processing complete! File saved to:\n',
        'failed_message': 'Processing failed:\n',
        'missing_libs': 'Missing required libraries, please install:\n\npip install ',
        'xlrd_missing_error': 'The xlrd library is required to read .xls files. Please run: pip install xlrd==2.0.1',
        'xls_convert_error': 'Failed to convert .xls file: ',
        'xlwt_missing_error': 'xlwt is not installed, cannot save as .xls. The file has been saved as .xlsx instead.',
        'reset_confirm': 'Are you sure you want to reset course recognition rules to default?',
        'select_file_title': 'Select Schedule File',
        'excel_files': 'Excel Files (*.xlsx *.xls)',
        'all_files': 'All Files (*)',
        'ok': 'OK',
        'cancel': 'Cancel',
        'version': 'Version 1.0',
    }
}

# --- 全局状态 ---
current_teacher_list = []
current_language = 'zh'
current_course_rules = {}


# ============================================================================
# Windows 系统集成（DPI、主题色、深色检测）
# ============================================================================

def set_dpi_awareness():
    """启用高 DPI 感知，避免在高 DPI 屏上模糊。Qt6 原生支持 HiDPI，此处仅作兜底。"""
    if os.name == 'nt':
        try:
            ctypes.windll.shcore.SetProcessDpiAwarenessContext(-4)
        except Exception:
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(2)
            except Exception:
                pass


def is_dark_theme_windows():
    """
    检测 Windows 是否使用深色主题。

    保留以备外部脚本扩展使用；当前 UI 走的是 qfluentwidgets 自带的
    Theme.AUTO，会自行处理系统深浅色切换，无需手工判断。
    """
    if os.name == 'nt' and winreg:
        try:
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            )
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            winreg.CloseKey(key)
            return value == 0
        except Exception:
            pass
    return False


def get_windows_accent_color():
    """获取 Windows 系统强调色，返回 #rrggbb 字符串或 None"""
    if os.name != 'nt' or winreg is None:
        return None
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Explorer\Accent"
        )
        palette_bytes, _ = winreg.QueryValueEx(key, "AccentPalette")
        winreg.CloseKey(key)
        # 调色板第 4 项是经过亮度调整的主色
        color_index = 4
        offset = color_index * 4
        r = palette_bytes[offset + 0]
        g = palette_bytes[offset + 1]
        b = palette_bytes[offset + 2]
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        try:
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\DWM"
            )
            accent_color, _ = winreg.QueryValueEx(key, "AccentColor")
            winreg.CloseKey(key)
            r = accent_color & 0xFF
            g = (accent_color >> 8) & 0xFF
            b = (accent_color >> 16) & 0xFF
            return f"#{r:02x}{g:02x}{b:02x}"
        except Exception:
            return None


# ============================================================================
# 配置 / 教师名单 / 课程规则的磁盘 I/O
# ============================================================================

def load_teachers():
    """加载教师名单"""
    if not os.path.exists(TEACHERS_FILE):
        with open(TEACHERS_FILE, 'w', encoding='utf-8') as f:
            f.write('\n'.join(DEFAULT_TEACHER_LIST))
    with open(TEACHERS_FILE, 'r', encoding='utf-8') as f:
        return [line.strip() for line in f if line.strip()]


def save_teachers(teacher_list):
    """保存教师名单"""
    with open(TEACHERS_FILE, 'w', encoding='utf-8') as f:
        f.write('\n'.join(teacher_list))


def _migrate_course_rules(rules):
    """把旧版本的字段迁移到新结构。

    新结构：
        course_types = [
            {"id", "name", "keywords": [...], "protected_words": [...]},
            ...
        ]

    旧字段兼容：
        - al_patterns / ap_keywords    -> course_a_keywords / course_b_patterns
        - course_a_keywords / course_b_patterns -> course_types
        - 顶层 special_courses         -> 并入第一个 course_type 的 protected_words

    返回 (新规则字典, 是否发生了迁移) 的二元组。
    """
    migrated = False

    if 'al_patterns' in rules:
        rules['course_b_patterns'] = rules.pop('al_patterns')
        migrated = True
    if 'ap_keywords' in rules:
        rules['course_a_keywords'] = rules.pop('ap_keywords')
        migrated = True

    if 'course_types' not in rules:
        course_types = []
        if rules.get('course_a_keywords'):
            course_types.append({
                "id": "1",
                "name": "课程类型 1",
                "keywords": list(rules.get('course_a_keywords', []))
            })
        if rules.get('course_b_patterns'):
            course_types.append({
                "id": "2",
                "name": "课程类型 2",
                "keywords": list(rules.get('course_b_patterns', []))
            })
        rules['course_types'] = course_types
        rules.pop('course_a_keywords', None)
        rules.pop('course_b_patterns', None)
        migrated = True

    fixed_types = []
    for i, t in enumerate(rules.get('course_types', [])):
        if not isinstance(t, dict):
            continue
        fixed_types.append({
            "id": str(t.get('id') or (i + 1)),
            "name": str(t.get('name') or f"课程类型 {i + 1}"),
            "keywords": list(t.get('keywords', [])),
            "protected_words": list(t.get('protected_words', []))
        })
    if fixed_types != rules.get('course_types'):
        rules['course_types'] = fixed_types
        migrated = True

    # 迁移：把旧的顶层 special_courses 并入第一个类型的 protected_words
    legacy_special = rules.pop('special_courses', None)
    if legacy_special:
        if not rules['course_types']:
            # 若完全没有类型，建一个空类型来安放
            rules['course_types'].append({
                "id": "1",
                "name": "课程类型 1",
                "keywords": [],
                "protected_words": []
            })
        first = rules['course_types'][0]
        existing = set(first.get('protected_words', []))
        for word in legacy_special:
            if isinstance(word, str) and word.strip() and word not in existing:
                first.setdefault('protected_words', []).append(word)
                existing.add(word)
        migrated = True

    return rules, migrated


def load_course_rules():
    """加载课程识别规则"""
    if not os.path.exists(COURSE_RULES_FILE):
        save_course_rules(DEFAULT_COURSE_RULES)
        return json.loads(json.dumps(DEFAULT_COURSE_RULES))
    try:
        with open(COURSE_RULES_FILE, 'r', encoding='utf-8') as f:
            rules = json.load(f)
        rules, migrated = _migrate_course_rules(rules)
        if migrated:
            save_course_rules(rules)
        return rules
    except Exception:
        return json.loads(json.dumps(DEFAULT_COURSE_RULES))


def save_course_rules(rules):
    """保存课程识别规则"""
    with open(COURSE_RULES_FILE, 'w', encoding='utf-8') as f:
        json.dump(rules, f, indent=4, ensure_ascii=False)


def load_config():
    """加载配置"""
    if not os.path.exists(CONFIG_FILE):
        return {'theme': 'system', 'use_system_accent': True, 'language': 'zh'}
    try:
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            config = json.load(f)
            config.setdefault('theme', 'system')
            config.setdefault('use_system_accent', True)
            config.setdefault('language', 'zh')
            return config
    except Exception:
        return {'theme': 'system', 'use_system_accent': True, 'language': 'zh'}


def save_config(config_data):
    """保存配置"""
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(config_data, f, indent=4)


def get_text(key):
    """获取当前语言的文本"""
    return LANG.get(current_language, LANG['zh']).get(key, key)


# ============================================================================
# 核心处理逻辑（从 dtnv4_2.py 原样保留）
# ============================================================================

def to_halfwidth(s: str) -> str:
    """将全角字符转半角"""
    if not s:
        return s
    return ''.join(
        chr(ord(ch) - 0xFEE0) if 0xFF01 <= ord(ch) <= 0xFF5E else ' ' if ord(ch) == 0x3000 else ch
        for ch in s
    )


def get_type_pattern(course_type):
    """根据课程类型生成关键词定位正则。

    返回的正则只匹配关键词本身，不含后续到行尾的部分。
    长关键词优先匹配，避免短关键词误命中长关键词前缀。
    截断行尾的工作由调用者负责，因为需要逐个匹配点判断特殊课程豁免。
    """
    keywords = course_type.get('keywords', []) if isinstance(course_type, dict) else []
    valid = [k for k in keywords if isinstance(k, str) and k.strip()]
    if not valid:
        return None
    escaped = sorted([re.escape(k) for k in valid], key=len, reverse=True)
    return re.compile('(?:' + '|'.join(escaped) + ')', flags=re.IGNORECASE)


def get_teacher_pattern():
    """生成教师姓名定位正则。"""
    valid = [t for t in current_teacher_list if isinstance(t, str) and t.strip()]
    if not valid:
        return None
    escaped = sorted([re.escape(t) for t in valid], key=len, reverse=True)
    return re.compile('(?:' + '|'.join(escaped) + ')', flags=re.IGNORECASE)


def get_all_protected_words():
    """聚合所有课程类型的保护词，返回去重后的列表。

    各类型的 protected_words 在运行期统一作用——任意一个类型登记的保护词
    都会保护单元格中对应的子串不被任何关键词截断。这样组织既便于在 UI 上
    把保护词归属到具体类型，也保留了原先全局保护语义。
    """
    words = []
    seen = set()
    for t in current_course_rules.get('course_types', []):
        if not isinstance(t, dict):
            continue
        for w in t.get('protected_words', []) or []:
            if isinstance(w, str) and w.strip() and w not in seen:
                words.append(w)
                seen.add(w)
    return words


def find_special_course_spans(line):
    """返回 line 中所有保护词子串出现的 [start, end) 范围列表。

    用于关键词级豁免：判定某个关键词匹配点是否落在受保护的子串范围内。
    匹配大小写不敏感；line 应已是经 to_halfwidth 处理过的字符串。
    """
    spans = []
    if not isinstance(line, str) or not line:
        return spans
    line_lower = line.lower()
    for course in get_all_protected_words():
        course_lower = course.lower()
        if not course_lower:
            continue
        start = 0
        while True:
            idx = line_lower.find(course_lower, start)
            if idx == -1:
                break
            spans.append((idx, idx + len(course_lower)))
            start = idx + 1
    return spans


def is_match_within_spans(match_start, match_end, spans):
    """判断 [match_start, match_end) 是否完全位于某个豁免 span 内。"""
    for s, e in spans:
        if s <= match_start and match_end <= e:
            return True
    return False


def find_first_unexempted_match(line, pattern, spans):
    """返回该行中第一个不被 spans 豁免的匹配的起始位置；找不到则返回 None。"""
    if pattern is None or not line:
        return None
    for m in pattern.finditer(line):
        if not is_match_within_spans(m.start(), m.end(), spans):
            return m.start()
    return None


def contains_special_course(value):
    """检查文本是否包含任意保护词"""
    if not isinstance(value, str) or not value.strip():
        return False
    value_lower = to_halfwidth(value).lower()
    for course in get_all_protected_words():
        if course.lower() in value_lower:
            return True
    return False


def line_matches_type(line, course_type):
    """判断一行是否属于指定的课程类型。"""
    if not isinstance(line, str) or not line.strip():
        return False
    pattern = get_type_pattern(course_type)
    if pattern is None:
        return False
    spans = find_special_course_spans(line)
    return find_first_unexempted_match(line, pattern, spans) is not None


def is_evening_study_cell(value) -> bool:
    """判断是否为晚自习单元格"""
    if not isinstance(value, str) or not value.strip():
        return False
    if contains_special_course(value):
        return False
    temp_str = to_halfwidth(value)
    for teacher in current_teacher_list:
        temp_str = re.sub(re.escape(teacher), '', temp_str, flags=re.IGNORECASE)
    remaining_text = re.sub(r'[\s\n\r\-\–\—\－·•:：、，,\.。/／]+', '', temp_str)
    return not remaining_text


def find_merged_range(sheet, cell):
    """查找合并单元格范围"""
    for rng in sheet.merged_cells.ranges:
        if cell.coordinate in rng:
            return rng
    return None


def process_cell_value(value, type_actions=None, remove_teachers=True):
    """处理单元格内容。

    type_actions: dict, type_id -> "none" | "keep" | "remove"
        - "keep": 仅保留属于此类型的行（白名单模式，与其他 keep 类型取并集）
        - "remove": 对此类型的关键词执行行内截断
        - "none" 或缺省: 该类型不参与本次处理
    remove_teachers: 是否对教师姓名做点状删除
    """
    if not value or not isinstance(value, str):
        return value

    type_actions = type_actions or {}
    course_types = current_course_rules.get('course_types', [])

    keep_types = [t for t in course_types if type_actions.get(t.get('id')) == 'keep']
    remove_types = [t for t in course_types if type_actions.get(t.get('id')) == 'remove']

    if not keep_types and not remove_types and not remove_teachers:
        return value

    # 守门检查：既无教师名也无保护词的单元格视为非课程单元格，
    # 直接原样返回。保护表头、星期、节次等无关内容不被过滤掉。
    has_teacher = any(
        isinstance(t, str) and t.strip() and t.lower() in value.lower()
        for t in current_teacher_list
    )
    is_special = contains_special_course(value)
    if not has_teacher and not is_special:
        return value

    s = to_halfwidth(value).replace('\r\n', '\n')

    # 第一阶段：根据课程类型动作处理课程相关行
    if keep_types:
        new_lines = []
        for line in s.split('\n'):
            if not line.strip():
                continue
            spans = find_special_course_spans(line)
            if spans:
                new_lines.append(line)
                continue
            if any(line_matches_type(line, t) for t in keep_types):
                new_lines.append(line)
        s = '\n'.join(new_lines)
    elif remove_types:
        new_lines = []
        for line in s.split('\n'):
            if not line.strip():
                continue
            spans = find_special_course_spans(line)
            earliest_cut = None
            for t in remove_types:
                pat = get_type_pattern(t)
                pos = find_first_unexempted_match(line, pat, spans)
                if pos is not None and (earliest_cut is None or pos < earliest_cut):
                    earliest_cut = pos
            if earliest_cut is not None:
                modified = line[:earliest_cut].strip()
                if modified:
                    new_lines.append(modified)
            else:
                new_lines.append(line)
        s = '\n'.join(new_lines)

    # 第二阶段：教师姓名点状删除——只移除教师名本身，保留前后内容如教室号
    if remove_teachers:
        teacher_pattern = get_teacher_pattern()
        if teacher_pattern is not None:
            new_lines = []
            for line in s.split('\n'):
                spans = find_special_course_spans(line)

                def _sub(m, _spans=spans):
                    # 命中位置若落在保护词范围内则原样保留，否则替换为空
                    if is_match_within_spans(m.start(), m.end(), _spans):
                        return m.group(0)
                    return ''

                modified = teacher_pattern.sub(_sub, line).strip()
                if modified:
                    new_lines.append(modified)
            s = '\n'.join(new_lines)

    # 清理格式
    cleaned = []
    for line in s.split('\n'):
        line = line.strip()
        line = re.sub(r'^[\-\–\—\－·•:：、，,\.。/／\s]+', '', line)
        line = re.sub(r'[\-\–\—\－·•:：、，,\.。/／\s]+$', '', line)
        line = re.sub(r'\s{2,}', ' ', line)
        if line:
            cleaned.append(line)
    return '\n'.join(cleaned)


def convert_xls_to_xlsx(xls_path):
    """转换 xls 到 xlsx，返回临时文件路径。"""
    try:
        temp_file = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False)
        temp_path = temp_file.name
        temp_file.close()

        xls_file = pd.ExcelFile(xls_path, engine='xlrd')
        with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
            for sheet_name in xls_file.sheet_names:
                df = pd.read_excel(xls_file, sheet_name=sheet_name, header=None, dtype=str)
                df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
        return temp_path
    except ImportError:
        raise ImportError(get_text('xlrd_missing_error'))
    except Exception as e:
        raise Exception(f"{get_text('xls_convert_error')}{e}")


def save_as_xls(workbook, file_path):
    """保存为 xls 格式；若缺 xlwt 则回退为 xlsx 并抛出 ImportError 提示。"""
    try:
        import xlwt
        xls_workbook = xlwt.Workbook()
        for sheet in workbook.worksheets:
            xls_sheet = xls_workbook.add_sheet(sheet.title)
            for r in range(sheet.max_row):
                for c in range(sheet.max_column):
                    cell = sheet.cell(row=r + 1, column=c + 1)
                    if cell.value is not None:
                        try:
                            xls_sheet.write(r, c, cell.value)
                        except Exception:
                            xls_sheet.write(r, c, str(cell.value))
        xls_workbook.save(file_path)
    except ImportError:
        # 回退方案：以 .xlsx 保存，并向上抛出可读提示
        file_path = file_path.replace('.xls', '.xlsx')
        workbook.save(file_path)
        raise ImportError(get_text('xlwt_missing_error'))


# ============================================================================
# Excel 处理后台线程
# ============================================================================

class ProcessWorker(QThread):
    """在后台线程中执行 Excel 处理，避免阻塞 UI 线程。"""

    status_update = pyqtSignal(str)
    finished_with_result = pyqtSignal(str, str)  # 第一个参数为成功路径，第二个为错误信息

    def __init__(self, file_path, type_actions, remove_teachers,
                 keep_evening, save_as_original_format, language):
        super().__init__()
        self.file_path = file_path
        self.type_actions = type_actions
        self.remove_teachers = remove_teachers
        self.keep_evening = keep_evening
        self.save_as_original_format = save_as_original_format
        self.language = language

    def run(self):
        temp_file_path = None
        is_xls = self.file_path.lower().endswith('.xls')
        try:
            working_file_path = self.file_path
            if is_xls:
                self.status_update.emit(LANG[self.language]['converting'])
                temp_file_path = convert_xls_to_xlsx(self.file_path)
                working_file_path = temp_file_path

            workbook = openpyxl.load_workbook(working_file_path, data_only=True)
            for sheet in workbook.worksheets:
                processed_masters = set()
                for r in range(1, sheet.max_row + 1):
                    for c in range(1, sheet.max_column + 1):
                        cell = sheet.cell(row=r, column=c)
                        rng = find_merged_range(sheet, cell)
                        target_cell = cell
                        if rng:
                            master_coord = (rng.min_row, rng.min_col)
                            if (r, c) != master_coord or master_coord in processed_masters:
                                continue
                            processed_masters.add(master_coord)
                            target_cell = sheet.cell(row=master_coord[0], column=master_coord[1])

                        if is_evening_study_cell(target_cell.value) and self.keep_evening:
                            continue

                        target_cell.value = process_cell_value(
                            target_cell.value,
                            type_actions=self.type_actions,
                            remove_teachers=self.remove_teachers
                        )

            dir_name, file_name = os.path.split(self.file_path)
            name, _ = os.path.splitext(file_name)

            suffix = "_已处理" if self.language == 'zh' else "_processed"

            if self.save_as_original_format and is_xls:
                new_file_path = os.path.join(dir_name, f"{name}{suffix}.xls")
                save_as_xls(workbook, new_file_path)
            else:
                new_file_path = os.path.join(dir_name, f"{name}{suffix}.xlsx")
                workbook.save(new_file_path)

            self.finished_with_result.emit(new_file_path, "")
        except Exception as e:
            self.finished_with_result.emit("", str(e))
        finally:
            if temp_file_path and os.path.exists(temp_file_path):
                try:
                    os.remove(temp_file_path)
                except Exception:
                    pass


# ============================================================================
# 自定义对话框：重命名 / 输入文本
# ============================================================================

class InputDialog(MessageBoxBase):
    """带文本输入框的 Fluent 风格对话框，用于重命名等场景。"""

    def __init__(self, title, prompt, default_value="", parent=None):
        super().__init__(parent)
        self.title_label = SubtitleLabel(title, self)
        self.prompt_label = BodyLabel(prompt, self)
        self.line_edit = LineEdit(self)
        self.line_edit.setText(default_value)
        self.line_edit.setClearButtonEnabled(True)
        self.line_edit.selectAll()

        self.viewLayout.addWidget(self.title_label)
        self.viewLayout.addWidget(self.prompt_label)
        self.viewLayout.addWidget(self.line_edit)

        self.yesButton.setText(get_text('ok'))
        self.cancelButton.setText(get_text('cancel'))
        self.widget.setMinimumWidth(380)

        # 回车直接确认
        self.line_edit.returnPressed.connect(self.yesButton.click)

    def getText(self):
        return self.line_edit.text().strip()


def show_confirm(title, message, parent):
    """显示是 / 否确认对话框，返回 True 表示用户点了确定。"""
    box = MessageBox(title, message, parent)
    box.yesButton.setText(get_text('ok'))
    box.cancelButton.setText(get_text('cancel'))
    return box.exec()


# ============================================================================
# 课程类型卡片：设置页中编辑单个课程类型用
# ============================================================================

class CourseTypeCard(CardWidget):
    """单个课程类型的编辑卡片：名称、删除按钮、关键词文本框、保护词文本框。"""

    rename_requested = pyqtSignal(str)  # type_id
    delete_requested = pyqtSignal(str)  # type_id

    def __init__(self, type_id, name, keywords, protected_words, parent=None):
        super().__init__(parent)
        self.type_id = type_id

        self.setBorderRadius(8)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 14)
        layout.setSpacing(8)

        # 头部：名字 + 重命名 + 删除
        header = QHBoxLayout()
        header.setSpacing(8)

        self.name_label = StrongBodyLabel(name)
        self.name_label.setCursor(Qt.CursorShape.PointingHandCursor)
        self.name_label.setToolTip(get_text('rename_type'))
        self.name_label.mousePressEvent = self._on_name_clicked  # 点击名字直接重命名
        header.addWidget(self.name_label)
        header.addStretch()

        self.rename_btn = TransparentToolButton(FluentIcon.EDIT)
        self.rename_btn.setToolTip(get_text('rename_type'))
        self.rename_btn.setFixedSize(QSize(30, 30))
        self.rename_btn.clicked.connect(lambda: self.rename_requested.emit(self.type_id))
        header.addWidget(self.rename_btn)

        self.delete_btn = TransparentToolButton(FluentIcon.DELETE)
        self.delete_btn.setToolTip(get_text('delete_type'))
        self.delete_btn.setFixedSize(QSize(30, 30))
        self.delete_btn.clicked.connect(lambda: self.delete_requested.emit(self.type_id))
        header.addWidget(self.delete_btn)

        layout.addLayout(header)

        # 关键词区
        self.hint_label = CaptionLabel(get_text('type_keywords_hint'))
        layout.addWidget(self.hint_label)

        self.keywords_text = TextEdit(self)
        self.keywords_text.setPlainText('\n'.join(keywords))
        self.keywords_text.setMinimumHeight(90)
        self.keywords_text.setMaximumHeight(150)
        layout.addWidget(self.keywords_text)

        # 保护词区
        self.protected_label = StrongBodyLabel(get_text('type_protected_label'))
        layout.addWidget(self.protected_label)

        self.protected_hint_label = CaptionLabel(get_text('type_protected_hint'))
        self.protected_hint_label.setWordWrap(True)
        layout.addWidget(self.protected_hint_label)

        self.protected_text = TextEdit(self)
        self.protected_text.setPlainText('\n'.join(protected_words))
        self.protected_text.setMinimumHeight(72)
        self.protected_text.setMaximumHeight(130)
        layout.addWidget(self.protected_text)

    def _on_name_clicked(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.rename_requested.emit(self.type_id)

    def get_keywords(self):
        text = self.keywords_text.toPlainText()
        return [line.strip() for line in text.split('\n') if line.strip()]

    def get_protected_words(self):
        text = self.protected_text.toPlainText()
        return [line.strip() for line in text.split('\n') if line.strip()]

    def set_name(self, name):
        self.name_label.setText(name)

    def update_language(self):
        self.rename_btn.setToolTip(get_text('rename_type'))
        self.delete_btn.setToolTip(get_text('delete_type'))
        self.name_label.setToolTip(get_text('rename_type'))
        self.hint_label.setText(get_text('type_keywords_hint'))
        self.protected_label.setText(get_text('type_protected_label'))
        self.protected_hint_label.setText(get_text('type_protected_hint'))


# ============================================================================
# 首页界面：文件选择、处理选项、开始按钮、使用说明
# ============================================================================

class HomeInterface(QWidget):
    """主界面：文件选择 + 处理选项 + 开始处理 + 使用说明。"""

    def __init__(self, main_window):
        super().__init__()
        self.main_window = main_window
        self.setObjectName("homeInterface")

        # 状态
        self.file_path = ""
        self.type_action_groups = {}  # type_id -> QButtonGroup
        self.type_radio_buttons = {}  # type_id -> {none, keep, remove}
        self.process_worker = None

        # 顶层垂直布局
        root = QVBoxLayout(self)
        root.setContentsMargins(28, 20, 28, 20)
        root.setSpacing(16)

        # 标题
        self.title_label = TitleLabel(get_text('main_title'))
        root.addWidget(self.title_label)

        # 主滚动区域
        scroll = SingleDirectionScrollArea(self, orient=Qt.Orientation.Vertical)
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("QScrollArea { background-color: transparent; border: none; }")
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        scroll_content = QWidget()
        scroll_content.setStyleSheet("background-color: transparent;")
        scroll_layout = QHBoxLayout(scroll_content)
        scroll_layout.setContentsMargins(0, 0, 0, 0)
        scroll_layout.setSpacing(16)

        # 左列：文件 + 选项 + 开始按钮
        left_column = QVBoxLayout()
        left_column.setSpacing(16)

        left_column.addWidget(self._build_file_card())
        left_column.addWidget(self._build_options_card())
        left_column.addWidget(self._build_action_button())
        left_column.addStretch()

        # 右列：使用说明
        right_column = QVBoxLayout()
        right_column.setSpacing(16)
        right_column.addWidget(self._build_info_card())
        right_column.addStretch()

        scroll_layout.addLayout(left_column, 3)
        scroll_layout.addLayout(right_column, 2)

        scroll.setWidget(scroll_content)
        root.addWidget(scroll, 1)

        # 状态栏
        root.addLayout(self._build_status_bar())

    # ----- 各区块构建 -----

    def _build_file_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(12)

        self.file_section_label = StrongBodyLabel(get_text('select_file'))
        layout.addWidget(self.file_section_label)

        row = QHBoxLayout()
        row.setSpacing(10)
        self.file_entry = LineEdit(card)
        self.file_entry.setPlaceholderText(get_text('file_placeholder'))
        self.file_entry.setReadOnly(False)
        self.file_entry.setMinimumHeight(36)
        row.addWidget(self.file_entry, 1)

        self.browse_btn = PushButton(FluentIcon.FOLDER, get_text('browse'), card)
        self.browse_btn.setMinimumHeight(36)
        self.browse_btn.clicked.connect(self.select_file)
        row.addWidget(self.browse_btn)

        layout.addLayout(row)
        return card

    def _build_options_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        self.options_card = card

        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(10)

        self.options_section_label = StrongBodyLabel(get_text('process_options'))
        layout.addWidget(self.options_section_label)

        # 课程类型动作表格容器
        self.type_table_container = QWidget(card)
        self.type_table_grid = QGridLayout(self.type_table_container)
        self.type_table_grid.setContentsMargins(0, 4, 0, 4)
        self.type_table_grid.setHorizontalSpacing(16)
        self.type_table_grid.setVerticalSpacing(8)
        layout.addWidget(self.type_table_container)

        # 分隔线
        sep = QFrame(card)
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setStyleSheet("color: rgba(127, 127, 127, 60);")
        layout.addWidget(sep)

        # 三个独立选项
        self.remove_teachers_check = CheckBox(get_text('remove_teachers'), card)
        self.remove_teachers_check.setChecked(True)
        layout.addWidget(self.remove_teachers_check)

        self.evening_check = CheckBox(get_text('keep_evening'), card)
        self.evening_check.setChecked(True)
        layout.addWidget(self.evening_check)

        self.format_check = CheckBox(get_text('keep_format'), card)
        self.format_check.setChecked(False)
        layout.addWidget(self.format_check)

        # 初次构建表格
        self.rebuild_options_table()
        return card

    def _build_action_button(self):
        self.process_btn = PrimaryPushButton(FluentIcon.PLAY, get_text('start_process'))
        self.process_btn.setMinimumHeight(46)
        font = self.process_btn.font()
        # Qt 在某些平台下返回的 pointSize 可能为 -1（无效），用 pointSizeF 配合下限保护
        size = font.pointSizeF() if font.pointSizeF() > 0 else 10.0
        font.setPointSizeF(size + 1)
        font.setBold(True)
        self.process_btn.setFont(font)
        self.process_btn.clicked.connect(self.start_processing)
        return self.process_btn

    def _build_info_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(10)

        self.info_title_label = StrongBodyLabel(get_text('usage_title'))
        layout.addWidget(self.info_title_label)

        self.info_text_label = BodyLabel(get_text('usage_text'))
        self.info_text_label.setWordWrap(True)
        layout.addWidget(self.info_text_label)

        layout.addStretch()

        self.version_label = CaptionLabel(get_text('version'))
        self.version_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.version_label)
        return card

    def _build_status_bar(self):
        row = QHBoxLayout()
        row.setContentsMargins(4, 0, 4, 0)
        row.setSpacing(10)

        self.status_label = CaptionLabel(get_text('ready'))
        row.addWidget(self.status_label, 1)

        self.progress_bar = IndeterminateProgressBar(self)
        self.progress_bar.setFixedHeight(4)
        self.progress_bar.setFixedWidth(180)
        self.progress_bar.hide()
        row.addWidget(self.progress_bar)
        return row

    # ----- 课程类型选项表格 -----

    def rebuild_options_table(self):
        """根据当前 course_types 重新构建主页面表格。"""
        # 保留旧状态，方便延续
        previous_states = {}
        for tid, group in self.type_action_groups.items():
            checked = group.checkedButton()
            if checked is not None:
                previous_states[tid] = checked.property('action_value')

        # 清空旧 widget
        while self.type_table_grid.count():
            item = self.type_table_grid.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()

        self.type_action_groups = {}
        self.type_radio_buttons = {}

        course_types = current_course_rules.get('course_types', [])

        if not course_types:
            empty = CaptionLabel(get_text('options_no_types'))
            self.type_table_grid.addWidget(empty, 0, 0, 1, 3)
            return

        # 三列：类型名 | 示例 | 操作组
        self.type_table_grid.setColumnStretch(0, 0)
        self.type_table_grid.setColumnStretch(1, 1)
        self.type_table_grid.setColumnStretch(2, 0)

        for i, course_type in enumerate(course_types):
            tid = course_type.get('id')

            # 类型名
            name_label = BodyLabel(course_type.get('name', ''))
            self.type_table_grid.addWidget(
                name_label, i, 0, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

            # 示例
            keywords = [k for k in course_type.get('keywords', [])
                        if isinstance(k, str) and k.strip()]
            if keywords:
                sample_teacher = current_teacher_list[0] if current_teacher_list else (
                    "教师" if current_language == 'zh' else "Teacher")
                example_text = f'例: "{keywords[0]} 课程 {sample_teacher}"' \
                    if current_language == 'zh' \
                    else f'e.g. "{keywords[0]} class {sample_teacher}"'
            else:
                example_text = '（无关键词）' if current_language == 'zh' else '(no keywords)'
            example_label = CaptionLabel(example_text)
            self.type_table_grid.addWidget(
                example_label, i, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

            # 单选组
            action_widget = QWidget()
            action_row = QHBoxLayout(action_widget)
            action_row.setContentsMargins(0, 0, 0, 0)
            action_row.setSpacing(14)

            group = QButtonGroup(self)
            group.setExclusive(True)

            radios = {}
            for value, label_key in [
                ('none', 'options_col_action_none'),
                ('keep', 'options_col_action_keep'),
                ('remove', 'options_col_action_remove'),
            ]:
                rb = RadioButton(get_text(label_key))
                rb.setProperty('action_value', value)
                action_row.addWidget(rb)
                group.addButton(rb)
                radios[value] = rb

            initial = previous_states.get(tid, 'none')
            if initial not in radios:
                initial = 'none'
            radios[initial].setChecked(True)

            self.type_action_groups[tid] = group
            self.type_radio_buttons[tid] = radios

            self.type_table_grid.addWidget(
                action_widget, i, 2, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        # 末尾追加一行批量快捷按钮：全部不处理 / 全部保留 / 全部去除
        # 顺序与上方各类型的单选项一一对应
        shortcut_widget = QWidget()
        shortcut_row = QHBoxLayout(shortcut_widget)
        shortcut_row.setContentsMargins(0, 6, 0, 0)
        shortcut_row.setSpacing(8)
        shortcut_row.addStretch(1)

        self.select_all_none_btn = PushButton(
            get_text('options_select_all_none'), shortcut_widget)
        self.select_all_none_btn.clicked.connect(
            lambda: self.set_all_type_actions('none'))
        shortcut_row.addWidget(self.select_all_none_btn)

        self.select_all_keep_btn = PushButton(
            get_text('options_select_all_keep'), shortcut_widget)
        self.select_all_keep_btn.clicked.connect(
            lambda: self.set_all_type_actions('keep'))
        shortcut_row.addWidget(self.select_all_keep_btn)

        self.select_all_remove_btn = PushButton(
            get_text('options_select_all_remove'), shortcut_widget)
        self.select_all_remove_btn.clicked.connect(
            lambda: self.set_all_type_actions('remove'))
        shortcut_row.addWidget(self.select_all_remove_btn)

        # 放在所有课程类型行之下，跨越整张表格
        self.type_table_grid.addWidget(
            shortcut_widget, len(course_types), 0, 1, 3)

    def set_all_type_actions(self, action_value):
        """批量把所有课程类型的单选项设为指定动作。"""
        for radios in self.type_radio_buttons.values():
            rb = radios.get(action_value)
            if rb is not None:
                rb.setChecked(True)

    def get_type_actions(self):
        """收集每个课程类型的当前选中动作。"""
        result = {}
        for tid, group in self.type_action_groups.items():
            btn = group.checkedButton()
            result[tid] = btn.property('action_value') if btn is not None else 'none'
        return result

    # ----- 文件选择与处理 -----

    def select_file(self):
        filters = f"{get_text('excel_files')};;{get_text('all_files')}"
        path, _ = QFileDialog.getOpenFileName(
            self, get_text('select_file_title'), "", filters
        )
        if path:
            self.file_path = path
            self.file_entry.setText(path)
            self.status_label.setText(get_text('file_selected'))

    def start_processing(self):
        path = self.file_entry.text().strip()
        if not path:
            InfoBar.warning(
                title=get_text('warning'),
                content=get_text('select_file_warning'),
                duration=3000,
                position=InfoBarPosition.TOP,
                parent=self,
            )
            return

        self.process_btn.setEnabled(False)
        self.progress_bar.show()
        self.progress_bar.start()
        self.status_label.setText(get_text('processing'))

        worker = ProcessWorker(
            file_path=path,
            type_actions=self.get_type_actions(),
            remove_teachers=self.remove_teachers_check.isChecked(),
            keep_evening=self.evening_check.isChecked(),
            save_as_original_format=self.format_check.isChecked(),
            language=current_language,
        )
        worker.status_update.connect(self.status_label.setText)
        worker.finished_with_result.connect(self._on_processing_done)
        # 先持有引用再启动，避免线程极快结束时 self.process_worker 仍为旧值
        self.process_worker = worker
        worker.start()

    def _on_processing_done(self, success_path, error_msg):
        self.progress_bar.stop()
        self.progress_bar.hide()
        self.process_btn.setEnabled(True)
        # 处理完成后释放 worker 引用，便于 GC 回收线程对象
        self.process_worker = None

        if success_path:
            self.status_label.setText(get_text('complete'))
            InfoBar.success(
                title=get_text('success'),
                content=f"{get_text('complete_message')}{success_path}",
                duration=5000,
                position=InfoBarPosition.TOP,
                parent=self,
            )
        else:
            self.status_label.setText(get_text('failed'))
            InfoBar.error(
                title=get_text('error'),
                content=f"{get_text('failed_message')}{error_msg}",
                duration=6000,
                position=InfoBarPosition.TOP,
                parent=self,
            )

    # ----- 多语言刷新 -----

    def update_language(self):
        self.title_label.setText(get_text('main_title'))
        self.file_section_label.setText(get_text('select_file'))
        self.file_entry.setPlaceholderText(get_text('file_placeholder'))
        self.browse_btn.setText(get_text('browse'))
        self.options_section_label.setText(get_text('process_options'))
        self.remove_teachers_check.setText(get_text('remove_teachers'))
        self.evening_check.setText(get_text('keep_evening'))
        self.format_check.setText(get_text('keep_format'))
        self.process_btn.setText(get_text('start_process'))
        self.info_title_label.setText(get_text('usage_title'))
        self.info_text_label.setText(get_text('usage_text'))
        self.version_label.setText(get_text('version'))
        self.status_label.setText(get_text('ready'))
        # 重建表格以更新单选按钮文字与示例
        self.rebuild_options_table()


# ============================================================================
# 设置界面：外观、教师名单、课程规则、保护词
# ============================================================================

class SettingInterface(QWidget):
    """设置页：外观 + 教师名单 + 课程识别规则 + 保护词。"""

    def __init__(self, main_window):
        super().__init__()
        self.main_window = main_window
        self.setObjectName("settingInterface")

        # 编辑用临时状态，保存按钮按下时才写入全局
        self._editing_course_types = []
        self._course_type_cards = []  # CourseTypeCard 列表

        root = QVBoxLayout(self)
        root.setContentsMargins(28, 20, 28, 20)
        root.setSpacing(16)

        self.title_label = TitleLabel(get_text('settings_title'))
        root.addWidget(self.title_label)

        # 滚动区
        scroll = SingleDirectionScrollArea(self, orient=Qt.Orientation.Vertical)
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("QScrollArea { background-color: transparent; border: none; }")
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        scroll_content = QWidget()
        scroll_content.setStyleSheet("background-color: transparent;")
        v = QVBoxLayout(scroll_content)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(16)

        v.addWidget(self._build_appearance_card())
        v.addWidget(self._build_teacher_card())
        v.addWidget(self._build_course_rules_card())
        v.addStretch()

        scroll.setWidget(scroll_content)
        root.addWidget(scroll, 1)

        # 底部按钮
        bottom = QHBoxLayout()
        bottom.setContentsMargins(0, 0, 0, 0)
        bottom.setSpacing(12)

        self.save_btn = PrimaryPushButton(FluentIcon.SAVE, get_text('save_settings'))
        self.save_btn.setMinimumHeight(40)
        self.save_btn.clicked.connect(self.save_settings)
        bottom.addWidget(self.save_btn, 1)

        self.reset_btn = PushButton(FluentIcon.SYNC, get_text('reset_default'))
        self.reset_btn.setMinimumHeight(40)
        self.reset_btn.clicked.connect(self.reset_course_rules)
        bottom.addWidget(self.reset_btn, 1)

        root.addLayout(bottom)

    # ----- 外观 -----

    def _build_appearance_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 18)
        layout.setSpacing(12)

        self.appearance_label = StrongBodyLabel(get_text('appearance'))
        layout.addWidget(self.appearance_label)

        # 主题模式
        theme_row = QHBoxLayout()
        self.theme_label = BodyLabel(get_text('theme_mode'))
        theme_row.addWidget(self.theme_label)
        theme_row.addStretch()

        self.theme_combo = ComboBox(card)
        self.theme_combo.addItems([
            get_text('system'), get_text('light'), get_text('dark')
        ])
        # 内部用 system / light / dark 作为值，索引位置即 0/1/2
        self.theme_combo.setMinimumWidth(160)
        theme_row.addWidget(self.theme_combo)
        layout.addLayout(theme_row)

        # 跟随系统主题色
        accent_row = QHBoxLayout()
        self.accent_label = BodyLabel(get_text('use_accent'))
        accent_row.addWidget(self.accent_label)
        accent_row.addStretch()

        self.accent_switch = SwitchButton(
            parent=card, indicatorPos=IndicatorPosition.RIGHT
        )
        self.accent_switch.setOnText("")
        self.accent_switch.setOffText("")
        accent_row.addWidget(self.accent_switch)
        layout.addLayout(accent_row)

        # 当前系统主题色预览
        accent_color = get_windows_accent_color()
        self.accent_preview_row = QHBoxLayout()
        self.accent_preview_label = CaptionLabel(
            f"{get_text('current_accent')}: {accent_color or 'N/A'}"
        )
        self.accent_preview_row.addWidget(self.accent_preview_label)
        if accent_color:
            self.color_swatch = QFrame(card)
            self.color_swatch.setFixedSize(28, 18)
            self.color_swatch.setStyleSheet(
                f"background-color: {accent_color}; border-radius: 3px; border: 1px solid rgba(127,127,127,80);"
            )
            self.accent_preview_row.addWidget(self.color_swatch)
        self.accent_preview_row.addStretch()
        layout.addLayout(self.accent_preview_row)

        # 语言
        lang_row = QHBoxLayout()
        self.language_label = BodyLabel(get_text('language_setting'))
        lang_row.addWidget(self.language_label)
        lang_row.addStretch()

        self.language_combo = ComboBox(card)
        self.language_combo.addItems(['中文', 'English'])
        self.language_combo.setMinimumWidth(160)
        lang_row.addWidget(self.language_combo)
        layout.addLayout(lang_row)

        return card

    # ----- 教师名单 -----

    def _build_teacher_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 18)
        layout.setSpacing(8)

        self.teacher_list_label = StrongBodyLabel(get_text('teacher_list'))
        layout.addWidget(self.teacher_list_label)

        self.teacher_hint_label = CaptionLabel(get_text('teacher_hint'))
        layout.addWidget(self.teacher_hint_label)

        self.teacher_text = TextEdit(card)
        self.teacher_text.setMinimumHeight(180)
        self.teacher_text.setMaximumHeight(260)
        layout.addWidget(self.teacher_text)
        return card

    # ----- 课程识别规则 -----

    def _build_course_rules_card(self):
        card = CardWidget(self)
        card.setBorderRadius(8)
        self.course_rules_card = card
        layout = QVBoxLayout(card)
        layout.setContentsMargins(20, 16, 20, 18)
        layout.setSpacing(10)

        self.course_rules_label = StrongBodyLabel(get_text('course_rules'))
        layout.addWidget(self.course_rules_label)

        self.course_rules_hint_label = CaptionLabel(get_text('course_rules_hint'))
        self.course_rules_hint_label.setWordWrap(True)
        layout.addWidget(self.course_rules_hint_label)

        # 课程类型卡片容器
        self.course_types_container = QWidget(card)
        self.course_types_layout = QVBoxLayout(self.course_types_container)
        self.course_types_layout.setContentsMargins(0, 4, 0, 4)
        self.course_types_layout.setSpacing(10)
        layout.addWidget(self.course_types_container)

        # 暂无类型占位
        self.no_types_label = CaptionLabel(get_text('no_types_in_settings'))
        self.no_types_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.no_types_label)

        # 新建按钮
        self.add_type_btn = PushButton(FluentIcon.ADD, get_text('add_course_type'))
        self.add_type_btn.setMinimumHeight(36)
        self.add_type_btn.clicked.connect(self._add_course_type)
        layout.addWidget(self.add_type_btn)

        return card

    # ----- 课程类型管理 -----

    def _reset_editing_state_from_current(self):
        """根据 current_course_rules 重置编辑用的临时状态。"""
        self._editing_course_types = [
            {
                'id': str(t.get('id', '')),
                'name': str(t.get('name', '')),
                'keywords': list(t.get('keywords', [])),
                'protected_words': list(t.get('protected_words', []))
            }
            for t in current_course_rules.get('course_types', [])
        ]

    def _next_type_id(self):
        """生成下一个未使用的课程类型 ID。"""
        used = set()
        for t in self._editing_course_types:
            try:
                used.add(int(t.get('id', '0')))
            except (TypeError, ValueError):
                continue
        n = 1
        while n in used:
            n += 1
        return str(n)

    def _sync_cards_to_model(self):
        """从所有卡片读回关键词和保护词，写入 _editing_course_types。"""
        keywords_by_id = {}
        protected_by_id = {}
        for card in self._course_type_cards:
            keywords_by_id[card.type_id] = card.get_keywords()
            protected_by_id[card.type_id] = card.get_protected_words()
        for t in self._editing_course_types:
            tid = t['id']
            if tid in keywords_by_id:
                t['keywords'] = keywords_by_id[tid]
            if tid in protected_by_id:
                t['protected_words'] = protected_by_id[tid]

    def _rebuild_course_type_cards(self):
        """根据 _editing_course_types 重建所有卡片。"""
        # 清空旧卡片
        for card in self._course_type_cards:
            try:
                self.course_types_layout.removeWidget(card)
                card.deleteLater()
            except Exception:
                pass
        self._course_type_cards = []

        if not self._editing_course_types:
            self.no_types_label.show()
            return

        self.no_types_label.hide()

        for t in self._editing_course_types:
            card = CourseTypeCard(
                type_id=t['id'],
                name=t.get('name', ''),
                keywords=t.get('keywords', []),
                protected_words=t.get('protected_words', []),
                parent=self.course_types_container,
            )
            card.rename_requested.connect(self._rename_course_type)
            card.delete_requested.connect(self._delete_course_type)
            self.course_types_layout.addWidget(card)
            self._course_type_cards.append(card)

    def _add_course_type(self):
        """新建课程类型。"""
        self._sync_cards_to_model()
        new_id = self._next_type_id()
        name_template = get_text('default_type_name_template')
        try:
            new_name = name_template.format(n=new_id)
        except Exception:
            new_name = f"{name_template} {new_id}"
        self._editing_course_types.append({
            'id': new_id,
            'name': new_name,
            'keywords': [],
            'protected_words': []
        })
        self._rebuild_course_type_cards()

    def _rename_course_type(self, type_id):
        """重命名课程类型。"""
        target = next((t for t in self._editing_course_types if t['id'] == type_id), None)
        if target is None:
            return
        dlg = InputDialog(
            get_text('rename_dialog_title'),
            get_text('rename_dialog_prompt'),
            target['name'],
            self.window(),
        )
        if dlg.exec():
            new_name = dlg.getText()
            if not new_name:
                return
            self._sync_cards_to_model()
            for t in self._editing_course_types:
                if t['id'] == type_id:
                    t['name'] = new_name
                    break
            # 只更新该卡片名字，不必整表重建
            for card in self._course_type_cards:
                if card.type_id == type_id:
                    card.set_name(new_name)
                    break

    def _delete_course_type(self, type_id):
        """删除课程类型，先弹出确认框。"""
        target = next((t for t in self._editing_course_types if t['id'] == type_id), None)
        if target is None:
            return
        confirmed = show_confirm(
            get_text('delete_confirm_title'),
            get_text('delete_confirm_message').format(name=target['name']),
            self.window(),
        )
        if not confirmed:
            return
        self._sync_cards_to_model()
        self._editing_course_types = [
            t for t in self._editing_course_types if t['id'] != type_id
        ]
        self._rebuild_course_type_cards()

    # ----- 数据加载与持久化 -----

    def populate_from_current(self):
        """从全局状态填充控件。每次切到该页都会调用一次。"""
        # 教师名单
        self.teacher_text.setPlainText('\n'.join(current_teacher_list))

        # 课程类型（含每类型的保护词）
        self._reset_editing_state_from_current()
        self._rebuild_course_type_cards()

        # 主题、强调色、语言
        config = self.main_window.config
        theme_value = config.get('theme', 'system')
        self.theme_combo.setCurrentIndex(['system', 'light', 'dark'].index(
            theme_value if theme_value in ('system', 'light', 'dark') else 'system'
        ))
        self.accent_switch.setChecked(bool(config.get('use_system_accent', True)))
        self.language_combo.setCurrentIndex(0 if current_language == 'zh' else 1)

    def save_settings(self):
        """保存所有设置。"""
        global current_teacher_list, current_language, current_course_rules

        # 教师名单
        text = self.teacher_text.toPlainText()
        new_list = [name.strip() for name in text.split('\n') if name.strip()]
        current_teacher_list = new_list
        save_teachers(new_list)

        # 同步所有卡片关键词与保护词
        self._sync_cards_to_model()

        # 写入课程规则（保护词已并入各 course_type）
        current_course_rules = {
            'course_types': [
                {
                    'id': t['id'],
                    'name': t['name'],
                    'keywords': list(t.get('keywords', [])),
                    'protected_words': list(t.get('protected_words', []))
                }
                for t in self._editing_course_types
            ]
        }
        save_course_rules(current_course_rules)

        # 主题
        theme_value = ['system', 'light', 'dark'][self.theme_combo.currentIndex()]
        self.main_window.config['theme'] = theme_value
        self.main_window.config['use_system_accent'] = self.accent_switch.isChecked()

        # 语言
        new_language = 'zh' if self.language_combo.currentIndex() == 0 else 'en'
        if new_language != current_language:
            current_language = new_language
        self.main_window.config['language'] = current_language

        save_config(self.main_window.config)

        # 应用主题与语言
        self.main_window.apply_theme()
        self.main_window.apply_accent_color()
        self.main_window.update_language()

        # 主页表格也要刷新（课程类型可能有增删）
        self.main_window.home_interface.rebuild_options_table()

        InfoBar.success(
            title=get_text('success'),
            content=get_text('settings_saved'),
            duration=2500,
            position=InfoBarPosition.TOP,
            parent=self,
        )

    def reset_course_rules(self):
        """恢复默认课程识别规则。"""
        if not show_confirm(get_text('warning'), get_text('reset_confirm'), self.window()):
            return

        global current_course_rules
        current_course_rules = json.loads(json.dumps(DEFAULT_COURSE_RULES))
        save_course_rules(current_course_rules)

        # 刷新设置面板（课程类型卡片中已包含保护词）
        self._reset_editing_state_from_current()
        self._rebuild_course_type_cards()

        # 主页表格也要刷新
        self.main_window.home_interface.rebuild_options_table()

        InfoBar.success(
            title=get_text('success'),
            content=get_text('rules_reset'),
            duration=2500,
            position=InfoBarPosition.TOP,
            parent=self,
        )

    # ----- 多语言刷新 -----

    def update_language(self):
        self.title_label.setText(get_text('settings_title'))
        self.appearance_label.setText(get_text('appearance'))
        self.theme_label.setText(get_text('theme_mode'))
        self.accent_label.setText(get_text('use_accent'))
        self.language_label.setText(get_text('language_setting'))
        self.teacher_list_label.setText(get_text('teacher_list'))
        self.teacher_hint_label.setText(get_text('teacher_hint'))
        self.course_rules_label.setText(get_text('course_rules'))
        self.course_rules_hint_label.setText(get_text('course_rules_hint'))
        self.add_type_btn.setText(get_text('add_course_type'))
        self.no_types_label.setText(get_text('no_types_in_settings'))
        self.save_btn.setText(get_text('save_settings'))
        self.reset_btn.setText(get_text('reset_default'))

        # 更新主题下拉
        idx = self.theme_combo.currentIndex()
        self.theme_combo.clear()
        self.theme_combo.addItems([
            get_text('system'), get_text('light'), get_text('dark')
        ])
        self.theme_combo.setCurrentIndex(idx)

        # 强调色文本
        accent_color = get_windows_accent_color()
        self.accent_preview_label.setText(
            f"{get_text('current_accent')}: {accent_color or 'N/A'}"
        )

        # 让所有课程类型卡片刷新自己的工具提示和提示文字
        for card in self._course_type_cards:
            card.update_language()


# ============================================================================
# 主窗口：FluentWindow + 左侧导航 + 两个子界面
# ============================================================================

class MainWindow(FluentWindow):
    """应用主窗口。继承自 FluentWindow，自动获得 Mica 效果（Win11）和左侧导航栏。"""

    def __init__(self):
        super().__init__()

        self.config = load_config()
        global current_language
        current_language = self.config.get('language', 'zh')

        # 创建子界面
        self.home_interface = HomeInterface(self)
        self.setting_interface = SettingInterface(self)

        # 添加到导航
        self.addSubInterface(
            self.home_interface, FluentIcon.HOME, get_text('home_nav'),
            position=NavigationItemPosition.TOP,
        )
        self.addSubInterface(
            self.setting_interface, FluentIcon.SETTING, get_text('settings_nav'),
            position=NavigationItemPosition.BOTTOM,
        )

        # 切换到设置页时刷新一次内容
        self.stackedWidget.currentChanged.connect(self._on_interface_changed)

        # 初始化窗口
        self.setWindowTitle(get_text('app_title'))
        self.resize(1000, 720)
        try:
            self.setWindowIcon(QIcon('icon.ico'))
        except Exception:
            pass

        # 应用主题与强调色
        self.apply_theme()
        self.apply_accent_color()

        # 检查依赖
        self._check_dependencies()

    # ----- 主题与强调色 -----

    def apply_theme(self):
        """根据 config 设置 qfluentwidgets 主题。AUTO 会自动跟随系统深色 / 浅色。"""
        mode = self.config.get('theme', 'system')
        if mode == 'light':
            setTheme(Theme.LIGHT)
        elif mode == 'dark':
            setTheme(Theme.DARK)
        else:
            setTheme(Theme.AUTO)

    def apply_accent_color(self):
        """如果启用了跟随系统主题色，则把它应用到 qfluentwidgets。"""
        if not self.config.get('use_system_accent', True):
            return
        accent_hex = get_windows_accent_color()
        if accent_hex:
            try:
                setThemeColor(QColor(accent_hex))
            except Exception:
                pass

    # ----- 接口切换 -----

    def _on_interface_changed(self, _index):
        """切换到设置页时刷新设置内容；其它情况下不做特殊处理。"""
        current = self.stackedWidget.currentWidget()
        if current is self.setting_interface:
            self.setting_interface.populate_from_current()

    # ----- 多语言刷新 -----

    def update_language(self):
        """语言改变时刷新整个 UI 的文本。"""
        self.setWindowTitle(get_text('app_title'))
        self.home_interface.update_language()
        self.setting_interface.update_language()

        # 导航栏文字。使用 routeKey 找到对应 widget。
        try:
            home_key = self.home_interface.objectName()
            setting_key = self.setting_interface.objectName()
            for key, target_text in [
                (home_key, get_text('home_nav')),
                (setting_key, get_text('settings_nav')),
            ]:
                widget = self.navigationInterface.panel.widget(key)
                if widget is not None and hasattr(widget, 'setText'):
                    widget.setText(target_text)
        except Exception:
            # 老版本 qfluentwidgets 可能没有这条路径，忽略即可，只是导航栏文本不变
            pass

    # ----- 依赖检查 -----

    def _check_dependencies(self):
        """启动后检查可选依赖是否齐全，缺失则弹出警告横幅。

        openpyxl / pandas 在模块顶部以可选方式导入：缺失时为 None。
        xlrd 仅在读取 .xls 时调用，这里同样做一次 import 探测。
        """
        missing_libs = []
        if openpyxl is None:
            missing_libs.append("openpyxl")
        if pd is None:
            missing_libs.append("pandas")
        try:
            import xlrd  # noqa: F401
        except ImportError:
            missing_libs.append("xlrd==2.0.1")
        if missing_libs:
            InfoBar.warning(
                title=get_text('warning'),
                content=f"{get_text('missing_libs')}{' '.join(missing_libs)}",
                duration=6000,
                position=InfoBarPosition.TOP,
                parent=self,
            )


# ============================================================================
# 入口
# ============================================================================

def main():
    set_dpi_awareness()

    global current_teacher_list, current_course_rules
    current_teacher_list = load_teachers()
    current_course_rules = load_course_rules()

    app = QApplication(sys.argv)
    app.setApplicationName("Schedule Processor")

    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()