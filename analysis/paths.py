"""
项目路径解析（跨平台）
======================
所有分析脚本统一从此模块获取路径，兼容 Windows / macOS / Linux。

路径优先级：
1. 环境变量 THYROID_REPO_ROOT（显式指定仓库根目录）
2. 由本文件所在位置向上两级推导（本文件位于 <repo>/analysis/paths.py）

说明：仓库中不包含含患者标识信息的原始数据文件。
数据获取方式见 data/README.md。
"""
import os

_THIS = os.path.abspath(__file__)
_ANALYSIS_DIR = os.path.dirname(_THIS)
REPO_ROOT = os.environ.get(
    'THYROID_REPO_ROOT',
    os.path.abspath(os.path.join(_ANALYSIS_DIR, os.pardir)))

ANALYSIS_DIR = os.path.join(REPO_ROOT, 'analysis')
FIG_ROOT = os.path.join(REPO_ROOT, 'figures')
PANEL_DIR = os.path.join(FIG_ROOT, 'panels')
COMBINED_DIR = os.path.join(FIG_ROOT, 'combined')
SOURCE_DIR = os.path.join(FIG_ROOT, 'source')
DATA_DIR = os.path.join(REPO_ROOT, 'data')
TABLES_DIR = os.path.join(REPO_ROOT, 'tables')

# 关键数据文件
PREPARED_CSV = os.path.join(DATA_DIR, 'prepared_data.csv')
MATCHED_CSV = os.path.join(DATA_DIR, 'matched_final.csv')
NUMBERS_JSON = os.path.join(ANALYSIS_DIR, 'authoritative_numbers.json')


def ensure_dirs():
    """确保输出目录存在。"""
    for d in (ANALYSIS_DIR, PANEL_DIR, COMBINED_DIR, SOURCE_DIR,
              TABLES_DIR):
        os.makedirs(d, exist_ok=True)


def check_inputs():
    """检查必需输入文件是否存在，返回缺失列表。"""
    missing = []
    for f in (PREPARED_CSV, MATCHED_CSV):
        if not os.path.isfile(f):
            missing.append(f)
    return missing
