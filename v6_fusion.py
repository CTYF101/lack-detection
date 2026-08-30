#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
采购单审核 - 融合版 v6.1（超采+少采+未采）
============================================
基于 v6.0，补货内配再增强：

v6.0 核心修复（低有货天数导致补货量虚高）：
- 问题：日均销量 = 7日销量 / 7日有货天数。当 7日有货天数极小(1~2天)时，
  缺货期的偶发销量被放大成虚高日均（实测放大 6~14 倍），补货量随之离谱偏大。
  典型案例：某高光修容棒·长沙，7日销6件但仅有货1天→日均被算成6件/天，
  按20天铺货得120件、补货建议51件；而其30日销量仅18件(真实日均0.6)，人工只下15件。
- 修复：新增 robust_daily()，当 7日有货天数 < LOW_DAYS_GUARD(=3) 时，
  日均改取 min(7日口径, 30日口径)，用更长窗口的30日数据压住虚高；
  有货天数充足(>=3)时维持纯7日口径，与 v5 完全一致。
- 周转、补货量、内配配出量三处统一改用稳健日均驱动，口径一致。

v6.1 新增（2026-08-11）：
- ① 日历日均封顶（治本补 v6.0 残余漏洞）：v6.0 的 min(7日,30日) 在「7日和30日
     有货天数都极小」时仍失效（两口径被同一缺货污染）。v6.1 追加一层封顶：当
     本仓 30日有货天数 < CAP_DAYS_GUARD(=5) 时，日均不得超过 (30日销量/30)×CAP_K(=3)，
     即用「日历日均」给不可信的高日均封顶，×K 留出缺货少卖的余量。
     实测：隔离霜PRO·重庆 补货 27→不再报（在途已够）；唇膏812·厦门 27→17。
- ② 赠品不管控补货：采购价为0的赠品（采销大表「全国平均仓报价」=0）不参与补货信号，
     直接跳过（GIFT_SKIP_REBUY=True）。
- ③ 三个业务标（仅打标、不参与计算判断，供采控参考 + 看板分区展示）：
     · 高周转慎补：全国「数量周转」> HIGH_TURN_TAG(=40)，一般不补除非单仓缺很严重；
     · 月销少建议售止：全国30日销量 < LOW_MONTH_SALES_TAG(=10)，基本卖不动，建议售止不补；
     · 赠品：全国平均仓报价=0。
- ④ band 加成天数可自定义：超采 std_purchase 的 band 加成（A/B/C/D/E/F）从硬编码
     改为参数 BAND_BONUS，skill 触发前询问用户，用户不填则用默认值。
     ⚠️ 修正：原 v6.0 代码只处理 A/B/C/D，E/F 落到 else=+0；v6.1 显式列全六档。

继承 v5 全部逻辑：
  v5.3 未采「是否售完即止」标记；v5.2 补货内配重构(采购优先/内配次之/滞销线45)；
  v5.1 超采区域信息修复。

输出：
  - 采购单审核结果_融合版_v5.xlsx（超采+少采+未采合并，审核类型列区分）
  - 采购单审核结果_超采/少采/未采_v5.xlsx

依赖：caigoudan-shenhe-dajian-luoji-v6.py（超采核心，内容同v5，仅文件名区分）
"""

import sys, os, pandas as pd, numpy as np
from math import radians, cos, sin, asin, sqrt

# ========== 路径配置（用户自行修改） ==========
PO_PATH = ""       # 采购单文件路径，亦可通过 run_audit_fusion() 传入
GE_PATH = ""       # 采销大表文件路径
THRESHOLD_PATH = "" # 阈值配置路径，无则用30兜底
OUT_DIR = ""       # 输出目录，默认为当前目录
IS_MEIZHUANG = True  # True=美妆14大区, False=普通8大区

# ========== 补货内配参数 ==========
IN_TURNOVER_GOAL = 20      # 配入仓缺货阈值（周转<20天需补货）
UNSALABLE_TURNOVER = 45    # 滞销线（唯一一条线）：周转>45才算滞销、才有资格当配出源；
                           # 配出到该仓剩余周转回落到45为止。采购优先、内配次之。

# ========== v6 新增：低有货天数保护 ==========
# 背景：日均销量 = 7日销量 / 7日有货天数。当有货天数极小(1~2天)时，这个除法会把
# 缺货那几天的偶发销量放大成虚高日均（实测放大 6~14 倍），进而把补货量吹到离谱。
# 而"有货天数很小"本身往往正是缺货造成的——不能反用缺货期销量当常态日均去铺货。
# 修复：当 7日有货天数 < 阈值时，改用 30日口径日均 与 7日口径日均 取小者，
#       用更稳的 30日数据压住虚高。有货天数充足(>=阈值)时维持原 7日口径不变。
LOW_DAYS_GUARD = 3         # 7日有货天数 < 3 触发保护（即 1、2 天时启用）
DAILY_FALLBACK_30 = True   # True=启用30日口径兜底取小；False=回到纯7日口径(旧v5行为)

# ========== v6.1 新增：日历日均封顶（治本补 v6.0 残余漏洞） ==========
# 背景：v6.0 的 min(7日,30日) 在「7日和30日有货天数都极小」时仍失效——两个口径
# 被同一段缺货污染，min 出来照样虚高（典型：隔离霜PRO·重庆，7日/30日有货天数都=1，
# 日均仍被算成2件/天）。真正的信号是「有货天数=样本置信度」：有货天数越少，这个高
# 日均越不可信。修复：当本仓 30日有货天数 < CAP_DAYS_GUARD 时，日均不得超过
# 「日历日均」(30日销量/30) × CAP_K；×K 给「因缺货而少卖」留出上浮余量，避免误杀真快销断货品。
CAP_ON = True              # 是否启用日历日均封顶
CAP_DAYS_GUARD = 5         # 本仓30日有货天数 < 5 → 样本可疑，启用封顶
CAP_K = 3                  # 日历日均上浮系数（2偏保守/3偏宽松，实测K=3已能干净压掉脏数据）

# ========== v6.1 新增：赠品不管控补货 ==========
# 采购价为0的赠品，业务上不管控其补货，直接不产生补货信号。
# 判定字段：采销大表「全国平均仓报价」=0（SKU级，未采品也能判到，最稳）。
GIFT_SKIP_REBUY = True     # True=赠品跳过补货计算；False=照常算（仅靠打标区分）
GIFT_PRICE_COL_ALIASES = ['全国平均仓报价', '全国平均报价', '平均仓报价']

# ========== v6.1 新增：三个业务标（仅打标，不参与计算判断） ==========
# 采控的经验规则，按用户要求只在输出打标 + 看板分区展示，不改补货计算逻辑本身。
# 全部按「全国行」口径（每SKU一个全国汇总行）判定。
HIGH_TURN_TAG = 40         # 全国「数量周转」> 40 → 打「高周转慎补」标（一般不补，除非单仓缺很严重）
LOW_MONTH_SALES_TAG = 10   # 全国 30日有效销量 < 10 → 打「月销少·建议售止」标（基本卖不动）
NATIONAL_TURN_COL_ALIASES = ['数量周转', '全国数量周转', '周转天数', '数量周转天数']

# ========== v6.1 新增：band 加成天数（可由用户在 skill 触发前自定义） ==========
# 超采核心 std_purchase 的 band 加成：阈值 = 有销量阈值 + band加成。
# 原 v6.0 代码只硬编码了 A/B/C/D，E/F 落到 else=+0（漏档）；v6.1 显式列全六档，
# 并改为参数传入。skill 触发时询问用户是否自定义，用户不填则用下方默认值。
BAND_BONUS_DEFAULT = {'A': 10, 'B': 8, 'C': 8, 'D': 3, 'E': 0, 'F': 0}
BAND_BONUS = dict(BAND_BONUS_DEFAULT)  # 运行时可被 run_audit_fusion(band_bonus=...) 覆盖

# 规则1「是否铺货」判断所用列名（采销大表可能用不同别名，按序取首个命中的列）
PURCHASE_IN_30_ALIASES = ['30日采购入库数量', '30天采购入库量', '30日采购入库量', '30天采购入库数量']

# ========== 地理位置（内配调拨用） ==========
LOCATION_DF = {
    '北京':(116.414042,39.912389), '上海':(121.452602,31.245565),
    '广州':(113.265805,23.145276), '成都':(104.103951,30.579317),
    '武汉':(114.314451,30.627061), '沈阳':(123.494702,41.705038),
    '西安':(108.94244,34.352617), '德州':(116.374948,37.450407),
    '南京':(118.7915619,32.0615513), '郑州':(113.300109,34.8049096),
    '杭州':(120.1551,30.2741), '重庆':(106.5516,29.5630),
    '厦门':(118.0894,24.4798), '长沙':(112.9794,28.2133),
    '青岛':(120.3826,36.0671), '天津':(117.2009,39.0850)
}
LI_WAREHOUSE = list(LOCATION_DF.keys())

def distance(a, b):
    """Haversine 距离计算（km）"""
    if a not in LOCATION_DF or b not in LOCATION_DF:
        return 9999
    d1, d2 = LOCATION_DF[a], LOCATION_DF[b]
    lon1, lat1, lon2, lat2 = map(radians, [d1[0], d1[1], d2[0], d2[1]])
    dlon = lon2 - lon1
    dlat = lat2 - lat1
    a_v = sin(dlat/2)**2 + cos(lat1) * cos(lat2) * sin(dlon/2)**2
    c = 2 * asin(sqrt(a_v))
    return c * 6371  # km


def _norm_sold_out(v):
    """采销大表『是否售完即止』原始值归一化为 是/否 两值（未标记/空/0 一律视为『否』）"""
    s = str(v).strip().lower()
    return '是' if s in ('是', '1', '1.0', 'y', 'yes', 'true', '√', '是的') else '否'


def robust_daily(sales7, days7, sales30, days30):
    """v6/v6.1 稳健日均销量（件/天）。

    旧口径：日均 = 7日销量 / 7日有货天数。有货天数极小(1~2天)时，
    这个除法把缺货期的偶发销量放大成虚高日均（实测 6~14 倍），补货量随之虚高。

    v6.0：当 7日有货天数 < LOW_DAYS_GUARD 时，取 min(7日口径, 30日口径)。
    v6.1：再追加一层「日历日均封顶」——当本仓 30日有货天数 < CAP_DAYS_GUARD 时，
          日均不得超过 (30日销量/30) × CAP_K。这治本补上 v6.0 的残余漏洞：
          当 7日和30日有货天数都极小时，min(7日,30日) 仍虚高，而日历日均
          (以整30天为分母) 不受「有货天数少」污染，能真正压住。

    返回 (daily, used) —— daily 为件/天，used 为口径标记
      ('7日' / 'min(7,30)' / '单口径' / '封顶' / 'none')。
    """
    d7 = None
    if sales7 > 0 and days7 > 0:
        d7 = sales7 / days7
    if not DAILY_FALLBACK_30 or days7 >= LOW_DAYS_GUARD:
        # 有货天数充足或未启用兜底：维持 7 日口径
        base, used = (d7 if d7 is not None else 0.0), '7日'
    else:
        # 触发 v6.0 保护：7日有货天数 < 阈值 → 用 30 日口径兜底取小
        d30 = None
        if sales30 > 0 and days30 > 0:
            d30 = sales30 / days30
        cands = [x for x in (d7, d30) if x is not None and x > 0]
        if not cands:
            base, used = 0.0, 'none'
        else:
            base, used = min(cands), ('min(7,30)' if len(cands) == 2 else '单口径')

    # v6.1 日历日均封顶：本仓30日有货天数少 → 高日均不可信，用日历日均×K 封顶
    if CAP_ON and base > 0 and days30 < CAP_DAYS_GUARD:
        cap = (sales30 / 30.0) * CAP_K
        if cap > 0 and cap < base:
            return cap, '封顶'
    return base, used

# ========== v6.1 辅助：赠品/三标 SKU 级映射（基于采销大表全国行） ==========
def build_sku_tag_maps(df_national, price_col, turn_col):
    """从采销大表全国行构建 SKU→(是否赠品/是否高周转/是否月销少/全国周转/全国月销) 映射。
    三标与赠品判定都用全国行(每SKU一行汇总)，最稳、未采品也覆盖。"""
    gift, high_turn, low_sales, nat_turn, nat_m30 = {}, {}, {}, {}, {}
    for _, r in df_national.iterrows():
        sku = r.get('SKU', None)
        if sku is None:
            continue
        try:
            key = int(sku) if not (isinstance(sku, float) and np.isnan(sku)) else sku
        except Exception:
            key = sku
        price = pd.to_numeric(r.get(price_col, np.nan), errors='coerce') if price_col else np.nan
        turn = pd.to_numeric(r.get(turn_col, np.nan), errors='coerce') if turn_col else np.nan
        m30 = pd.to_numeric(r.get('30日有效销量', np.nan), errors='coerce')
        gift[key] = (not pd.isna(price)) and price == 0
        high_turn[key] = (not pd.isna(turn)) and turn > HIGH_TURN_TAG
        low_sales[key] = (not pd.isna(m30)) and m30 < LOW_MONTH_SALES_TAG
        nat_turn[key] = (round(float(turn), 1) if not pd.isna(turn) else '')
        nat_m30[key] = (int(m30) if not pd.isna(m30) else '')
    return gift, high_turn, low_sales, nat_turn, nat_m30

# ========== 供应商评分卡（v5.4 移植进 v6.1；v6 从 v5.3 分支时曾遗漏此段） ==========
# 评级阈值（可调）：综合精准度 >= EXCELLENT 且 下单量 >= MIN_ORDER → 优秀；< POOR → 需关注；其余 一般
GRADE_EXCELLENT = 1.0     # 综合精准度达此值且下单量达标 → 🟢优秀
GRADE_POOR = 0.8          # 综合精准度低于此值 → 🔴需关注
SCORECARD_MIN_ORDER = 20  # 进入「优秀表扬榜」的最低下单SKU数（防止只下1单刷满分）


def build_supplier_scorecard(df_po, df_fusion):
    """按供应商汇总下单量/金额与超采·少采·未采问题，算下单精准率+综合精准度+评级。
    返回 (表扬榜DataFrame, 问题榜DataFrame, 供应商→(综合精准度,评级)映射)。
    补货精准度口径：
      下单精准率 = 1 - (超采行+少采行)/下单SKU数           （下的单准不准）
      综合精准度 = 1 - (超采行+少采行+未采行)/(下单SKU数+未采行)（含漏下的整体质量）
    """
    if df_po is None or len(df_po) == 0 or '供应商名称' not in df_po.columns:
        empty = pd.DataFrame()
        return empty, empty, {}

    po = df_po.copy()
    po['供应商名称'] = po['供应商名称'].astype(str).str.strip()
    amt_col = 'SKU采购金额' if 'SKU采购金额' in po.columns else None
    if amt_col:
        po[amt_col] = pd.to_numeric(po[amt_col], errors='coerce').fillna(0)

    g = po.groupby('供应商名称').agg(下单SKU数=('SKU', 'count'))
    if amt_col:
        g['下单金额'] = po.groupby('供应商名称')[amt_col].sum()
    else:
        g['下单金额'] = 0

    # 融合版里各供应商的问题行数（超采/少采/未采）
    fus = df_fusion.copy()
    if '供应商名称' in fus.columns:
        fus['供应商名称'] = fus['供应商名称'].astype(str).str.strip()
    else:
        fus['供应商名称'] = ''

    def cnt(t):
        return fus[fus['审核类型'] == t].groupby('供应商名称').size()
    over_c = cnt('超采').rename('超采行')
    less_c = cnt('少采').rename('少采行')
    none_c = cnt('未采').rename('未采行')
    over_amt = pd.to_numeric(fus.loc[fus['审核类型'] == '超采', '超采金额'], errors='coerce')
    over_amt = fus[fus['审核类型'] == '超采'].assign(_a=over_amt).groupby('供应商名称')['_a'].sum().rename('超采金额')

    sc = g.join([over_c, less_c, none_c, over_amt]).fillna(0)
    for c in ['超采行', '少采行', '未采行']:
        sc[c] = sc[c].astype(int)

    # 精准度
    order = sc['下单SKU数'].replace(0, 1)
    sc['下单精准率'] = ((sc['下单SKU数'] - sc['超采行'] - sc['少采行']) / order).clip(0, 1).round(4)
    denom = (sc['下单SKU数'] + sc['未采行']).replace(0, 1)
    sc['综合精准度'] = ((sc['下单SKU数'] - sc['超采行'] - sc['少采行']) / denom).clip(0, 1).round(4)

    def grade(r):
        if r['综合精准度'] < GRADE_POOR:
            return '🔴需关注'
        if r['综合精准度'] >= GRADE_EXCELLENT and r['下单SKU数'] >= SCORECARD_MIN_ORDER:
            return '🟢优秀'
        return '🟡一般'
    sc['评级'] = sc.apply(grade, axis=1)
    sc = sc.reset_index()

    # 表扬榜：零超采零少采零未采（下单全对），按下单金额降序
    praise = sc[(sc['超采行'] == 0) & (sc['少采行'] == 0) & (sc['未采行'] == 0)].copy()
    praise = praise.sort_values('下单金额', ascending=False)
    # 问题榜：有任一问题，按综合精准度升序（最差在前）
    issue = sc[(sc['超采行'] > 0) | (sc['少采行'] > 0) | (sc['未采行'] > 0)].copy()
    issue = issue.sort_values(['综合精准度', '下单金额'], ascending=[True, False])

    cols = ['供应商名称', '评级', '下单SKU数', '下单金额', '超采行', '少采行', '未采行',
            '超采金额', '下单精准率', '综合精准度']
    praise = praise[cols].round({'下单金额': 0, '超采金额': 0})
    issue = issue[cols].round({'下单金额': 0, '超采金额': 0})

    supplier_map = {r['供应商名称']: (r['综合精准度'], r['评级']) for _, r in sc.iterrows()}
    return praise, issue, supplier_map

# ========== 加载超采核心模块 ==========
import importlib.util
_HERE = os.path.dirname(os.path.abspath(__file__))
# v6 优先加载 -v6 版超采核心（内容与 v5 一致，仅文件名区分版本），找不到回退原文件
_CORE_CANDIDATES = [
    os.path.join(_HERE, "caigoudan-shenhe-dajian-luoji-v6.py"),
    os.path.join(_HERE, "caigoudan-shenhe-dajian-luoji.py"),
    "./scripts/caigoudan-shenhe-dajian-luoji-v6.py",
    "./scripts/caigoudan-shenhe-dajian-luoji.py",
]
_core_path = next((p for p in _CORE_CANDIDATES if os.path.exists(p)), None)
if _core_path is None:
    raise FileNotFoundError(
        "找不到超采核心脚本 caigoudan-shenhe-dajian-luoji.py，请确认路径。\n已尝试：\n"
        + "\n".join(_CORE_CANDIDATES))
print(f"加载超采核心脚本: {_core_path}")
sys.path.insert(0, os.path.dirname(_core_path))
spec = importlib.util.spec_from_file_location("m", _core_path)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)


# ========== 辅助函数：长库龄占比计算 ==========
def calc_age_pct(age, stock):
    """计算长库龄占比（百分比），返回字符串"""
    age = pd.to_numeric(age, errors='coerce')
    stock = pd.to_numeric(stock, errors='coerce')
    if pd.isna(age) or age <= 0:
        age = 0
    if pd.isna(stock) or stock <= 0:
        stock = 0
    if stock == 0:
        if age == 0:
            return '无现货库存且无长库龄'
        return '无现货库存'
    if age == 0:
        return '0%'
    return f'{age / stock * 100:.2f}%'


def calc_national_col(df_combined, df_national):
    """基于独立保留的全国行数据计算长库龄占比_全国"""
    if df_national.empty or '长库龄库存件数' not in df_national.columns:
        df_combined['长库龄占比_全国'] = '无全国行数据'
        return df_combined

    national_map = {}
    for _, r in df_national.iterrows():
        sku = r.get('SKU', None)
        age = pd.to_numeric(r.get('长库龄库存件数', 0), errors='coerce')
        stock = pd.to_numeric(r.get('现货库存', 0), errors='coerce')
        if pd.isna(age): age = 0
        if pd.isna(stock): stock = 0
        if sku is not None:
            national_map[sku] = (age, stock)

    def get_national_pct(row):
        sku = row.get('SKU')
        if sku in national_map:
            a, s = national_map[sku]
            return calc_age_pct(a, s)
        sku_key = int(sku) if not (isinstance(sku, float) and np.isnan(sku)) else sku
        if sku_key in national_map:
            a, s = national_map[sku_key]
            return calc_age_pct(a, s)
        return '无全国行数据'

    df_combined['长库龄占比_全国'] = df_combined.apply(get_national_pct, axis=1)
    return df_combined


# ========== 缺货分析模块（v6.3 新增；移植自库存缺货分析，逻辑搬进后端） ==========
# 缺货预警表 → 缺货明细。用于：①给少采/未采行贴 PV/损失；②独立缺货分析输出。
# 匹配粒度 SKU×仓（用户铁律）；仓名去「配送中心/仓」后缀对齐到 16 大仓城市。

# 缺货预警表字段别名映射（付表 45 列）
SHORTAGE_FIELD_MAP = {
    'SKU':        ['商品编码', 'SKU编码', 'SKU', 'sku'],
    '商品名称':    ['商品名称', 'sku名称', '商品标题'],
    'DC编码':      ['配送中心ID', 'DC编码', '配送中心编码', 'dcid'],
    '区域':        ['配送中心名称', '配送中心', 'DC名称', '仓库名称'],  # 去后缀后对齐城市名
    '品牌':        ['主品牌名称', '品牌', '品牌名称'],
    '品牌编码':    ['主品牌编码', '品牌编码'],
    '供应商':      ['默认供应商名称', '供应商名称', '供应商'],
    '预警类型':    ['预警类型'],
    '连续断货天数': ['连续断货天数', '最长断货天数'],
    '累计无货PV':  ['累计无货PV', '累计无货pv', '无货PV'],
    '现货库存':    ['现货库存'],
    '可售天数':    ['可售天数'],
    '采购未到货数量': ['采购未到货数量', '采购未到货'],
    '预订数量':    ['预订数量'],
    '预订到货日期': ['预订到货日期'],
    '前台是否有货': ['前台是否有货'],
    '是否开平行库存': ['平行库存', '是否开平行库存'],
    '是否售完即止': ['售完即止', '是否售完即止'],
    '促销赠品标识': ['促销赠品', '促销赠品标识'],
    '新品':        ['新品', '是否新品'],
    '采销负责人':  ['销售员名称', '采销负责人', '采销', '销售员'],
    '采销erp':     ['销售员ERP', '采销erp', '销售员erp'],
    '采控负责人':  ['采控员名称', '采控负责人', '采控'],
    '采控erp':     ['采控员ERP', '采控erp'],
    '7日收货地有效销量':  ['7日收货地有效销量', '7日有效销量'],
    '14日收货地有效销量': ['14日收货地有效销量', '14日有效销量'],
    '28日收货地有效销量': ['28日收货地有效销量', '28日有效销量'],
    '二级部门':    ['二级部门名称', '二级部门'],
    '预估销售损失金额': ['预估销售损失金额', '预计销售损失金额'],
}


def _norm_dc_city(v):
    """仓名归一化：去「配送中心/仓」后缀 → 对齐到 16 大仓城市名（北京/上海…）。"""
    return str(v).strip().replace('配送中心', '').replace('仓', '').strip()


def _s_yes(v):
    """缺货表 是/否 或 0/1 归一化布尔。"""
    s = str(v).strip().lower()
    return s in ('是', '1', '1.0', 'y', 'yes', 'true', '√', '是的')


def _s_num(v):
    try:
        if v is None or str(v).strip() == '':
            return 0.0
        return float(str(v).replace(',', ''))
    except Exception:
        return 0.0


def _map_shortage_cols(df_raw):
    """按 SHORTAGE_FIELD_MAP 把缺货表原始列取到标准列名（原表列名去空格小写匹配）。"""
    idx = {str(c).replace(' ', '').replace('（', '(').replace('）', ')').lower(): c
           for c in df_raw.columns}
    out = pd.DataFrame()
    for tgt, aliases in SHORTAGE_FIELD_MAP.items():
        col = None
        for a in aliases:
            key = str(a).replace(' ', '').replace('（', '(').replace('）', ')').lower()
            if key in idx:
                col = idx[key]
                break
        out[tgt] = df_raw[col] if col is not None else ''
    return out


def build_shortage_detail(shortage_path):
    """读缺货预警表 → 缺货明细 DataFrame（含补货建议）。

    移植缺货判断逻辑，搬进后端并修正低日销 bug：
      - 仅保留主品「累计无货PV」非空；
      - 连续断货>20天 且 (售完即止 或 开平行) → 剔除（长期断货）；
      - 可售天数>7 → 剔除（库存够卖）；
      - 低日销(28日销量<5)正常品：已开平行→"低日销开平行库存无需补货"；
        未开平行→"需打开平行库存"（付 md 两条件误写成都=是，此处以其 HTML 正确版为准）。
    """
    raw = pd.read_excel(shortage_path, engine='openpyxl')
    df = _map_shortage_cols(raw)
    rows = []
    for _, r in df.iterrows():
        if str(r['SKU']).strip() == '' or str(r['区域']).strip() == '':
            continue
        is_gift = _s_yes(r['促销赠品标识'])
        r_out = dict(r)
        r_out['商品属性'] = '赠品' if is_gift else '主品'
        r_out['区域'] = _norm_dc_city(r['区域'])
        if (not is_gift) and str(r['累计无货PV']).strip() == '':
            continue
        if _s_num(r['连续断货天数']) > 20 and _s_yes(r['是否售完即止']):
            continue
        if (not is_gift) and _s_num(r['连续断货天数']) > 20 and _s_yes(r['是否开平行库存']):
            continue
        if _s_num(r['可售天数']) > 7:
            continue
        is_new = _s_yes(r['新品'])
        if _s_num(r['预订数量']) > 0:
            r_out['补货建议'] = '已打开预定'
        elif _s_num(r['采购未到货数量']) > 0:
            r_out['补货建议'] = '需打开预定'
        elif (not is_new) and _s_num(r['28日收货地有效销量']) < 5:
            r_out['补货建议'] = '低日销开平行库存无需补货' if _s_yes(r['是否开平行库存']) else '需打开平行库存'
        else:
            r_out['补货建议'] = ''
        rows.append(r_out)
    return pd.DataFrame(rows)


def build_shortage_lookup(df_short):
    """缺货明细 → {(SKU_int, 区域城市名): (累计无货PV, 预估销售损失金额)}，供少采/未采行贴列。"""
    lut = {}
    for _, r in df_short.iterrows():
        try:
            sku = int(float(r['SKU']))
        except Exception:
            continue
        city = _norm_dc_city(r['区域'])
        pv = _s_num(r['累计无货PV'])
        loss = _s_num(r['预估销售损失金额'])
        key = (sku, city)
        # 同键取 PV 较大的一条（保守取最严重缺货信号）
        if key not in lut or pv > lut[key][0]:
            lut[key] = (round(pv, 2), round(loss, 2))
    return lut


def build_rebuy_lookup(new_rows):
    """审核 new_rows（少采/未采行）→ {(SKU_int, 区域城市名): (建议补货量, 当前周转, 操作建议)}。
    供反向贴到缺货明细，让缺货侧看到「系统建议补多少 / 能否内配」。超采行不参与。"""
    lut = {}
    for x in new_rows:
        if x.get('审核类型') not in ('少采', '未采'):
            continue
        try:
            sku = int(float(x.get('SKU')))
        except Exception:
            continue
        city = _norm_dc_city(x.get('区域', ''))
        qty = x.get('建议补货量', '')
        turn = x.get('当前周转', '')
        action = x.get('操作建议', '')
        key = (sku, city)
        # 同键取建议补货量较大的一条
        prev = lut.get(key)
        if prev is None or _s_num(qty) > _s_num(prev[0]):
            lut[key] = (qty, turn, action)
    return lut


def build_shortage_summaries(df_short):
    """缺货明细 → (品牌汇总, 采销Top20) 两张 DataFrame，供独立缺货分析输出。"""
    if df_short.empty:
        return pd.DataFrame(), pd.DataFrame()
    d = df_short.copy()
    for c in ['累计无货PV', '预估销售损失金额', '连续断货天数']:
        d[c] = pd.to_numeric(d[c], errors='coerce').fillna(0)
    # 品牌汇总
    brand = d.groupby('品牌').agg(
        缺货SKU数=('SKU', 'nunique'),
        缺货条目数=('SKU', 'size'),
        总无货PV=('累计无货PV', 'sum'),
        预计销售损失=('预估销售损失金额', 'sum'),
        最长断货天数=('连续断货天数', 'max'),
    ).reset_index().sort_values('预计销售损失', ascending=False)
    brand['总无货PV'] = brand['总无货PV'].round(2)
    brand['预计销售损失'] = brand['预计销售损失'].round(2)
    # 采销Top20（仅主品）
    dm = d[d['商品属性'] != '赠品']
    buyer = dm.groupby('采销负责人').agg(
        缺货SKU数=('SKU', 'nunique'),
        总无货PV=('累计无货PV', 'sum'),
        预计销售损失=('预估销售损失金额', 'sum'),
        最长断货天数=('连续断货天数', 'max'),
    ).reset_index().sort_values('预计销售损失', ascending=False).head(20)
    buyer.insert(0, '排名', range(1, len(buyer) + 1))
    buyer['总无货PV'] = buyer['总无货PV'].round(2)
    buyer['预计销售损失'] = buyer['预计销售损失'].round(2)
    return brand, buyer


# 缺货明细独立输出列（存在才取）
SHORTAGE_OUT_COLS = ['SKU', '商品名称', '区域', '品牌', '商品属性', '预警类型',
                     '前台是否有货', '累计无货PV', '预估销售损失金额', '现货库存',
                     '连续断货天数', '7日收货地有效销量', '28日收货地有效销量',
                     '是否开平行库存', '是否售完即止', '采购未到货数量', '预订数量',
                     '预订到货日期', '采销负责人', '采控负责人', '二级部门', '补货建议']


def build_shortage_detail_sheet(df_shortage, rebuy_lut=None):
    """缺货明细 DataFrame → 排好序、（可选）反向贴补货列的展示用 DataFrame。
    rebuy_lut 非空时（三表模式）给每条缺货明细贴「建议补货量/当前周转/操作建议(审核)」三列，
    让缺货侧也能看到"这个缺货点系统建议补多少、能否内配"。返回 (展示DF, 反向命中行数)。"""
    _sd = df_shortage[[c for c in SHORTAGE_OUT_COLS if c in df_shortage.columns]].copy()
    # 主品在前、按预估损失降序
    if '预估销售损失金额' in _sd.columns:
        _sd['_loss'] = pd.to_numeric(_sd['预估销售损失金额'], errors='coerce').fillna(0)
        _sd['_g'] = (_sd['商品属性'] == '赠品').astype(int) if '商品属性' in _sd.columns else 0
        _sd = _sd.sort_values(['_g', '_loss'], ascending=[True, False]).drop(columns=['_loss', '_g'])
    back_linked = 0
    if rebuy_lut:
        qtys, turns, acts = [], [], []
        for _, r in _sd.iterrows():
            try:
                sku = int(float(r['SKU']))
            except Exception:
                sku = r['SKU']
            hit = rebuy_lut.get((sku, _norm_dc_city(r.get('区域', ''))))
            if hit:
                back_linked += 1
                qtys.append(hit[0]); turns.append(hit[1]); acts.append(hit[2])
            else:
                qtys.append(''); turns.append(''); acts.append('')
        _sd['建议补货量'] = qtys
        _sd['当前周转'] = turns
        _sd['操作建议(审核)'] = acts
    return _sd, back_linked


def write_shortage_report(df_shortage, out_path, rebuy_lut=None):
    """缺货明细 DataFrame → 写出「缺货分析」xlsx（3 sheet：缺货明细/品牌汇总/采销Top20）。
    rebuy_lut 非空（三表模式）时缺货明细额外反向贴补货列。返回 (输出路径, 缺货明细行数)。"""
    if df_shortage is None or df_shortage.empty:
        return None, 0
    df_brand_s, df_buyer_s = build_shortage_summaries(df_shortage)
    _sd, _ = build_shortage_detail_sheet(df_shortage, rebuy_lut)
    with pd.ExcelWriter(out_path) as xw:
        _sd.to_excel(xw, sheet_name='缺货明细', index=False)
        df_brand_s.to_excel(xw, sheet_name='品牌汇总', index=False)
        df_buyer_s.to_excel(xw, sheet_name='采销Top20', index=False)
    return out_path, len(_sd)


# 看板模板文件名（与本脚本同目录）
DASHBOARD_TEMPLATE = "采购单审核+缺货融合看板_v6.3.html"
EMBED_OUT_NAME = "结果看板_可直接打开.html"


def _find_dashboard_template():
    """定位看板模板 html。优先脚本同目录，再回退 备用部署路径 / 核心脚本所在目录 / 输出目录附近。
    找不到返回 None（调用方跳过内嵌看板生成，不影响 xlsx）。"""
    candidates = [
        os.path.join(_HERE, DASHBOARD_TEMPLATE),
        "./scripts/" + DASHBOARD_TEMPLATE,
    ]
    # 核心脚本所在目录（若与本脚本不同目录）
    try:
        if _core_path:
            candidates.append(os.path.join(os.path.dirname(_core_path), DASHBOARD_TEMPLATE))
    except NameError:
        pass
    return next((p for p in candidates if os.path.exists(p)), None)


def build_embedded_dashboard(out_dir, mode, fusion_path=None, shortage_path=None):
    """把跑出的结果 xlsx 以 base64 内嵌进一份看板 html 副本，双击即展示，无需上传、不受 file:// 限制。
    mode: 'audit'(仅审核①) / 'fusion'(三表②) / 'shortage_only'(仅缺货③)。
    定位看板模板（同目录/备用路径/核心脚本目录），注入 window.__EMBED__，写出「结果看板_可直接打开.html」。
    找不到模板时跳过（不影响 xlsx 产出）。返回生成的 html 路径或 None。"""
    tpl = _find_dashboard_template()
    if not tpl:
        print(f"  ⚠️ 未找到看板模板 {DASHBOARD_TEMPLATE}（已在脚本目录/备用路径查找），"
              f"跳过内嵌看板生成——xlsx 已正常产出，可手动上传到空看板查看。")
        return None
    import base64, json
    def _b64(p):
        if p and os.path.exists(p):
            with open(p, 'rb') as f:
                return base64.b64encode(f.read()).decode('ascii')
        return None
    embed = {'mode': mode}
    if fusion_path:
        embed['fusionB64'] = _b64(fusion_path)
    if shortage_path:
        embed['shortageB64'] = _b64(shortage_path)
    with open(tpl, 'r', encoding='utf-8') as f:
        html = f.read()
    inject = "<script>window.__EMBED__=" + json.dumps(embed, ensure_ascii=False) + ";</script>"
    # 必须注入在主脚本之前（放 </head> 前），否则主脚本执行 if(window.__EMBED__) 时它还没定义
    if '</head>' in html:
        html = html.replace('</head>', inject + '</head>', 1)
    elif '</body>' in html:
        html = html.replace('</body>', inject + '</body>', 1)
    else:
        html = inject + html
    out_html = os.path.join(out_dir, EMBED_OUT_NAME)
    with open(out_html, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"✅ 结果看板(双击即看): {out_html}")
    return out_html


def run_shortage_only(shortage_path, out_dir=None):
    """仅缺货表入口：只读缺货预警表 → 输出独立缺货分析（不做采购单审核）。
    供命令行「只给 --shortage」分支、看板单独上传、或外部脚本直接调用。"""
    out_dir = out_dir or os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, "采购单审核结果_缺货分析_v6.xlsx")
    print("=" * 50)
    print("缺货分析（仅缺货表模式，不做采购单审核）")
    print("=" * 50)
    df_shortage = build_shortage_detail(shortage_path)
    saved, rows = write_shortage_report(df_shortage, out_path)
    if saved:
        print(f"✅ 缺货分析: {saved}（缺货明细{rows}行）")
        build_embedded_dashboard(out_dir, 'shortage_only', shortage_path=saved)
    else:
        print("⚠️ 缺货表无有效缺货明细，未输出文件。")
    return {'shortage': saved, 'shortage_rows': rows}


# ========== 采控/采购员筛选（通用，不写死姓名） ==========
# 一份采购单可能混了多个下单人的行。规则：单人→直接跑；多人→必须先确认选谁再跑，
# 绝不默认把多人混着算（多人混算会让别人下的行也进你的审核结果）。
BUYER_COL_ALIASES = ['采控/采购员', '采控员名称', '采控负责人', '采控', '采购员', '下单人']


def _find_buyer_col(df):
    """在采购单里定位「采控/采购员」列，找不到返回 None（老表无此列时不筛，向后兼容）。"""
    cols = {str(c).strip(): c for c in df.columns}
    for alias in BUYER_COL_ALIASES:
        if alias in cols:
            return cols[alias]
    return None


def detect_buyers(po_path):
    """
    探测采购单里「采控/采购员」列的人员分布。供 skill 流程先探测：
      - 单人 → 直接跑；
      - 多人 → 让使用者确认选谁，再带 buyer 重跑。
    返回 dict：{'col': 列名 or None, 'counts': {姓名: 行数, ...}(按行数降序), 'total': 总行数}。
    """
    df = pd.read_excel(po_path, engine='openpyxl')
    col = _find_buyer_col(df)
    if col is None:
        return {'col': None, 'counts': {}, 'total': len(df)}
    s = df[col].dropna().astype(str).str.strip()
    s = s[s != '']
    vc = s.value_counts()
    counts = {name: int(n) for name, n in vc.items()}
    return {'col': col, 'counts': counts, 'total': len(df)}


def _apply_buyer_filter(df_po, buyer):
    """
    按采控/采购员筛采购单。返回 (筛后df, 说明字符串)。
      - 无采控列：不筛，向后兼容（返回原表）。
      - 单人：直接返回全表（buyer 传不传都行），说明记录该唯一人。
      - 多人且 buyer=None：抛 ValueError，列出候选人及行数，要求先确认。
      - 多人且指定 buyer：筛该人；buyer 不在候选里也抛 ValueError 列出可选值。
    """
    col = _find_buyer_col(df_po)
    if col is None:
        print("  [采控筛选] 采购单无「采控/采购员」列，跳过筛选（向后兼容）")
        return df_po, '无采控列'

    s = df_po[col].dropna().astype(str).str.strip()
    s = s[s != '']
    vc = s.value_counts()
    names = list(vc.index)

    if len(names) <= 1:
        only = names[0] if names else '（空）'
        print(f"  [采控筛选] 采购单仅 1 位采控「{only}」({len(df_po)}行)，无需筛选，直接跑")
        return df_po, f'单人:{only}'

    # 多人
    dist = ' / '.join(f'{n}({int(vc[n])}行)' for n in names)
    if not buyer:
        raise ValueError(
            f"采购单混了 {len(names)} 位采控/采购员，需先确认按谁分析后再跑：\n"
            f"    候选：{dist}\n"
            f"    请指定 buyer=姓名（命令行 --buyer 姓名）后重跑。"
        )
    buyer = str(buyer).strip()
    if buyer not in names:
        raise ValueError(
            f"指定的采控「{buyer}」不在采购单里。可选：{dist}"
        )
    mask = df_po[col].astype(str).str.strip() == buyer
    df_f = df_po[mask].copy()
    print(f"  [采控筛选] 多人表，按「{buyer}」筛出 {len(df_f)}/{len(df_po)} 行（其余 {len(names)-1} 人已排除）")
    return df_f, f'多人筛:{buyer}'


# ========== 主流程 ==========
def run_audit_fusion(po_path, ge_path, threshold_path=None, out_dir=None, is_meizhuang=True,
                     band_bonus=None, shortage_path=None, buyer=None):
    """
    完整执行采购单审核融合版（超采+少采+未采）

    参数：
        po_path: 采购单Excel路径
        ge_path: 采销大表Excel路径
        threshold_path: 阈值配置Excel路径（None则全用30兜底）
        out_dir: 输出目录（None则输出到当前目录）
        is_meizhuang: True=美妆14大区, False=普通8大区
        band_bonus: dict，超采 band 加成天数，形如 {'A':10,'B':8,'C':8,'D':3,'E':0,'F':0}。
                    None → 用默认 BAND_BONUS_DEFAULT。skill 触发前询问用户，用户不填走默认。
        shortage_path: 缺货预警表Excel路径（None=不做缺货关联，行为与旧版完全一致）。
                    传入时：①给少采/未采行按 SKU×仓 贴「累计无货PV」「预估销售损失金额」两列；
                    ②额外输出独立「缺货分析」结果表。超采行不参与缺货关联。
        buyer: 采控/采购员姓名（可选）。采购单常混多人下单行，规则：
                    单人→忽略该参数直接跑；多人且未指定→抛错列出候选让先确认；
                    多人且指定→只保留该人的行再分析。姓名来自数据、不写死。
    """
    global PO_PATH, GE_PATH, THRESHOLD_PATH, OUT_DIR, IS_MEIZHUANG, BAND_BONUS
    PO_PATH = po_path
    GE_PATH = ge_path
    THRESHOLD_PATH = threshold_path or ''
    OUT_DIR = out_dir or os.getcwd()
    IS_MEIZHUANG = is_meizhuang
    # band 加成：用户传入则覆盖默认（缺档自动补默认值，容错）
    BAND_BONUS = dict(BAND_BONUS_DEFAULT)
    if band_bonus:
        for k, v in band_bonus.items():
            try:
                BAND_BONUS[str(k).strip().upper()] = float(v)
            except Exception:
                pass
    print(f"  [band加成] 本次采用：{BAND_BONUS}")

    # 输出路径
    OUT_FUSION = os.path.join(OUT_DIR, "采购单审核结果_融合版_v5.xlsx")
    OUT_OVER   = os.path.join(OUT_DIR, "采购单审核结果_超采_v5.xlsx")
    OUT_LESS   = os.path.join(OUT_DIR, "采购单审核结果_少采_v5.xlsx")
    OUT_NONE   = os.path.join(OUT_DIR, "采购单审核结果_未采_v5.xlsx")
    OUT_SUPPLIER = os.path.join(OUT_DIR, "采购单审核结果_供应商评分卡_v5.xlsx")
    OUT_SHORTAGE = os.path.join(OUT_DIR, "采购单审核结果_缺货分析_v6.xlsx")

    print("=" * 50)
    print("采购单审核 - 融合版 v6.1（封顶+三标+band可填）")
    print("=" * 50)

    # ========== 1. 读取并校验原始字段 ==========
    print("\n步骤0: 读取文件...")
    df_po = pd.read_excel(PO_PATH, engine='openpyxl')

    # v6.3.3：采控/采购员筛选。采购单常混多人下单行，单人直跑、多人须先确认选谁。
    df_po, _buyer_note = _apply_buyer_filter(df_po, buyer)

    df_ge_raw = pd.read_excel(GE_PATH, engine='openpyxl')

    # 字段命名标准化：商品编码 → SKU
    if '商品编码' in df_ge_raw.columns and 'SKU' not in df_ge_raw.columns:
        df_ge_raw = df_ge_raw.rename(columns={'商品编码': 'SKU'})

    print(f"采购单: {len(df_po)}行 | 采销大表: {len(df_ge_raw)}行")

    # ========== v6.3：读缺货预警表，建 SKU×仓 关联字典（不传则跳过，行为同旧版） ==========
    shortage_lut = {}      # {(SKU_int, 区域): (累计无货PV, 预估销售损失金额)}
    df_shortage = None     # 缺货明细（独立输出用）
    if shortage_path and os.path.exists(shortage_path):
        print("步骤0b: 读取缺货预警表，做 SKU×仓 关联...")
        df_shortage = build_shortage_detail(shortage_path)
        shortage_lut = build_shortage_lookup(df_shortage)
        print(f"  缺货明细: {len(df_shortage)}行 | 可关联 SKU×仓: {len(shortage_lut)}个")

    # ========== 读取阈值，缺失则用30兜底 ==========
    # 命中优先级：品牌+三级类目 → 二级类目 → 一级类目 → 30 兜底
    # 品牌层连接键 = 品牌编码(数字) + 三级分类；类目层按分类名连接。
    df_brand3 = None      # 品牌感知的三级阈值表（新版）
    use_brand = False     # True=走品牌+三级；False=走旧类目三级
    if THRESHOLD_PATH and os.path.exists(THRESHOLD_PATH):
        print("步骤0a: 读取阈值配置...")
        file_s = pd.ExcelFile(THRESHOLD_PATH)
        sheets = file_s.sheet_names
        if '品牌+三级分类' in sheets:
            # —— 新版：品牌+三级类目底表（美妆按品牌控阈值）——
            print("  识别为『品牌+三级类目』阈值底表")
            use_brand = True
            b3 = pd.read_excel(file_s, sheet_name='品牌+三级分类')
            b3 = b3[['品牌编码', '三级分类', '三级分类有销量阈值', '三级分类无销量阈值']]
            b3 = b3.dropna(subset=['品牌编码', '三级分类'])
            b3 = b3.drop_duplicates(subset=['品牌编码', '三级分类'])
            df_brand3 = b3.rename(columns={
                '三级分类有销量阈值': '三级类目维度_有销量阈值1',
                '三级分类无销量阈值': '三级类目维度_无销量阈值数量1',
            })

            s2 = pd.read_excel(file_s, sheet_name='二级分类')
            s2 = s2[['一级分类', '二级分类', '二级类目有销量阈值', '二级类目无销量阈值']]
            s2 = s2.dropna(subset=['一级分类', '二级分类']).drop_duplicates(subset=['一级分类', '二级分类'])
            df_class_second = s2.rename(columns={
                '二级类目有销量阈值': '二级类目维度_有销量阈值1',
                '二级类目无销量阈值': '二级类目维度_无销量阈值数量1',
            })

            s1 = pd.read_excel(file_s, sheet_name='一级分类')
            s1 = s1[['一级分类', '一级分类有销量阈值', '一级分类无销量阈值']]
            s1 = s1.dropna(subset=['一级分类']).drop_duplicates(subset=['一级分类'])
            df_class_first = s1.rename(columns={
                '一级分类有销量阈值': '一级类目维度_有销量阈值1',
                '一级分类无销量阈值': '一级类目维度_无销量阈值数量1',
            })
            df_class_third = None  # 品牌模式下由 df_brand3 顶替
            print(f"  品牌+三级={len(df_brand3)}组 | 二级={len(df_class_second)} | 一级={len(df_class_first)}")
        elif 'class_third' in sheets:
            # —— 旧版：按类目三级底表（向后兼容）——
            print("  识别为旧版『class_first/second/third』类目阈值底表")
            df_class_first = pd.read_excel(file_s, sheet_name='class_first')
            df_class_second = pd.read_excel(file_s, sheet_name='class_second')
            df_class_third = pd.read_excel(file_s, sheet_name='class_third')
        else:
            raise ValueError(
                f"阈值文件 sheet 无法识别：{sheets}。"
                "需含『品牌+三级分类』(新版) 或『class_third』(旧版)。"
            )
    else:
        print("  无阈值配置文件，全用30兜底")
        cats_first = df_ge_raw['一级分类'].dropna().unique()
        cats_second = df_ge_raw[['一级分类', '二级分类']].dropna().drop_duplicates()
        cats_third = df_ge_raw[['一级分类', '二级分类', '三级分类']].dropna().drop_duplicates()
        df_class_first = pd.DataFrame({'一级分类': cats_first})
        df_class_first['一级类目维度_有销量阈值1'] = 30
        df_class_first['一级类目维度_无销量阈值数量1'] = 30
        df_class_second = pd.DataFrame({
            '一级分类': cats_second['一级分类'].values,
            '二级分类': cats_second['二级分类'].values
        })
        df_class_second['二级类目维度_有销量阈值1'] = 30
        df_class_second['二级类目维度_无销量阈值数量1'] = 30
        df_class_third = pd.DataFrame({
            '一级分类': cats_third['一级分类'].values,
            '二级分类': cats_third['二级分类'].values,
            '三级分类': cats_third['三级分类'].values
        })
        df_class_third['三级类目维度_有销量阈值1'] = 30
        df_class_third['三级类目维度_无销量阈值数量1'] = 30

    # ========== 聚合前独立备份全国行 ==========
    print("步骤1: 独立备份全国行（v5修正：全国行不参与聚合）...")
    df_national = df_ge_raw[df_ge_raw['区域名称'].astype(str).str.strip() == '全国'].copy()
    print(f"  全国行: {len(df_national)}行")

    # ========== v6.1：SKU级三标映射（超采+少采+未采都回填，业务标是商品固有属性） ==========
    # 提前到此构建，供超采段与补货段共用。基于采销大表全国行（每SKU一行汇总），最稳。
    _gift_col = next((c for c in GIFT_PRICE_COL_ALIASES if c in df_ge_raw.columns), None)
    _turn_col = next((c for c in NATIONAL_TURN_COL_ALIASES if c in df_ge_raw.columns), None)
    print(f"  [v6.1] 赠品判定列={_gift_col}  全国周转列={_turn_col}")
    gift_map, high_turn_map, low_sales_map, nat_turn_map, nat_m30_map = build_sku_tag_maps(
        df_national, _gift_col, _turn_col)
    print(f"  [v6.1] 赠品SKU={sum(1 for v in gift_map.values() if v)}个 | "
          f"高周转慎补(>{HIGH_TURN_TAG})={sum(1 for v in high_turn_map.values() if v)}个 | "
          f"月销少建议售止(<{LOW_MONTH_SALES_TAG})={sum(1 for v in low_sales_map.values() if v)}个")

    def _tag_cols_for_sku(sku_raw):
        """按SKU取三标+全国周转/月销，超采/少采/未采统一回填用。"""
        try:
            k = int(sku_raw) if not (isinstance(sku_raw, float) and np.isnan(sku_raw)) else sku_raw
        except Exception:
            k = sku_raw
        return {
            '高周转慎补标': '高周转慎补' if high_turn_map.get(k, False) else '',
            '月销售止标': '月销少·建议售止' if low_sales_map.get(k, False) else '',
            '赠品标': '赠品' if gift_map.get(k, False) else '',
            '全国数量周转': nat_turn_map.get(k, ''),
            '全国30日销量': nat_m30_map.get(k, ''),
        }

    # ========== 超采审核流程 ==========
    print("\n超采审核流程...")

    # 步骤2：中小件区域聚合
    print("步骤2: 中小件区域聚合...")
    df_ge = mod.step_aggregate_small_area(df_ge_raw, is_meizhuang=IS_MEIZHUANG)

    print("步骤3: 大件大区指标重建...")
    df_ge = mod.step_rebuild_big_area(df_ge)

    if len(df_national) > 0:
        print(f"  确认全国行存在: {len(df_ge[df_ge['区域名称']=='全国'])}行")

    print("步骤4: 采购单标注...")
    df_po_prep = mod.step_annotate_po(df_po, df_ge)

    print("步骤5: 合并阈值（品牌+三级 / 类目）...")
    df_ge = pd.merge(df_ge, df_class_first, on=['一级分类'], how='left')
    df_ge = pd.merge(df_ge, df_class_second, on=['一级分类', '二级分类'], how='left')
    if use_brand:
        # 品牌感知三级：按 品牌编码(数字) + 三级分类 连接
        df_ge['品牌编码'] = pd.to_numeric(df_ge['品牌编码'], errors='coerce')
        df_brand3['品牌编码'] = pd.to_numeric(df_brand3['品牌编码'], errors='coerce')
        df_ge = pd.merge(df_ge, df_brand3, on=['品牌编码', '三级分类'], how='left')
    else:
        df_ge = pd.merge(df_ge, df_class_third, on=['一级分类', '二级分类', '三级分类'], how='left')

    print("步骤6: 阈值三级级联填充...")
    df_ge = mod.step_fill_thresholds(df_ge)

    print("步骤7: 检查主区扣减场景...")
    df_po_prep = mod.step_check_deduction(df_po_prep)

    print("步骤8: 大区指标扣减已送子区...")
    df_ge = mod.step_deduct_metrics(df_ge, df_po_prep)

    print("步骤9: 采销大表字段筛选 + 采购单字段处理...")
    df_ge_final = mod.step_prepare_ge_fields(df_ge)
    df_po_final = mod.step_prepare_po_fields(df_po_prep, is_meizhuang=IS_MEIZHUANG)

    print("步骤10: 平行库存处理...")
    is_px = df_po_final['是否开通平行库存'].astype(str).str.strip().eq('是')
    px_df = pd.DataFrame()
    if is_px.any():
        px_df = mod.step_parallel_inventory(df_po_final[is_px], df_ge_final)
    df_po_final = df_po_final[~is_px]

    print("步骤11: 采购单+采销大表合并...")
    df_combined = mod.step_merge_po_ge(df_po_final, df_ge_final, px_df)

    # 计算长库龄占比
    print("步骤11b: 计算长库龄占比（基于备份的全国行数据）...")
    if '长库龄库存件数' in df_combined.columns and '现货库存' in df_combined.columns:
        df_combined['长库龄占比_区域'] = df_combined.apply(
            lambda r: calc_age_pct(r.get('长库龄库存件数', 0), r.get('现货库存', 0)), axis=1
        )
    else:
        df_combined['长库龄占比_区域'] = '无数据'

    df_combined = calc_national_col(df_combined, df_national)

    # 首次入库时间→天数
    if '首次入库时间' in df_combined.columns:
        df_combined['首次入库时间→天数'] = (
            pd.Timestamp.now() - pd.to_datetime(df_combined['首次入库时间'], errors='coerce')
        ).dt.days.fillna(0).astype(int)
    else:
        df_combined['首次入库时间→天数'] = 0

    print("步骤12: 计算支撑天数+单价...")
    df_combined = mod.step_calc_metrics(df_combined)

    print("步骤13: 第1轮 应采→应调整→超采（30日基准）...")
    df_combined['应采数量'] = df_combined.apply(lambda d: mod.std_purchase(
        d['30日有货天数'], d['区域7日三级销量band'],
        d['采购审核阈值_有销量阈值1'], d['30日有效销量'],
        d['30日有货天数'], d['现货库存'], d['内配在途'],
        d['采购未到货'], d['原始采购数量'], d['采购审核阈值_无销量阈值数量1'],
        BAND_BONUS), 1)
    df_combined['应调整数量'] = df_combined.apply(
        lambda d: mod.adjust_num(d['30日有货天数'], d['应采数量'],
                                 d['原始采购数量'], d['采购未到货']), 1)
    df_combined['超采金额'] = df_combined.apply(
        lambda d: max(0, (d['原始采购数量'] - d['应采数量']) * d['单价']), 1)

    print("步骤14: 第2轮 应采2→应调整2→超采2（7日基准）...")
    df_combined['应采数量2'] = df_combined.apply(lambda d: mod.std_purchase(
        d['7日有货天数'], d['区域7日三级销量band'],
        d['采购审核阈值_有销量阈值1'], d['7日有效销量'],
        d['7日有货天数'], d['现货库存'], d['内配在途'],
        d['采购未到货'], d['原始采购数量'], d['采购审核阈值_无销量阈值数量1'],
        BAND_BONUS), 1)
    df_combined['应调整数量2'] = df_combined.apply(
        lambda d: mod.adjust_num(d['7日有货天数'], d['应采数量2'],
                                 d['原始采购数量'], d['采购未到货']), 1)
    df_combined['超采金额2'] = df_combined.apply(
        lambda d: max(0, (d['原始采购数量'] - d['应采数量2']) * d['单价']), 1)

    print("步骤15: 布尔筛选 → 提取超采...")
    cond_over = (
        (df_combined['应调整数量2'] < -5) &
        (df_combined['超采金额2'] > 300) &
        (df_combined['应调整数量'] < -3) &
        (df_combined['超采金额'] > 500)
    )
    df_over = df_combined[cond_over].copy()
    df_over['审核类型'] = '超采'
    df_over['操作建议'] = '需调整采购量'
    # v6.1：超采行也回填 SKU 级三标（业务标是商品固有属性，不因走超采分支就丢）
    if len(df_over) > 0:
        _tagdf = df_over['SKU'].apply(lambda s: pd.Series(_tag_cols_for_sku(s)))
        for _c in ['高周转慎补标', '月销售止标', '赠品标', '全国数量周转', '全国30日销量']:
            df_over[_c] = _tagdf[_c]
    print(f"超采: {len(df_over)}行")

    # ========== 补货内配（少采/未采） ==========
    print("\n补货内配（内配+采购判断）...")
    df_raw = pd.read_excel(GE_PATH, engine='openpyxl')
    if '商品编码' in df_raw.columns and 'SKU' not in df_raw.columns:
        df_raw = df_raw.rename(columns={'商品编码': 'SKU'})
    # v6.1 修 bug：现行「可上柜」应筛『中台上下柜状态』（有 上柜/下柜/可上柜 三态），
    # 而非『上下柜状态』（只有 上柜/下柜 两值——原代码筛的『可上柜』永远匹配不到，
    # 导致中台在架/可上架但老列标下柜的品被漏掉）。缺中台列时回退老列，保证兼容。
    _shelf_col = '中台上下柜状态' if '中台上下柜状态' in df_raw.columns else '上下柜状态'
    print(f"  [v6.1] 上下柜筛选使用列: {_shelf_col}（筛 上柜/可上柜）")
    df_raw = df_raw[df_raw[_shelf_col].astype(str).isin(['上柜', '可上柜'])].fillna(0)

    # 采购单映射
    def _norm_dc(dc):
        dc = str(dc).strip()
        for w in LI_WAREHOUSE:
            if dc == w or dc.startswith(w):
                return w
        return dc

    po_sku_region = {}
    for _, r in df_po.iterrows():
        sku = r['SKU']
        dc = _norm_dc(r['配送中心'])
        try:
            sku_int = int(sku) if not (isinstance(sku, float) and np.isnan(sku)) else sku
            po_sku_region[f"{sku_int}_{dc}"] = True
        except:
            pass

    # 规则1「是否铺货」：确定30日采购入库数量列名（按别名列表取首个命中）
    purchase_in_col = next((c for c in PURCHASE_IN_30_ALIASES if c in df_raw.columns), None)
    if purchase_in_col:
        print(f"  「是否铺货」判断使用列: {purchase_in_col}")
    else:
        print(f"  ⚠️ 未找到30日采购入库数量列（尝试过 {PURCHASE_IN_30_ALIASES}），未采一律标记为'须采购'")

    # ---- v6.1：三标映射已在步骤1后统一构建（gift_map/high_turn_map/low_sales_map 等），此处直接复用 ----

    def calc_out_capacity(wj):
        """配出仓可调出量 = 配出到剩余周转回落到滞销线(45)为止能腾出的量，且不超过现货库存。
        剩余周转 = (stock - take)/daily >= 45  →  take <= stock - 45*daily
        v6：用稳健日均 daily（与缺货判定同口径），无销量则可全部现货调出。"""
        if wj.get('daily', 0) <= 0:
            return wj['stock']
        keep = UNSALABLE_TURNOVER * wj['daily']  # 维持45周转所需最低库存
        return int(max(0, wj['stock'] - keep))

    new_rows = []
    _gift_skipped = 0
    for sku, grp in df_raw.groupby('SKU'):
        try:
            sku_key = int(sku) if not (isinstance(sku, float) and np.isnan(sku)) else sku
            name = grp.iloc[0].get('商品名称', '')
        except:
            continue

        # v6.1：赠品（采购价=0）不管控补货 → 整个SKU跳过，不产生任何补货信号
        if GIFT_SKIP_REBUY and gift_map.get(sku_key, False):
            _gift_skipped += 1
            continue

        warehouse_data = {}
        for p in LI_WAREHOUSE:
            row = grp[grp['区域名称'] == p]
            if row.empty:
                continue
            r = row.iloc[0]

            sales7 = pd.to_numeric(r.get('7日有效销量', 0), errors='coerce')
            days7 = pd.to_numeric(r.get('7日有货天数', 0), errors='coerce')
            sales30 = pd.to_numeric(r.get('30日有效销量', 0), errors='coerce')
            days30 = pd.to_numeric(r.get('30日有货天数', 0), errors='coerce')
            stock = pd.to_numeric(r.get('现货库存', 0), errors='coerce')
            in_way = pd.to_numeric(r.get('内配在途', 0), errors='coerce')
            not_arr = pd.to_numeric(r.get('采购未到货', 0), errors='coerce')
            pin30 = pd.to_numeric(r.get(purchase_in_col, 0), errors='coerce') if purchase_in_col else 0
            sold_out = _norm_sold_out(r.get('是否售完即止', ''))

            sales7 = 0 if pd.isna(sales7) else sales7
            days7 = 0 if pd.isna(days7) else days7
            sales30 = 0 if pd.isna(sales30) else sales30
            days30 = 0 if pd.isna(days30) else days30
            stock = 0 if pd.isna(stock) else stock
            in_way = 0 if pd.isna(in_way) else in_way
            not_arr = 0 if pd.isna(not_arr) else not_arr
            pin30 = 0 if pd.isna(pin30) else pin30

            # v6：稳健日均（有货天数<3时用30日口径压虚高），周转与补货量统一用它驱动
            daily, daily_src = robust_daily(sales7, days7, sales30, days30)
            inv = stock + in_way + not_arr
            if daily <= 0:
                # 无销量的仓：周转记为inf，仍纳入（可作滞销配出源，不会被判缺货）
                turn = float('inf')
            else:
                turn = inv / daily

            warehouse_data[p] = {
                'sales7': int(sales7), 'days7': int(days7),
                'daily': daily, 'daily_src': daily_src,
                'stock': int(stock), 'in_way': int(in_way), 'not_arr': int(not_arr),
                'inv': int(inv), 'turn': (round(turn, 1) if turn != float('inf') else float('inf')),
                'pin30': int(pin30),
                'sold_out': sold_out,
            }

        # 逐仓判断缺货 → 有滞销源则内配、补不满走采购 → 无滞销源全采购
        for p, wd in warehouse_data.items():
            # 只有真正缺货（周转 < 20）才需要补货；周转=inf(无销量)不缺货
            if wd['turn'] >= IN_TURNOVER_GOAL:
                continue

            if wd['daily'] > 0:
                # v6：用稳健日均算补货量（(目标周转-当前周转)×日均），再扣现有库存+在途+未到货
                raw_needed = (IN_TURNOVER_GOAL - wd['turn']) * wd['daily']
                needed = max(0, raw_needed - wd['stock'] - wd['in_way'] - wd['not_arr'])
            else:
                needed = 1
            if needed <= 0:
                continue
            needed_int = int(needed + 1)

            po_key = f"{sku_key}_{p}"
            in_po = po_key in po_sku_region

            # 找滞销配出源：其它区域实体仓、周转 > 45（局部匹配即可，全国行不参与）
            cand = [
                x for x in warehouse_data
                if x != p and warehouse_data[x]['turn'] > UNSALABLE_TURNOVER
            ]

            alloc_detail = []
            remaining = needed_int  # 按整数需求分配，与「建议补货量」口径一致，避免浮点截断误判
            if cand:
                # 采购优先、内配次之：仅当存在滞销源才走内配，就近调拨
                cand_sorted = sorted(cand, key=lambda c: distance(p, c))
                for j in cand_sorted:
                    wj = warehouse_data[j]
                    avail_qty = calc_out_capacity(wj)  # 配出到剩余周转=45为止
                    take = int(min(avail_qty, remaining))
                    if take > 0:
                        alloc_detail.append(f'{j}={take}件')
                        warehouse_data[j]['stock'] -= take  # 原地扣减，避免同源被重复调出
                        remaining -= take
                    if remaining <= 0:
                        break

            if not alloc_detail:
                # 无滞销源可调 → 直接全额采购
                action = '建议采购'
                suggestion = '采购（无滞销仓可内配）'
            elif remaining <= 0:
                action = '建议内配'
                suggestion = '内配（' + '+'.join(alloc_detail) + '）'
            else:
                # 内配补不满的缺口走采购
                action = '建议内配+采购'
                suggestion = '内配（' + '+'.join(alloc_detail) + '）+采购（仍需' + str(int(remaining)) + '件）'

            # 从采销大表找到这个SKU的品牌和供应商
            sku_row = df_raw[df_raw['SKU'] == sku_key]
            brand = ''
            super_name = ''
            if len(sku_row) > 0:
                brand = str(sku_row.iloc[0].get('主品牌', ''))
                super_name = str(sku_row.iloc[0].get('全国默认供应商名称', ''))

            audit_type = '少采' if in_po else '未采'
            # 规则1：仅未采需要「是否铺货」分类；30日采购入库=0 且 现货库存=0 → 没铺仓，否则须采购
            if audit_type == '未采':
                is_stocked = '没铺仓' if (wd['pin30'] == 0 and wd['stock'] == 0) else '须采购'
                sold_out_flag = wd['sold_out']  # 规则2：仅未采打「是否售完即止」标（取自采销大表）
            else:
                is_stocked = ''
                sold_out_flag = ''

            # v6.1：三个业务标（仅打标、不参与上面的计算判断），全国口径
            tag_high_turn = '高周转慎补' if high_turn_map.get(sku_key, False) else ''
            tag_low_sales = '月销少·建议售止' if low_sales_map.get(sku_key, False) else ''
            # 赠品若开了跳过就到不了这里；关掉跳过时仍打标
            tag_gift = '赠品' if gift_map.get(sku_key, False) else ''

            # v6.3：缺货关联——按 (SKU, 区域) 贴 PV/损失（未传缺货表或未命中则为空）
            _sk = None
            try:
                _sk = int(sku_key)
            except Exception:
                _sk = sku_key
            _pv, _loss = shortage_lut.get((_sk, p), ('', ''))

            new_rows.append({
                'SKU': sku_key,
                '商品名称': name,
                '主品牌': brand,
                '供应商名称': super_name,
                '区域': p,
                '审核类型': audit_type,
                '是否铺货': is_stocked,
                '是否售完即止': sold_out_flag,
                '操作建议': action,
                '补充说明': suggestion,
                '建议补货量': needed_int,
                '当前周转': (wd['turn'] if wd['turn'] != float('inf') else ''),
                '30日采购入库数量': wd['pin30'],
                '现货库存': wd['stock'],
                '内配在途': wd['in_way'],
                '采购未到货': wd['not_arr'],
                '7日有效销量': wd['sales7'],
                '7日有货天数': wd['days7'],
                '日均销量口径': wd.get('daily_src', '7日'),
                '高周转慎补标': tag_high_turn,
                '月销售止标': tag_low_sales,
                '赠品标': tag_gift,
                '全国数量周转': nat_turn_map.get(sku_key, ''),
                '全国30日销量': nat_m30_map.get(sku_key, ''),
                '是否在采购单': '是' if in_po else '否',
                '累计无货PV': _pv,
                '预估销售损失金额': _loss,
            })

    print(f"识别: {len(new_rows)}行")
    less_rows = [x for x in new_rows if x['审核类型'] == '少采']
    none_rows = [x for x in new_rows if x['审核类型'] == '未采']
    print(f"  少采={len(less_rows)}行, 未采={len(none_rows)}行")
    print(f"  其中含内配建议={sum(1 for x in new_rows if '内配' in str(x['操作建议']))}行, "
          f"纯采购={sum(1 for x in new_rows if x['操作建议'] == '建议采购')}行")
    print(f"  未采铺货分类: 没铺仓={sum(1 for x in none_rows if x['是否铺货']=='没铺仓')}行, "
          f"须采购={sum(1 for x in none_rows if x['是否铺货']=='须采购')}行")
    print(f"  未采售完即止: 是={sum(1 for x in none_rows if x['是否售完即止']=='是')}行, "
          f"否={sum(1 for x in none_rows if x['是否售完即止']=='否')}行")
    _guard = sum(1 for x in new_rows if x.get('日均销量口径') not in ('7日', None))
    print(f"  [v6] 低有货天数保护触发(改用30日口径压虚高)={_guard}行")
    _capped = sum(1 for x in new_rows if x.get('日均销量口径') == '封顶')
    print(f"  [v6.1] 日历日均封顶触发(30日有货天数<{CAP_DAYS_GUARD}, 日均封到日历日均×{CAP_K})={_capped}行")
    print(f"  [v6.1] 赠品SKU整体跳过补货(采购价=0)={_gift_skipped}个")
    print(f"  [v6.1] 命中『高周转慎补』标={sum(1 for x in new_rows if x['高周转慎补标'])}行, "
          f"『月销少·建议售止』标={sum(1 for x in new_rows if x['月销售止标'])}行")

    df_less_none = pd.DataFrame(new_rows)

    # ========== 输出 ==========
    print("\n输出...")

    # 融合版统一列
    FUSION_COLS = [
        'SKU', '商品名称', '区域', '审核类型', '是否铺货', '是否售完即止', '操作建议', '补充说明',
        '原始采购数量', '应采数量', '应调整数量', '超采金额',
        '应采数量2', '应调整数量2', '超采金额2',
        '建议补货量', '当前周转', '30日采购入库数量',
        '现货库存', '内配在途', '采购未到货',
        '7日有效销量', '7日有货天数', '30日有效销量', '30日有货天数',
        '高周转慎补标', '月销售止标', '赠品标', '全国数量周转', '全国30日销量',
        '长库龄库存件数', '长库龄库存金额',
        '长库龄占比_区域', '长库龄占比_全国', '首次入库时间→天数',
        '采购审核阈值_有销量阈值1', '采购审核阈值_无销量阈值数量1',
        '本次不采购支撑天数-7天销售', '本次采购支撑天数-7天销售',
        '本次不采购支撑天数-30天销售', '本次采购支撑天数-30天销售',
        '单价', 'SKU采购金额',
        '一级分类', '二级分类', '三级分类', '主品牌', '销售员',
        '供应商名称', '供应商简码',
        '供应商综合精准度', '供应商评级',
        '是否开通平行库存', '网络类型', '大件指标归因方式',
        '是否在采购单',
        '累计无货PV', '预估销售损失金额'
    ]

    # 超采输出（v5.1修复：使用 区域名称 而非 区域）
    OVER_COLS = [
        'SKU', '商品名称', '区域名称', '审核类型', '操作建议',
        '原始采购数量', '应采数量', '应调整数量', '超采金额',
        '应采数量2', '应调整数量2', '超采金额2',
        '现货库存', '内配在途', '采购未到货',
        '7日有效销量', '7日有货天数', '30日有效销量', '30日有货天数',
        '高周转慎补标', '月销售止标', '赠品标', '全国数量周转', '全国30日销量',
        '长库龄库存件数', '长库龄库存金额',
        '长库龄占比_区域', '长库龄占比_全国', '首次入库时间→天数',
        '采购审核阈值_有销量阈值1', '采购审核阈值_无销量阈值数量1',
        '本次不采购支撑天数-7天销售', '本次采购支撑天数-7天销售',
        '本次不采购支撑天数-30天销售', '本次采购支撑天数-30天销售',
        '单价', 'SKU采购金额',
        '一级分类', '二级分类', '三级分类', '主品牌', '销售员',
        '供应商名称', '供应商简码',
        '是否开通平行库存', '网络类型', '大件指标归因方式'
    ]

    # 少采/未采输出
    LESS_COLS = [
        'SKU', '商品名称', '主品牌', '供应商名称', '区域', '审核类型', '是否铺货', '是否售完即止', '操作建议', '补充说明',
        '建议补货量', '当前周转', '30日采购入库数量',
        '现货库存', '内配在途', '采购未到货',
        '7日有效销量', '7日有货天数', '日均销量口径',
        '高周转慎补标', '月销售止标', '赠品标', '全国数量周转', '全国30日销量',
        '是否在采购单',
        '累计无货PV', '预估销售损失金额'
    ]

    # 超采
    over_exists = [c for c in OVER_COLS if c in df_over.columns]
    df_over_out = df_over[over_exists].rename(columns={'区域名称': '区域'}).copy().round(2)

    # 少采/未采（补货量 >= 5）；补货段可能无识别行，需兜底空 DataFrame 避免 KeyError
    if df_less_none.empty:
        df_less_out = pd.DataFrame(columns=LESS_COLS)
        df_none_out = pd.DataFrame(columns=LESS_COLS)
    else:
        less_exists = [c for c in LESS_COLS if c in df_less_none.columns]
        df_less_out = df_less_none[df_less_none["审核类型"] == "少采"][less_exists].copy()
        df_less_out = df_less_out[df_less_out["建议补货量"] >= 5].copy()

        df_none_out = df_less_none[df_less_none["审核类型"] == "未采"][less_exists].copy()
        df_none_out = df_none_out[df_none_out["建议补货量"] >= 5].copy()

    # 融合版拼接
    over_adapted = df_over_out.copy()
    for c in FUSION_COLS:
        if c not in over_adapted.columns:
            if c == '补充说明':
                over_adapted[c] = ''
            elif c == '建议补货量':
                over_adapted[c] = 0
            elif c == '当前周转':
                over_adapted[c] = 0
            elif c == '是否在采购单':
                over_adapted[c] = '是'
            else:
                over_adapted[c] = ''

    less_adapted = df_less_out.copy()
    for c in FUSION_COLS:
        if c not in less_adapted.columns:
            less_adapted[c] = ''

    none_adapted = df_none_out.copy()
    for c in FUSION_COLS:
        if c not in none_adapted.columns:
            none_adapted[c] = ''

    df_fusion = pd.concat([
        over_adapted[FUSION_COLS],
        less_adapted[FUSION_COLS],
        none_adapted[FUSION_COLS]
    ], ignore_index=True)

    type_order = {'超采': 0, '少采': 1, '未采': 2}
    df_fusion['_sort'] = df_fusion['审核类型'].map(type_order)
    df_fusion = df_fusion.sort_values(['_sort', 'SKU']).drop(columns=['_sort'])
    df_fusion = df_fusion.fillna('')
    df_fusion = df_fusion.round(2)

    # ========== 供应商评分卡（表扬榜+问题榜）+ 回填融合版（v5.4移植进v6.1） ==========
    print("\n供应商评分卡（补货精准度）...")
    df_praise, df_issue, supplier_map = build_supplier_scorecard(df_po, df_fusion)

    def _sup_acc(name):
        v = supplier_map.get(str(name).strip())
        return v[0] if v else ''

    def _sup_grade(name):
        v = supplier_map.get(str(name).strip())
        return v[1] if v else ''
    if '供应商名称' in df_fusion.columns:
        df_fusion['供应商综合精准度'] = df_fusion['供应商名称'].map(_sup_acc)
        df_fusion['供应商评级'] = df_fusion['供应商名称'].map(_sup_grade)
        df_fusion = df_fusion[[c for c in FUSION_COLS if c in df_fusion.columns]]
    print(f"  供应商总数={len(supplier_map)}, 表扬榜(零问题)={len(df_praise)}, 问题榜={len(df_issue)}")

    os.makedirs(OUT_DIR, exist_ok=True)

    _has_shortage = df_shortage is not None and not df_shortage.empty
    if not _has_shortage:
        # 无缺货表：总表单 sheet（与 v6.2 一致）。有缺货表时下方改写为多 sheet。
        df_fusion.to_excel(OUT_FUSION, index=False)
    df_over_out.to_excel(OUT_OVER, index=False)
    df_less_out.to_excel(OUT_LESS, index=False)
    df_none_out.to_excel(OUT_NONE, index=False)

    # 评分卡：两张 sheet（表扬榜 / 问题榜）
    _sc_cols = ['供应商名称', '评级', '下单SKU数', '下单金额', '超采行', '少采行', '未采行',
                '超采金额', '下单精准率', '综合精准度']
    with pd.ExcelWriter(OUT_SUPPLIER) as xw:
        (df_praise if len(df_praise) else pd.DataFrame(columns=_sc_cols)).to_excel(xw, sheet_name='表扬榜', index=False)
        (df_issue if len(df_issue) else pd.DataFrame(columns=_sc_cols)).to_excel(xw, sheet_name='问题榜', index=False)

    print(f"\n✅ 融合版: {OUT_FUSION} ({len(df_fusion)}行)")
    print(f"  超采={len(df_over_out)}, 少采={len(df_less_out)}, 未采={len(df_none_out)}")
    print(f"✅ 超采: {OUT_OVER}")
    print(f"✅ 少采: {OUT_LESS}")
    print(f"✅ 未采: {OUT_NONE}")
    print(f"✅ 供应商评分卡: {OUT_SUPPLIER}（表扬榜{len(df_praise)} / 问题榜{len(df_issue)}）")

    # ========== v6.3：缺货分析独立输出（仅当传了缺货表） ==========
    shortage_out = None
    shortage_rows = 0
    if df_shortage is not None and not df_shortage.empty:
        # 反向 lookup：审核少采/未采 → 缺货明细贴补货列（双向融合）
        rebuy_lut = build_rebuy_lookup(new_rows)
        shortage_out, shortage_rows = write_shortage_report(df_shortage, OUT_SHORTAGE, rebuy_lut=rebuy_lut)
        print(f"✅ 缺货分析: {OUT_SHORTAGE}（缺货明细{shortage_rows}行）")
        # 正向命中：少采/未采行贴到 PV/损失
        _linked = sum(1 for x in new_rows if str(x.get('累计无货PV', '')) != '')
        # 反向命中：缺货明细贴到补货建议
        _sd_disp, _back_linked = build_shortage_detail_sheet(df_shortage, rebuy_lut)
        _df_brand_s, _df_buyer_s = build_shortage_summaries(df_shortage)
        print(f"  [缺货关联] 正向 少采/未采行贴PV/损失={_linked}/{len(new_rows)}行 | "
              f"反向 缺货明细贴补货建议={_back_linked}/{len(_sd_disp)}行")

        # 总表升级为多 sheet：审核明细 + 缺货明细 + 品牌汇总 + 采销Top20 + _元信息
        # → 顶部一次上传总表即可填满看板所有 tab，无需再单独传缺货表
        _meta = pd.DataFrame([
            {'项': '本次含原始表', '值': '采购单审核 + 缺货预警'},
            {'项': '审核明细行数', '值': len(df_fusion)},
            {'项': '缺货明细行数', '值': len(_sd_disp)},
            {'项': '正向命中(少采未采贴PV/损失)', '值': f'{_linked}/{len(new_rows)}'},
            {'项': '反向命中(缺货明细贴补货建议)', '值': f'{_back_linked}/{len(_sd_disp)}'},
            {'项': '未关联缺货(仅在缺货明细/无对应审核行)', '值': len(_sd_disp) - _back_linked},
        ])
        with pd.ExcelWriter(OUT_FUSION) as xw:
            df_fusion.to_excel(xw, sheet_name='审核明细', index=False)
            _sd_disp.to_excel(xw, sheet_name='缺货明细', index=False)
            _df_brand_s.to_excel(xw, sheet_name='品牌汇总', index=False)
            _df_buyer_s.to_excel(xw, sheet_name='采销Top20', index=False)
            _meta.to_excel(xw, sheet_name='_元信息', index=False)
        print(f"  融合总表已升级为多sheet：审核明细/缺货明细/品牌汇总/采销Top20/_元信息（顶部一次上传即填满看板）")

    # 生成「结果看板_可直接打开.html」：内嵌融合总表，双击即展示（模式②三表填全/模式①仅审核）
    build_embedded_dashboard(OUT_DIR, 'fusion' if _has_shortage else 'audit', fusion_path=OUT_FUSION)

    return {
        'fusion': OUT_FUSION,
        'over': OUT_OVER,
        'less': OUT_LESS,
        'none': OUT_NONE,
        'supplier': OUT_SUPPLIER,
        'shortage': shortage_out,
        'fusion_rows': len(df_fusion),
        'over_rows': len(df_over_out),
        'less_rows': len(df_less_out),
        'none_rows': len(df_none_out),
        'praise_rows': len(df_praise),
        'issue_rows': len(df_issue),
        'shortage_rows': shortage_rows,
    }


if __name__ == "__main__":
    # 命令行直接调用（三种可选输入，按提供的文件组合自动分派）
    if len(sys.argv) > 2:
        import argparse
        parser = argparse.ArgumentParser(
            description='采购单审核融合版 v6.3。三种可选输入：'
                        '①采购单+采销大表(+阈值)=三链审核；'
                        '②再加缺货表=三链+少采未采贴PV/损失+独立缺货分析；'
                        '③仅缺货表=只出缺货分析。')
        parser.add_argument('--po', help='采购单Excel路径（做采购单审核时必填）')
        parser.add_argument('--ge', help='采销大表Excel路径（做采购单审核时必填）')
        parser.add_argument('--threshold', help='阈值配置Excel路径（可选，不给全默认30）')
        parser.add_argument('--out', default=os.getcwd(), help='输出目录（可选）')
        parser.add_argument('--meizhuang', action='store_true', help='美妆14大区模式')
        parser.add_argument('--shortage', help='缺货预警表Excel路径（可选）')
        parser.add_argument('--buyer', help='采控/采购员姓名（采购单混多人时指定按谁分析；单人可省）')
        parser.add_argument('--detect-buyers', action='store_true',
                            help='只探测采购单里有哪些采控/采购员及各自行数，不跑审核（供先确认选谁）')
        args = parser.parse_args()

        if args.detect_buyers:
            # 只探测采控分布：单人可直接跑，多人需带 --buyer 姓名 再跑
            if not args.po:
                parser.error('--detect-buyers 需配合 --po 采购单.xlsx 使用')
            info = detect_buyers(args.po)
            if info['col'] is None:
                print(f"采购单无「采控/采购员」列（共{info['total']}行），无需筛选，可直接跑。")
            else:
                names = list(info['counts'].items())
                print(f"采购单「{info['col']}」共 {len(names)} 位、{info['total']} 行：")
                for n, c in names:
                    print(f"    {n}: {c} 行")
                if len(names) <= 1:
                    print("→ 仅 1 位，无需筛选，直接跑即可。")
                else:
                    print(f"→ 混了 {len(names)} 位，请确认按谁分析，重跑时加  --buyer 姓名")
            sys.exit(0)

        if args.po and args.ge:
            # 分支①/②：采购单审核（有缺货表则顺带融合+独立缺货分析）
            run_audit_fusion(args.po, args.ge, args.threshold, args.out, args.meizhuang,
                             shortage_path=args.shortage, buyer=args.buyer)
        elif args.shortage:
            # 分支③：仅缺货表 → 只出缺货分析
            run_shortage_only(args.shortage, args.out)
        else:
            parser.error(
                '请至少提供一种有效输入组合：\n'
                '  ① 采购单审核：  --po 采购单.xlsx --ge 采销大表.xlsx [--threshold 阈值.xlsx] [--meizhuang]\n'
                '  ② 三链+缺货融合：在①基础上加  --shortage 缺货预警表.xlsx\n'
                '  ③ 仅缺货分析：  --shortage 缺货预警表.xlsx')
    else:
        # 默认走文件顶部配置的路径，需先在文件顶部设置
        if PO_PATH and GE_PATH:
            run_audit_fusion(PO_PATH, GE_PATH, THRESHOLD_PATH, OUT_DIR, IS_MEIZHUANG)
        else:
            print("请先设置文件顶部路径（PO_PATH, GE_PATH），或使用命令行参数调用。")
            print("三种输入示例：")
            print("  ① python v6_fusion.py --po 采购单.xlsx --ge 采销大表.xlsx --threshold 阈值.xlsx --meizhuang")
            print("  ② python v6_fusion.py --po 采购单.xlsx --ge 采销大表.xlsx --threshold 阈值.xlsx --meizhuang --shortage 缺货预警表.xlsx")
            print("  ③ python v6_fusion.py --shortage 缺货预警表.xlsx")