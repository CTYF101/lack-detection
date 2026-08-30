#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
采购单审核 - 大件逻辑完善版
==============================
用途：大件采购单超采审核（应采 → 应调整 → 超采金额 → 支撑天数）

⚠️  此脚本为 Agent 调用模式
    - 不再是独立执行脚本
    - 所有函数接收 DataFrame 参数，返回 DataFrame
    - Agent 从用户提供的文件读取数据后，逐段调用以下函数执行审核
"""

import pandas as pd
import numpy as np
import math

# ============================================================
# 区域映射：中小件8大区（非美妆）
# ============================================================
AREA_GROUP_8 = {
    '上海': ['杭州', '南京', '宁波', '金华', '温州', '合肥', '宿迁', '泰州', '阜阳',
             '徐州FDC配送中心', '台州', '无锡', '嘉兴', '上海零售', '上海FDC配送中心',
             '芜湖', '南通本地仓中心', '常州本地仓中心', '上海重货FDC配送中心'],
    '北京': ['唐山', '呼和浩特', '大同', '石家庄', '天津', '唐山', '北京补货',
             '北京城市', '北京大商超', '天津水站中心', '北京北'],
    '广州': ['厦门', '深圳', '中山', '三亚', '南宁', '海口', '柳州', '揭阳',
             '茂名', '福州', '广州城市', '广州大商超', '湛江', '玉林'],
    '成都': ['重庆', '南充', '宜宾', '昆明', '贵阳', '拉萨', '林芝', '绵阳本地仓中心', '成都大商超'],
    '武汉': ['长沙', '南昌', '衡阳', '荆州', '襄阳', '赣州', '郑州', '洛阳', '驻马店', '鹤壁', '武汉大商超'],
    '沈阳': ['哈尔滨', '长春', '大连', '锦州', '沈阳大商超'],
    '西安': ['兰州', '乌鲁木齐', '喀什配送中心', '银川', '西宁', '汉中', '天水', '西安大商超'],
    '德州': ['青岛', '沧州', '潍坊', '济宁', '太原', '烟台', '邯郸', '邢台配送中心', '临沂配送中心']
}

AREA_MAP_8 = {c: m for m, cs in AREA_GROUP_8.items() for c in cs}

# ============================================================
# 区域映射：中小件14大区（美妆专用）
# ============================================================
# 说明：美妆审核新增青岛、天津两个小仓
# 青岛 → 德州大区，天津 → 北京大区
# 14个大仓：北京、上海、广州、成都、武汉、沈阳、西安、德州、杭州、郑州、南京、重庆、厦门、长沙
AREA_GROUP_14 = {
    '北京': ['唐山', '呼和浩特', '大同', '石家庄', '天津', '唐山', '北京补货',
             '北京城市', '北京大商超', '天津水站中心', '北京北'],
    '上海': ['杭州', '南京', '宁波', '金华', '温州', '合肥', '宿迁', '泰州', '阜阳',
             '徐州FDC配送中心', '台州', '无锡', '嘉兴', '上海零售', '上海FDC配送中心',
             '芜湖', '南通本地仓中心', '常州本地仓中心', '上海重货FDC配送中心'],
    '广州': ['厦门', '深圳', '中山', '三亚', '南宁', '海口', '柳州', '揭阳',
             '茂名', '福州', '广州城市', '广州大商超', '湛江', '玉林'],
    '成都': ['重庆', '南充', '宜宾', '昆明', '贵阳', '拉萨', '林芝', '绵阳本地仓中心', '成都大商超'],
    '武汉': ['长沙', '南昌', '衡阳', '荆州', '襄阳', '赣州', '郑州', '洛阳', '驻马店', '鹤壁', '武汉大商超'],
    '沈阳': ['哈尔滨', '长春', '大连', '锦州', '沈阳大商超'],
    '西安': ['兰州', '乌鲁木齐', '喀什配送中心', '银川', '西宁', '汉中', '天水', '西安大商超'],
    '德州': ['青岛', '沧州', '潍坊', '济宁', '太原', '烟台', '邯郸', '邢台配送中心', '临沂配送中心'],
    '杭州': [],
    '郑州': ['驻马店', '鹤壁', '商丘', '洛阳'],
    '南京': [],
    '重庆': [],
    '厦门': [],
    '长沙': []
}

AREA_MAP_14 = {c: m for m, cs in AREA_GROUP_14.items() for c in cs}

# ============================================================
# 区域映射：大件10大区
# ============================================================
BIG_AREA_GROUP = {
    '北京': ['唐山', '天津', '邯郸', '保定', '临汾', '太原', '固安', '顺义', '呼和浩特'],
    '济南': ['济宁', '青岛', '潍坊'],
    '南京': ['杭州', '上海', '南通', '苏州', '宁波', '金华', '温州', '宿迁', '扬州', '合肥', '怀远', '芜湖'],
    '中山': ['广州', '海口', '茂名', '三水', '南宁', '柳州'],
    '深圳': ['汕头', '东莞', '厦门', '福州'],
    '武汉': ['长沙', '荆州', '襄阳', '赣州', '南昌', '衡阳', '常德'],
    '天府': ['眉州', '成都', '重庆', '拉萨', '绵阳', '自贡', '南充', '渝北', '达州', '贵阳', '昆明', '遵义'],
    '沈阳': ['哈尔滨', '长春', '大连', '锦州'],
    '咸阳': ['兰州', '乌鲁木齐', '西安', '喀什', '银川'],
    '郑州': ['驻马店', '鹤壁', '商丘', '洛阳']
}
BIG_AREA_GROUP = {k: list(dict.fromkeys(v)) for k, v in BIG_AREA_GROUP.items()}
BIG_AREA_MAP = {c: m for m, cs in BIG_AREA_GROUP.items() for c in cs}
BIG_MAIN_AREAS = set(BIG_AREA_GROUP.keys())
BIG_CHILD_AREAS = set(BIG_AREA_MAP.keys())

SUM_COLS = ['7日有效销量', '30日有效销量', '现货库存', '采购未到货', '内配在途']
REGION_COL = '区域名称'
NETWORK_COL = '网络类型'

# ============================================================
# 全局输出字段列表
# ============================================================
OUTPUT_FIELDS = [
    'SKU', '供应商名称', '配送中心', 'SKU+区域', '原始采购数量', 'SKU采购金额',
    '区域7日三级销量band', '销售员', '商品名称',
    '一级部门', '二级部门', '一级分类', '二级分类', '三级分类', '主品牌',
    '网络类型', '大件指标归因方式',
    REGION_COL, '是否开通平行库存',
    '采购未到货', '内配在途', '7日有效销量', '7日有货天数',
    '30日有效销量', '30日有货天数', '现货库存',
    '采购审核阈值_有销量阈值1', '采购审核阈值_无销量阈值数量1',
    '单价', '应采数量', '应调整数量', '超采金额',
    '应采数量2', '应调整数量2', '超采金额2',
    '平行库存标识',
    '本次不采购支撑天数-7天销售', '本次采购支撑天数-7天销售',
    '本次不采购支撑天数-30天销售', '本次采购支撑天数-30天销售',
    '长库龄占比_区域', '长库龄占比_全国', '首次入库时间→天数',
    '超采类型', '超采类型2'
]

# 新增必读字段：长库龄、首次入库时间（用于输出）

GE_BASE_FIELDS = [
    'SKU', '商品名称', '商品主SKU', NETWORK_COL, '一级部门', '二级部门',
    '一级分类', '三级分类', '二级分类', '主品牌', '品牌编码',
    '全国默认供应商简码', '全国默认供应商名称', '上下柜状态', '中台上下柜状态',
    '销售员', '销售员ERP', '是否平行库存', '首次入库时间',
    '全国平均仓报价', '全国7日三级销量band', REGION_COL, '区域7日三级销量band',
    '仓报价', '现货库存', 'VMI库存', '现货库存成本', '内配在途',
    '已锁定', '7日有货天数', '30日有货天数', '采购未到货', '可用库存', '可用库存金额',
    '7日有效销量', '30日有效销量', '14日有效销量', '数量周转',
    '长库龄库存件数', '长库龄库存金额',
    '0-7天库存数量', '8-15天库存数量', '16-30天库存数量', '31-60天库存数量', '61-90天库存数量', '91-120天库存数量',
    '一级类目维度_有销量阈值1', '一级类目维度_无销量阈值数量1',
    '二级类目维度_有销量阈值1', '二级类目维度_无销量阈值数量1',
    '三级类目维度_有销量阈值1', '三级类目维度_无销量阈值数量1',
    '采购审核阈值_有销量阈值1', '采购审核阈值_无销量阈值数量1'
]


# ============================================================
# 核心数学函数
# ============================================================

def sigmoid_fuc(x):
    """sigmoid 函数"""
    if np.isnan(x):
        return 0
    return round(1 / (1 + math.exp(-x)))


def inv_turnover_pre(cur_inv, on_way, in_way, purchase, sales, days):
    """不采购支撑天数 = (库存+在途-采购) / 销量 × 有货天数"""
    if sales == 0:
        return np.inf
    return (cur_inv + on_way + in_way - purchase) / sales * days


def inv_turnover(cur_inv, on_way, in_way, sales, days):
    """采购支撑天数 = (库存+在途) / 销量 × 有货天数"""
    if sales == 0:
        return np.inf
    return (cur_inv + on_way + in_way) / sales * days


def std_purchase(available_stock, band, threshold_y, sales, days,
                cur_inv, in_way, on_way, purchase, threshold_num, band_bonus=None):
    """标准应采数量。
    band_bonus: dict，band→加成天数。None 时用默认 {'A':10,'B':8,'C':8,'D':3,'E':0,'F':0}。
    v6.1：加成改为可传参（skill 触发前询问用户）；并显式列全 A~F 六档
          （原版只处理 A/B/C/D，E/F 落到 else=+0，属漏档，行为不变但现在可配置）。"""
    if band_bonus is None:
        band_bonus = {'A': 10, 'B': 8, 'C': 8, 'D': 3, 'E': 0, 'F': 0}
    if available_stock > 0:
        bonus = band_bonus.get(str(band).strip().upper(), 0)
        threshold1 = threshold_y + bonus
        return sales / days * threshold1 - cur_inv - in_way - (on_way - purchase)
    return threshold_num


def adjust_num(available_stock, std_num, purchase, on_way):
    """应调整数量 = 应采 - sigmoid×采购 - (1-sigmoid)×在途"""
    return std_num - sigmoid_fuc(available_stock) * purchase - (1 - sigmoid_fuc(available_stock)) * on_way


def over_purchase_num(std_num, purchase, price):
    """超采金额"""
    if std_num > 0:
        return (purchase - std_num) * price
    return purchase * price


# ============================================================
# 大件大区指标重建
# ============================================================

def rebuild_big_area_metrics(df_ge):
    """
    重建大件大区指标行
    - 大件子区原始行保留
    - 大件主区原始行替换为"主区+所有子区"汇总行
    """
    df = df_ge.copy()
    is_big = df[NETWORK_COL].astype(str).str.strip().eq('自营大件')
    df_big = df.loc[is_big].copy()
    df_not_big = df.loc[~is_big].copy()

    if df_big.empty:
        return df_ge

    for col in SUM_COLS:
        if col in df_big.columns:
            df_big[col] = pd.to_numeric(df_big[col], errors='coerce').fillna(0)

    original_cols = df_ge.columns.tolist()
    df_big_detail = df_big.loc[~df_big[REGION_COL].isin(BIG_MAIN_AREAS)].copy()

    big_area_scope = BIG_MAIN_AREAS | BIG_CHILD_AREAS
    df_big_agg_base = df_big.loc[df_big[REGION_COL].isin(big_area_scope)].copy()
    if df_big_agg_base.empty:
        return df_ge

    df_big_agg_base['_大件汇总主区'] = df_big_agg_base[REGION_COL].map(BIG_AREA_MAP)
    df_big_agg_base.loc[df_big_agg_base[REGION_COL].isin(BIG_MAIN_AREAS), '_大件汇总主区'] = \
        df_big_agg_base[REGION_COL]
    df_big_agg_base = df_big_agg_base.dropna(subset=['_大件汇总主区']).copy()
    df_big_agg_base['_是否主区自身'] = \
        (df_big_agg_base[REGION_COL] == df_big_agg_base['_大件汇总主区']).astype(int)

    product_col = 'SKU'
    group_cols = [product_col, '_大件汇总主区']
    other_cols = [c for c in original_cols if c not in ['SKU', REGION_COL] + SUM_COLS]

    df_big_agg_base = df_big_agg_base.sort_values(
        by=group_cols + ['_是否主区自身'],
        ascending=[True] * len(group_cols) + [False],
        kind='mergesort'
    )

    agg_dict = {c: 'first' for c in other_cols}
    agg_dict.update({c: 'sum' for c in SUM_COLS})

    df_big_main_agg = df_big_agg_base.groupby(group_cols, as_index=False).agg(agg_dict)
    # ⚠️ 修复：groupby后SKU列被商品主SKU的first值覆盖
    df_big_main_agg['SKU'] = df_big_agg_base['SKU'].values
    df_big_main_agg = df_big_main_agg.rename(columns={'_大件汇总主区': REGION_COL})
    df_big_main_agg = df_big_main_agg[original_cols]

    df_big_new = pd.concat([df_big_detail[original_cols], df_big_main_agg], ignore_index=True, sort=False)
    return pd.concat([df_not_big[original_cols], df_big_new[original_cols]], ignore_index=True, sort=False)


# ============================================================
# 大区指标扣减已送子区
# ============================================================

def apply_big_area_metric_deduction(df_ge, df_po):
    """大区指标扣减已送子区"""
    if '大件归属主区' not in df_po.columns:
        return df_ge

    child_po = df_po.loc[df_po['_大件是否子区'], ['SKU', '配送中心', '大件归属主区']].drop_duplicates()
    main_po = df_po.loc[df_po['_大件是否主区'], ['SKU', '配送中心']].rename(
        columns={'配送中心': '大件归属主区'}
    ).drop_duplicates()
    if child_po.empty or main_po.empty:
        return df_ge

    child_need_deduct = pd.merge(child_po, main_po, on=['SKU', '大件归属主区'], how='inner')
    if child_need_deduct.empty:
        return df_ge

    ge_child_metric = df_ge.loc[
        df_ge[NETWORK_COL].astype(str).str.strip().eq('自营大件')
        & df_ge[REGION_COL].isin(BIG_CHILD_AREAS),
        ['SKU', REGION_COL] + SUM_COLS
    ].copy()

    for col in SUM_COLS:
        ge_child_metric[col] = pd.to_numeric(ge_child_metric[col], errors='coerce').fillna(0)
    ge_child_metric = ge_child_metric.groupby(['SKU', REGION_COL], as_index=False)[SUM_COLS].sum()

    deduct_detail = pd.merge(
        child_need_deduct, ge_child_metric,
        left_on=['SKU', '配送中心'], right_on=['SKU', REGION_COL], how='left'
    )
    for col in SUM_COLS:
        deduct_detail[col] = pd.to_numeric(deduct_detail[col], errors='coerce').fillna(0)
    deduct_sum = deduct_detail.groupby(['SKU', '大件归属主区'], as_index=False)[SUM_COLS].sum()
    deduct_sum = deduct_sum.rename(columns={col: f'{col}_子区扣减' for col in SUM_COLS})

    df_ge = pd.merge(df_ge, deduct_sum, left_on=['SKU', REGION_COL], right_on=['SKU', '大件归属主区'], how='left')

    is_big_main_ge = (
        df_ge[NETWORK_COL].astype(str).str.strip().eq('自营大件')
        & df_ge[REGION_COL].isin(BIG_MAIN_AREAS)
    )
    for col in SUM_COLS:
        deduct_col = f'{col}_子区扣减'
        df_ge[col] = pd.to_numeric(df_ge[col], errors='coerce').fillna(0)
        df_ge[deduct_col] = pd.to_numeric(df_ge[deduct_col], errors='coerce').fillna(0)
        df_ge.loc[is_big_main_ge, col] -= df_ge.loc[is_big_main_ge, deduct_col]

    drop_cols = ['大件归属主区'] + [f'{col}_子区扣减' for col in SUM_COLS]
    return df_ge.drop(columns=drop_cols, errors='ignore')


# ============================================================
# 业务流程各步骤函数
# ============================================================

def step_aggregate_small_area(df_ge, is_meizhuang=False):
    """
    第1步：中小件区域聚合
    - is_meizhuang=True  → 按14大区聚合（美妆审核专用）
    - is_meizhuang=False → 按8大区聚合（普通审核）
    """
    area_map = AREA_MAP_14 if is_meizhuang else AREA_MAP_8
    
    df = df_ge.copy()
    mask = df[NETWORK_COL].astype(str).str.strip().eq("自营中小件")
    df_self = df.loc[mask].copy()
    df_other = df.loc[~mask].copy()
    original_cols = df_ge.columns.tolist()

    if df_self.empty:
        return df_ge

    df_work = df_self.copy()
    df_work["_原始区域名称"] = df_work[REGION_COL]
    df_work[REGION_COL] = df_work[REGION_COL].replace(area_map)

    sum_cols_names = ['7日有效销量', '30日有效销量', '现货库存', '采购未到货', '内配在途']
    product_key = 'SKU'
    other_cols = [c for c in original_cols if c not in [product_key, REGION_COL] + sum_cols_names]
    df_work["_是否目标区域本身"] = (df_work["_原始区域名称"] == df_work[REGION_COL]).astype(int)
    group_cols = [product_key, REGION_COL]

    df_work = df_work.sort_values(
        by=group_cols + ["_是否目标区域本身"],
        ascending=[True] * len(group_cols) + [False], kind="mergesort"
    )

    agg_dict = {c: "first" for c in other_cols}
    agg_dict.update({"7日有效销量": "sum", "30日有效销量": "sum",
                     "现货库存": "sum", "采购未到货": "sum", "内配在途": "sum"})

    result_self = df_work.groupby(group_cols, as_index=False).agg(agg_dict)
    result_self = result_self[original_cols]
    df = pd.concat([result_self, df_other], ignore_index=True, sort=False)
    return df[original_cols]


def step_rebuild_big_area(df_ge):
    """第2步：大件大区指标重建"""
    return rebuild_big_area_metrics(df_ge)


def step_annotate_po(df_po, df_ge):
    """第3步：采购单网络类型补充 + 大件归因标注"""
    df_po = df_po.copy()

    sku_network = (
        df_ge[['SKU', NETWORK_COL]]
        .dropna(subset=['SKU'])
        .drop_duplicates(subset=['SKU'])
        .rename(columns={'SKU': 'SKU'})
        .reset_index(drop=True)
    )
    df_po = df_po.drop(columns=[NETWORK_COL], errors='ignore')
    df_po = pd.merge(df_po, sku_network, on='SKU', how='left')
    df_po[NETWORK_COL] = df_po[NETWORK_COL].fillna('未知')

    df_po['_是否大件'] = df_po[NETWORK_COL].astype(str).str.strip().eq('自营大件')
    df_po['_大件是否子区'] = df_po['_是否大件'] & df_po['配送中心'].isin(BIG_CHILD_AREAS)
    df_po['_大件是否主区'] = df_po['_是否大件'] & df_po['配送中心'].isin(BIG_MAIN_AREAS)
    df_po['大件归属主区'] = df_po['配送中心'].replace(BIG_AREA_MAP)

    df_po['大件指标归因方式'] = '非大件-原逻辑'
    df_po.loc[df_po['_是否大件'] & df_po['_大件是否子区'], '大件指标归因方式'] = '大件送子区-按子区指标'
    df_po.loc[df_po['_是否大件'] & df_po['_大件是否主区'], '大件指标归因方式'] = '大件送大区-按大区汇总指标'
    df_po.loc[
        df_po['_是否大件'] & (~df_po['_大件是否子区']) & (~df_po['_大件是否主区']),
        '大件指标归因方式'
    ] = '大件-区域未配置映射'

    return df_po


def step_fill_thresholds(df_ge):
    """第4步：合并类目阈值 + 阈值三级级联填充"""
    df = df_ge.copy()
    df['采购审核阈值_有销量阈值1'] = df['三级类目维度_有销量阈值1']
    for level in ['二级类目维度_有销量阈值1', '一级类目维度_有销量阈值1']:
        df['采购审核阈值_有销量阈值1'] = df['采购审核阈值_有销量阈值1'].fillna(0)
        df['采购审核阈值_有销量阈值1'] = df.apply(
            lambda r: r[level] if r['采购审核阈值_有销量阈值1'] == 0 else r['采购审核阈值_有销量阈值1'], axis=1
        )
    df.loc[df['二级部门'] == '阿迪耐克组', '采购审核阈值_有销量阈值1'] = 90

    df['采购审核阈值_无销量阈值数量1'] = df['三级类目维度_无销量阈值数量1']
    for level in ['二级类目维度_无销量阈值数量1', '一级类目维度_无销量阈值数量1']:
        df['采购审核阈值_无销量阈值数量1'] = df['采购审核阈值_无销量阈值数量1'].fillna(0)
        df['采购审核阈值_无销量阈值数量1'] = df.apply(
            lambda r: r[level] if r['采购审核阈值_无销量阈值数量1'] == 0 else r['采购审核阈值_无销量阈值数量1'], axis=1
        )
    return df


def step_check_deduction(df_po):
    """第5步：识别需扣减的主区场景"""
    df_po = df_po.copy()
    big_child_po = df_po.loc[df_po['_大件是否子区'], ['SKU', '配送中心', '大件归属主区']].drop_duplicates()
    big_main_po = df_po.loc[df_po['_大件是否主区'], ['SKU', '配送中心']].rename(
        columns={'配送中心': '大件归属主区'}
    ).drop_duplicates()

    big_main_need_deduct = pd.merge(
        big_main_po, big_child_po[['SKU', '大件归属主区']].drop_duplicates(),
        on=['SKU', '大件归属主区'], how='inner'
    )

    if not big_main_need_deduct.empty:
        df_po['_大件主区扣减key'] = df_po['SKU'].astype(str) + '||' + df_po['配送中心'].astype(str)
        deduct_key = big_main_need_deduct['SKU'].astype(str) + '||' + big_main_need_deduct['大件归属主区'].astype(str)
        df_po.loc[
            df_po['_是否大件'] & df_po['_大件是否主区'] & df_po['_大件主区扣减key'].isin(set(deduct_key)),
            '大件指标归因方式'
        ] = '大件送大区-大区汇总指标扣减已送子区'
    else:
        df_po['_大件主区扣减key'] = np.nan
    return df_po


def step_deduct_metrics(df_ge, df_po):
    """第6步：大区指标扣减已送子区"""
    return apply_big_area_metric_deduction(df_ge, df_po)


def step_prepare_ge_fields(df_ge):
    """第7步：采销大表字段筛选 + 生成SKU+区域"""
    df = df_ge[GE_BASE_FIELDS].copy()
    df['SKU+区域'] = df['SKU'].astype(str).str.strip() + df[REGION_COL].astype(str).str.strip()
    return df


def step_prepare_po_fields(df_po, is_meizhuang=False):
    """第8步：采购单字段处理 + 生成SKU+区域
    - is_meizhuang=True  → 中小件配送中心映射到14大区（美妆）
    - is_meizhuang=False → 中小件配送中心映射到8大区（普通）
    """
    area_map = AREA_MAP_14 if is_meizhuang else AREA_MAP_8
    
    df = df_po.copy()
    df['匹配区域名称'] = df['配送中心']
    is_small_po = df[NETWORK_COL].astype(str).str.strip().eq('自营中小件')
    df.loc[is_small_po, '匹配区域名称'] = df.loc[is_small_po, '配送中心'].replace(area_map)
    df['SKU+区域'] = df['SKU'].astype(str).str.strip() + df['匹配区域名称'].astype(str).str.strip()
    return df


def step_parallel_inventory(df_po, df_ge):
    """第9步：平行库存处理"""
    df_po_px = df_po[df_po['是否开通平行库存'] == '是'].copy()
    df_po_sku_px = df_po_px.pivot_table(
        index=['SKU', '供应商名称', '是否开通平行库存', NETWORK_COL, '大件指标归因方式'],
        values=['原始采购数量', 'SKU采购金额'], aggfunc='sum'
    ).reset_index()
    df_ge_px = df_ge[df_ge[REGION_COL] == '全国'].copy()
    de_po_ge_px = pd.merge(df_po_sku_px, df_ge_px, on=['SKU'], how='left', suffixes=('', '_ge'))
    return de_po_ge_px.drop(columns=[f'{NETWORK_COL}_ge'], errors='ignore')


def step_merge_po_ge(df_po, df_ge, px_df):
    """第10步：采购单聚合 + 合并采销大表"""
    df_po_sku = df_po.groupby(
        ['SKU', '供应商名称', '配送中心', 'SKU+区域', '是否开通平行库存',
         NETWORK_COL, '大件指标归因方式'],
        dropna=False, as_index=False
    )[['原始采购数量', 'SKU采购金额']].sum()

    df_po_ge = pd.merge(df_po_sku, df_ge, on=['SKU+区域'], how='left')
    df_po_ge = df_po_ge.rename(columns={'SKU_y': 'SKU'})
    # 修复网络类型合并冲突：因df_po_sku和df_ge都有网络类型列，
    # merge产生网络类型_x（采购单）和网络类型_y（采销大表），
    # 统一取_x以确保后续逻辑正确
    if '网络类型_x' in df_po_ge.columns:
        df_po_ge['网络类型'] = df_po_ge['网络类型_x']
    return pd.concat([px_df, df_po_ge])


def step_calc_metrics(df_combined):
    """第11步：计算支撑天数 + 单价"""
    df = df_combined.copy()
    for i in (7, 30):
        df[f'本次不采购支撑天数-{i}天销售'] = df.apply(
            lambda d: inv_turnover_pre(d['现货库存'], d['采购未到货'], d['内配在途'],
                                       d['原始采购数量'], d[f'{i}日有效销量'], d[f'{i}日有货天数']), 1
        )
        df[f'本次采购支撑天数-{i}天销售'] = df.apply(
            lambda d: inv_turnover(d['现货库存'], d['采购未到货'], d['内配在途'],
                                   d[f'{i}日有效销量'], d[f'{i}日有货天数']), 1
        )
    df['单价'] = df['SKU采购金额'] / df['原始采购数量']
    return df


def step_round1_calc(df):
    """第12步：第1轮 应采→应调整→超采（30日基准）"""
    df = df.copy()
    df['应采数量'] = df.apply(
        lambda d: std_purchase(d['30日有货天数'], d['区域7日三级销量band'],
                               d['采购审核阈值_有销量阈值1'], d['30日有效销量'],
                               d['30日有货天数'], d['现货库存'], d['内配在途'],
                               d['采购未到货'], d['原始采购数量'], d['采购审核阈值_无销量阈值数量1']), 1
    )
    df['应调整数量'] = df.apply(
        lambda d: adjust_num(d['30日有货天数'], d['应采数量'], d['原始采购数量'], d['采购未到货']), 1
    )
    # 超采（应调整<0）+ 未采/少采（应调整>0）都保留
    df['超采金额'] = df.apply(
        lambda d: over_purchase_num(d['应采数量'], d['原始采购数量'], d['单价']), 1
    )
    # 超采标记：应调整<0 → 超采；应调整>0 → 少采/未采
    df['超采类型'] = df['应调整数量'].apply(lambda x: '超采' if x < 0 else '少采/未采')
    return df


def step_round2_calc(df):
    """第13步：第2轮 应采2→应调整2→超采2（7日基准）"""
    df = df.copy()
    df['应采数量2'] = df.apply(
        lambda d: std_purchase(d['7日有货天数'], d['区域7日三级销量band'],
                               d['采购审核阈值_有销量阈值1'], d['7日有效销量'],
                               d['7日有货天数'], d['现货库存'], d['内配在途'],
                               d['采购未到货'], d['原始采购数量'], d['采购审核阈值_无销量阈值数量1']), 1
    )
    df['应调整数量2'] = df.apply(
        lambda d: adjust_num(d['7日有货天数'], d['应采数量2'], d['原始采购数量'], d['采购未到货']), 1
    )
    # 超采（应调整<0）+ 未采/少采（应调整>0）都保留
    df['超采金额2'] = df.apply(
        lambda d: over_purchase_num(d['应采数量2'], d['原始采购数量'], d['单价']), 1
    )
    df['超采类型2'] = df['应调整数量2'].apply(lambda x: '超采' if x < 0 else '少采/未采')
    return df


def step_apply_final_filters(df):
    """第14步：最终布尔筛选 + 平行库存过滤 + 字段修剪"""
    df = df.copy()

    df['平行库存标识'] = 'N'
    y_rows = df[(df['是否开通平行库存'] == '是') & (df[REGION_COL] != '全国')]
    df.loc[y_rows.index, '平行库存标识'] = 'Y'
    n_rows_f = df[df['是否开通平行库存'] == '否']
    df.loc[n_rows_f.index, '平行库存标识'] = 'N'
    index_drop = df[(df['是否开通平行库存'] == '是') & (df['平行库存标识'] == 'Y')].index
    df = df.drop(index_drop)

    missing_cols = [c for c in OUTPUT_FIELDS if c not in df.columns]
    if missing_cols:
        print(f"缺失字段：{missing_cols}")
    
    # 同时输出超采（应调整<0）和少采/未采（应调整>0）
    # 超采筛选：应调整<0 且超采金额超出阈值
    over_buy = (
        (df['应调整数量2'] < -5) & (df['超采金额2'] > 300) & 
        (df['应调整数量'] < -3) & (df['超采金额'] > 500)
    )
    # 少采/未采筛选：应调整>0（采购不足）
    # ⚠️ 旧逻辑勿用：此处按「应调整数量」判定少采/未采，是 v5.0 前的旧口径。
    #    现行少采/未采以 v5_fusion.py 补货内配段为准（周转<20缺货→滞销>45内配→否则采购+未采铺货分类）。
    #    v5_fusion 未调用 run_audit/step_apply_final_filters，此段实际不参与最新流程；
    #    仅 entrypoint.py 直连 run_audit 时才会执行，会得到与 v5.2 口径不一致的结果。
    under_buy = (df['应调整数量'] > 3) & (df['应调整数量2'] > 5)
    
    # 为防止平行库存drop后索引冲突，先筛选再选取输出字段
    df = df.loc[over_buy | under_buy].copy()
    
    # 只保留OUTPUT_FIELDS中存在的列
    available = [c for c in OUTPUT_FIELDS if c in df.columns]
    df = df[available]
    df = df.drop_duplicates()

    target_slice = df.columns[-10:-1]
    numeric_cols_in_slice = df[target_slice].select_dtypes(include=[np.number]).columns
    if len(numeric_cols_in_slice) > 0:
        df[numeric_cols_in_slice] = df[numeric_cols_in_slice].apply(np.floor)
    else:
        print("警告：指定范围内未发现数值列，floor 操作被跳过。")

    return df


# ============================================================
# 主入口：完整执行审核流程
# ============================================================

def run_audit(df_po, df_ge, df_class_first, df_class_second, df_class_third,
              is_meizhuang=False, df_brand_third=None):
    """
    完整采购单审核流程

    ⚠️ 少采/未采口径提醒：本函数内的少采/未采基于「应调整数量」旧口径（见 step_apply_final_filters）。
       现行生产流程走 v5_fusion.py，其少采/未采以补货内配（周转/滞销45/铺货分类）为准，
       且 v5_fusion 并不调用本函数。本函数主要服务超采审核与 entrypoint.py 直连场景。

    参数：
        df_po             — 采购单 DataFrame
        df_ge             — 采销大表 DataFrame
        df_class_first    — 一级类目阈值
        df_class_second   — 二级类目阈值
        df_class_third    — 三级类目阈值（旧版类目底表；传 df_brand_third 时可为 None）
        is_meizhuang      — True=美妆审核（中小件14大区），False=普通审核（中小件8大区）
        df_brand_third    — 品牌感知三级阈值（列：品牌编码/三级分类/三级类目维度_有销量阈值1/三级类目维度_无销量阈值数量1）。
                            给定时三级层按 [品牌编码, 三级分类] 连接（品牌+三级类目优先），未命中经级联兜底到二级/一级；
                            None 时维持旧版按 [一级,二级,三级] 类目连接。

    返回：
        筛选后的超采 DataFrame
    """
    # 保留原始采销大表数据（聚合前），用于全国行长库龄占比计算
    df_ge_original = df_ge.copy()

    region_desc = "美妆14大区" if is_meizhuang else "普通8大区"
    print(f"步骤1: 中小件区域聚合（{region_desc}）...")
    df_ge = step_aggregate_small_area(df_ge, is_meizhuang=is_meizhuang)

    print("步骤2: 大件大区指标重建 ...")
    df_ge = step_rebuild_big_area(df_ge)

    print("步骤3: 采购单网络类型补充 + 大件归因 ...")
    df_po = step_annotate_po(df_po, df_ge)

    print("步骤4: 合并阈值 ...")
    df_ge = pd.merge(df_ge, df_class_first, on=['一级分类'], how='left')
    df_ge = pd.merge(df_ge, df_class_second, on=['一级分类', '二级分类'], how='left')
    if df_brand_third is not None:
        # 品牌感知三级：按 品牌编码(数字) + 三级分类 连接（品牌+三级类目优先）
        df_ge['品牌编码'] = pd.to_numeric(df_ge['品牌编码'], errors='coerce')
        df_brand_third = df_brand_third.copy()
        df_brand_third['品牌编码'] = pd.to_numeric(df_brand_third['品牌编码'], errors='coerce')
        df_ge = pd.merge(df_ge, df_brand_third, on=['品牌编码', '三级分类'], how='left')
    else:
        df_ge = pd.merge(df_ge, df_class_third, on=['一级分类', '二级分类', '三级分类'], how='left')
    # 注意：采销大表的商品编码列名需由 Agent 在字段适配环节统一映射为 SKU

    print("步骤5: 阈值三级级联 ...")
    df_ge = step_fill_thresholds(df_ge)

    print("步骤6: 检查主区扣减场景 ...")
    df_po = step_check_deduction(df_po)

    print("步骤7: 大区指标扣减已送子区 ...")
    df_ge = step_deduct_metrics(df_ge, df_po)

    print("步骤8: 准备字段 ...")
    df_ge = step_prepare_ge_fields(df_ge)
    df_po = step_prepare_po_fields(df_po, is_meizhuang=is_meizhuang)

    print("步骤9: 平行库存处理 ...")
    px_df = step_parallel_inventory(df_po, df_ge)

    print("步骤10: 采购单+采销大表合并 ...")
    df_combined = step_merge_po_ge(df_po, df_ge, px_df)

    # ⚠️ 新增：在合并后全量数据上计算额外输出字段（不参与审核计算）
    # 长库龄占比_区域 = 当前匹配区域行的「长库龄库存件数 / 现货库存」×100%（百分比，保留2位小数）
    # 长库龄占比_全国 = 同一SKU在采销大表中「区域名称=全国」行的「长库龄库存件数 / 现货库存」×100%（百分比）
    # 注意：用户文件中长库龄字段名可能是"长库龄库存件数"，需做映射
    inv_age_col = '长库龄库存件数'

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

    # 长库龄占比_区域（按当前匹配区域行计算）
    if inv_age_col in df_combined.columns and '现货库存' in df_combined.columns:
        df_combined['长库龄占比_区域'] = df_combined.apply(
            lambda r: calc_age_pct(r.get(inv_age_col, 0), r.get('现货库存', 0)), axis=1
        )
    else:
        df_combined['长库龄占比_区域'] = '无数据'

    # 长库龄占比_全国：从原始采销大表数据（聚合前）取全国行
    # 利用 run_audit 中保留的 df_ge_original 获取全国行数据
    if inv_age_col in df_ge_original.columns and '现货库存' in df_ge_original.columns and '区域名称' in df_ge_original.columns:
        national_ge = df_ge_original[df_ge_original['区域名称'] == '全国'].copy()
        national_map = {}
        if not national_ge.empty:
            national_map = (
                national_ge.groupby('SKU')[['现货库存', inv_age_col]]
                .first().to_dict('index')
            )

        def get_national_age_pct(row):
            sku = row.get('SKU')
            if sku in national_map:
                n = national_map[sku]
                return calc_age_pct(n.get(inv_age_col, 0), n.get('现货库存', 0))
            return '无全国行数据'

        df_combined['长库龄占比_全国'] = df_combined.apply(get_national_age_pct, axis=1)
    else:
        df_combined['长库龄占比_全国'] = '无数据'

    # 首次入库时间→天数 = 系统当前日期 - 首次入库时间（天）
    if '首次入库时间' in df_combined.columns:
        df_combined['首次入库时间→天数'] = (
            pd.Timestamp.now() - pd.to_datetime(df_combined['首次入库时间'], errors='coerce')
        ).dt.days.fillna(0).astype(int)
    else:
        df_combined['首次入库时间→天数'] = 0

    print("步骤11: 计算支撑天数+单价 ...")
    df_combined = step_calc_metrics(df_combined)

    print("步骤12: 第1轮 应采→应调整→超采 ...")
    df_round1 = step_round1_calc(df_combined)

    print("步骤13: 第2轮 应采2→应调整2→超采2 ...")
    df_round2 = step_round2_calc(df_round1)

    print("步骤14: 最终布尔筛选 ...")
    result = step_apply_final_filters(df_round2)

    over_cnt = len(result[result['超采类型'] == '超采'])
    under_cnt = len(result[result['超采类型'] == '少采/未采'])
    
    print(f"\n✅ 审核完成，共输出 {len(result)} 行")
    print(f"   - 超采：{len(result[result['超采类型'] == '超采'])} 行（采购过多）")
    print(f"   - 少采/未采：{len(result[result['超采类型'] == '少采/未采'])} 行（采购不足）")
    return result


# ============================================================
# 主入口（独立执行模式——供自行调试用）
# ============================================================
if __name__ == "__main__":
    import time
    print("=" * 60)
    print("采购单审核 - 大件逻辑完善版")
    print("独立执行模式 - 请在下方修改变量后运行")
    print("=" * 60)

    # ⚠️ 以下路径仅用于本地独立调试，发布后使用者需自行修改
    PO_PATH = r"path/to/采购单.xlsx"
    GOLDENEYE_PATH = r"path/to/采销大表.xlsx"
    THRESHOLD_PATH = r"path/to/阈值配置.xlsx"

    df_po = pd.read_excel(PO_PATH)
    df_ge = pd.read_excel(GOLDENEYE_PATH)
    file_s = pd.ExcelFile(THRESHOLD_PATH)
    df_brand_third = None
    if '品牌+三级分类' in file_s.sheet_names:
        # 新版：品牌+三级类目底表
        b3 = pd.read_excel(file_s, sheet_name='品牌+三级分类')
        b3 = b3[['品牌编码', '三级分类', '三级分类有销量阈值', '三级分类无销量阈值']]
        b3 = b3.dropna(subset=['品牌编码', '三级分类']).drop_duplicates(subset=['品牌编码', '三级分类'])
        df_brand_third = b3.rename(columns={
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
        df_class_third = None
    else:
        # 旧版：class_first/second/third 类目底表
        df_class_first = pd.read_excel(file_s, sheet_name='class_first')
        df_class_second = pd.read_excel(file_s, sheet_name='class_second')
        df_class_third = pd.read_excel(file_s, sheet_name='class_third')

    result = run_audit(df_po, df_ge, df_class_first, df_class_second, df_class_third,
                       is_meizhuang=False, df_brand_third=df_brand_third)

    if len(result) > 0:
        print("\n📋 超采摘要：")
        print(result[['SKU', '供应商名称', '配送中心', 'SKU+区域', '销售员', '商品名称',
                      '一级部门', '二级部门', '一级分类', '二级分类', '三级分类', '主品牌',
                      '原始采购数量', '应采数量', '单价', '超采金额', '超采金额2',
                      '长库龄占比_区域', '长库龄占比_全国', '首次入库时间→天数']].to_string(index=False))
    else:
        print("✅ 无超采数据")