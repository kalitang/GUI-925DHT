"""
市政雨污水管网施工及工程量自动计算软件
==========================================
适用对象: 施工单位项目技术人员
管材:      承插式水泥管 (DN300/400/600/800/1000)
计算范围:  沟槽开挖土石方、管材、混凝土/砂石包封、垫层、回填、
           检查井(现浇+预制 / 现浇+砌筑 / 砌筑井)、井内外抹灰

用户输入项 (最少必要输入):
  管段: 编号、起点井(可空)、终点井、管径、管长、地貌标高(加权平均)、土质类别
  检查井: 编号、完成面标高、管内底标高、开挖底标高、做法
  构造: 垫层厚度、包封厚度、包封材质、包封角度、沟槽底宽
其余全部自动计算。

关键口径:
  - 沟槽底部开挖宽度默认 1660mm (管道外部两侧各外扩350作业面), 可手动修改
  - 检查井开挖基坑 = 井外廓两侧各外扩350mm
  - 管段外部直径 = 公称直径 + 壁厚×2 (DN400→480, DN600→720, DN800→960)
  - 包封: 管道四周及顶部满浇, 浇筑高度=管外径+包封厚, 宽度=沟槽底宽
         V包封 = [(D外+δ)×B - π×R外²]×L  (扣管体占据断面, 垫层独立计量)
  - 放坡按海南省图集 1、2类土: 深度≤1.2m 不放坡, >1.2m K=0.50
  - 开挖与回填顶面统一为自然地貌标高 (挖多深填多深)
  - 井位地貌标高自动取所属管段的地貌标高 (同井多段取平均)
  - 回填 = 挖方 - 垫层 - 包封 (包封已含管周满浇, 管顶以上空隙自动成为回填)
  - 井深 = 完成面标高 - 开挖底标高 + 0.200
  - 爬梯每 45cm 高度一个: N = ceil(井深 / 0.45)
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import math
import os
import sys
import json
import copy
import datetime
import traceback

APP_TITLE = "市政雨污水管网施工及工程量自动计算软件 V1.0"
DATA_FILE = "项目数据.json"


# ==================================================================
#  常量与规范参数
# ==================================================================

class ValidationError(Exception):
    """输入数据校验失败"""


def _to_float(v, default=0.0):
    """安全转 float: 处理 None / 空串 / NaN / 非数字"""
    if v is None:
        return default
    try:
        if isinstance(v, str):
            v = v.strip()
            if not v:
                return default
        f = float(v)
        if f != f:          # NaN
            return default
        return f
    except (TypeError, ValueError):
        return default


# 输入框默认背景色 (恢复默认时使用, tk.Entry 不接受空字符串)
SYS_BG = "SystemButtonFace"
# 输入错误高亮色
ERR_BG = "#FFD6D6"
# 载入修改时的提示色
EDIT_BG = "#FFF4C2"


class Const:
    # ------------------------------------------------------------------
    #  沟槽边坡系数 (放坡系数 K = 水平投影 / 垂直投影)
    #
    #  依据: 海南省现行市政工程计价依据 / 公开图集, 按 1、2 类土 (普通土)
    #        管道沟槽土方放坡规定:
    #          · 开挖深度 ≤ 1.2m : 不放坡 (K = 0)
    #          · 开挖深度 > 1.2m : 按普通土 K = 0.50 放坡
    #
    #  说明: 当沟槽无法自然放坡时应设支护, 并单独计入支护工程量。
    #        本程序按自然放坡计算土方。
    #
    #  格式: (深度上限 m, 放坡系数 K, 文字说明)
    # ------------------------------------------------------------------
    SLOPE_BY_DEPTH = [
        (1.2,  0.00, "深度≤1.2m 不放坡"),
        (99.0, 0.50, "1、2类土 普通土 K=0.50"),
    ]

    # 可选土质档位 (供切换, 结构同上)
    #   3 类土 (硬塑粘质粉土/粘土, 坡顶无荷载) 按 GB50268 表4.3.3 取 1:0.33
    #   4 类土 (老黄土) 按 GB50268 表4.3.3 取 1:0.10
    SLOPE_SOIL_PRESETS = {
        "1、2类土 (普通土)": [
            (1.2,  0.00, "深度≤1.2m 不放坡"),
            (99.0, 0.50, "1、2类土 普通土 K=0.50"),
        ],
        "3类土 (粘性土)": [
            (1.2,  0.00, "深度≤1.2m 不放坡"),
            (99.0, 0.33, "3类土 硬塑粘性土 K=0.33"),
        ],
        "4类土 (老黄土)": [
            (1.2,  0.00, "深度≤1.2m 不放坡"),
            (99.0, 0.10, "4类土 老黄土 K=0.10"),
        ],
    }
    DEFAULT_SOIL = "1、2类土 (普通土)"

    # ------------------------------------------------------------------
    #  五指山市定额概算单价 (2025年参考) - 仅人工+机械+辅材，不含主材
    #  主材（甲方提供，不计费）：承插水泥管、预制井筒、铸铁盖板、水泥盖板、钢筋、混凝土
    #  辅材（计入费用）：砖、沙、水泥、爬梯预制件等
    # ------------------------------------------------------------------
    #  单位: 元
    QUOTE_PRICES_WZS = {
        # 承插水泥管安装人工+机械+辅材 (元/米) - 不含管材主材费
        #  含接口水泥/砂浆等辅材
        "pipe_install": {
            300: 65,  400: 85,  600: 120,  800: 160,  1000: 220,
        },
        # 检查井安装人工+机械+辅材 (元/座) - 不含混凝土/砖/钢筋/盖板主材费
        "manhole": {
            "现浇+预制井": 1200,
            "现浇+砌筑井": 1000,
            "砌筑井": 900,
        },
        # 土方人工+机械费 (元/m³)
        "earthwork": {
            "挖方_普通土": 18,
            "回填_原土": 12,
            "外运_≤10km": 35,
        },
        # 辅材单价 (按重量 kg / 个 / m³)
        "material_helper": {
            "水泥": 0.52,      # 元/kg  (P.O 42.5 袋装参考)
            "沙": 0.13,        # 元/kg  (中砂)
            "砖": 0.45,        # 元/块  (MU10 200×100×50)
            "爬梯": 25,        # 元/个  (铸铁爬梯预制件)
            "抹灰水泥": 12,    # 元/m²  (抹灰层水泥, 厚20mm 用量约0.023m³/m²)
            "抹灰沙": 25,      # 元/m²  (抹灰层沙)
        },
    }
    DEFAULT_QUOTE_CITY = "五指山市"

    # 承插式钢筋混凝土排水管 —— 管外径系列 (mm)
    #   按 GB/T 11836 钢筋混凝土排水管常用外径:
    #     DN400 → 外径 480   (壁厚 40)
    #     DN500 → 外径 600   (壁厚 50)
    #     DN600 → 外径 720   (壁厚 60)
    #     DN800 → 外径 960   (壁厚 80)
    #     DN1000 → 外径 1200 (壁厚 100)
    #   注意: 下表存的是【管外径】, 不是公称内径。
    #         壁厚 = (外径 - 公称内径) / 2
    PIPE_OUTER = {300: 360, 400: 480, 500: 600, 600: 720,
                  800: 960, 1000: 1200}

    # 承插式水泥管壁厚 (mm) —— 由 PIPE_OUTER 推导, 保留供外部引用
    PIPE_WALL = {dn: (out - dn) // 2 for dn, out in PIPE_OUTER.items()}

    # 承插式水泥管单节长度 (mm)
    PIPE_UNIT_LENGTH = 2000

    # 沟槽底部开挖宽度: 默认 1660mm (管道外部两侧各外扩 350mm 作业面)
    # 用户可手动修改此值
    TRENCH_WIDTH_DEFAULT = 1.66

    # 检查井基坑工作面宽度 (井外廓两侧各留 350mm)
    WORKSPACE = 0.35

    # 检查井现浇段: 内径1000×1000, 壁厚200 → 外径1400×1400, 高2000
    CAST_MH_SIZE_INNER = 1.0        # 内径 m
    CAST_MH_SIZE_OUTER = 1.4        # 外径 m (内径+2×壁厚)
    CAST_MH_HEIGHT = 2.0            # 现浇段高度 m
    CAST_MH_WALL = 0.2              # 壁厚 m
    CAST_MH_BOTTOM = 0.2            # 底板厚 m

    # 砌筑井: Φ1000 收口至 Φ600
    MASONRY_TOP_DIA = 1.0
    MASONRY_BOTTOM_DIA = 0.6
    BRICK_SIZE = (0.2, 0.1, 0.05)   # 砖 200×100×50
    PLASTER_THICK = 0.02            # 抹灰厚 20mm

    # 检查井装配式结构 (自下而上堆叠):
    #   1) 现浇方井: 1000×1000, 固定高 2000 (壁厚200, 底板200)
    #   2) 预制圆筒: 内径1000 壁厚200 高1000 (外径1400), 可多节接驳
    #   3) 预制盖板: 直径1400 带孔板, 盖住Φ1400井筒
    #   4) 上段圆筒: 内径600 壁厚200 高600 (外径1000), 置于盖板上
    #   5) 铸铁井盖: 顶面即检查井完成面
    # 例: 井深5.85m = 现浇2.0 + 预制圆筒3×1.0 + 盖板0.2 + Φ600筒0.6 + 铸铁盖0.05
    PRECAST_RING_INNER = 1.0     # 预制圆筒内径
    PRECAST_RING_WALL = 0.2      # 预制圆筒壁厚
    PRECAST_RING_H = 1.0         # 预制圆筒单节高
    PRECAST_RING_OUTER = 1.4     # 预制圆筒外径 (=内径+2×壁厚)
    PRECAST_COVER_DIA = 1.4      # 预制盖板直径
    PRECAST_COVER_TH = 0.2       # 预制盖板厚
    PRECAST_TOP_INNER = 0.6      # 上段圆筒内径
    PRECAST_TOP_WALL = 0.2       # 上段圆筒壁厚
    PRECAST_TOP_H = 0.6          # 上段圆筒高
    PRECAST_TOP_OUTER = 1.0      # 上段圆筒外径

    # 铸铁井盖: 顶面 = 检查井完成面
    CAST_IRON_COVER_TH = 0.05    # 铸铁井盖厚 50mm

    # 检查井做法
    MH_TYPES = ["现浇+预制井", "现浇+砌筑井", "砌筑井"]

    # 包封材质
    ENVELOPE_MATS = ["混凝土", "砂石料"]


# ==================================================================
#  数据结构
# ==================================================================

class PipeSection:
    """管段"""

    def __init__(self):
        # ---- 用户输入 ----
        self.pipe_id = ""
        self.start_mh_id = ""          # 起点检查井编号, 允许为空
        self.end_mh_id = ""
        self.diameter = 300
        self.length = 0.0
        self.ground_elev = 0.0         # 自然地貌标高(管段加权平均)

        # 起点/终点管内底标高 (由检查井带出; 无起点井时手工输入)
        self.start_invert = 0.0
        self.end_invert = 0.0

        # 构造参数
        self.cushion_thickness = 0.10   # 垫层厚 m
        self.envelope_thickness = 0.10  # 包封厚 m
        self.envelope_material = "混凝土"
        self.envelope_angle = 270.0     # 包封角度(度), 270=满包封
        self.unit_length = 2000         # 承插式水泥管单节长度 (mm)
        self.soil_type = Const.DEFAULT_SOIL   # 土质类别(决定放坡系数)

        # ---- 自动计算 ----
        self.avg_invert = 0.0
        self.bury_depth = 0.0
        self.excavation_depth = 0.0
        self.trench_width = 0.0
        self.slope_k = 0.0
        self.slope_desc = ""
        self.excavation_vol = 0.0
        self.pipe_occupy_vol = 0.0      # 管段安装后占据体积(外包圆实体, 内腔空置不回填)
        self.pipe_material_vol = 0.0    # 管材消耗量(管壁实体, 采购计量用)
        self.envelope_vol = 0.0
        self.cushion_vol = 0.0
        self.backfill_vol = 0.0
        self.pipe_count = 0             # 管节数
        self.joint_count = 0            # 接口数


class Manhole:
    """检查井"""

    def __init__(self):
        self.mh_id = ""
        self.completion_elev = 0.0      # 完成面标高
        self.pipe_invert_elev = 0.0     # 检查井处管内底标高
        self.excavation_bottom_elev = 0.0  # 检查井开挖底标高（可独立填写，默认等于管内底标高）
        self.ground_elev = 0.0          # 井位自然地貌标高（基坑开挖顶面，0=不参与）
        self.method = "现浇+预制井"     # 做法

        # ---- 自动计算 ----
        self.total_depth = 0.0
        self.cast_height = 0.0          # 现浇段实际高度
        self.cast_concrete_vol = 0.0    # 现浇混凝土体积
        self.cast_bottom_vol = 0.0      # 现浇底板体积
        self.precast_vol = 0.0          # 预制井体积
        self.precast_base_vol = 0.0     # 预制圆筒体积(可多节)
        self.precast_ring_count = 0     # 预制圆筒节数
        self.precast_cover_vol = 0.0    # 带孔井盖板体积(Φ1400)
        self.precast_top_vol = 0.0      # 预制上段体积(Φ1000×600)
        self.cast_iron_cover_vol = 0.0  # 铸铁井盖体积
        self.cast_iron_cover_h = 0.0    # 铸铁井盖占高
        self.masonry_height = 0.0       # 砌筑段高度
        self.masonry_vol = 0.0          # 砌体体积
        self.plaster_vol = 0.0          # 抹灰体积
        self.cushion_vol = 0.0          # 井底垫层体积
        self.brick_count = 0            # 砖数(块)
        self.occupy_vol = 0.0           # 井体安装后占据体积(外廓实体, 内腔空置不回填)
        self.pit_depth = 0.0            # 基坑深度
        self.pit_area = 0.0             # 基坑底面积
        self.pit_slope_k = 0.0          # 基坑边坡系数
        self.pit_slope_desc = ""
        self.excavation_vol = 0.0       # 基坑开挖土方
        self.backfill_vol = 0.0         # 基坑回填土方
        # ---- 钢筋 (kg) ----
        self.wall_rein_weight = 0.0     # 井壁钢筋
        self.board_rein_weight = 0.0    # 底板钢筋
        self.total_rein_weight = 0.0    # 钢筋合计
        # ---- 其他工程量 ----
        self.ladder_count = 0           # 爬梯个数 (每45cm一个)
        self.plaster_area = 0.0         # 井内壁抹灰面积 (m²)
        self.concrete_cement = 0.0      # 混凝土用水泥 (kg)
        self.concrete_sand = 0.0        # 混凝土用沙 (kg)
        self.mortar_cement = 0.0        # 砂浆用水泥 (kg)
        self.mortar_sand = 0.0          # 砂浆用沙 (kg)


# ==================================================================
#  计算引擎
# ==================================================================

class Calculator:

    # 计算过程中的警告信息 (非致命, 但需提示用户)
    WARNINGS = []

    # ---------- 工具 ----------
    @staticmethod
    def get_slope(depth, soil_type=None):
        """按土质类别与开挖深度匹配边坡系数

        depth     : 开挖深度 (m)
        soil_type : 土质类别名, 见 Const.SLOPE_SOIL_PRESETS
                    默认为 Const.DEFAULT_SOIL (1、2类土 普通土)
        """
        if depth <= 0:
            raise ValidationError(
                f"开挖深度为 {depth:.3f}m, 不能为负数或零。\n"
                "请检查: 地貌标高是否高于管内底标高, 以及垫层/管壁厚度是否填写正确。")
        table = Const.SLOPE_SOIL_PRESETS.get(
            soil_type or Const.DEFAULT_SOIL, Const.SLOPE_BY_DEPTH)
        for limit, k, desc in table:
            if depth <= limit:
                return k, desc
        return table[-1][1], table[-1][2]

    # ---------- 输入校验 ----------
    @staticmethod
    def validate_pipe(pipe: PipeSection):
        """管段输入合法性校验, 不通过抛 ValidationError"""
        errs = []
        if pipe.length <= 0:
            errs.append("管长必须大于 0")
        if pipe.cushion_thickness < 0:
            errs.append("垫层厚度不能为负数")
        if pipe.envelope_thickness < 0:
            errs.append("包封厚度不能为负数")
        if not (0 < pipe.envelope_angle <= 360):
            errs.append("包封角度应在 0~360° 之间 (270°为满包封)")
        if pipe.envelope_material not in Const.ENVELOPE_MATS:
            errs.append(f"包封材质应为 {'/'.join(Const.ENVELOPE_MATS)}")
        if pipe.diameter not in Const.PIPE_WALL:
            errs.append(f"管径 {pipe.diameter}mm 无对应壁厚数据")
        if errs:
            raise ValidationError("管段数据有误:\n· " + "\n· ".join(errs))

    @staticmethod
    def validate_manhole(mh: Manhole):
        """检查井输入合法性校验"""
        errs = []
        if mh.method not in Const.MH_TYPES:
            errs.append(f"做法应为 {'/'.join(Const.MH_TYPES)}")
        if mh.completion_elev <= mh.pipe_invert_elev:
            errs.append(
                f"完成面标高({mh.completion_elev:.3f}) 必须高于 "
                f"管内底标高({mh.pipe_invert_elev:.3f}), 否则井深为负")
        if errs:
            raise ValidationError(f"检查井 {mh.mh_id} 数据有误:\n· " + "\n· ".join(errs))

    @staticmethod
    def assign_manhole_ground(pipes, manholes):
        """由管段地貌标高推算各检查井的井位地貌标高, 并重算检查井

        规则:
          - 检查井不单独填写地貌标高, 直接采用所属管段的地貌标高
          - 同一井被多段管引用时, 取各引用管段地貌标高的平均值
          - 无任何管段引用的井, 保留原值(0 表示基坑顶面取完成面标高)
        """
        buckets = {}
        for p in pipes:
            if p.ground_elev <= 0:
                continue
            if p.start_mh_id:
                buckets.setdefault(p.start_mh_id, []).append(p.ground_elev)
            if p.end_mh_id:
                buckets.setdefault(p.end_mh_id, []).append(p.ground_elev)

        for mh in manholes:
            vals = buckets.get(mh.mh_id)
            if vals:
                mh.ground_elev = sum(vals) / len(vals)
            # 井深与基坑深度均依赖地貌标高, 需重算
            Calculator.calc_manhole(mh)
        return manholes

    # ---------- 管段 ----------
    @staticmethod
    def calc_pipe(pipe: PipeSection, trench_width: float = 0.0):
        # 1. 平均管内底标高 (加权平均)
        #    有起点井: 取两端平均; 无起点井: 仅取终点
        if pipe.start_mh_id:
            pipe.avg_invert = (pipe.start_invert + pipe.end_invert) / 2.0
        else:
            pipe.avg_invert = pipe.end_invert

        # 2. 埋深 = 地貌标高 - 管内底标高
        pipe.bury_depth = pipe.ground_elev - pipe.avg_invert
        if pipe.bury_depth <= 0:
            raise ValidationError(
                f"管段 {pipe.pipe_id} 埋深为 {pipe.bury_depth:.3f}m, 不合理。\n"
                f"自然地貌标高 {pipe.ground_elev:.3f}m 须高于管内底标高 "
                f"{pipe.avg_invert:.3f}m。\n"
                "请核对: 地貌标高是否填错、管内底标高是否填错。")

        # 3. 开挖深度 = 埋深 + 垫层厚 + 管壁厚(槽底至管外底)
        wall_mm = Const.PIPE_WALL.get(pipe.diameter, 40)
        wall = wall_mm / 1000.0
        pipe.excavation_depth = pipe.bury_depth + pipe.cushion_thickness + wall
        if pipe.excavation_depth <= 0:
            raise ValidationError(
                f"管段 {pipe.pipe_id} 开挖深度为 {pipe.excavation_depth:.3f}m, 不合理。")

        # 4. 沟槽底宽: 用户可手动修改, 默认 1660mm (管道两侧各外扩 350mm 作业面)
        pipe.trench_width = trench_width if trench_width > 0 else Const.TRENCH_WIDTH_DEFAULT

        # 5. 边坡系数自动匹配 (按土质类别 + 开挖深度)
        pipe.slope_k, pipe.slope_desc = Calculator.get_slope(
            pipe.excavation_depth, pipe.soil_type)

        # 6. 沟槽开挖土石方 (放坡梯形断面)
        #    上口宽 = 底宽 + 2×k×H ;  V = L × (底宽 + k×H) × H
        pipe.excavation_vol = pipe.length * (
            pipe.trench_width + pipe.slope_k * pipe.excavation_depth
        ) * pipe.excavation_depth

        # 7. 管段体积
        #    DN 为公称内径: R内 = DN/2, R外 = R内 + 壁厚
        r_in = pipe.diameter / 2000.0
        r_out = r_in + wall

        #    (a) 管段安装后占据体积 = 整个外包圆实体
        #        管道内腔为过水空间, 永久空置不回填,
        #        故回填计算时按整个外包圆扣减
        pipe.pipe_occupy_vol = math.pi * (r_out ** 2) * pipe.length

        #    (b) 管材消耗量 = 管壁实体 (采购/材料清单用)
        pipe.pipe_material_vol = math.pi * (r_out ** 2 - r_in ** 2) * pipe.length

        unit_len_m = max(0.1, pipe.unit_length / 1000.0)
        pipe.pipe_count = math.ceil(pipe.length / unit_len_m)
        pipe.joint_count = pipe.pipe_count

        # 8. 包封体积 (混凝土 / 砂石料)
        #    口径 (用户 2026-12-16 确认):
        #      管道四周及顶部, 自垫层面起全部浇满, 浇筑高度 = 管外径 + 包封厚度,
        #      浇筑宽度 = 整个沟槽底宽 (管体占据的部分不计混凝土)。
        #      每延米沟槽包封体积:
        #        V包封 = (管外径 + 包封厚) × 沟槽底宽 - 管段占据截面(π·R外²)
        #      管段包封体积 = V包封 × 管长
        #    示例 (DN800: 外径0.96, 包封0.2, 槽宽1.66, 长21.8):
        #        (0.96+0.2) × 1.66 - π×0.48² = 1.9256 - 0.7238 = 1.2018 m²/m
        #        × 21.8 = 26.20 m³
        #    注: 垫层为独立计量项, 不从包封中扣减。
        if pipe.envelope_material in Const.ENVELOPE_MATS and pipe.envelope_thickness > 0:
            d_out = 2.0 * r_out                      # 管外径 (m)
            # 沟槽底宽必须容得下管体外径 (否则管道放不进沟槽)
            if pipe.trench_width < d_out:
                raise ValidationError(
                    f"管段 {pipe.pipe_id}: 沟槽底宽 {pipe.trench_width:.3f}m "
                    f"小于管外径 {d_out:.3f}m, 管道无法放入沟槽。\n"
                    f"请把沟槽底宽改为不小于 {d_out:.3f}m。")
            # 满浇矩形断面 (宽=槽底宽, 高=管外径+包封厚)
            fill_cross_section = pipe.trench_width * (d_out + pipe.envelope_thickness)
            # 扣减管体占据的断面 (管内腔空置, 不是混凝土)
            pipe_cross_section = math.pi * (r_out ** 2)
            env_cross_section = fill_cross_section - pipe_cross_section
            if env_cross_section < 0:
                raise ValidationError(
                    f"管段 {pipe.pipe_id}: 包封断面为负 ({env_cross_section:.4f} m²), "
                    f"请核对沟槽底宽 {pipe.trench_width:.3f}m 与管外径 {d_out:.3f}m。")
            pipe.envelope_vol = env_cross_section * pipe.length
        else:
            pipe.envelope_vol = 0.0

        # 9. 垫层体积 = 管段长 × 底宽 × 垫层厚
        pipe.cushion_vol = pipe.length * pipe.trench_width * pipe.cushion_thickness

        # 10. 回填土方
        #     V回填 = V挖方 - V垫层 - V包封
        #     注: 新包封口径下, 包封断面已把 "垫层面→管顶+包封厚" 这一整块
        #         槽宽范围的混凝土全算进去 (只扣掉管体圆本身),
        #         该高度内槽内已无空隙, 故不再扣管段占据体积(否则重复扣减)。
        #         管顶以上的空隙由挖方自然剩余, 自动成为回填量。
        pipe.backfill_vol = (
            pipe.excavation_vol - pipe.cushion_vol - pipe.envelope_vol
        )

        # 如果回填为负, 说明挖方不足以覆盖管段占据+包封+垫层, 记录警告
        if pipe.backfill_vol < 0:
            Calculator.WARNINGS.append(
                f"管段 {pipe.pipe_id}: 回填土方为负 ({pipe.backfill_vol:.3f} m³), "
                f"请核对埋深 {pipe.bury_depth:.3f}m 是否过小。")

        return pipe

    # ---------- 检查井 ----------
    @staticmethod
    def calc_manhole(mh: Manhole):
        # 1. 井深 = 完成面标高 - 开挖底标高 + 200mm(井底板厚)
        #    若未填写开挖底标高，默认等于管内底标高
        if mh.excavation_bottom_elev <= 0:
            mh.excavation_bottom_elev = mh.pipe_invert_elev
        mh.total_depth = mh.completion_elev - mh.excavation_bottom_elev + 0.200
        if mh.total_depth <= 0:
            raise ValidationError(
                f"检查井 {mh.mh_id} 井深为 {mh.total_depth:.3f}m, 不合理。\n"
                f"完成面标高 {mh.completion_elev:.3f}m 必须高于 "
                f"开挖底标高 {mh.excavation_bottom_elev:.3f}m。")

        cast_h = 0.0
        masonry_h = 0.0
        ring_count = 0          # 预制圆筒节数
        ring_h = 0.0            # 预制圆筒接驳总高
        tail_h = (Const.PRECAST_COVER_TH + Const.PRECAST_TOP_H
                  + Const.CAST_IRON_COVER_TH)   # 尾部构件 0.85m

        if mh.method == "砌筑井":
            masonry_h = mh.total_depth
        elif mh.method == "现浇+预制井":
            # 自下而上堆叠: 现浇2000 → N节预制圆筒(1000/节) → 盖板200 → Φ600筒600 → 铸铁盖50
            cast_h = min(Const.CAST_MH_HEIGHT, mh.total_depth)
            remaining = mh.total_depth - cast_h
            # 可用于预制圆筒的高度（扣除尾部构件 0.85m）
            # 注: 累加的浮点误差会让 3.0 变成 2.9999..., 故先四舍五入到毫米级
            ring_avail = max(0.0, round(remaining - tail_h, 6))
            # 预制圆筒节数
            ring_count = int(round(ring_avail / Const.PRECAST_RING_H, 6))
            ring_h = ring_count * Const.PRECAST_RING_H
            mh.precast_ring_count = ring_count
        elif mh.method == "现浇+砌筑井":
            cast_h = min(Const.CAST_MH_HEIGHT, mh.total_depth)
            masonry_h = max(0.0, mh.total_depth - Const.CAST_MH_HEIGHT)

        mh.cast_height = cast_h
        mh.masonry_height = masonry_h

        # --- 现浇段: 方形 内径1000×1000, 外径1400×1400, 壁厚200 ---
        if cast_h > 0:
            # 侧面积 = 4 × 外径 × 壁厚 × 高度
            side_vol = 4 * Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_WALL * cast_h
            mh.cast_concrete_vol = side_vol
            # 底板 (1.4×1.4 × 0.2)
            mh.cast_bottom_vol = Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_BOTTOM
        else:
            mh.cast_concrete_vol = 0.0
            mh.cast_bottom_vol = 0.0

        # --- 预制井段: 自下而上逐节堆叠 ---
        #   预制圆筒Φ1400(内1000)×1000 高 ×N节 → 预制盖板Φ1400×200
        #   → 上段Φ1000(内600)×600 → 铸铁井盖×50 (顶面=完成面)
        mh.precast_base_vol = 0.0      # 预制圆筒体积
        mh.precast_cover_vol = 0.0     # 预制盖板体积
        mh.precast_top_vol = 0.0       # 上段Φ600圆筒体积
        mh.cast_iron_cover_vol = 0.0   # 铸铁井盖体积
        mh.cast_iron_cover_h = 0.0     # 铸铁井盖占高
        mh.precast_vol = 0.0           # 预制井合计

        if ring_count > 0:
            # 1) 预制圆筒: 环状实体 Φ1400(内1000) × 接驳总高
            ring_area = math.pi * (
                (Const.PRECAST_RING_OUTER / 2) ** 2 - (Const.PRECAST_RING_INNER / 2) ** 2
            )
            mh.precast_base_vol = ring_area * ring_h

            # 2) 预制盖板 Φ1400 × 0.2
            mh.precast_cover_vol = math.pi * (
                Const.PRECAST_COVER_DIA / 2
            ) ** 2 * Const.PRECAST_COVER_TH

            # 3) 上段圆筒 Φ1000(内600) × 0.6
            mh.precast_top_vol = math.pi * (
                (Const.PRECAST_TOP_OUTER / 2) ** 2 - (Const.PRECAST_TOP_INNER / 2) ** 2
            ) * Const.PRECAST_TOP_H

            # 4) 铸铁井盖 Φ1000 × 0.05 (顶面=完成面)
            mh.cast_iron_cover_h = Const.CAST_IRON_COVER_TH
            mh.cast_iron_cover_vol = math.pi * (
                Const.PRECAST_TOP_OUTER / 2
            ) ** 2 * Const.CAST_IRON_COVER_TH

            mh.precast_vol = (mh.precast_base_vol + mh.precast_cover_vol
                              + mh.precast_top_vol + mh.cast_iron_cover_vol)

        # --- 砌筑段: Φ1000 收口至 Φ600 圆台 + 砖数 + 抹灰 ---
        if masonry_h > 0:
            R = Const.MASONRY_TOP_DIA / 2.0
            r = Const.MASONRY_BOTTOM_DIA / 2.0
            mh.masonry_vol = math.pi * masonry_h / 3.0 * (R ** 2 + R * r + r ** 2)
            # 砖数: 环砌层数 × 每层砖数 (按 240 灰缝计, 简化按砖长200+灰缝40)
            brick_len, brick_wid, brick_h = Const.BRICK_SIZE
            courses = max(1, math.ceil(masonry_h / (brick_h + 0.01)))
            per_course = math.pi * (R + r) / (brick_len + 0.04)
            mh.brick_count = int(courses * per_course)
            # 抹灰: 井内表面, 斜面展开面积 × 厚度
            slant = math.sqrt(masonry_h ** 2 + (R - r) ** 2)
            mh.plaster_vol = math.pi * (R + r) * slant * Const.PLASTER_THICK
        else:
            mh.masonry_vol = 0.0
            mh.brick_count = 0
            mh.plaster_vol = 0.0

        # --- 井底垫层 / 底板 ---
        # 垫层铺满井坑底面, 坑形与基坑一致:
        #   方井(现浇+) -> 1.4×1.4 见方;  圆井(砌筑井) -> Φ1.4 (井身外径)
        # 砌筑井另设钢筋混凝土底板 (Φ1.8), 与垫层分开计量:
        #   垫层 = Φ1.4 × 0.2 (素混凝土垫层, 铺在底板下)
        #   底板 = Φ1.8 × 0.2 (钢筋混凝土底板, 独立算量)
        if mh.method == "砌筑井":
            cushion_dia = Const.MASONRY_TOP_DIA + 2 * Const.CAST_MH_WALL  # 井身外径1.4
            mh.cushion_vol = math.pi * (cushion_dia / 2.0) ** 2 * Const.CAST_MH_BOTTOM
            # 砌筑井钢筋混凝土底板 (外扩200mm, 即 Φ1.8)
            board_dia = cushion_dia + 0.4
            mh.cast_bottom_vol = math.pi * (board_dia / 2.0) ** 2 * Const.CAST_MH_BOTTOM
        else:
            mh.cushion_vol = (Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_SIZE_OUTER
                              * Const.CAST_MH_BOTTOM)
            # 现浇方井底板已计入 cast_bottom_vol (上面算过), 此处不重复

        # --- 井体占据体积 (外廓实体) ---
        #     检查井内部不允许回填, 故按井体外廓实体扣减
        #     构成: 现浇方形段 + 预制圆筒(Φ1400) + 预制盖板(Φ1400) + 上段(Φ1000) + 铸铁井盖
        occ = 0.0
        if cast_h > 0:
            # 方形井外廓实体 = 1.4×1.4 × 现浇段高 (含壁厚, 内腔空置不扣)
            occ += Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_SIZE_OUTER * cast_h
            # 底板 = 1.4×1.4 × 0.2
            occ += Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_SIZE_OUTER * Const.CAST_MH_BOTTOM
        if ring_count > 0:
            # 预制圆筒外廓实体 (Φ1400) × 接驳总高
            occ += math.pi * (Const.PRECAST_RING_OUTER / 2) ** 2 * ring_h
            # 预制盖板 (Φ1400 × 0.2)
            occ += math.pi * (Const.PRECAST_COVER_DIA / 2) ** 2 * Const.PRECAST_COVER_TH
            # 上段圆筒 (Φ1000 × 0.6)
            occ += math.pi * (Const.PRECAST_TOP_OUTER / 2) ** 2 * Const.PRECAST_TOP_H
            # 铸铁井盖 (Φ1000 × 0.05)
            occ += math.pi * (Const.PRECAST_TOP_OUTER / 2) ** 2 * Const.CAST_IRON_COVER_TH
        if masonry_h > 0:
            R = Const.MASONRY_TOP_DIA / 2.0
            r = Const.MASONRY_BOTTOM_DIA / 2.0
            occ += math.pi * masonry_h / 3.0 * (R ** 2 + R * r + r ** 2)
        mh.occupy_vol = occ

        # --- 井基坑开挖与回填 ---
        #   检查井基础坑单独开挖, 井内不允许回填, 仅坑周回填
        # 基坑开挖土方
        #   检查井基坑为竖直开挖(不放大坡), 坑壁支护另行计列
        # 基坑尺寸: 井外廓 + 2×工作面(350mm)
        #   坑形由井体最底部构造决定:
        #     现浇+预制井 / 现浇+砌筑井 -> 底部为现浇方井(外廓1.4m) -> 方形坑
        #     砌筑井                     -> 井身外径1.4m 圆井         -> 圆形坑
        #   注意: 砌筑井按【井身外径】算坑, 不是井内径(内径1.0 < 外径1.4),
        #         否则基坑连井身都包不住。
        if mh.method == "砌筑井":
            pit_outer = (Const.MASONRY_TOP_DIA + 2 * Const.CAST_MH_WALL
                         + 2 * Const.WORKSPACE)   # 1.4+0.7=2.1
            pit_shape = "circular"
        else:
            # 现浇+预制井、现浇+砌筑井：按方井外径1.4m算方形坑
            pit_outer = Const.CAST_MH_SIZE_OUTER + 2 * Const.WORKSPACE  # 1.4+0.7=2.1
            pit_shape = "square"

        # 基坑深度:
        #   顶面 = 自然地貌标高 (与管道一致, 挖多深填多深)
        #   底面 = 开挖底标高
        #   若未填地貌标高, 则以完成面标高为顶面
        if mh.ground_elev > 0:
            pit_top_elev = mh.ground_elev
        else:
            pit_top_elev = mh.completion_elev
        mh.pit_depth = pit_top_elev - mh.excavation_bottom_elev
        if mh.pit_depth <= 0:
            raise ValidationError(
                f"检查井 {mh.mh_id} 基坑深度为 {mh.pit_depth:.3f}m, 不合理。\n"
                f"基坑顶面标高({pit_top_elev:.3f}m) 必须高于 "
                f"开挖底标高({mh.excavation_bottom_elev:.3f}m)。")
        if pit_shape == "circular":
            pit_area = math.pi * (pit_outer / 2) ** 2
        else:
            pit_area = pit_outer * pit_outer
        mh.pit_area = pit_area

        # 基坑开挖土方 = 坑底面积 × 坑深 (竖直开挖)
        mh.pit_slope_k = 0.0
        mh.pit_slope_desc = "竖直开挖(支护)"
        mh.excavation_vol = pit_area * mh.pit_depth

        # 基坑回填 = 基坑挖方 - 井体占据体积 - 井底垫层
        #   (井内空腔不回填, 只回填井壁外侧)
        mh.backfill_vol = (
            mh.excavation_vol - mh.occupy_vol - mh.cushion_vol
        )
        if mh.backfill_vol < 0:
            Calculator.WARNINGS.append(
                f"检查井 {mh.mh_id}: 基坑回填为负 ({mh.backfill_vol:.3f} m³), "
                f"请核对基坑深度 {mh.pit_depth:.3f}m 是否过小。")
            mh.backfill_vol = 0.0

        # 12. 现浇井钢筋计算（仅现浇+预制井 / 现浇+砌筑井做法）
        if mh.method in ("现浇+预制井", "现浇+砌筑井"):
            # 井壁钢筋：双层双向 PHB400 Φ12@150
            # 井壁周长 = 4 * 1.4 = 5.6m（外廓）
            # 每层钢筋长度 = 4 * 1.4 - 8*0.02(保护层) = 5.44m
            # 井壁高度 = 井深 - 底板厚 - 顶部预留 = total_depth - 0.200
            wall_h = max(0, mh.total_depth - 0.200)
            wall_layer_len = 4 * 1.4 - 8 * 0.02  # 5.44m
            # 间距150mm → 每米约 1/0.15 = 6.67 根
            wall_rods_per_layer = wall_h / 0.15 + 1
            # 双层双向 = 4个方向 * 2层
            wall_total_rods = 4 * 2 * wall_rods_per_layer
            # Φ12 钢筋理论重量 0.888kg/m
            wall_rein_weight = wall_total_rods * wall_layer_len * 0.888
            mh.wall_rein_weight = wall_rein_weight

            # 底板钢筋：双层双向 PHB400 Φ12@150
            # 底板面积 = 1.4 * 1.4 = 1.96m²
            # 每个方向钢筋根数 = 1.4 / 0.15 + 1 ≈ 10 根
            board_rods_per_dir = int(round(1.4 / 0.15)) + 1
            # 双层双向 = 2层 * 2个方向
            board_total_rods = 2 * 2 * board_rods_per_dir
            board_rein_weight = board_total_rods * 1.4 * 0.888
            mh.board_rein_weight = board_rein_weight

            # 钢筋总重
            mh.total_rein_weight = mh.wall_rein_weight + mh.board_rein_weight

        # 13. 砌筑井钢筋计算（仅砌筑井做法）
        # 底板：双层双向 Φ14@150 PHB400
        # 底板直径 = 井外径 + 200mm = 1400 + 200 = 1600mm? 不对，用户说外扩200
        # 内径1000, 壁厚200 → 外径1400 → 底板直径 = 1400 + 200 = 1600mm
        # 但用户举例：内径1000的圆形井，壁厚200，外径1400，底板直径1800
        # 这意味着外扩是两侧各200mm → 直径方向+400mm → 1400+400=1800mm
        if mh.method == "砌筑井":
            # 砌筑井底板直径 = 井外径 + 2*200 = 1400 + 400 = 1800mm
            board_dia = Const.MASONRY_TOP_DIA + 2 * Const.CAST_MH_WALL + 0.4  # 1.0+0.4+0.4=1.8m
            board_radius = board_dia / 2.0
            # 圆形底板双层双向 Φ14@150
            # 每个方向钢筋根数 = 直径 / 间距 + 1
            board_rods_per_dir = int(board_dia / 0.15) + 1
            # 双层双向 = 2层 * 2个方向（圆形的"双向"指互相垂直的两个直径方向）
            board_total_rods = 2 * 2 * board_rods_per_dir
            # Φ14 钢筋理论重量 1.21kg/m
            board_rein_weight = board_total_rods * board_dia * 1.21
            mh.board_rein_weight = board_rein_weight
            mh.total_rein_weight = board_rein_weight  # 砌筑井只有底板钢筋

        # 15. 检查井抹灰面积 (井内壁抹灰, Circular/Rectangular)
        if mh.method == "砌筑井":
            # 圆形井内壁抹灰面积 = π × 内径 × 井深
            # 内径 = 1000mm = 1.0m
            mh.plaster_area = math.pi * 1.0 * mh.total_depth
        elif mh.method in ("现浇+预制井", "现浇+砌筑井"):
            # 方形井内壁抹灰面积 = 4 × 内径 × 井深
            # 内径 = 1000mm = 1.0m
            mh.plaster_area = 4 * 1.0 * mh.total_depth
        else:
            mh.plaster_area = 0.0

        # 17. 材料用量换算 (混凝土/砂浆 → 水泥+沙)
        # C30混凝土: 水泥300kg/m³, 沙700kg/m³
        # M10砂浆: 水泥200kg/m³, 沙1500kg/m³
        mh.concrete_cement = mh.cast_concrete_vol * 300.0 + mh.cushion_vol * 300.0
        mh.concrete_sand = mh.cast_concrete_vol * 700.0 + mh.cushion_vol * 700.0
        mh.mortar_cement = mh.masonry_vol * 200.0 + mh.plaster_vol * 200.0
        mh.mortar_sand = mh.masonry_vol * 1500.0 + mh.plaster_vol * 1500.0

        # 18. 检查井爬梯数 (每45cm高度一个爬梯, 从井底到完成面)
        #    爬梯数量 = ceil(井深 / 0.45)
        mh.ladder_count = max(1, int(math.ceil(mh.total_depth / 0.45)))

        return mh


# ==================================================================
#  GUI
# ==================================================================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1560x950")
        self.root.minsize(1280, 800)

        self.pipes = []
        self.manholes = []
        self.calc = Calculator()
        # 检查井编辑标志: True 表示正在修改已有井 (允许覆盖同号井)
        self._mh_editing = False
        # 管段编辑标志: True 表示正在修改已有管段 (双击表格行进入)
        self._pipe_editing = False
        self._pipe_edit_idx = -1          # 正在编辑的管段在 self.pipes 中的下标
        self._pipe_recalc_timer = None    # 实时重算防抖计时器
        # 概算相关
        self.quote_city = Const.DEFAULT_QUOTE_CITY
        self.quote_prices = Const.QUOTE_PRICES_WZS

        self._build_ui()

    # ---------------------------------------------------------------
    #  界面搭建
    # ---------------------------------------------------------------
    def _build_ui(self):
        # ===== 顶部工具栏 =====
        bar = ttk.Frame(self.root)
        bar.pack(fill=tk.X, padx=8, pady=(8, 0))
        ttk.Button(bar, text="添加管段", command=self.add_pipe).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="删除选中管段", command=self.delete_selected).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出原始管段数据", command=self.export_raw_pipes).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出原始检查井数据", command=self.export_raw_manholes).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="概算造价", command=self.show_quote_dialog).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出概算表", command=self.export_quote).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="清空全部", command=self.clear_all).pack(side=tk.LEFT, padx=3)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(bar, text="导出工程量汇总表", command=self.export_summary).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出计算书", command=self.export_calculation).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出检查井明细", command=self.export_manhole).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="导出材料采购清单", command=self.export_material).pack(side=tk.LEFT, padx=3)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(bar, text="保存项目", command=self.save_project).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="打开项目", command=self.load_project).pack(side=tk.LEFT, padx=3)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(bar, text="批量导入管段", command=self.import_pipes_excel).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="批量导入检查井", command=self.import_manholes_excel).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="操作指南", command=self.show_help).pack(side=tk.LEFT, padx=3)

        # ===== 录入区 =====
        top = ttk.Frame(self.root)
        top.pack(fill=tk.X, padx=8, pady=6)

        self._build_pipe_input(top)
        self._build_manhole_input(top)

        # ===== 表格区 (Notebook 分页) =====
        nb = ttk.Notebook(self.root)
        nb.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        # --- 管段页 ---
        f_pipe = ttk.Frame(nb)
        nb.add(f_pipe, text="  管段工程量  ")

        pipe_cols = ("管段编号", "起点检查井", "终点检查井", "管径(mm)", "管长(m)",
                     "地貌标高(m)", "埋深(m)", "开挖深度(m)", "沟槽底宽(m)",
                     "土质类别", "边坡系数",
                     "挖方体积(m³)", "管段占据体积(m³)", "管材消耗量(m³)",
                     "包封体积(m³)", "垫层体积(m³)",
                     "回填体积(m³)", "管节数")
        self.tree_pipe = ttk.Treeview(f_pipe, columns=pipe_cols, show="headings")
        for c in pipe_cols:
            self.tree_pipe.heading(c, text=c)
            self.tree_pipe.column(c, width=86, anchor=tk.CENTER)
        vsb = ttk.Scrollbar(f_pipe, orient=tk.VERTICAL, command=self.tree_pipe.yview)
        hsb = ttk.Scrollbar(f_pipe, orient=tk.HORIZONTAL, command=self.tree_pipe.xview)
        self.tree_pipe.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree_pipe.grid(row=0, column=0, sticky="nsew")
        self.tree_pipe.bind("<Double-1>", self._on_pipe_row_dblclick)
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        f_pipe.rowconfigure(0, weight=1)
        f_pipe.columnconfigure(0, weight=1)

        # --- 检查井页 ---
        f_mh = ttk.Frame(nb)
        nb.add(f_mh, text="  检查井工程量  ")

        mh_cols = ("检查井编号", "做法", "完成面标高(m)", "管内底标高(m)",
                   "开挖底标高(m)", "地貌标高(m,自动)", "井深(m)",
                   "现浇段高(m)", "砌筑段高(m)", "预制圆筒节数",
                   "现浇混凝土(m³)", "底板(m³)",
                   "井壁钢筋(kg)", "底板钢筋(kg)", "钢筋总计(kg)",
                   "预制井(m³)", "砌体(m³)", "抹灰(m³)", "抹灰面积(m²)",
                   "垫层(m³)", "砖数(块)",
                   "井体占据(m³)", "基坑深度(m)", "基坑挖方(m³)", "基坑回填(m³)",
                   "爬梯(个)",
                   "混凝土水泥(kg)", "混凝土沙(kg)", "砂浆水泥(kg)", "砂浆沙(kg)")
        self.tree_mh = ttk.Treeview(f_mh, columns=mh_cols, show="headings")
        for c in mh_cols:
            self.tree_mh.heading(c, text=c)
            self.tree_mh.column(c, width=92, anchor=tk.CENTER)
        vsb2 = ttk.Scrollbar(f_mh, orient=tk.VERTICAL, command=self.tree_mh.yview)
        hsb2 = ttk.Scrollbar(f_mh, orient=tk.HORIZONTAL, command=self.tree_mh.xview)
        self.tree_mh.configure(yscrollcommand=vsb2.set, xscrollcommand=hsb2.set)
        self.tree_mh.grid(row=0, column=0, sticky="nsew")
        vsb2.grid(row=0, column=1, sticky="ns")
        hsb2.grid(row=1, column=0, sticky="ew")
        f_mh.rowconfigure(0, weight=1)
        f_mh.columnconfigure(0, weight=1)

        # --- 合计汇总页 ---
        f_sum = ttk.Frame(nb)
        nb.add(f_sum, text="  合计汇总  ")
        self.tree_sum = ttk.Treeview(f_sum, columns=("项目", "工程量", "单位", "计算说明"),
                                     show="headings")
        for c in ("项目", "工程量", "单位", "计算说明"):
            self.tree_sum.heading(c, text=c)
        self.tree_sum.column("项目", width=240)
        self.tree_sum.column("工程量", width=140, anchor=tk.E)
        self.tree_sum.column("单位", width=70, anchor=tk.CENTER)
        self.tree_sum.column("计算说明", width=560)
        self.tree_sum.pack(fill=tk.BOTH, expand=True)

        self.refresh_summary()

    # ---------------------------------------------------------------
    #  管段录入面板
    # ---------------------------------------------------------------
    def _build_pipe_input(self, parent):
        f = ttk.LabelFrame(parent, text="① 管段信息录入", padding=8)
        f.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        def lab(r, c, t):
            ttk.Label(f, text=t).grid(row=r, column=c, sticky=tk.W, padx=(2, 4), pady=2)

        lab(0, 0, "管段编号:")
        self.e_pipe_id = tk.Entry(f, width=12, bd=2, relief=tk.SOLID)
        self.e_pipe_id.grid(row=0, column=1, pady=2)

        lab(0, 2, "起始检查井:")
        self.c_start_mh = ttk.Combobox(f, values=["(无)"], width=13,
                                      state="readonly")
        self.c_start_mh.current(0)
        self.c_start_mh.grid(row=0, column=3, pady=2)
        self.c_start_mh.bind("<<ComboboxSelected>>", self._on_start_mh_selected)

        lab(0, 4, "终点检查井:")
        self.c_end_mh = ttk.Combobox(f, values=["(无)"], width=13,
                                    state="readonly")
        self.c_end_mh.current(0)
        self.c_end_mh.grid(row=0, column=5, pady=2)
        self.c_end_mh.bind("<<ComboboxSelected>>", self._on_end_mh_selected)

        lab(1, 0, "管径(mm):")
        self.c_diam = ttk.Combobox(f, values=[300, 400, 600, 800, 1000], width=8,
                                   state="readonly")
        self.c_diam.current(0)
        self.c_diam.grid(row=1, column=1, pady=2)
        self.c_diam.bind("<<ComboboxSelected>>", self._on_pipe_field_changed)

        lab(1, 2, "管长(m):")
        self.e_length = tk.Entry(f, width=12, bd=2, relief=tk.SOLID)
        self.e_length.grid(row=1, column=3, pady=2)
        self.e_length.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(1, 4, "地貌标高(m):")
        self.e_ground = tk.Entry(f, width=12, bd=2, relief=tk.SOLID)
        self.e_ground.insert(0, "20.00")
        self.e_ground.grid(row=1, column=5, pady=2)
        self.e_ground.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(2, 0, "起始管内底标高(m):")
        self.e_start_inv = tk.Entry(f, width=12, bd=2, relief=tk.SOLID)
        self.e_start_inv.grid(row=2, column=1, pady=2)
        self.e_start_inv.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(2, 2, "终点管内底标高(m):")
        self.e_end_inv = tk.Entry(f, width=12, bd=2, relief=tk.SOLID)
        self.e_end_inv.grid(row=2, column=3, pady=2)
        self.e_end_inv.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(2, 4, "管材:")
        self.c_material = ttk.Combobox(f, values=["承插式水泥管"], width=11,
                                       state="readonly")
        self.c_material.current(0)
        self.c_material.grid(row=2, column=5, pady=2)

        lab(3, 0, "沟槽底宽(mm):")
        self.e_trench = ttk.Entry(f, width=7)
        self.e_trench.insert(0, "1660")
        self.e_trench.grid(row=3, column=1, pady=2)
        self.e_trench.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(3, 2, "垫层厚度(cm):")
        self.e_cushion = ttk.Entry(f, width=7)
        self.e_cushion.insert(0, "10")
        self.e_cushion.grid(row=3, column=3, pady=2)
        self.e_cushion.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(3, 4, "包封厚度(cm):")
        self.e_env_th = ttk.Entry(f, width=7)
        self.e_env_th.insert(0, "10")
        self.e_env_th.grid(row=3, column=5, pady=2)
        self.e_env_th.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(4, 0, "包封材质:")
        self.c_env_mat = ttk.Combobox(f, values=Const.ENVELOPE_MATS, width=8,
                                     state="readonly")
        self.c_env_mat.current(0)
        self.c_env_mat.grid(row=4, column=1, pady=2)
        self.c_env_mat.bind("<<ComboboxSelected>>", self._on_pipe_field_changed)

        lab(4, 2, "包封角度(°):")
        self.e_env_ang = ttk.Entry(f, width=7)
        self.e_env_ang.insert(0, "270")
        self.e_env_ang.grid(row=4, column=3, pady=2)
        self.e_env_ang.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(4, 4, "管节长度(mm):")
        self.e_unit_len = ttk.Entry(f, width=7)
        self.e_unit_len.insert(0, str(Const.PIPE_UNIT_LENGTH))
        self.e_unit_len.grid(row=4, column=5, pady=2)
        self.e_unit_len.bind("<KeyRelease>", self._on_pipe_field_changed)

        lab(5, 0, "土质类别:")
        self.c_soil = ttk.Combobox(f, values=list(Const.SLOPE_SOIL_PRESETS.keys()),
                                  width=13, state="readonly")
        self.c_soil.current(0)
        self.c_soil.grid(row=5, column=1, pady=2)
        self.c_soil.bind("<<ComboboxSelected>>", self._on_pipe_field_changed)

        ttk.Label(f, text="说明: 先在右侧添加检查井, 此处下拉框可选取起始/终点井;\n"
                          "下拉框选井后自动带出该井的管内底标高, 可手工修改。\n"
                          "包封: 管道四周及顶部满浇 (浇筑高度=管外径+包封厚, 宽度=沟槽底宽);\n"
                          "     包封角度为保留字段, 当前口径不参与计算。\n"
                          "放坡: 深度≤1.2m 不放坡, 1、2类土(普通土) K=0.50; 井位地貌自动取管段地貌。",
                  foreground="#555555").grid(row=6, column=0, columnspan=6,
                                             sticky=tk.W, pady=(6, 0))

    # ---------------------------------------------------------------
    #  检查井录入面板
    # ---------------------------------------------------------------
    def _build_manhole_input(self, parent):
        f = ttk.LabelFrame(parent, text="② 检查井信息录入", padding=8)
        f.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0))

        # 手动录入区: 井号 / 完成面标高 / 开挖底标高 / 做法
        # 用 tk.Entry 而非 ttk.Entry: ttk 不支持 bg 参数, 无法做错误高亮
        hdr = ("检查井编号", "完成面标高(m)", "开挖底标高(m)", "做法")
        for i, t in enumerate(hdr):
            ttk.Label(f, text=t).grid(row=0, column=i, padx=4, pady=2,
                                      sticky=tk.W)
        self.e_mh_id = tk.Entry(f, width=13, bd=2, relief=tk.SOLID)
        self.e_mh_id.grid(row=1, column=0, padx=4, pady=2)
        self.e_mh_finish = tk.Entry(f, width=13, bd=2, relief=tk.SOLID)
        self.e_mh_finish.grid(row=1, column=1, padx=4, pady=2)
        self.e_mh_finish.bind("<KeyRelease>", self._on_mh_field_changed)
        self.e_mh_eb = tk.Entry(f, width=13, bd=2, relief=tk.SOLID)
        self.e_mh_eb.grid(row=1, column=2, padx=4, pady=2)
        self.e_mh_eb.bind("<KeyRelease>", self._on_mh_field_changed)
        # 每座井可独立选择做法
        self.c_mh_method = ttk.Combobox(f, values=list(Const.MH_TYPES),
                                         width=14, state="readonly")
        self.c_mh_method.current(0)
        self.c_mh_method.grid(row=1, column=3, padx=4, pady=2)
        self.c_mh_method.bind("<<ComboboxSelected>>", self._on_mh_field_changed)

        ttk.Button(f, text="添加检查井", command=self.add_manhole).grid(
            row=1, column=4, padx=6, pady=2)

        # 已录入检查井列表 (可删除/查看)
        ttk.Label(f, text="已录入检查井:").grid(row=2, column=0, sticky=tk.W,
                                                  pady=(8, 2))
        lst = ttk.Frame(f)
        lst.grid(row=3, column=0, columnspan=5, sticky=tk.NSEW)
        self.tree_mh_input = ttk.Treeview(
            lst, columns=("井号", "完成面标高(m)", "开挖底标高(m)", "做法"),
            show="headings", height=5)
        for c, w in (("井号", 110), ("完成面标高(m)", 110),
                     ("开挖底标高(m)", 110), ("做法", 130)):
            self.tree_mh_input.heading(c, text=c)
            self.tree_mh_input.column(c, width=w, anchor=tk.CENTER)
        sb = ttk.Scrollbar(lst, orient=tk.VERTICAL,
                            command=self.tree_mh_input.yview)
        self.tree_mh_input.configure(yscrollcommand=sb.set)
        self.tree_mh_input.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_mh_input.bind("<Double-1>", self._edit_manhole_from_tree)

        ttk.Button(f, text="删除选中检查井",
                   command=self.delete_manhole).grid(row=4, column=0, padx=4,
                                                     pady=4, sticky=tk.W)

        ttk.Label(f, text="做法说明:").grid(row=5, column=0, sticky=tk.W, pady=(8, 0))
        ttk.Label(
            f,
            text="现浇+预制井: 底部现浇方井 内1000×1000(外1400×1400)固定高2000(壁200/底200);\n"
                 "            上部预制圆筒(内1000壁200外1400)每节1000按需接驳,\n"
                 "            顶上盖预制盖板Φ1400, 放Φ600筒(高600), 再盖铸铁井盖\n"
                 "现浇+砌筑井: 底部现浇同左, 上部砌筑 Φ1000收口至Φ600\n"
                 "砌筑井:       全深砌筑 Φ1000收口至Φ600, 内外面抹灰20厚\n"
                 "注: 井深=完成面-开挖底标高+200(底板厚); 铸铁井盖顶面=完成面;\n"
                 "    井位地貌标高自动取所属管段的地貌标高(同井多段取平均);\n"
                 "    开挖/回填顶面均为自然地貌标高; 井内空间不回填",
            foreground="#333333", justify=tk.LEFT
        ).grid(row=6, column=0, columnspan=5, sticky=tk.W, pady=2)

    # ---------------------------------------------------------------
    #  数据校验
    # ---------------------------------------------------------------
    def _validate_pipe_input(self):
        """校验管段输入数据，错误时标红"""
        errors = []
        try:
            pipe_id = self.e_pipe_id.get().strip()
            if not pipe_id:
                errors.append("管段编号不能为空")
            
            length = float(self.e_length.get())
            if length <= 0:
                errors.append("管长必须大于0")
            
            ground_elev = float(self.e_ground.get())
            start_invert = float(self.e_start_inv.get())
            if ground_elev <= start_invert:
                errors.append("地貌标高必须高于管内底标高")
            
            if not errors:
                self.e_pipe_id.config(bg=SYS_BG)
                self.e_length.config(bg=SYS_BG)
                self.e_ground.config(bg=SYS_BG)
                self.e_start_inv.config(bg=SYS_BG)
                return True
        except ValueError:
            errors.append("请输入有效数字")

        if errors:
            self.e_pipe_id.config(bg=ERR_BG)
            self.e_length.config(bg=ERR_BG)
            self.e_ground.config(bg=ERR_BG)
            self.e_start_inv.config(bg=ERR_BG)
            messagebox.showwarning("输入错误", "\n".join(errors))
            return False
        return True

    def _validate_mh_input(self):
        """校验检查井输入数据，错误时标红"""
        errors = []
        try:
            mh_id = self.e_mh_id.get().strip()
            if not mh_id:
                errors.append("检查井编号不能为空")
            else:
                existing = self._find_mh(mh_id)
                # 已存在时: 若是"双击载入修改"则允许覆盖, 否则提示重复
                if existing and not self._mh_editing:
                    errors.append(f"检查井 {mh_id} 已存在, "
                                  "如需修改请在列表中双击该井")

            finish_elev = float(self.e_mh_finish.get())
            eb = float(self.e_mh_eb.get())
            if finish_elev <= eb:
                errors.append("完成面标高必须高于开挖底标高")

            if not errors:
                self.e_mh_id.config(bg=SYS_BG)
                self.e_mh_finish.config(bg=SYS_BG)
                self.e_mh_eb.config(bg=SYS_BG)
                return True
        except ValueError:
            errors.append("请输入有效数字")

        if errors:
            self.e_mh_id.config(bg=ERR_BG)
            self.e_mh_finish.config(bg=ERR_BG)
            self.e_mh_eb.config(bg=ERR_BG)
            messagebox.showwarning("输入错误", "\n".join(errors))
            return False
        return True

    # ---------------------------------------------------------------
    #  检查井增删改
    # ---------------------------------------------------------------
    def add_manhole(self):
        """添加/修改检查井 (手动输入: 井号 / 完成面标高 / 开挖底标高 / 做法)"""
        if not self._validate_mh_input():
            return
        try:
            mh_id = self.e_mh_id.get().strip()
            existing = self._find_mh(mh_id)
            if existing is not None:
                # 修改模式: 覆盖原记录
                existing.completion_elev = float(self.e_mh_finish.get())
                existing.excavation_bottom_elev = float(self.e_mh_eb.get())
                existing.method = self.c_mh_method.get()
                self.calc.calc_manhole(existing)
                self._recalc_manholes()
                self._refresh_mh_input_tree()
                self._refresh_tables()
                self._clear_mh_form()
                messagebox.showinfo("完成", f"检查井 {mh_id} 已更新")
                return

            mh = Manhole()
            mh.mh_id = mh_id
            mh.completion_elev = float(self.e_mh_finish.get())
            mh.excavation_bottom_elev = float(self.e_mh_eb.get())
            # 每座井独立选择做法
            mh.method = self.c_mh_method.get()
            # 管内底标高由关联管段带入; 井深 = 完成面 - 开挖底 + 200
            self.manholes.append(mh)
            self._refresh_mh_input_tree()
            self._refresh_mh_dropdowns()
            self._refresh_tables()
            self._clear_mh_form()
            messagebox.showinfo("完成",
                                f"检查井 {mh.mh_id} 已添加\n"
                                f"做法: {mh.method}\n"
                                f"可在管段录入时下拉框选择本井。")
        except Exception as e:
            messagebox.showerror("录入错误", str(e))

    def delete_manhole(self):
        """删除选中的检查井"""
        sel = self.tree_mh_input.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在列表中选择要删除的检查井")
            return
        mh_id = self.tree_mh_input.item(sel[0], "values")[0]
        mh = self._find_mh(mh_id)
        if mh:
            # 若有管段引用该井, 提示
            used = [p.pipe_id for p in self.pipes
                    if p.start_mh_id == mh_id or p.end_mh_id == mh_id]
            if used:
                if not messagebox.askyesno(
                        "确认删除",
                        f"检查井 {mh_id} 被以下管段引用:\n"
                        f"{', '.join(used)}\n\n删除后这些管段的井关联将失效, 继续?"):
                    return
                for p in self.pipes:
                    if p.start_mh_id == mh_id:
                        p.start_mh_id = ""
                    if p.end_mh_id == mh_id:
                        p.end_mh_id = ""
            self.manholes.remove(mh)
            self._refresh_mh_input_tree()
            self._refresh_tables()
            self._refresh_mh_dropdowns()

    def _edit_manhole_from_tree(self, event):
        """双击已录入检查井 -> 回填到输入框进行修改"""
        sel = self.tree_mh_input.selection()
        if not sel:
            return
        vals = self.tree_mh_input.item(sel[0], "values")
        mh_id = vals[0]
        mh = self._find_mh(mh_id)
        if not mh:
            return
        self.e_mh_id.delete(0, tk.END)
        self.e_mh_id.insert(0, mh.mh_id)
        self.e_mh_finish.delete(0, tk.END)
        self.e_mh_finish.insert(0, f"{mh.completion_elev:.3f}")
        self.e_mh_eb.delete(0, tk.END)
        eb = mh.excavation_bottom_elev
        self.e_mh_eb.insert(0, f"{eb:.3f}" if eb else "")
        # 回填做法
        if mh.method in list(self.c_mh_method["values"]):
            self.c_mh_method.set(mh.method)
        # 进入编辑模式: 允许再次提交同号井 (覆盖更新)
        self._mh_editing = True
        self.e_mh_id.config(bg=EDIT_BG)
        messagebox.showinfo("修改检查井",
                            f"已载入检查井 {mh_id} (做法: {mh.method})。\n"
                            "修改完成面标高/开挖底标高/做法后, 工程量将实时自动重算。\n"
                            "点击'添加检查井'保存修改。")

    def _refresh_mh_input_tree(self):
        for item in self.tree_mh_input.get_children():
            self.tree_mh_input.delete(item)
        for mh in self.manholes:
            eb = mh.excavation_bottom_elev
            self.tree_mh_input.insert("", tk.END, values=(
                mh.mh_id, f"{mh.completion_elev:.2f}",
                f"{eb:.2f}" if eb else "—", mh.method))

    def _refresh_mh_dropdowns(self):
        """刷新管段面板的起始/终点检查井下拉框"""
        ids = [mh.mh_id for mh in self.manholes]
        for cb in (self.c_start_mh, self.c_end_mh):
            cur = cb.get()
            cb["values"] = ["(无)"] + ids
            if cur in ids:
                cb.set(cur)
            else:
                cb.set("(无)")

    # ---------------------------------------------------------------
    #  管段实时联动计算
    # ---------------------------------------------------------------
    def _on_pipe_row_dblclick(self, event):
        """双击管段表格行 -> 进入编辑模式, 输入框载入该管段数据"""
        sel = self.tree_pipe.selection()
        if not sel:
            return
        item = sel[0]
        ids = self.tree_pipe.get_children()
        if item not in ids:
            return
        idx = ids.index(item)
        if idx >= len(self.pipes):
            return
        pipe = self.pipes[idx]
        self._pipe_editing = True
        self._pipe_edit_idx = idx

        # 把该管段的数据填回输入框
        self.e_pipe_id.delete(0, tk.END)
        self.e_pipe_id.insert(0, pipe.pipe_id)
        self.c_start_mh.set(pipe.start_mh_id if pipe.start_mh_id else "(无)")
        self.c_end_mh.set(pipe.end_mh_id if pipe.end_mh_id else "(无)")
        self.c_diam.set(str(pipe.diameter))
        self.e_length.delete(0, tk.END)
        self.e_length.insert(0, f"{pipe.length:g}")
        self.e_ground.delete(0, tk.END)
        self.e_ground.insert(0, f"{pipe.ground_elev:g}")
        self.e_start_inv.delete(0, tk.END)
        self.e_start_inv.insert(0, f"{pipe.start_invert:g}")
        self.e_end_inv.delete(0, tk.END)
        self.e_end_inv.insert(0, f"{pipe.end_invert:g}")
        self.e_trench.delete(0, tk.END)
        self.e_trench.insert(0, f"{pipe.trench_width * 1000:.0f}")
        self.e_cushion.delete(0, tk.END)
        self.e_cushion.insert(0, f"{pipe.cushion_thickness * 100:g}")
        self.e_env_th.delete(0, tk.END)
        self.e_env_th.insert(0, f"{pipe.envelope_thickness * 100:g}")
        self.c_env_mat.set(pipe.envelope_material)
        self.e_env_ang.delete(0, tk.END)
        self.e_env_ang.insert(0, f"{pipe.envelope_angle:g}")
        self.e_unit_len.delete(0, tk.END)
        self.e_unit_len.insert(0, str(pipe.unit_length))
        self.c_soil.set(pipe.soil_type)

        # 标题提示当前处于编辑模式
        self.e_pipe_id.configure(bg=EDIT_BG)
        messagebox.showinfo("编辑模式",
                            f"已载入管段「{pipe.pipe_id}」到录入框。\n"
                            "直接修改左侧任意输入项, 工程量将实时自动重算。\n"
                            "点击「添加管段」保存修改, 或双击其他行切换。")

    def _on_pipe_field_changed(self, event=None):
        """管段录入框内容变化 -> 防抖后实时重算当前编辑的管段"""
        if not self._pipe_editing or self._pipe_edit_idx < 0:
            return
        if self._pipe_edit_idx >= len(self.pipes):
            return
        # 防抖: 停止输入 400ms 后才重算, 避免逐字符频繁重算
        if self._pipe_recalc_timer is not None:
            try:
                self.root.after_cancel(self._pipe_recalc_timer)
            except Exception:
                pass
        self._pipe_recalc_timer = self.root.after(400, self._recalc_editing_pipe)

    def _recalc_editing_pipe(self):
        """把录入框当前值写回被编辑的管段并重算"""
        self._pipe_recalc_timer = None
        if not self._pipe_editing or self._pipe_edit_idx >= len(self.pipes):
            return
        pipe = self.pipes[self._pipe_edit_idx]

        def _num(widget, default):
            txt = widget.get().strip()
            if not txt:
                return default
            # 明显是"输入中途"的半成品(如 "3." / "-" / "1e") -> 本轮不重算
            if txt.endswith(".") or txt in ("-", "+", "e", "-e", "+e"):
                return None
            try:
                return float(txt)
            except ValueError:
                return None

        # 逐字段读取, 任一非法则放弃本次重算(保留上次有效结果)
        vals = {
            "length": _num(self.e_length, pipe.length),
            "ground_elev": _num(self.e_ground, pipe.ground_elev),
            "start_invert": _num(self.e_start_inv, pipe.start_invert),
            "end_invert": _num(self.e_end_inv, pipe.end_invert),
            "trench": _num(self.e_trench, pipe.trench_width * 1000),
            "cushion": _num(self.e_cushion, pipe.cushion_thickness * 100),
            "env_th": _num(self.e_env_th, pipe.envelope_thickness * 100),
            "env_ang": _num(self.e_env_ang, pipe.envelope_angle),
        }
        if any(v is None for v in vals.values()):
            return   # 输入中途(如 "2." 或 "-") 暂不重算

        try:
            # 先在临时副本上试算, 成功后才写回原管段
            # 避免非法输入把脏数据写进对象
            trial = copy.copy(pipe)
            trial.length = vals["length"]
            trial.ground_elev = vals["ground_elev"]
            trial.start_invert = vals["start_invert"]
            trial.end_invert = vals["end_invert"]
            trial.trench_width = vals["trench"] / 1000.0
            trial.cushion_thickness = vals["cushion"] / 100.0
            trial.envelope_thickness = vals["env_th"] / 100.0
            trial.envelope_angle = vals["env_ang"]
            trial.envelope_material = self.c_env_mat.get()
            trial.soil_type = self.c_soil.get()
            try:
                trial.diameter = int(self.c_diam.get())
            except ValueError:
                return
            try:
                trial.unit_length = int(self.e_unit_len.get())
            except ValueError:
                return
            if trial.length <= 0:
                return

            # 井选择变化也要同步
            smh = self.c_start_mh.get().strip()
            emh = self.c_end_mh.get().strip()
            trial.start_mh_id = "" if smh == "(无)" else smh
            trial.end_mh_id = "" if emh == "(无)" else emh

            # 试算 (抛异常则不写回)
            self.calc.calc_pipe(trial, trial.trench_width)
        except ValidationError as e:
            # 输入不合法(如埋深为负) -> 提示但不破坏已有结果
            messagebox.showwarning("输入不合法", str(e))
            return
        except Exception:
            return

        # 试算成功 -> 正式写回
        pipe.length = trial.length
        pipe.ground_elev = trial.ground_elev
        pipe.start_invert = trial.start_invert
        pipe.end_invert = trial.end_invert
        pipe.trench_width = trial.trench_width
        pipe.cushion_thickness = trial.cushion_thickness
        pipe.envelope_thickness = trial.envelope_thickness
        pipe.envelope_angle = trial.envelope_angle
        pipe.envelope_material = trial.envelope_material
        pipe.soil_type = trial.soil_type
        pipe.diameter = trial.diameter
        pipe.unit_length = trial.unit_length
        pipe.start_mh_id = trial.start_mh_id
        pipe.end_mh_id = trial.end_mh_id
        pipe.avg_invert = trial.avg_invert
        pipe.bury_depth = trial.bury_depth
        pipe.excavation_depth = trial.excavation_depth
        pipe.slope_k = trial.slope_k
        pipe.slope_desc = trial.slope_desc
        pipe.excavation_vol = trial.excavation_vol
        pipe.pipe_occupy_vol = trial.pipe_occupy_vol
        pipe.pipe_material_vol = trial.pipe_material_vol
        pipe.envelope_vol = trial.envelope_vol
        pipe.cushion_vol = trial.cushion_vol
        pipe.backfill_vol = trial.backfill_vol
        pipe.pipe_count = trial.pipe_count
        pipe.joint_count = trial.joint_count

        # 重算关联的检查井(地貌标高/管内底可能变化)
        self.calc.assign_manhole_ground(self.pipes, self.manholes)
        self._refresh_tables()

    # ---------------------------------------------------------------
    #  检查井实时联动计算
    # ---------------------------------------------------------------
    def _on_mh_field_changed(self, event=None):
        """检查井录入框内容变化 -> 防抖后实时重算当前编辑的检查井"""
        if not self._mh_editing:
            return
        if self._pipe_recalc_timer is not None:
            try:
                self.root.after_cancel(self._pipe_recalc_timer)
            except Exception:
                pass
        self._pipe_recalc_timer = self.root.after(400, self._recalc_editing_mh)

    def _recalc_editing_mh(self):
        """把录入框当前值写回被编辑的检查井并重算"""
        self._pipe_recalc_timer = None
        if not self._mh_editing:
            return
        mh_id = self.e_mh_id.get().strip()
        mh = self._find_mh(mh_id)
        if mh is None:
            return

        def _num(widget, default):
            txt = widget.get().strip()
            if not txt:
                return default
            if txt.endswith(".") or txt in ("-", "+", "e", "-e", "+e"):
                return None
            try:
                return float(txt)
            except ValueError:
                return None

        finish = _num(self.e_mh_finish, mh.completion_elev)
        eb = _num(self.e_mh_eb, mh.excavation_bottom_elev)
        if finish is None or eb is None:
            return

        # 试算: 复制一份, 成功才写回
        trial = copy.copy(mh)
        trial.completion_elev = finish
        trial.excavation_bottom_elev = eb
        trial.method = self.c_mh_method.get()
        try:
            self.calc.calc_manhole(trial)
        except ValidationError as e:
            messagebox.showwarning("输入不合法", str(e))
            return
        except Exception:
            return

        # 写回
        mh.completion_elev = trial.completion_elev
        mh.excavation_bottom_elev = trial.excavation_bottom_elev
        mh.method = trial.method
        mh.total_depth = trial.total_depth
        mh.cast_height = trial.cast_height
        mh.masonry_height = trial.masonry_height
        mh.precast_ring_count = trial.precast_ring_count
        mh.cast_concrete_vol = trial.cast_concrete_vol
        mh.cast_bottom_vol = trial.cast_bottom_vol
        mh.wall_rein_weight = trial.wall_rein_weight
        mh.board_rein_weight = trial.board_rein_weight
        mh.total_rein_weight = trial.total_rein_weight
        mh.precast_vol = trial.precast_vol
        mh.masonry_vol = trial.masonry_vol
        mh.plaster_vol = trial.plaster_vol
        mh.cushion_vol = trial.cushion_vol
        mh.brick_count = trial.brick_count
        mh.occupy_vol = trial.occupy_vol
        mh.pit_depth = trial.pit_depth
        mh.pit_area = trial.pit_area
        mh.excavation_vol = trial.excavation_vol
        mh.backfill_vol = trial.backfill_vol
        mh.ladder_count = trial.ladder_count
        mh.plaster_area = trial.plaster_area
        mh.concrete_cement = trial.concrete_cement
        mh.concrete_sand = trial.concrete_sand
        mh.mortar_cement = trial.mortar_cement
        mh.mortar_sand = trial.mortar_sand

        self._refresh_tables()
        self._refresh_mh_input_tree()

    def _on_start_mh_selected(self, event=None):
        """选择起始检查井后, 自动带出该井管内底标高"""
        self._fill_invert_from_mh(self.c_start_mh, self.e_start_inv)
        self._on_pipe_field_changed(event)

    def _on_end_mh_selected(self, event=None):
        """选择终点检查井后, 自动带出该井管内底标高"""
        self._fill_invert_from_mh(self.c_end_mh, self.e_end_inv)
        self._on_pipe_field_changed(event)

    def _fill_invert_from_mh(self, cb, entry):
        """把选中井已知的管内底标高填入对应输入框"""
        mh_id = cb.get()
        if not mh_id or mh_id == "(无)":
            return
        mh = self._find_mh(mh_id)
        if not mh:
            return
        # 井的管内底来自已录入的管段关联; 未关联时留空由用户手填
        inv = getattr(mh, "pipe_invert_elev", None)
        if inv:
            entry.delete(0, tk.END)
            entry.insert(0, f"{inv:.3f}")

    # ---------------------------------------------------------------
    #  数据采集
    # ---------------------------------------------------------------
    def _collect_manholes(self):
        """按当前下拉框选择查找已录入的检查井, 返回 (mh_start, mh_end)"""
        s_id = self.c_start_mh.get()
        e_id = self.c_end_mh.get()
        mh_s = None
        mh_e = None
        if s_id and s_id != "(无)":
            mh_s = self._find_mh(s_id)
            if mh_s is None:
                raise ValueError(f"起始检查井 {s_id} 不存在, 请先添加")
        if e_id and e_id != "(无)":
            mh_e = self._find_mh(e_id)
            if mh_e is None:
                raise ValueError(f"终点检查井 {e_id} 不存在, 请先添加")
        return mh_s, mh_e

    def add_pipe(self):
        # 先校验输入
        if not self._validate_pipe_input():
            return
        try:
            pipe = PipeSection()
            pipe.pipe_id = self.e_pipe_id.get().strip()
            if not pipe.pipe_id:
                raise ValueError("请填写管段编号")

            pipe.start_mh_id = self.c_start_mh.get().strip()
            pipe.end_mh_id = self.c_end_mh.get().strip()
            if pipe.start_mh_id == "(无)":
                pipe.start_mh_id = ""
            if pipe.end_mh_id == "(无)":
                pipe.end_mh_id = ""

            pipe.diameter = int(self.c_diam.get())
            pipe.length = float(self.e_length.get())
            if pipe.length <= 0:
                raise ValueError("管长必须大于0")
            pipe.ground_elev = float(self.e_ground.get())

            pipe.cushion_thickness = float(self.e_cushion.get()) / 100.0
            pipe.envelope_thickness = float(self.e_env_th.get()) / 100.0
            pipe.envelope_material = self.c_env_mat.get()
            pipe.envelope_angle = float(self.e_env_ang.get())
            # 单节长度存到管段自身, 不污染全局常量
            pipe.unit_length = int(self.e_unit_len.get())
            # 土质类别 (决定放坡系数)
            pipe.soil_type = self.c_soil.get()

            # 沟槽底宽 (mm)
            trench_width_mm = float(self.e_trench.get())
            if trench_width_mm <= 0:
                raise ValueError("沟槽底宽必须大于0")
            pipe.trench_width = trench_width_mm / 1000.0  # 转为米

            mh_s, mh_e = self._collect_manholes()
            if mh_s is None and mh_e is None:
                raise ValueError("请至少选择一个起始或终点检查井")

            # 起始管内底: 优先手工输入, 否则取所选井已有的管内底
            inv_s = self.e_start_inv.get().strip()
            if inv_s:
                pipe.start_invert = float(inv_s)
            elif mh_s is not None and mh_s.pipe_invert_elev:
                pipe.start_invert = mh_s.pipe_invert_elev
            else:
                raise ValueError("请填写起始管内底标高")

            # 终点管内底: 优先手工输入, 否则取所选井已有的管内底
            inv_e = self.e_end_inv.get().strip()
            if inv_e:
                pipe.end_invert = float(inv_e)
            elif mh_e is not None and mh_e.pipe_invert_elev:
                pipe.end_invert = mh_e.pipe_invert_elev
            else:
                raise ValueError(
                    "请填写终点管内底标高 (选中终点井后, "
                    "若该井尚无管内底则需手工输入)")

            # 计算管段
            self.calc.calc_pipe(pipe, pipe.trench_width)

            # 编辑模式: 覆盖原管段而非新增
            if self._pipe_editing and 0 <= self._pipe_edit_idx < len(self.pipes):
                old = self.pipes[self._pipe_edit_idx]
                pipe.pipe_id = pipe.pipe_id or old.pipe_id
                self.pipes[self._pipe_edit_idx] = pipe
                self._pipe_editing = False
                self._pipe_edit_idx = -1
                self.e_pipe_id.configure(bg=SYS_BG)
            else:
                self.pipes.append(pipe)

            # 把管段内底回写到所选检查井 (井的管内底由关联管段确定)
            for mh in (mh_s, mh_e):
                if mh is None:
                    continue
                if mh is mh_s:
                    mh.pipe_invert_elev = pipe.start_invert
                else:
                    mh.pipe_invert_elev = pipe.end_invert
                # 井的开挖底留空时默认取管内底
                if not mh.excavation_bottom_elev:
                    mh.excavation_bottom_elev = pipe.start_invert if mh is mh_s else pipe.end_invert
                self.calc.calc_manhole(mh)

            # 井位地貌统一由管段推算 (同井多段引用取平均), 并重算受影响的井
            self._recalc_manholes()

            self._refresh_tables()
            self._refresh_mh_input_tree()
            self._clear_pipe_form()
            msg = f"管段 {pipe.pipe_id} 已计算\n挖方 {pipe.excavation_vol:.2f} m³\n回填 {pipe.backfill_vol:.2f} m³"
            if Calculator.WARNINGS:
                msg += "\n\n⚠ 警告:\n" + "\n".join(Calculator.WARNINGS)
                Calculator.WARNINGS.clear()
            messagebox.showinfo("完成", msg)
        except Exception as e:
            messagebox.showerror("录入错误", str(e))

    def _find_mh(self, mh_id):
        for mh in self.manholes:
            if mh.mh_id == mh_id:
                return mh
        return None

    def _recalc_manholes(self):
        """由管段推算井位地貌标高, 并重算全部检查井"""
        self.calc.assign_manhole_ground(self.pipes, self.manholes)

    def _clear_pipe_form(self):
        for e in (self.e_pipe_id, self.e_length, self.e_start_inv, self.e_end_inv):
            e.delete(0, tk.END)
        self.e_pipe_id.configure(bg=SYS_BG)
        self.c_start_mh.set("(无)")
        self.c_end_mh.set("(无)")
        self.e_ground.delete(0, tk.END)
        self.e_ground.insert(0, "20.00")
        # 退出管段编辑模式
        self._pipe_editing = False
        self._pipe_edit_idx = -1
        if self._pipe_recalc_timer is not None:
            try:
                self.root.after_cancel(self._pipe_recalc_timer)
            except Exception:
                pass
            self._pipe_recalc_timer = None

    def _clear_mh_form(self):
        for e in (self.e_mh_id, self.e_mh_finish, self.e_mh_eb):
            e.delete(0, tk.END)
            e.config(bg=SYS_BG)
        self.c_mh_method.current(0)
        # 退出编辑模式
        self._mh_editing = False

    # ---------------------------------------------------------------
    #  表格刷新
    # ---------------------------------------------------------------
    def _refresh_tables(self):
        for item in self.tree_pipe.get_children():
            self.tree_pipe.delete(item)
        for p in self.pipes:
            self.tree_pipe.insert("", tk.END, values=(
                p.pipe_id,
                p.start_mh_id if p.start_mh_id else "—",
                p.end_mh_id, p.diameter, round(p.length, 2),
                round(p.ground_elev, 2), round(p.bury_depth, 2),
                round(p.excavation_depth, 2), round(p.trench_width, 2),
                p.soil_type,
                f"{p.slope_k:.2f}({p.slope_desc})",
                round(p.excavation_vol, 2), round(p.pipe_occupy_vol, 2),
                round(p.pipe_material_vol, 2),
                round(p.envelope_vol, 2), round(p.cushion_vol, 2),
                round(p.backfill_vol, 2), p.pipe_count,
            ))

        for item in self.tree_mh.get_children():
            self.tree_mh.delete(item)
        for m in self.manholes:
            self.tree_mh.insert("", tk.END, values=(
                m.mh_id, m.method, round(m.completion_elev, 2),
                round(m.pipe_invert_elev, 2),
                round(m.excavation_bottom_elev, 2),
                round(m.ground_elev, 2) if m.ground_elev > 0 else "—",
                round(m.total_depth, 2),
                round(m.cast_height, 2), round(m.masonry_height, 2), m.precast_ring_count,
                round(m.cast_concrete_vol, 2), round(m.cast_bottom_vol, 2),
                round(m.wall_rein_weight, 2) if hasattr(m, 'wall_rein_weight') else "—",
                round(m.board_rein_weight, 2) if hasattr(m, 'board_rein_weight') else "—",
                round(m.total_rein_weight, 2) if hasattr(m, 'total_rein_weight') else "—",
                round(m.precast_vol, 2), round(m.masonry_vol, 2),
                round(m.plaster_vol, 2), round(m.plaster_area, 2),
                round(m.cushion_vol, 2), m.brick_count,
                round(m.occupy_vol, 2), round(m.pit_depth, 2),
                round(m.excavation_vol, 2), round(m.backfill_vol, 2),
                m.ladder_count,
                round(m.concrete_cement, 1), round(m.concrete_sand, 1),
                round(m.mortar_cement, 1), round(m.mortar_sand, 1),
            ))

        self.refresh_summary()

    def refresh_summary(self):
        for item in self.tree_sum.get_children():
            self.tree_sum.delete(item)

        s = sum(p.excavation_vol for p in self.pipes)
        occ_v = sum(p.pipe_occupy_vol for p in self.pipes)
        mat_v = sum(p.pipe_material_vol for p in self.pipes)
        env_v = sum(p.envelope_vol for p in self.pipes)
        cush_v = sum(p.cushion_vol for p in self.pipes)
        back_v = sum(p.backfill_vol for p in self.pipes)
        total_len = sum(p.length for p in self.pipes)

        rows = [
            ("沟槽开挖土石方(管道)", s, "m³",
             "Σ 管段长×(沟槽底宽+边坡系数×开挖深度)×开挖深度 "
             "(放坡按土质: ≤1.2m不放坡, 1、2类土K=0.50)"),
            ("管段安装后占据体积", occ_v, "m³",
             "Σ π×管外半径²×管长  (内腔空置不回填, 按整圆扣减)"),
            ("管材消耗量(采购)", mat_v, "m³",
             "Σ π×(管外半径²-管内半径²)×管长  (管壁实体)"),
            ("包封(混凝土/砂石料)", env_v, "m³", "Σ 角度/360×管外径×包封厚×管长  (仅顶部包封, 侧边原槽浇筑)"),
            ("垫层", cush_v, "m³", "Σ 管段长×沟槽底宽×垫层厚"),
            ("管道回填土方", back_v, "m³", "开挖方 - 管段占据 - 包封 - 垫层"),
            ("管道总长", total_len, "m", "Σ 各管段长度"),
            ("管节总数", sum(p.pipe_count for p in self.pipes), "节", f"单节长 {Const.PIPE_UNIT_LENGTH}mm"),
            ("检查井基坑开挖土石方", sum(m.excavation_vol for m in self.manholes), "m³",
             "Σ 坑底面积×基坑深度 (顶面=自然地貌标高, 竖直开挖, 含350工作面)"),
            ("检查井回填土方", sum(m.backfill_vol for m in self.manholes), "m³",
             "基坑挖方 - 井体占据 - 井底垫层 (井内不回填)"),
            ("现浇混凝土(检查井)", sum(m.cast_concrete_vol for m in self.manholes), "m³",
             "Σ 4×1.4×0.2×现浇段高 (方井外廓1.4m见方)"),
            ("检查井底板", sum(m.cast_bottom_vol for m in self.manholes), "m³",
             "Σ 1.4×1.4×0.2"),
            ("预制井(成品)", sum(m.precast_vol for m in self.manholes), "m³",
             "预制圆筒Φ1400(每节1.0m)+盖板Φ1400×0.2+上段Φ1000×0.6+铸铁井盖"),
            ("砌体(检查井)", sum(m.masonry_vol for m in self.manholes), "m³", "Σ 圆台体 πh/3×(R²+Rr+r²)"),
            ("井内外抹灰", sum(m.plaster_vol for m in self.manholes), "m³", "Σ 内表面斜面展开面积×0.02"),
            ("砖砌体用砖", sum(m.brick_count for m in self.manholes), "块", "层数×每层砖数"),
            ("开挖土石方总计(管道+井)",
             s + sum(m.excavation_vol for m in self.manholes), "m³", "管道沟槽 + 检查井基坑"),
            ("回填土方总计", back_v + sum(m.backfill_vol for m in self.manholes), "m³",
             "管道回填 + 检查井回填"),
        ]
        for r in rows:
            v = round(r[1], 2) if isinstance(r[1], float) else r[1]
            self.tree_sum.insert("", tk.END, values=(r[0], v, r[2], r[3]))

    # ---------------------------------------------------------------
    #  删除 / 清空
    # ---------------------------------------------------------------
    def delete_selected(self):
        sel = self.tree_pipe.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在管段工程量表中选中要删除的行")
            return
        for item in sel:
            idx = self.tree_pipe.index(item)
            if 0 <= idx < len(self.pipes):
                self.pipes.pop(idx)
                # 正在编辑的管段被删除 -> 退出编辑模式
                if self._pipe_editing and self._pipe_edit_idx == idx:
                    self._pipe_editing = False
                    self._pipe_edit_idx = -1
                    self._clear_pipe_form()
                elif self._pipe_editing and self._pipe_edit_idx > idx:
                    self._pipe_edit_idx -= 1
        # 删除管段后, 井位地貌标高可能变化, 需重算检查井
        self._recalc_manholes()
        self._refresh_tables()
        self._refresh_mh_input_tree()

    def clear_all(self):
        if not messagebox.askyesno("确认", "确定清空全部管段与检查井数据?"):
            return
        self.pipes.clear()
        self.manholes.clear()
        self._clear_pipe_form()
        self._clear_mh_form()
        self._refresh_mh_input_tree()
        self._refresh_mh_dropdowns()
        self._refresh_tables()

    def calc_quote(self):
        """计算概算造价, 返回结构化结果字典"""
        prices = self.quote_prices
        helper = prices["material_helper"]

        # ===== 管段费用 (人工+机械+接口辅材) =====
        pipe_cost = 0
        pipe_detail = []
        for p in self.pipes:
            dia = p.diameter
            if dia in prices["pipe_install"]:
                c = p.length * prices["pipe_install"][dia]
                pipe_cost += c
                pipe_detail.append((p.pipe_id, dia, p.length, c))

        # ===== 检查井费用 (人工+机械) =====
        manhole_cost = 0
        mh_detail = []
        for m in self.manholes:
            method = m.method
            c = prices["manhole"].get(method, 0)
            manhole_cost += c
            mh_detail.append((m.mh_id, method, c))

        # ===== 辅材分项 =====
        cost_brick = 0
        cost_cement = 0
        cost_sand = 0
        cost_plaster = 0
        cost_ladder = 0

        for m in self.manholes:
            cost_brick += m.brick_count * helper["砖"]
            cost_cement += m.masonry_vol * 200.0 * helper["水泥"]
            cost_sand += m.masonry_vol * 1500.0 * helper["沙"]
            cost_plaster += m.plaster_area * (helper["抹灰水泥"] + helper["抹灰沙"])
            cost_ladder += m.ladder_count * helper["爬梯"]

        helper_cost = (cost_brick + cost_cement + cost_sand +
                       cost_plaster + cost_ladder)

        # ===== 土方费用 =====
        exc_vol = sum(p.excavation_vol for p in self.pipes)
        back_vol = sum(p.backfill_vol for p in self.pipes)
        earthwork_cost = exc_vol * prices["earthwork"]["挖方_普通土"] + \
                         back_vol * prices["earthwork"]["回填_原土"]

        labor_total = pipe_cost + manhole_cost + earthwork_cost
        total = labor_total + helper_cost

        return {
            "city": self.quote_city,
            "pipe_cost": pipe_cost, "pipe_detail": pipe_detail,
            "pipe_length": sum(p.length for p in self.pipes),
            "manhole_cost": manhole_cost, "mh_detail": mh_detail,
            "earthwork_cost": earthwork_cost,
            "exc_vol": exc_vol, "back_vol": back_vol,
            "helper": {
                "brick": cost_brick, "brick_qty": sum(m.brick_count for m in self.manholes),
                "cement": cost_cement, "cement_qty": sum(m.masonry_vol for m in self.manholes) * 200,
                "sand": cost_sand, "sand_qty": sum(m.masonry_vol for m in self.manholes) * 1500,
                "plaster": cost_plaster, "plaster_qty": sum(m.plaster_area for m in self.manholes),
                "ladder": cost_ladder, "ladder_qty": sum(m.ladder_count for m in self.manholes),
            },
            "helper_cost": helper_cost,
            "labor_total": labor_total,
            "total": total,
            "prices": prices,
        }

    def show_quote_dialog(self):
        """显示概算造价对话框 - 人工+机械+辅材, 不含主材"""
        if not self.pipes and not self.manholes:
            messagebox.showwarning("提示", "请先录入管段和检查井数据")
            return

        try:
            q = self.calc_quote()
        except Exception as e:
            messagebox.showerror("概算错误", f"计算概算造价时发生错误:\n\n{e}")
            return

        h = q["helper"]
        result = f"""【{q['city']}雨污水管网概算造价】
{'='*46}
【一、人工+机械费】 {(q['labor_total']):>12,.0f} 元

  管段安装费   {q['pipe_length']:>8.1f} 米 → {q['pipe_cost']:>10,.0f} 元
  检查井安装费 {len(self.manholes):>8} 座 → {q['manhole_cost']:>10,.0f} 元
  土方工程费                        → {q['earthwork_cost']:>10,.0f} 元
    (挖方 {q['exc_vol']:.1f} m³ + 回填 {q['back_vol']:.1f} m³)

【二、辅材费】(不含主材)             {q['helper_cost']:>12,.0f} 元

  砖 (砌筑井)   {h['brick_qty']:>8} 块 → {h['brick']:>10,.0f} 元
  砌筑砂浆水泥   {h['cement_qty']:>8.1f} kg → {h['cement']:>10,.0f} 元
  砌筑砂浆沙     {h['sand_qty']:>8.1f} kg → {h['sand']:>10,.0f} 元
  抹灰材料       {h['plaster_qty']:>8.1f} m² → {h['plaster']:>10,.0f} 元
  爬梯预制件     {h['ladder_qty']:>8} 个 → {h['ladder']:>10,.0f} 元

{'='*46}
【概算总价（不含主材）】              {q['total']:>12,.0f} 元
{'='*46}

主材（甲方提供，不计费）:
  承插水泥管 · 预制井筒 · 铸铁盖板 · 水泥盖板 · 钢筋 · 混凝土

辅材（计入费用）:
  砖 · 沙 · 水泥 · 爬梯预制件 · 管接口砂浆

注: 单价为{ q['city'] }参考概算价，实际需结合现场地质、水深、
    道路恢复、夜间施工等条件调整。
"""
        messagebox.showinfo("概算造价", result)

    def export_quote(self):
        """导出概算造价表 (Excel)"""
        if not self.pipes and not self.manholes:
            messagebox.showwarning("提示", "请先录入管段和检查井数据")
            return

        try:
            q = self.calc_quote()
        except Exception as e:
            messagebox.showerror("导出错误", f"计算概算造价时发生错误:\n\n{e}")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="概算造价表.xlsx",
            filetypes=[("Excel文件", "*.xlsx")])
        if not file_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "概算造价"

            bold = Font(bold=True, size=12)
            hdr_font = Font(bold=True)
            hdr_fill = PatternFill("solid", fgColor="D9E1F2")
            thin = Side(style="thin", color="AAAAAA")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            def put(row, col, val, font=None, fill=None, fmt=None, align="center"):
                c = ws.cell(row=row, column=col, value=val)
                if font:
                    c.font = font
                if fill:
                    c.fill = fill
                if fmt:
                    c.number_format = fmt
                c.border = border
                c.alignment = Alignment(horizontal=align, vertical="center")
                return c

            r = 1
            put(r, 1, f"{q['city']}雨污水管网工程概算造价表", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            put(r, 1, "编制范围: 主材（承插水泥管、预制井筒、铸铁盖板、水泥盖板、钢筋、混凝土）由甲方提供，不计入本概算")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 2

            # 一、人工+机械费
            put(r, 1, "一、人工+机械费", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            for i, t in enumerate(["序号", "项目名称", "工程量", "单位", "单价(元)", "合价(元)"]):
                put(r, i + 1, t, hdr_font, hdr_fill)
            r += 1
            items = [
                ("管段安装费", q["pipe_length"], "m", q["pipe_cost"]),
                ("检查井安装费", len(self.manholes), "座", q["manhole_cost"]),
                ("土方工程费", q["exc_vol"] + q["back_vol"], "m³", q["earthwork_cost"]),
            ]
            for i, (name, qty, unit, amt) in enumerate(items):
                put(r, 1, i + 1)
                put(r, 2, name, align="left")
                put(r, 3, round(qty, 2))
                put(r, 4, unit)
                put(r, 5, "-", align="center")
                put(r, 6, round(amt, 2), fmt="#,##0.00")
                r += 1
            put(r, 2, "小计", hdr_font, hdr_fill, align="left")
            put(r, 1, "", hdr_fill)
            put(r, 3, "", hdr_fill)
            put(r, 4, "", hdr_fill)
            put(r, 5, "", hdr_fill)
            put(r, 6, round(q["labor_total"], 2), hdr_font, hdr_fill, fmt="#,##0.00")
            r += 2

            # 二、辅材费
            put(r, 1, "二、辅材费（不含主材）", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            for i, t in enumerate(["序号", "材料名称", "工程量", "单位", "单价(元)", "合价(元)"]):
                put(r, i + 1, t, hdr_font, hdr_fill)
            r += 1
            h = q["helper"]
            hp = q["prices"]["material_helper"]
            mats = [
                ("砖 (MU10 200×100×50)", h["brick_qty"], "块", hp["砖"], h["brick"]),
                ("砌筑砂浆水泥", h["cement_qty"], "kg", hp["水泥"], h["cement"]),
                ("砌筑砂浆沙", h["sand_qty"], "kg", hp["沙"], h["sand"]),
                ("抹灰材料 (水泥+沙)", h["plaster_qty"], "m²",
                 hp["抹灰水泥"] + hp["抹灰沙"], h["plaster"]),
                ("爬梯预制件 (铸铁)", h["ladder_qty"], "个", hp["爬梯"], h["ladder"]),
            ]
            for i, (name, qty, unit, price, amt) in enumerate(mats):
                put(r, 1, i + 1)
                put(r, 2, name, align="left")
                put(r, 3, round(qty, 2))
                put(r, 4, unit)
                put(r, 5, round(price, 4), fmt="#,##0.0000")
                put(r, 6, round(amt, 2), fmt="#,##0.00")
                r += 1
            put(r, 2, "小计", hdr_font, hdr_fill, align="left")
            for cc in (1, 3, 4, 5):
                put(r, cc, "", hdr_fill)
            put(r, 6, round(q["helper_cost"], 2), hdr_font, hdr_fill, fmt="#,##0.00")
            r += 2

            # 汇总
            put(r, 1, "三、概算总价", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            put(r, 2, "人工+机械费", align="left")
            put(r, 6, round(q["labor_total"], 2), fmt="#,##0.00")
            r += 1
            put(r, 2, "辅材费", align="left")
            put(r, 6, round(q["helper_cost"], 2), fmt="#,##0.00")
            r += 1
            put(r, 2, "概算总价（不含主材）", hdr_font, hdr_fill, align="left")
            for cc in (1, 3, 4, 5):
                put(r, cc, "", hdr_fill)
            put(r, 6, round(q["total"], 2), Font(bold=True, size=12), hdr_fill, fmt="#,##0.00")
            r += 2

            # 明细表
            put(r, 1, "四、管段安装明细", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            for i, t in enumerate(["管段编号", "管径(mm)", "长度(m)", "单价(元/m)", "合价(元)", ""]):
                put(r, i + 1, t, hdr_font, hdr_fill)
            r += 1
            for pid, dia, ln, amt in q["pipe_detail"]:
                put(r, 1, pid)
                put(r, 2, dia)
                put(r, 3, round(ln, 2))
                put(r, 4, q["prices"]["pipe_install"][dia], fmt="#,##0.00")
                put(r, 5, round(amt, 2), fmt="#,##0.00")
                r += 1
            r += 1

            put(r, 1, "五、检查井安装明细", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            for i, t in enumerate(["检查井编号", "做法", "单价(元/座)", "合价(元)", "", ""]):
                put(r, i + 1, t, hdr_font, hdr_fill)
            r += 1
            for mid, mth, amt in q["mh_detail"]:
                put(r, 1, mid)
                put(r, 2, mth, align="left")
                put(r, 3, q["prices"]["manhole"].get(mth, 0), fmt="#,##0.00")
                put(r, 4, round(amt, 2), fmt="#,##0.00")
                r += 1
            r += 1

            put(r, 1, "六、单价取值说明", bold)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            r += 1
            notes = [
                "主材（甲方提供，不计入概算）：承插水泥管、预制井筒、铸铁盖板、水泥盖板、钢筋、混凝土",
                "辅材（计入概算）：砖、沙、水泥、爬梯预制件、管接口砂浆",
                "管段安装单价（元/米）：" + "、".join(
                    f"DN{k}={v}" for k, v in sorted(q["prices"]["pipe_install"].items())),
                "检查井单价（元/座）：" + "、".join(
                    f"{k}={v}" for k, v in q["prices"]["manhole"].items()),
                "土方单价（元/m³）：挖方(普通土)=18、回填(原土)=12、外运(≤10km)=35",
                "辅材单价：水泥 0.52 元/kg、沙 0.13 元/kg、砖 0.45 元/块、爬梯 25 元/个",
                "抹灰材料 37 元/m²（水泥12+沙25）",
                "注：以上为参考概算价，实际需结合现场地质、水深、道路恢复、夜间施工等条件调整。",
            ]
            for n in notes:
                put(r, 1, n, align="left")
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
                r += 1

            ws.column_dimensions["A"].width = 18
            ws.column_dimensions["B"].width = 34
            ws.column_dimensions["C"].width = 14
            ws.column_dimensions["D"].width = 10
            ws.column_dimensions["E"].width = 14
            ws.column_dimensions["F"].width = 16

            wb.save(file_path)
            messagebox.showinfo("导出成功",
                                f"概算造价表已导出:\n{file_path}\n\n"
                                f"概算总价（不含主材）: {q['total']:,.0f} 元")
        except Exception as e:
            messagebox.showerror("导出失败", f"导出概算表时发生错误:\n\n{e}")

    # ---------------------------------------------------------------
    #  项目存取
    # ---------------------------------------------------------------
    def save_project(self):
        """保存项目到JSON文件（含版本信息）"""
        path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("项目文件", "*.json")],
            title="保存项目")
        if not path:
            return
        data = {
            "version": "1.1",
            "save_time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "quote_city": self.quote_city,
            "quote_prices": self.quote_prices,
            "pipes": [],
            "manholes": []
        }
        # 保存管段原始数据（只保存输入字段，不保存计算结果）
        for p in self.pipes:
            data["pipes"].append({
                "pipe_id": p.pipe_id,
                "start_mh_id": p.start_mh_id or "",
                "end_mh_id": p.end_mh_id or "",
                "diameter": p.diameter,
                "length": p.length,
                "ground_elev": p.ground_elev,
                "start_invert": p.start_invert,
                "end_invert": p.end_invert,
                "soil_type": p.soil_type,
                "cushion_thickness": p.cushion_thickness * 100,
                "envelope_thickness": p.envelope_thickness * 100,
                "envelope_angle": p.envelope_angle,
                "unit_length": p.unit_length,
                "trench_width_mm": round(p.trench_width * 1000, 1)
            })
        # 保存检查井原始数据
        for m in self.manholes:
            data["manholes"].append({
                "mh_id": m.mh_id,
                "method": m.method,
                "finish_elev": m.completion_elev,
                "invert_elev": m.pipe_invert_elev,
                "excavation_bottom_elev": m.excavation_bottom_elev
            })
        try:
            with open(path, "w", encoding="utf-8") as fp:
                json.dump(data, fp, ensure_ascii=False, indent=2)
            messagebox.showinfo("成功", f"项目已保存:\n{path}")
        except Exception as e:
            messagebox.showerror("保存失败", str(e))

    def load_project(self):
        """从JSON文件加载项目（带版本验证）"""
        path = filedialog.askopenfilename(
            filetypes=[("项目文件", "*.json")], title="打开项目")
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            # 版本检查 (1.0/1.1 均兼容)
            ver = data.get("version", "1.0")
            if ver not in ("1.0", "1.1"):
                messagebox.showwarning("警告", f"项目版本 {ver} 可能不兼容")
            # 恢复概算单价 (兼容旧项目: 无则用默认值)
            if data.get("quote_city"):
                self.quote_city = data["quote_city"]
            saved_prices = data.get("quote_prices")
            if saved_prices:
                # 合并保存的单价, 保证新增键有默认值
                merged = copy.deepcopy(Const.QUOTE_PRICES_WZS)
                for grp, vals in saved_prices.items():
                    if grp == "pipe_install":
                        # JSON 会把 int key 变成 str key, 需转回 int
                        merged[grp] = {int(k): v for k, v in vals.items()}
                    elif isinstance(vals, dict):
                        merged[grp].update(vals)
                    else:
                        merged[grp] = vals
                self.quote_prices = merged
            self.pipes.clear()
            self.manholes.clear()
            self.tree_pipe.delete(*self.tree_pipe.get_children())
            self.tree_mh.delete(*self.tree_mh.get_children())
            # 恢复管段
            for pd in data.get("pipes", []):
                pipe = PipeSection()
                pipe.pipe_id = pd["pipe_id"]
                pipe.start_mh_id = pd.get("start_mh_id", "")
                pipe.end_mh_id = pd.get("end_mh_id", "")
                pipe.diameter = pd["diameter"]
                pipe.length = pd["length"]
                pipe.ground_elev = pd["ground_elev"]
                # 管内底标高: 旧项目缺失时从关联井反查, 都取不到则回退为 0
                pipe.start_invert = pd.get("start_invert", None)
                pipe.end_invert = pd.get("end_invert", None)
                pipe.soil_type = pd["soil_type"]
                pipe.cushion_thickness = pd["cushion_thickness"] / 100.0
                pipe.envelope_thickness = pd["envelope_thickness"] / 100.0
                pipe.envelope_angle = pd["envelope_angle"]
                pipe.unit_length = pd["unit_length"]
                # 沟槽底宽(mm): 兼容旧项目(无此字段时用默认1660)
                pipe.trench_width = pd.get("trench_width_mm", 1660) / 1000.0
                self.pipes.append(pipe)
            # 恢复检查井
            for md in data.get("manholes", []):
                mh = Manhole()
                mh.mh_id = md["mh_id"]
                mh.method = md["method"]
                mh.completion_elev = md["finish_elev"]
                mh.pipe_invert_elev = md["invert_elev"]
                mh.excavation_bottom_elev = md.get("excavation_bottom_elev")
                self.manholes.append(mh)

            # 兼容旧项目: 缺少管内底标高时, 从关联检查井反查
            mh_map = {m.mh_id: m for m in self.manholes}
            for pipe in self.pipes:
                if pipe.start_invert is None:
                    m = mh_map.get(pipe.start_mh_id)
                    pipe.start_invert = (m.pipe_invert_elev if m else 0.0) or 0.0
                if pipe.end_invert is None:
                    m = mh_map.get(pipe.end_mh_id)
                    pipe.end_invert = (m.pipe_invert_elev if m else 0.0) or 0.0

            # 重新计算所有管段和检查井
            for pipe in self.pipes:
                # 用该管段自己保存的沟槽底宽重算
                self.calc.calc_pipe(pipe, pipe.trench_width)
            for mh in self.manholes:
                self.calc.calc_manhole(mh)

            # 刷新表格和汇总
            self._refresh_tables()
            self._refresh_mh_input_tree()
            self._refresh_mh_dropdowns()
            messagebox.showinfo("成功", f"已载入 {len(self.pipes)} 个管段, "
                                        f"{len(self.manholes)} 座检查井\n"
                                        f"保存时间: {data.get('save_time', '未知')}")
        except Exception as e:
            messagebox.showerror("载入失败", str(e))

    # ---------------------------------------------------------------
    #  导出功能
    # ---------------------------------------------------------------
    def export_raw_pipes(self):
        """导出原始管段录入数据（不含计算结果）"""
        if not self.pipes:
            messagebox.showwarning("提示", "暂无管段数据")
            return
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")],
            title="导出原始管段数据")
        if not file_path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "原始管段数据"
        # 表头：管段编号,起点井,终点井,管径,管长,地貌标高,土质类别,
        #       垫层厚,包封厚,包封角度,包封材质,管节长,沟槽底宽
        ws.append(["管段编号", "起点检查井", "终点检查井", "管径(mm)", "管长(m)",
                   "地貌标高(m)", "土质类别", "垫层厚度(cm)", "包封厚度(cm)",
                   "包封角度(度)", "包封材质", "管节长度(mm)", "沟槽底宽(mm)"])
        for p in self.pipes:
            ws.append([
                p.pipe_id, p.start_mh_id or "", p.end_mh_id or "",
                p.diameter, p.length, p.ground_elev, p.soil_type,
                p.cushion_thickness * 100, p.envelope_thickness * 100,
                p.envelope_angle, p.envelope_material, p.unit_length,
                round(p.trench_width * 1000, 1)
            ])
        wb.save(file_path)
        messagebox.showinfo("完成", f"原始管段数据已导出至:\n{file_path}")

    def export_raw_manholes(self):
        """导出原始检查井录入数据（不含计算结果）"""
        if not self.manholes:
            messagebox.showwarning("提示", "暂无检查井数据")
            return
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")],
            title="导出原始检查井数据")
        if not file_path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "原始检查井数据"
        # 表头：检查井编号,完成面标高,管内底标高,开挖底标高,做法
        ws.append(["检查井编号", "完成面标高(m)", "管内底标高(m)", "开挖底标高(m)", "做法"])
        for mh in self.manholes:
            ws.append([
                mh.mh_id, mh.completion_elev, mh.pipe_invert_elev,
                mh.excavation_bottom_elev or "", mh.method
            ])
        wb.save(file_path)
        messagebox.showinfo("完成", f"原始检查井数据已导出至:\n{file_path}")

    def import_pipes_excel(self):
        """批量导入管段数据（Excel）

        用 openpyxl 直接读表(不用 pandas, 避免打包体积膨胀且 pandas 已被排除)
        """
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel文件", "*.xlsx")],
            title="选择管段数据文件")
        if not file_path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(file_path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                messagebox.showwarning("提示", "文件为空")
                return
            headers = [str(h).strip() if h is not None else ""
                       for h in rows[0]]

            def get(row, name, default=None):
                if name not in headers:
                    return default
                idx = headers.index(name)
                return row[idx] if idx < len(row) else default

            count = 0
            errs = []
            for idx, row in enumerate(rows[1:], start=2):
                if row is None or all(v is None for v in row):
                    continue
                try:
                    pipe = PipeSection()
                    pipe.pipe_id = str(get(row, "管段编号", "") or "").strip()
                    pipe.start_mh_id = str(get(row, "起点检查井", "") or "").strip()
                    pipe.end_mh_id = str(get(row, "终点检查井", "") or "").strip()
                    pipe.diameter = int(_to_float(get(row, "管径(mm)"), 300))
                    pipe.length = _to_float(get(row, "管长(m)"), 50.0)
                    pipe.ground_elev = _to_float(get(row, "地貌标高(m)"), 20.0)
                    pipe.soil_type = str(get(row, "土质类别", Const.DEFAULT_SOIL))
                    pipe.cushion_thickness = _to_float(get(row, "垫层厚度(cm)"), 10.0) / 100.0
                    pipe.envelope_thickness = _to_float(get(row, "包封厚度(cm)"), 10.0) / 100.0
                    pipe.envelope_angle = _to_float(get(row, "包封角度(度)"), 270.0)
                    pipe.envelope_material = str(get(row, "包封材质", "混凝土"))
                    pipe.unit_length = int(_to_float(get(row, "管节长度(mm)"), 2000))
                    # 沟槽底宽(mm): 缺省用默认 1660
                    tw = _to_float(get(row, "沟槽底宽(mm)", None),
                                   Const.TRENCH_WIDTH_DEFAULT * 1000)
                    if tw <= 0:
                        tw = Const.TRENCH_WIDTH_DEFAULT * 1000
                    pipe.trench_width = tw / 1000.0
                    # 管内底标高(可选): 未填则从关联井取
                    pipe.start_invert = _to_float(get(row, "起始管内底标高(m)", None))
                    pipe.end_invert = _to_float(get(row, "终点管内底标高(m)", None))
                    if not pipe.start_invert:
                        m = self._find_mh(pipe.start_mh_id)
                        pipe.start_invert = m.pipe_invert_elev if m else 0.0
                    if not pipe.end_invert:
                        m = self._find_mh(pipe.end_mh_id)
                        pipe.end_invert = m.pipe_invert_elev if m else 0.0

                    self.calc.calc_pipe(pipe, pipe.trench_width)
                    self.pipes.append(pipe)
                    count += 1
                except ValidationError as e:
                    errs.append(f"第{idx}行: {str(e).splitlines()[0]}")
                except Exception as e:
                    errs.append(f"第{idx}行: {e}")
            # 重算检查井(地貌标高由管段推算)
            self._recalc_manholes()
            self._refresh_tables()
            self._refresh_mh_dropdowns()
            self._refresh_mh_input_tree()
            msg = f"已导入 {count} 条管段数据"
            if errs:
                msg += f"\n\n跳过 {len(errs)} 行:\n" + "\n".join(errs[:10])
                messagebox.showwarning("导入完成(部分失败)", msg)
            else:
                messagebox.showinfo("导入成功", msg)
        except Exception as e:
            messagebox.showerror("导入失败", f"请检查文件格式:\n{str(e)}")

    def import_manholes_excel(self):
        """批量导入检查井数据（Excel）—— 用 openpyxl 直接读表"""
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel文件", "*.xlsx")],
            title="选择检查井数据文件")
        if not file_path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(file_path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                messagebox.showwarning("提示", "文件为空")
                return
            headers = [str(h).strip() if h is not None else ""
                       for h in rows[0]]

            def get(row, name, default=None):
                if name not in headers:
                    return default
                idx = headers.index(name)
                return row[idx] if idx < len(row) else default

            count = 0
            errs = []
            for idx, row in enumerate(rows[1:], start=2):
                if row is None or all(v is None for v in row):
                    continue
                try:
                    mh = Manhole()
                    mh.mh_id = str(get(row, "检查井编号", "") or "").strip()
                    method = str(get(row, "做法", "现浇+预制井") or "现浇+预制井")
                    mh.method = method if method in Const.MH_TYPES else "现浇+预制井"
                    mh.completion_elev = _to_float(get(row, "完成面标高(m)"), 20.0)
                    mh.pipe_invert_elev = _to_float(get(row, "管内底标高(m)"), 18.0)
                    mh.excavation_bottom_elev = _to_float(
                        get(row, "开挖底标高(m)"), mh.pipe_invert_elev)
                    self.calc.calc_manhole(mh)
                    self.manholes.append(mh)
                    count += 1
                except ValidationError as e:
                    errs.append(f"第{idx}行: {str(e).splitlines()[0]}")
                except Exception as e:
                    errs.append(f"第{idx}行: {e}")
            self._recalc_manholes()
            self._refresh_tables()
            self._refresh_mh_input_tree()
            self._refresh_mh_dropdowns()
            msg = f"已导入 {count} 座检查井数据"
            if errs:
                msg += f"\n\n跳过 {len(errs)} 行:\n" + "\n".join(errs[:10])
                messagebox.showwarning("导入完成(部分失败)", msg)
            else:
                messagebox.showinfo("导入成功", msg)
        except Exception as e:
            messagebox.showerror("导入失败", f"请检查文件格式:\n{str(e)}")

    def show_help(self):
        """显示操作指南"""
        help_text = """
市政雨污水管网工程量计算软件 - 操作指南

【管段录入】
1. 填写管段编号、选择起点/终点检查井
2. 选择管径、输入管长
3. 填写起始/终点管内底标高（地貌标高自动推导）
4. 选择土质类别（决定放坡系数）
5. 设置沟槽底宽（默认1660mm）、垫层厚度、包封厚度/材质/角度
6. 点击"添加管段"

【检查井录入】
1. 填写检查井编号
2. 输入完成面标高、开挖底标高
3. 选择做法（现浇+预制井/现浇+砌筑井/砌筑井）
4. 点击"添加检查井"

【实时修改（推荐）】
- 双击"管段工程量"表格行 → 修改左侧任意输入项 → 停止输入0.4秒后
  工程量自动重算 → 点"添加管段"保存（覆盖原记录）
- 双击右侧"已录入检查井"列表行 → 修改标高/做法 → 自动重算
  → 点"添加检查井"保存

【导出功能】
- 导出原始管段/检查井数据：录入的原始输入值（可再导入修改）
- 导出工程量汇总表 / 检查井明细表：所有计算结果 + 计算口径说明
- 导出材料采购清单：含水泥/沙/砖/钢筋/爬梯等材料明细
- 导出计算书：详细计算公式与参数

【概算造价】
- 点"概算造价"按钮：弹窗显示概算总价
- 费用构成：
  一、人工+机械费（管段安装 + 检查井安装 + 土方工程）
  二、辅材费（砖、砌筑砂浆水泥/沙、抹灰材料、爬梯预制件）
  ※ 主材（承插水泥管、预制井筒、盖板、钢筋、混凝土）由甲方提供，不计费
- 点"导出概算表"：导出 Excel 概算造价表（含管段/检查井明细与单价说明）
- 内置五指山市参考单价，修改单价请编辑主程序 class Const.QUOTE_PRICES_WZS
- 单价随项目一同保存/恢复

【批量导入】
- 支持从Excel批量导入管段和检查井数据
- Excel表头需与"导出原始数据"的列名一致
- 导入后自动完成计算，非法行会被跳过并提示

【注意事项】
- 地貌标高无需填写，自动从所属管段推导
- 开挖深度 ≤1.2m 时不放坡（1、2类土）
- 沟槽底宽默认 1660mm（管道两侧各外扩350作业面），可手动修改
- 包封为管道四周及顶部满浇，浇筑高度=管外径+包封厚，宽度=沟槽底宽
- 检查井开挖基坑按井外廓两侧各外扩350mm
        """
        tk.messagebox.showinfo("操作指南", help_text)
    def _save_path(self, title):
        return filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel工作簿", "*.xlsx")],
            title=title)

    @staticmethod
    def _style_header(ws, row=1):
        fill = PatternFill("solid", fgColor="4472C4")
        font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        thin = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for cell in ws[row]:
            if cell.value is None:
                continue
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border = border

    def export_summary(self):
        if not self.pipes:
            messagebox.showinfo("提示", "暂无数据")
            return
        path = self._save_path("导出工程量汇总表")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "管段工程量汇总"
        ws.append(["管段编号", "起点检查井", "终点检查井", "管径(mm)", "管长(m)",
                   "地貌标高(m)", "管内底标高(m)", "埋深(m)", "开挖深度(m)",
                   "沟槽底宽(m)", "土质类别", "边坡系数", "边坡适用", "挖方体积(m³)",
                   "管段占据体积(m³)", "管材消耗量(m³)",
                   "包封材质", "包封角度(°,不参与计算)", "包封厚度(cm)",
                   "包封体积(m³)", "垫层厚度(cm)", "垫层体积(m³)",
                   "回填体积(m³)", "管节数"])
        for p in self.pipes:
            ws.append([
                p.pipe_id, p.start_mh_id if p.start_mh_id else "—", p.end_mh_id,
                p.diameter, p.length, p.ground_elev, round(p.avg_invert, 3),
                round(p.bury_depth, 2), round(p.excavation_depth, 2),
                round(p.trench_width, 2), p.soil_type, p.slope_k, p.slope_desc,
                round(p.excavation_vol, 3),
                round(p.pipe_occupy_vol, 3), round(p.pipe_material_vol, 3),
                p.envelope_material, p.envelope_angle,
                round(p.envelope_thickness * 100, 1), round(p.envelope_vol, 3),
                round(p.cushion_thickness * 100, 1), round(p.cushion_vol, 3),
                round(p.backfill_vol, 3), p.pipe_count,
            ])
        # 合计
        ws.append(["合计", "", "", "", round(sum(p.length for p in self.pipes), 2),
                   "", "", "", "", "", "", "", "",
                   round(sum(p.excavation_vol for p in self.pipes), 3),
                   round(sum(p.pipe_occupy_vol for p in self.pipes), 3),
                   round(sum(p.pipe_material_vol for p in self.pipes), 3),
                   "", "", "", round(sum(p.envelope_vol for p in self.pipes), 3),
                   "", round(sum(p.cushion_vol for p in self.pipes), 3),
                   round(sum(p.backfill_vol for p in self.pipes), 3),
                   sum(p.pipe_count for p in self.pipes)])
        for cell in ws[ws.max_row]:
            cell.font = Font(name="微软雅黑", size=10, bold=True)
        # 计算口径说明
        ws.append([])
        ws.append(["【计算口径】"])
        ws.append(["沟槽底宽", "默认1660mm(管道两侧各外扩350作业面), 可手动修改"])
        ws.append(["管段外部直径", "D外 = 公称直径 + 壁厚×2 (DN400→480, DN600→720, DN800→960)"])
        ws.append(["包封", "管道四周及顶部满浇: V = [(D外+δ)×B - π×R外²]×L; "
                           "浇筑高度=管外径+包封厚, 宽度=沟槽底宽, 扣管体占据断面"])
        ws.append(["管段占据体积", "π×R外²×L (内腔空置不回填, 仅作管段占位与材料清单参考)"])
        ws.append(["回填土方", "挖方 - 垫层 - 包封 (包封已含管周满浇, 管顶以上空隙自动成为回填)"])
        self._style_header(ws)
        for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWX",
                          [10, 12, 12, 9, 9, 12, 13, 9, 11, 11, 15, 10, 18,
                           12, 15, 15, 11, 11, 12, 12, 12, 12, 8]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(path)
        messagebox.showinfo("成功", f"工程量汇总表已导出:\n{path}")

    def export_manhole(self):
        if not self.manholes:
            messagebox.showinfo("提示", "暂无检查井数据")
            return
        path = self._save_path("导出检查井明细表")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "检查井工程量"
        ws.append(["检查井编号", "做法", "完成面标高(m)", "管内底标高(m)",
                   "开挖底标高(m)", "地貌标高(m,自动)", "井深(m)",
                   "现浇段高(m)", "预制圆筒节数", "现浇混凝土(m³)", "井底板(m³)",
                   "预制井(m³)", "砌筑段高(m)", "砌体(m³)", "抹灰体积(m³)",
                   "抹灰面积(m²)", "井底垫层(m³)", "用砖(块)",
                   "井壁钢筋(kg)", "底板钢筋(kg)", "钢筋总计(kg)",
                   "爬梯(个)",
                   "井体占据(m³)", "基坑深度(m)",
                   "基坑挖方(m³)", "基坑回填(m³)", "备注"])
        for m in self.manholes:
            ws.append([
                m.mh_id, m.method, round(m.completion_elev, 2),
                round(m.pipe_invert_elev, 2),
                round(m.excavation_bottom_elev, 2),
                round(m.ground_elev, 2) if m.ground_elev > 0 else "",
                round(m.total_depth, 2),
                round(m.cast_height, 2), m.precast_ring_count,
                round(m.cast_concrete_vol, 3),
                round(m.cast_bottom_vol, 3), round(m.precast_vol, 3),
                round(m.masonry_height, 2), round(m.masonry_vol, 3),
                round(m.plaster_vol, 3), round(m.plaster_area, 3),
                round(m.cushion_vol, 3),
                m.brick_count,
                round(m.wall_rein_weight, 2), round(m.board_rein_weight, 2),
                round(m.total_rein_weight, 2),
                m.ladder_count,
                round(m.occupy_vol, 3), round(m.pit_depth, 2),
                round(m.excavation_vol, 3), round(m.backfill_vol, 3), "",
            ])
        ws.append(["合计", "", "", "", "", "", "", "", "",
                   sum(m.precast_ring_count for m in self.manholes),
                   round(sum(m.cast_concrete_vol for m in self.manholes), 3),
                   round(sum(m.cast_bottom_vol for m in self.manholes), 3),
                   round(sum(m.precast_vol for m in self.manholes), 3), "",
                   round(sum(m.masonry_vol for m in self.manholes), 3),
                   round(sum(m.plaster_vol for m in self.manholes), 3),
                   round(sum(m.plaster_area for m in self.manholes), 3),
                   round(sum(m.cushion_vol for m in self.manholes), 3),
                   sum(m.brick_count for m in self.manholes),
                   round(sum(m.wall_rein_weight for m in self.manholes), 2),
                   round(sum(m.board_rein_weight for m in self.manholes), 2),
                   round(sum(m.total_rein_weight for m in self.manholes), 2),
                   sum(m.ladder_count for m in self.manholes),
                   round(sum(m.occupy_vol for m in self.manholes), 3), "",
                   round(sum(m.excavation_vol for m in self.manholes), 3),
                   round(sum(m.backfill_vol for m in self.manholes), 3), ""])
        for cell in ws[ws.max_row]:
            cell.font = Font(name="微软雅黑", size=10, bold=True)
        # 计算口径说明
        ws.append([])
        ws.append(["【计算口径】"])
        ws.append(["井深", "完成面标高 - 开挖底标高 + 0.200"])
        ws.append(["基坑工作面", "井外廓两侧各外扩350mm (方井2.1m见方, 圆井Φ1.7m)"])
        ws.append(["井壁钢筋", "现浇类: 双层双向Φ12@150 PHB400"])
        ws.append(["底板钢筋", "现浇类: 双层双向Φ12@150; 砌筑井: 双层双向Φ14@150, "
                               "底板直径=井外径+400mm"])
        ws.append(["爬梯", "N = ceil(井深 / 0.45), 每45cm一个"])
        ws.append(["抹灰面积", "圆井 π×内径×井深; 方井 4×内径×井深"])
        ws.append(["基坑回填", "基坑挖方 - 井体占据 - 井底垫层 (井内不回填)"])
        self._style_header(ws)
        for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWXYZ",
                          [12, 13, 14, 14, 14, 13, 10, 12, 13, 14, 11, 11, 12,
                           11, 13, 13, 13, 10, 13, 13, 13, 10, 13, 12, 13, 13, 10]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(path)
        messagebox.showinfo("成功", f"检查井明细表已导出:\n{path}")

    def export_material(self):
        if not self.pipes:
            messagebox.showinfo("提示", "暂无数据")
            return
        path = self._save_path("导出材料采购清单")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "材料采购清单"

        ws.append(["一、管材"])
        ws.append(["管径(mm)", "管长(m)", "管节数", "单节长(mm)", "管段占据体积(m³)",
                   "管材消耗量(m³)", "备注"])
        for d in sorted(set(p.diameter for p in self.pipes)):
            sub = [p for p in self.pipes if p.diameter == d]
            ws.append([d, round(sum(p.length for p in sub), 2),
                       sum(p.pipe_count for p in sub), Const.PIPE_UNIT_LENGTH,
                       round(sum(p.pipe_occupy_vol for p in sub), 3),
                       round(sum(p.pipe_material_vol for p in sub), 3),
                       "承插式水泥管"])
        ws.append([])

        ws.append(["二、沟槽开挖与回填"])
        ws.append(["项目", "工程量", "单位", "计算说明"])
        ws.append(["管道沟槽开挖土石方",
                   round(sum(p.excavation_vol for p in self.pipes), 3), "m³",
                   "含放坡土方, 需外运"])
        ws.append(["检查井基坑开挖土石方",
                   round(sum(m.excavation_vol for m in self.manholes), 3), "m³",
                   "竖直开挖, 含350工作面"])
        ws.append(["开挖土石方合计",
                   round(sum(p.excavation_vol for p in self.pipes)
                         + sum(m.excavation_vol for m in self.manholes), 3), "m³",
                   "管道+检查井"])
        ws.append(["管道回填土方(就地取土)",
                   round(sum(p.backfill_vol for p in self.pipes), 3), "m³",
                   "开挖-管段占据-包封-垫层 (管道内腔空置不回填)"])
        ws.append(["检查井回填土方(就地取土)",
                   round(sum(m.backfill_vol for m in self.manholes), 3), "m³",
                   "基坑挖方-井体占据-垫层 (井内不回填)"])
        ws.append(["回填土方合计",
                   round(sum(p.backfill_vol for p in self.pipes)
                         + sum(m.backfill_vol for m in self.manholes), 3), "m³",
                   "管道+检查井"])
        ws.append([])

        ws.append(["三、包封与垫层"])
        ws.append(["包封材质", "工程量(m³)", "单位", "计算说明"])
        for mat in Const.ENVELOPE_MATS:
            v = sum(p.envelope_vol for p in self.pipes if p.envelope_material == mat)
            if v > 0:
                ws.append([mat, round(v, 3), "m³", "管道包封"])
        ws.append([])
        ws.append(["垫层", round(sum(p.cushion_vol for p in self.pipes), 3), "m³",
                   "管道沟槽垫层"])
        ws.append([])

        ws.append(["四、检查井材料"])
        ws.append(["项目", "工程量", "单位", "计算说明"])
        ws.append(["现浇混凝土(C25)",
                   round(sum(m.cast_concrete_vol + m.cast_bottom_vol
                             for m in self.manholes), 3), "m³", "检查井井壁及底板"])
        ws.append(["预制井(成品)",
                   round(sum(m.precast_vol for m in self.manholes), 3), "m³",
                   "基础段Φ1400+井盖板Φ1400+上段Φ1000+铸铁井盖"])
        ws.append(["砌体(MU10砖)",
                   round(sum(m.masonry_vol for m in self.manholes), 3), "m³", "砖砌井身"])
        ws.append(["用砖",
                   sum(m.brick_count for m in self.manholes), "块", "200×100×50"])
        ws.append(["抹灰",
                   round(sum(m.plaster_vol for m in self.manholes), 3), "m³",
                   "井内外面抹灰20厚"])
        ws.append([])

        ws.append(["六、材料用量明细"])
        ws.append(["材料", "工程量", "单位", "备注"])
        ws.append(["水泥(混凝土)",
                   round(sum(m.concrete_cement for m in self.manholes), 1), "kg",
                   "C30混凝土换算: 300kg/m³"])
        ws.append(["沙(混凝土)",
                   round(sum(m.concrete_sand for m in self.manholes), 1), "kg",
                   "C30混凝土换算: 700kg/m³"])
        ws.append(["水泥(砂浆)",
                   round(sum(m.mortar_cement for m in self.manholes), 1), "kg",
                   "M10砂浆换算: 200kg/m³"])
        ws.append(["沙(砂浆)",
                   round(sum(m.mortar_sand for m in self.manholes), 1), "kg",
                   "M10砂浆换算: 1500kg/m³"])
        ws.append(["钢筋(Φ12/Φ14)",
                   round(sum(m.total_rein_weight for m in self.manholes), 1), "kg",
                   "现浇井Φ12@150双层双向; 砌筑井底板Φ14@150"])
        ws.append(["爬梯", sum(m.ladder_count for m in self.manholes), "个",
                   "每45cm高度一个"])
        ws.append(["抹灰面积",
                   round(sum(m.plaster_area for m in self.manholes), 3), "m²",
                   "井内壁: 圆井π×内径×井深, 方井4×内径×井深"])
        ws.append([])

        ws.append(["五、检查井数量统计"])
        ws.append(["做法", "数量(座)", "备注"])
        for t in Const.MH_TYPES:
            n = len([m for m in self.manholes if m.method == t])
            if n > 0:
                ws.append([t, n, ""])

        self._style_header(ws, 1)
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 44
        ws.column_dimensions["E"].width = 16
        ws.column_dimensions["F"].width = 18
        wb.save(path)
        messagebox.showinfo("成功", f"材料采购清单已导出:\n{path}")

    def export_calculation(self):
        """计算书: 每个工程量项列出公式、参数、结果、扣减项"""
        if not self.pipes and not self.manholes:
            messagebox.showinfo("提示", "暂无数据")
            return
        path = self._save_path("导出计算书")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "工程量计算书"
        ws.append(["序号", "部位/项目", "计算公式", "参数取值", "计算结果", "单位", "备注"])
        seq = 1
        rows = []

        for p in self.pipes:
            head = f"管段 {p.pipe_id}"
            rows.append((head, "", "", "", "", "", ""))
            rows.append((
                f"{head} 沟槽开挖", "V = L × (B + k×H) × H",
                f"L={p.length}m, B={p.trench_width:.2f}m(可手动修改, 默认1660), "
                f"k={p.slope_k}({p.slope_desc}), H={p.excavation_depth:.2f}m",
                round(p.excavation_vol, 3), "m³",
                f"H={p.bury_depth:.2f}m(埋深, 地貌{p.ground_elev:.3f}-管内底"
                f"{p.avg_invert:.3f}) + 垫层{p.cushion_thickness:.2f}m + "
                f"管壁{Const.PIPE_WALL.get(p.diameter,40)/1000:.2f}m; "
                f"土质: {p.soil_type}"))
            rows.append((
                f"{head} 管段占据体积", "V = π×R外²×L",
                f"管径{p.diameter}mm(公称内径), 壁厚{Const.PIPE_WALL.get(p.diameter,40)}mm, "
                f"R外={(p.diameter/2000 + Const.PIPE_WALL.get(p.diameter,40)/1000):.3f}m, "
                f"L={p.length}m, 共{p.pipe_count}节×{p.unit_length}mm",
                round(p.pipe_occupy_vol, 3), "m³",
                "管道安装后占据空间(内腔空置), 回填扣减用此值"))
            rows.append((
                f"{head} 管材消耗量", "V = π×(R外²-R内²)×L",
                f"R外={(p.diameter/2000 + Const.PIPE_WALL.get(p.diameter,40)/1000):.3f}m, "
                f"R内={p.diameter/2000:.3f}m, L={p.length}m",
                round(p.pipe_material_vol, 3), "m³",
                "管壁实体, 仅作材料采购计量"))
            rows.append((
                f"{head} 包封", "V = [(D外+δ)×B - π×R外²]×L",
                f"D外={(p.diameter + 2*Const.PIPE_WALL.get(p.diameter,40))/1000:.3f}m, "
                f"δ={p.envelope_thickness:.2f}m, B={p.trench_width:.2f}m, "
                f"R外={(p.diameter/2000 + Const.PIPE_WALL.get(p.diameter,40)/1000):.3f}m, "
                f"L={p.length}m, 材质{p.envelope_material}",
                round(p.envelope_vol, 3), "m³",
                "管道四周及顶部满浇: 浇筑高度=管外径+包封厚, "
                "宽度=沟槽底宽, 扣管体占据断面; 垫层为独立项不扣减"))
            rows.append((
                f"{head} 垫层", "V = L × B × δ",
                f"L={p.length}m, B={p.trench_width:.2f}m, δ={p.cushion_thickness:.2f}m",
                round(p.cushion_vol, 3), "m³", ""))
            rows.append((
                f"{head} 回填", "V回填 = V挖方 - V垫层 - V包封",
                f"{p.excavation_vol:.3f} - {p.cushion_vol:.3f} - "
                f"{p.envelope_vol:.3f}",
                round(p.backfill_vol, 3), "m³",
                "扣减项: 垫层+包封(包封已含管周满浇, 管顶以上空隙自动成为回填)"))

        for m in self.manholes:
            head = f"检查井 {m.mh_id}"
            # 预制段总高 (圆筒+盖板+上段+铸铁盖)
            const_precast_h = (m.precast_ring_count * Const.PRECAST_RING_H
                               + Const.PRECAST_COVER_TH + Const.PRECAST_TOP_H
                               + Const.CAST_IRON_COVER_TH) if m.precast_vol else 0.0
            rows.append((head, "", "", "", "", "", ""))
            rows.append((
                f"{head} 井深", "H = 完成面标高 - 开挖底标高 + 0.20",
                f"{m.completion_elev:.3f} - {m.excavation_bottom_elev:.3f} + 0.200",
                round(m.total_depth, 3), "m", f"做法: {m.method}"))
            if m.cast_height > 0:
                rows.append((
                    f"{head} 现浇井壁", "V = 4×1.4×0.2×H (方井外廓1.4m见方)",
                    f"H={m.cast_height:.2f}m, 壁厚0.2m",
                    round(m.cast_concrete_vol, 3), "m³", "C25现浇混凝土"))
                rows.append((
                    f"{head} 井底板", "V = 1.4×1.4×0.2",
                    "板厚0.2m",
                    round(m.cast_bottom_vol, 3), "m³", ""))
            if m.precast_vol > 0:
                rows.append((
                    f"{head} 预制圆筒", "V = π×(0.7²-0.5²)×H × N节",
                    f"内径1000壁厚200(外径1400)高1000, 共{m.precast_ring_count}节, "
                    f"接驳总高={m.precast_ring_count * 1.0:.2f}m",
                    round(m.precast_base_vol, 3), "m³", "成品预制井筒"))
                rows.append((
                    f"{head} 预制盖板", "V = π×0.7²×0.2",
                    "直径1400 带孔板, 盖住Φ1400井筒",
                    round(m.precast_cover_vol, 3), "m³", ""))
                rows.append((
                    f"{head} 上段Φ600筒", "V = π×(0.5²-0.3²)×0.6",
                    "外径1000(内600) 壁厚200 高600, 置于盖板上",
                    round(m.precast_top_vol, 3), "m³", ""))
                rows.append((
                    f"{head} 铸铁井盖", "V = π×0.5²×0.05",
                    f"厚0.05m, 占高{m.cast_iron_cover_h:.3f}m, 顶面即完成面",
                    round(m.cast_iron_cover_vol, 3), "m³", "顶面=检查井完成面"))
            if m.masonry_height > 0:
                rows.append((
                    f"{head} 砌体", "V = π×H/3×(R²+Rr+r²)",
                    f"H={m.masonry_height:.2f}m, R=0.5m, r=0.3m",
                    round(m.masonry_vol, 3), "m³", "Φ1000收口至Φ600"))
                rows.append((
                    f"{head} 抹灰", "V = π×(R+r)×斜面长×0.02",
                    f"R=0.5, r=0.3, 斜面长={math.sqrt(m.masonry_height**2 + 0.04):.3f}m",
                    round(m.plaster_vol, 3), "m³", "井内外抹灰20厚"))
                rows.append((
                    f"{head} 用砖", "N = 层数 × 每层砖数",
                    f"层数={math.ceil(m.masonry_height/(Const.BRICK_SIZE[2]+0.01))}",
                    m.brick_count, "块", "200×100×50"))
            # 井体占据体积
            rows.append((
                f"{head} 井体占据体积", "V = 各段外廓实体之和",
                f"现浇{m.cast_height:.2f}m + 预制{const_precast_h:.2f}m"
                f" + 砌筑{m.masonry_height:.2f}m (按外廓实体, 内腔空置)",
                round(m.occupy_vol, 3), "m³",
                "井内不允许回填, 按此外廓扣减"))
            # 基坑开挖
            pit_top = m.ground_elev if m.ground_elev > 0 else m.completion_elev
            rows.append((
                f"{head} 基坑开挖", "V = 坑底面积 × 基坑深度",
                f"坑底面积={m.pit_area:.3f}m² (井外廓+350工作面), "
                f"坑深={pit_top:.3f}(地貌顶, 取自管段) - {m.excavation_bottom_elev:.3f}(开挖底)"
                f" = {m.pit_depth:.2f}m, 竖直开挖",
                round(m.excavation_vol, 3), "m³", "坑壁支护另行计列"))
            # 基坑回填
            rows.append((
                f"{head} 基坑回填", "V回填 = V基坑挖方 - V井体占据 - V井底垫层",
                f"{m.excavation_vol:.3f} - {m.occupy_vol:.3f} - {m.cushion_vol:.3f}",
                round(m.backfill_vol, 3), "m³",
                "扣减项: 井体占据(含内腔)+井底垫层"))
            # 钢筋
            if m.total_rein_weight > 0:
                if m.method == "砌筑井":
                    rows.append((
                        f"{head} 底板钢筋", "Φ14@150 双层双向 × 底板直径",
                        f"底板直径={Const.MASONRY_TOP_DIA + 2*Const.CAST_MH_WALL + 0.4:.2f}m "
                        f"(井外径+400), 双层双向Φ14@150 PHB400",
                        round(m.board_rein_weight, 2), "kg",
                        "井底板通长配筋, Φ14理论重1.21kg/m"))
                else:
                    rows.append((
                        f"{head} 井壁钢筋", "双层双向 Φ12@150 × 4×1.4m",
                        f"H={max(0, m.total_depth-0.2):.2f}m, 双层双向Φ12@150 PHB400",
                        round(m.wall_rein_weight, 2), "kg", "Φ12理论重0.888kg/m"))
                    rows.append((
                        f"{head} 底板钢筋", "双层双向 Φ12@150 × 1.4m",
                        "底板1.4×1.4m, 双层双向Φ12@150 PHB400",
                        round(m.board_rein_weight, 2), "kg", "Φ12理论重0.888kg/m"))
            # 爬梯
            rows.append((
                f"{head} 爬梯", "N = ceil(井深 / 0.45)",
                f"井深={m.total_depth:.3f}m, 每45cm一个",
                m.ladder_count, "个", "铸铁爬梯, 逐级布置"))
            # 抹灰面积
            if m.plaster_area > 0:
                if m.method == "砌筑井":
                    rows.append((
                        f"{head} 抹灰面积", "S = π × 内径 × 井深",
                        f"内径1.0m, 井深={m.total_depth:.3f}m",
                        round(m.plaster_area, 3), "m²", "井内壁抹灰面积"))
                else:
                    rows.append((
                        f"{head} 抹灰面积", "S = 4 × 内径 × 井深",
                        f"内径1.0m, 井深={m.total_depth:.3f}m",
                        round(m.plaster_area, 3), "m²", "井内壁抹灰面积"))

        for r in rows:
            if r[1] == "":
                ws.append([seq, r[0], "", "", "", "", ""])
                ws.cell(row=ws.max_row, column=2).font = Font(
                    name="微软雅黑", size=10, bold=True)
                ws.cell(row=ws.max_row, column=2).fill = PatternFill(
                    "solid", fgColor="DDEBF7")
            else:
                ws.append([seq, r[0], r[1], r[2], r[3], r[4], r[5]])
                seq += 1

        self._style_header(ws)
        for col, w in zip("ABCDEFG", [6, 30, 42, 56, 12, 8, 30]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(path)
        messagebox.showinfo("成功", f"计算书已导出:\n{path}")


def _app_dir():
    """程序所在目录 (打包成 exe 后为 exe 所在目录, 否则为脚本目录)"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _log_dir():
    """日志目录: 程序所在目录下的 logs"""
    d = os.path.join(_app_dir(), "logs")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        d = os.path.join(os.path.expanduser("~"), "雨污水管网日志")
        os.makedirs(d, exist_ok=True)
    return d


def _write_crash_log(exc):
    """把未捕获异常写入日志文件 (pythonw.exe 下异常不可见, 必须落盘)"""
    import traceback
    try:
        fn = os.path.join(
            _log_dir(),
            datetime.datetime.now().strftime("崩溃日志_%Y%m%d_%H%M%S.txt"))
        with open(fn, "w", encoding="utf-8") as f:
            f.write(f"时间: {datetime.datetime.now()}\n")
            f.write("".join(traceback.format_exception(
                type(exc), exc, exc.__traceback__)))
        return fn
    except Exception:
        return None


def _show_fatal(exc):
    """致命错误提示: 优先弹窗, 同时落盘日志"""
    fn = _write_crash_log(exc)
    import traceback
    detail = "".join(traceback.format_exception(
        type(exc), exc, exc.__traceback__))[-1200:]
    msg = f"程序遇到严重错误:\n\n{exc}\n\n"
    if fn:
        msg += f"详细信息已保存到:\n{fn}\n\n"
    msg += f"技术细节:\n{detail}"
    try:
        messagebox.showerror("程序错误", msg)
    except Exception:
        pass


def _selftest():
    """打包环境自检: 计算引擎 + openpyxl 导出 + 项目存取"""
    try:
        return _selftest_inner()
    except Exception as e:
        fn = _write_crash_log(e)
        out = os.path.join(_app_dir(), "logs", "自检结果.txt")
        os.makedirs(os.path.dirname(out), exist_ok=True)
        with open(out, "w", encoding="utf-8") as f:
            f.write(f"[FAIL] 自检异常: {e}\n日志: {fn}\n")
        return 1


def _selftest_inner():
    import tempfile
    ok_all = True
    lines = []

    def rep(name, cond, extra=""):
        nonlocal ok_all
        ok_all = ok_all and bool(cond)
        line = f"[{'OK' if cond else 'FAIL'}] {name} {extra}"
        lines.append(line)
        print(line)

    # noconsole 模式下模态弹窗会阻塞, 自检期间全部禁用
    messagebox.showinfo = lambda *a, **kw: None
    messagebox.showerror = lambda *a, **kw: None
    messagebox.showwarning = lambda *a, **kw: None
    messagebox.askyesno = lambda *a, **kw: True
    filedialog.askopenfilename = lambda *a, **kw: ""

    # 1) 计算引擎
    p = PipeSection()
    p.pipe_id = "T1"
    p.end_mh_id = "J1"
    p.diameter = 400
    p.length = 50.0
    p.ground_elev = 20.0
    p.start_invert = 18.5
    p.end_invert = 18.2
    C = Calculator()
    C.calc_pipe(p)
    rep("计算引擎-管段", p.excavation_vol > 0,
        f"挖方={p.excavation_vol:.3f} 回填={p.backfill_vol:.3f} "
        f"槽宽={p.trench_width} 边坡={p.slope_k}")

    mh = Manhole()
    mh.mh_id = "J1"
    mh.completion_elev = 20.0
    mh.excavation_bottom_elev = 18.3
    mh.pipe_invert_elev = 18.5
    mh.method = "现浇+预制井"
    C.calc_manhole(mh)
    rep("计算引擎-检查井", mh.total_depth > 0,
        f"井深={mh.total_depth:.3f} "
        f"钢筋={getattr(mh, 'total_rein_weight', 0):.2f}kg")

    # 2) GUI + 导出
    root = tk.Tk()
    root.withdraw()
    app = App(root)
    app.pipes.append(p)
    app.manholes.append(mh)
    app._refresh_tables()

    tmp = tempfile.mkdtemp()
    for fname, fn in (("汇总表.xlsx", app.export_summary),
                      ("检查井.xlsx", app.export_manhole),
                      ("材料清单.xlsx", app.export_material),
                      ("计算书.xlsx", app.export_calculation),
                      ("原始管段.xlsx", app.export_raw_pipes),
                      ("原始检查井.xlsx", app.export_raw_manholes),
                      ("概算造价表.xlsx", app.export_quote)):
        path = os.path.join(tmp, fname)
        filedialog.asksaveasfilename = lambda **kw: path
        try:
            fn()
            size = os.path.getsize(path) if os.path.exists(path) else 0
            rep(f"导出 {fname}", size > 3000, f"({size}B)")
        except Exception as e:
            rep(f"导出 {fname}", False, f"异常: {e}")

    # 2.5) 概算造价
    try:
        q = app.calc_quote()
        exp_pipe = sum(pp.length * app.quote_prices["pipe_install"].get(pp.diameter, 0)
                       for pp in app.pipes)
        rep("概算造价-管段安装费", abs(q["pipe_cost"] - exp_pipe) < 0.01,
            f"={q['pipe_cost']:.2f}元")
        rep("概算造价-辅材费", q["helper_cost"] > 0, f"={q['helper_cost']:.2f}元")
        rep("概算造价-总价", q["total"] > 0, f"={q['total']:.2f}元")
        rep("概算造价-主材不计",
            not any(("混凝土" in k or "钢筋" in k) for k in q["helper"].keys()),
            "主材由甲方提供")
    except Exception as e:
        rep("概算造价", False, f"异常: {e}")

    # 3) 项目存取
    proj = os.path.join(tmp, "p.json")
    filedialog.asksaveasfilename = lambda **kw: proj
    app.save_project()
    app.pipes.clear()
    app.manholes.clear()
    filedialog.askopenfilename = lambda **kw: proj
    app.load_project()
    rep("项目保存/载入",
        len(app.pipes) == 1 and len(app.manholes) == 1,
        f"pipes={len(app.pipes)} manholes={len(app.manholes)}")

    root.destroy()
    lines.append("SELFTEST_PASSED" if ok_all else "SELFTEST_FAILED")
    print(lines[-1])
    # noconsole 模式下 stdout 不可见, 结果落盘
    try:
        out = os.path.join(_app_dir(), "logs", "自检结果.txt")
        os.makedirs(os.path.dirname(out), exist_ok=True)
        with open(out, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
    except Exception:
        pass
    return 0 if ok_all else 1


def _startup_trace(msg):
    """启动阶段追踪: 写入 logs\启动追踪.txt (便于诊断打包环境问题)"""
    try:
        d = _log_dir()
        with open(os.path.join(d, "启动追踪.txt"), "a",
                  encoding="utf-8") as f:
            f.write(f"[{datetime.datetime.now():%H:%M:%S}] {msg}\n")
    except Exception:
        pass


def main():
    # 自检模式: 打包成 exe 后可直接运行  xxx.exe --selftest
    # 在打包环境验证计算引擎 / openpyxl 导出 / 项目存取
    if "--selftest" in sys.argv:
        return _selftest()

    _startup_trace(f"main() 进入  frozen={getattr(sys, 'frozen', False)} "
                   f"app_dir={_app_dir()}")

    root = tk.Tk()
    _startup_trace("tk.Tk() 已创建")
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    _startup_trace("DPI 设置完成")

    # 捕获 Tk 回调中的未处理异常: 记录警告 + 落盘, 不让程序直接退出
    def _excepthook(exc_type, exc_value, exc_tb):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_tb)
            return
        fn = _write_crash_log(exc_value)
        detail = "".join(traceback.format_exception(
            exc_type, exc_value, exc_tb))[-1000:]
        msg = f"操作过程中发生错误:\n\n{exc_value}\n\n"
        if fn:
            msg += f"详细信息已保存到:\n{fn}"
        messagebox.showerror("操作错误", msg)
        print(detail, file=sys.stderr)

    sys.excepthook = _excepthook

    try:
        App(root)
        _startup_trace("App 构建完成")
    except Exception as e:
        _startup_trace(f"App 构建失败: {e}")
        _show_fatal(e)
        return
    _startup_trace("进入 mainloop")
    root.mainloop()
    _startup_trace("mainloop 结束")


if __name__ == "__main__":
    main()
