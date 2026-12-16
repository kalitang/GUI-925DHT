"""
计算引擎自检脚本 (无GUI, 可在命令行运行)
python test_calc.py
"""
import math
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from 雨污水管网工程量计算 import (Calculator, PipeSection, Manhole, Const,
                                  ValidationError)

PASS = []
FAIL = []


def check(name, got, exp, tol=1e-6):
    if isinstance(exp, float) and isinstance(got, (int, float)):
        ok = abs(got - exp) <= tol
    else:
        ok = got == exp
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got} exp={exp}")


def main():
    C = Calculator

    # ---------- 1. 边坡系数自动匹配 (海南省图集 1、2类土) ----------
    # 1、2类土 (普通土): 深度≤1.2m 不放坡 K=0; >1.2m K=0.50
    check("边坡 ≤1.2m 不放坡", C.get_slope(0.8)[0], 0.00)
    check("边坡 1.2m 边界", C.get_slope(1.2)[0], 0.00)
    check("边坡 >1.2m K=0.50", C.get_slope(1.5)[0], 0.50)
    check("边坡 2-3m K=0.50", C.get_slope(2.5)[0], 0.50)
    check("边坡 >3m K=0.50", C.get_slope(4.0)[0], 0.50)
    # 3类土 / 4类土 备选档位
    check("3类土 K=0.33", C.get_slope(2.0, "3类土 (粘性土)")[0], 0.33)
    check("4类土 K=0.10", C.get_slope(2.0, "4类土 (老黄土)")[0], 0.10)
    check("3类土 ≤1.2m 不放坡", C.get_slope(1.0, "3类土 (粘性土)")[0], 0.00)

    # ---------- 2. 管段计算 ----------
    p = PipeSection()
    p.pipe_id = "P001"
    p.start_mh_id = "J1"
    p.end_mh_id = "J2"
    p.diameter = 400
    p.length = 50.0
    p.ground_elev = 20.00
    p.start_invert = 18.50
    p.end_invert = 18.20
    p.cushion_thickness = 0.10
    p.envelope_thickness = 0.10
    p.envelope_material = "混凝土"
    p.envelope_angle = 270.0
    C.calc_pipe(p)

    # 平均管内底 = (18.50+18.20)/2 = 18.35
    check("平均管内底标高", p.avg_invert, 18.35, 1e-9)
    # 埋深 = 20.00 - 18.35 = 1.65
    check("埋深", p.bury_depth, 1.65, 1e-9)
    # 开挖深度 = 1.65 + 0.10 + 0.040(DN400壁厚) = 1.79
    check("开挖深度", p.excavation_depth, 1.79, 1e-9)
    # 沟槽底宽 = 统一 1660mm
    check("沟槽底宽", p.trench_width, 1.66, 1e-9)
    # 边坡 1.79 -> 1-2m -> 0.50
    check("边坡系数", p.slope_k, 0.50)
    # 挖方 = 50 * (1.66 + 0.5*1.79) * 1.79
    exp_exc = 50.0 * (1.66 + 0.5 * 1.79) * 1.79
    check("挖方体积", p.excavation_vol, exp_exc, 1e-9)
    # 管段占据体积 = pi*(0.24)^2*50   (整个外包圆实体, 内腔也占位)
    # 注: DN400 按新管外径系列 -> 外径480mm, 壁厚40mm, R外=0.24
    exp_occ = math.pi * (0.24 ** 2) * 50.0
    check("管段占据体积", p.pipe_occupy_vol, exp_occ, 1e-9)
    # 管材消耗量 = pi*((0.24)^2-(0.20)^2)*50   (管壁实体, 采购用)
    exp_pipe = math.pi * (0.24 ** 2 - 0.20 ** 2) * 50.0
    check("管材消耗量", p.pipe_material_vol, exp_pipe, 1e-9)
    # 占据体积 > 管材消耗量 (差值即管内空腔)
    check("占据>管材(内腔空置)", p.pipe_occupy_vol > p.pipe_material_vol, True)
    # 内腔空置体积 = pi*R内^2*L
    exp_cavity = math.pi * (0.20 ** 2) * 50.0
    check("内腔空置体积", p.pipe_occupy_vol - p.pipe_material_vol, exp_cavity, 1e-9)
    # 包封 = [(管外径 + 包封厚) × 槽底宽 - 管体占据截面] × 管长
    #      = [(0.48 + 0.10) × 1.66 - π×0.24²] × 50
    #      = [0.9628 - 0.18096] × 50 = 39.0922 m³
    exp_env = ((0.48 + 0.10) * 1.66 - math.pi * (0.24 ** 2)) * 50.0
    check("包封体积", p.envelope_vol, exp_env, 1e-9)
    # 垫层 = 50 * 1.66 * 0.1 = 8.3
    check("垫层体积", p.cushion_vol, 8.3, 1e-9)
    # 回填 = 挖方 - 垫层 - 包封
    #   (新包封口径已含整槽满浇, 不再重复扣管体占据)
    check("回填体积", p.backfill_vol,
          p.excavation_vol - p.cushion_vol - p.envelope_vol, 1e-9)
    # 回填大于"扣管材实体"的旧算法 (旧算法多扣了管体)
    check("回填比旧算法大", p.backfill_vol > p.excavation_vol - p.pipe_material_vol
          - p.envelope_vol - p.cushion_vol, True)
    # 平衡校验: 挖方 = 回填 + 包封 + 垫层
    check("土方平衡校验",
          p.excavation_vol,
          p.backfill_vol + p.envelope_vol + p.cushion_vol, 1e-9)
    # 管节数 = ceil(50/2) = 25
    check("管节数", p.pipe_count, 25)

    # ---------- 3. 包封不随角度变化 (新口径为整槽满浇, 角度字段不再参与计算) ----------
    p2 = PipeSection()
    p2.pipe_id = "P002"
    p2.end_mh_id = "J2"
    p2.diameter = 400
    p2.length = 50.0
    p2.ground_elev = 20.00
    p2.end_invert = 18.20
    p2.cushion_thickness = 0.10
    p2.envelope_thickness = 0.10
    p2.envelope_material = "混凝土"
    p2.envelope_angle = 180.0
    C.calc_pipe(p2)
    exp_env180 = ((0.48 + 0.10) * 1.66 - math.pi * (0.24 ** 2)) * 50.0
    check("包封体积(不随角度变)", p2.envelope_vol, exp_env180, 1e-9)
    # 与 270° 口径一致的管段, 包封应完全相同
    p2b = PipeSection()
    p2b.pipe_id = "P002b"
    p2b.end_mh_id = "J2"
    p2b.diameter = 400
    p2b.length = 50.0
    p2b.ground_elev = 20.00
    p2b.end_invert = 18.20
    p2b.cushion_thickness = 0.10
    p2b.envelope_thickness = 0.10
    p2b.envelope_material = "混凝土"
    p2b.envelope_angle = 270.0
    C.calc_pipe(p2b)
    check("不同角度包封相同", p2.envelope_vol, p2b.envelope_vol, 1e-9)

    # ---------- 4. 无起点检查井 ----------
    p3 = PipeSection()
    p3.pipe_id = "P003"
    p3.start_mh_id = ""
    p3.end_mh_id = "J5"
    p3.diameter = 300
    p3.length = 30.0
    p3.ground_elev = 15.00
    p3.end_invert = 13.50
    p3.cushion_thickness = 0.10
    p3.envelope_thickness = 0.10
    p3.envelope_material = "砂石料"
    p3.envelope_angle = 270.0
    C.calc_pipe(p3)
    check("无起点井-平均管内底", p3.avg_invert, 13.50, 1e-9)
    check("无起点井-埋深", p3.bury_depth, 1.50, 1e-9)
    check("无起点井-砂石包封材质", p3.envelope_material, "砂石料")

    # ---------- 5. 检查井 ----------
    # 规则: 井深 = 完成面标高 - 开挖底标高 + 200(底板厚)
    #       开挖底标高默认 = 管内底标高
    #       基坑深度 = 顶面(自然地貌) - 开挖底标高
    # 浅井: 完成面20.00, 开挖底18.70 -> 井深=1.50 (不足2000, 全现浇)
    m = Manhole()
    m.mh_id = "J1"
    m.completion_elev = 20.00
    m.pipe_invert_elev = 18.70
    m.method = "现浇+预制井"
    C.calc_manhole(m)
    check("浅井-井深", m.total_depth, 1.50, 1e-9)
    check("浅井-开挖底默认=管内底", m.excavation_bottom_elev, 18.70, 1e-9)
    check("浅井-现浇取全深", m.cast_height, 1.50, 1e-9)
    check("浅井-现浇混凝土", m.cast_concrete_vol, 4 * 1.4 * 0.2 * 1.50, 1e-9)
    check("浅井-底板", m.cast_bottom_vol, 1.4 * 1.4 * 0.2, 1e-9)
    check("浅井-无预制", m.precast_vol, 0.0)
    check("浅井-无预制圆筒", m.precast_ring_count, 0)
    # 基坑顶面默认=完成面(未填地貌), 深度=20.00-18.70=1.30
    check("浅井-基坑深度", m.pit_depth, 1.30, 1e-9)
    check("浅井-基坑底面积", m.pit_area, 2.1 * 2.1, 1e-9)

    # 用户示例: 井深 5.85m = 现浇2.0 + 圆筒3×1.0 + 盖板0.2 + Φ600筒0.6 + 铸铁盖0.05
    m2 = Manhole()
    m2.mh_id = "J2"
    m2.completion_elev = 25.00
    m2.pipe_invert_elev = 19.15   # 开挖底 = 25.00 - 5.85 + 0.2 → 19.35
    m2.excavation_bottom_elev = 19.35
    m2.ground_elev = 25.00        # 地貌=完成面
    m2.method = "现浇+预制井"
    C.calc_manhole(m2)
    check("深井-井深", m2.total_depth, 5.85, 1e-9)
    check("深井-现浇固定2000", m2.cast_height, 2.00, 1e-9)
    check("深井-现浇混凝土", m2.cast_concrete_vol, 4 * 1.4 * 0.2 * 2.00, 1e-9)
    check("深井-预制段总高", m2.total_depth - m2.cast_height, 3.85, 1e-9)
    check("深井-预制圆筒3节", m2.precast_ring_count, 3)
    # 高度闭合校核: 2.0 + 3×1.0 + 0.2 + 0.6 + 0.05 = 5.85
    check("深井-高度闭合",
          m2.cast_height + m2.precast_ring_count * 1.0 + 0.2 + 0.6 + 0.05, 5.85, 1e-9)
    # 井体占据(外廓实体) = 现浇1.4²×2.0 + 底板1.4²×0.2
    #          + 预制圆筒外廓(π×0.7²×3.0) + 盖板(π×0.7²×0.2)
    #          + 上段(π×0.5²×0.6) + 铸铁井盖(π×0.5²×0.05)
    exp_occ_mh = (1.4 * 1.4 * 2.0 + 1.4 * 1.4 * 0.2
                  + math.pi * 0.7 ** 2 * 3.0 + math.pi * 0.7 ** 2 * 0.2
                  + math.pi * 0.5 ** 2 * 0.6 + math.pi * 0.5 ** 2 * 0.05)
    check("深井-井体占据体积", m2.occupy_vol, exp_occ_mh, 1e-9)
    # 基坑: 现浇方井外径1.4+2×0.3=2.0(方形), 面积4.0
    #      深度 = 地貌25.00 - 开挖底19.35 = 5.65
    check("深井-基坑底面积", m2.pit_area, 2.1 * 2.1, 1e-9)
    check("深井-基坑深度", m2.pit_depth, 5.65, 1e-9)
    check("深井-基坑挖方", m2.excavation_vol, 2.1 * 2.1 * 5.65, 1e-9)
    check("深井-基坑回填", m2.backfill_vol,
          m2.excavation_vol - m2.occupy_vol - m2.cushion_vol, 1e-9)
    check("深井-基坑回填>0", m2.backfill_vol > 0, True)

    # 现浇+砌筑
    m3 = Manhole()
    m3.mh_id = "J3"
    m3.completion_elev = 22.00
    m3.pipe_invert_elev = 19.00
    m3.method = "现浇+砌筑井"
    C.calc_manhole(m3)
    check("现浇+砌筑-井深", m3.total_depth, 3.20, 1e-9)   # 22.00-19.00+0.20
    check("现浇+砌筑-现浇段", m3.cast_height, 2.00, 1e-9)
    check("现浇+砌筑-砌筑段", m3.masonry_height, 1.20, 1e-9)
    exp_mas = math.pi * 1.2 / 3.0 * (0.5 ** 2 + 0.5 * 0.3 + 0.3 ** 2)
    check("现浇+砌筑-砌体", m3.masonry_vol, exp_mas, 1e-9)
    check("现浇+砌筑-用砖>0", m3.brick_count > 0, True)
    check("现浇+砌筑-抹灰>0", m3.plaster_vol > 0, True)
    # 现浇+砌筑: 底部为现浇方井 -> 方形坑 (1.4+0.6=2.0), 面积4.0
    check("现浇+砌筑-基坑底面积", m3.pit_area, 2.1 * 2.1, 1e-9)

    # 砌筑井
    m4 = Manhole()
    m4.mh_id = "J4"
    m4.completion_elev = 20.00
    m4.pipe_invert_elev = 18.00
    m4.method = "砌筑井"
    C.calc_manhole(m4)
    check("砌筑井-井深", m4.total_depth, 2.20, 1e-9)       # 20.00-18.00+0.20
    check("砌筑井-无现浇", m4.cast_concrete_vol, 0.0)
    exp_mas4 = math.pi * 2.2 / 3.0 * (0.5 ** 2 + 0.5 * 0.3 + 0.3 ** 2)
    check("砌筑井-砌体", m4.masonry_vol, exp_mas4, 1e-9)
    # 砌筑井基坑: 按井身外径1.4m + 2×0.35工作面 = Φ2.1 圆坑
    check("砌筑井-圆形基坑", m4.pit_area, math.pi * 1.05 ** 2, 1e-9)

    # 完成面高于地貌 (允许): 井深按完成面算, 基坑深度按地貌算
    m6 = Manhole()
    m6.mh_id = "J6"
    m6.completion_elev = 21.00
    m6.pipe_invert_elev = 19.00
    m6.excavation_bottom_elev = 19.00
    m6.ground_elev = 20.00        # 地貌低于完成面
    m6.method = "现浇+预制井"
    C.calc_manhole(m6)
    check("完成面高于地貌-井深", m6.total_depth, 2.20, 1e-9)
    check("完成面高于地貌-基坑深度", m6.pit_depth, 1.00, 1e-9)  # 20.00-19.00
    check("完成面高于地貌-基坑挖方", m6.excavation_vol, 2.1 * 2.1 * 1.00, 1e-9)

    # ---------- 6. 边界: 极浅井不崩溃 ----------
    m5 = Manhole()
    m5.mh_id = "J5"
    m5.completion_elev = 18.10
    m5.pipe_invert_elev = 18.00  # 井深=18.10-18.00+0.20=0.30 (极浅)
    m5.method = "砌筑井"
    C.calc_manhole(m5)
    check("浅井不崩", m5.total_depth, 0.30, 1e-9)

    # ---------- 7. 非法输入必须报错 (防止负数) ----------
    bad_cases = 0
    # (a) 地貌低于管内底 -> 埋深为负
    try:
        pb = PipeSection()
        pb.pipe_id = "PB"
        pb.diameter = 400
        pb.length = 50.0
        pb.ground_elev = 18.00
        pb.start_invert = 18.50
        pb.end_invert = 18.50
        pb.cushion_thickness = 0.10
        pb.envelope_thickness = 0.10
        C.calc_pipe(pb)
        print("  - 地貌低于管内底: 未报错 (应报错)")
    except ValidationError:
        bad_cases += 1
    # (b) 检查井完成面低于开挖底 -> 井深为负
    try:
        mb = Manhole()
        mb.mh_id = "MB"
        mb.completion_elev = 18.00
        mb.pipe_invert_elev = 18.50
        C.calc_manhole(mb)
        print("  - 井完成面低于开挖底: 未报错 (应报错)")
    except ValidationError:
        bad_cases += 1
    # (c) 基坑顶面低于开挖底 -> 基坑深度为负
    try:
        mb2 = Manhole()
        mb2.mh_id = "MB2"
        mb2.completion_elev = 20.00
        mb2.pipe_invert_elev = 19.00
        mb2.excavation_bottom_elev = 19.00
        mb2.ground_elev = 18.00   # 地貌低于开挖底
        C.calc_manhole(mb2)
        print("  - 地貌低于开挖底: 未报错 (应报错)")
    except ValidationError:
        bad_cases += 1
    check("非法输入全部拦截", bad_cases, 3)

    # ---------- 8. 土方守恒: 挖方 = 回填 + 包封 + 垫层 ----------
    p8 = PipeSection()
    p8.pipe_id = "P8"
    p8.diameter = 600
    p8.length = 80.0
    p8.ground_elev = 16.00
    p8.start_invert = 14.50
    p8.end_invert = 14.00
    p8.cushion_thickness = 0.15
    p8.envelope_thickness = 0.20
    p8.envelope_material = "混凝土"
    p8.envelope_angle = 270.0
    C.calc_pipe(p8)
    check("土方守恒", p8.excavation_vol,
          p8.backfill_vol + p8.envelope_vol + p8.cushion_vol,
          1e-9)
    check("土方守恒-回填为正", p8.backfill_vol > 0, True)
    check("管段占据>管材消耗", p8.pipe_occupy_vol > p8.pipe_material_vol, True)

    # ---------- 9. 井位地貌自动取自管段 ----------
    # (a) 单段引用 -> 直接取该段地貌
    pa = PipeSection()
    pa.pipe_id = "PA"
    pa.start_mh_id = "JA"
    pa.end_mh_id = "JB"
    pa.diameter = 400
    pa.length = 50.0
    pa.ground_elev = 20.00
    pa.start_invert = 18.50
    pa.end_invert = 18.20
    C.calc_pipe(pa)
    mj = Manhole()
    mj.mh_id = "JA"
    mj.completion_elev = 20.50
    mj.pipe_invert_elev = 18.50
    mj.method = "现浇+预制井"
    C.calc_manhole(mj)
    mj2 = Manhole()
    mj2.mh_id = "JB"
    mj2.completion_elev = 21.00
    mj2.pipe_invert_elev = 18.20
    mj2.method = "现浇+预制井"
    C.calc_manhole(mj2)
    C.assign_manhole_ground([pa], [mj, mj2])
    check("单段引用-井地貌=管段地貌", mj.ground_elev, 20.00, 1e-9)
    check("单段引用-基坑深度", mj.pit_depth, 20.00 - 18.50, 1e-9)

    # (b) 同一井被两段引用 -> 取平均
    pb = PipeSection()
    pb.pipe_id = "PB"
    pb.start_mh_id = "JB"      # 与 PA 共用 JB
    pb.end_mh_id = "JC"
    pb.diameter = 400
    pb.length = 30.0
    pb.ground_elev = 22.00
    pb.start_invert = 18.20
    pb.end_invert = 18.00
    C.calc_pipe(pb)
    mj3 = Manhole()
    mj3.mh_id = "JC"
    mj3.completion_elev = 22.00
    mj3.pipe_invert_elev = 18.00
    mj3.method = "砌筑井"
    C.calc_manhole(mj3)
    C.assign_manhole_ground([pa, pb], [mj, mj2, mj3])
    check("多段引用-井地貌取平均", mj2.ground_elev, (20.00 + 22.00) / 2, 1e-9)
    check("多段引用-单段井不变", mj.ground_elev, 20.00, 1e-9)
    check("多段引用-新井取本段", mj3.ground_elev, 22.00, 1e-9)
    check("多段引用-基坑深度随平均更新",
          mj2.pit_depth, (20.00 + 22.00) / 2 - 18.20, 1e-9)

    # ---------- 10. 浅沟槽不放坡 (海南图集 1、2类土 ≤1.2m) ----------
    psh = PipeSection()
    psh.pipe_id = "PSH"
    psh.start_mh_id = "JS"
    psh.end_mh_id = "JE"
    psh.diameter = 400
    psh.length = 40.0
    psh.ground_elev = 19.00
    psh.start_invert = 18.20
    psh.end_invert = 18.00
    psh.cushion_thickness = 0.10
    psh.envelope_thickness = 0.10
    C.calc_pipe(psh)
    # 开挖深度 = 19.00-18.10(平均内底) + 0.10 + 0.04 = 1.04 <= 1.2 -> 不放坡
    check("浅沟-开挖深度", psh.excavation_depth, 1.04, 1e-9)
    check("浅沟-不放坡K=0", psh.slope_k, 0.00)
    check("浅沟-挖方=直槽", psh.excavation_vol,
          40.0 * psh.trench_width * 1.04, 1e-9)

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("\n失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("全部通过 ✓")


if __name__ == "__main__":
    main()
