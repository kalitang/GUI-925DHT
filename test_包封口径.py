# -*- coding: utf-8 -*-
"""
专项测试: 包封口径 (2026-12-16 用户手算校核)

用户手算 (Y001 段, DN800):
    管外径 0.96m, 沟槽底宽 1.66m, 包封厚 0.2m, 垫层厚 0.3m, 管长 21.8m
    沟槽体积(1m)  = (管外径 + 管顶厚度) × 沟槽宽 = (0.96+0.2)×1.66 = 1.93 m³
    管体体积(1m)  = π×R外² = π×0.48² = 0.72 m³
    包封(1m)      = 1.93 - 0.72 = 1.21 m³
    21.8m 管段    = 1.21 × 21.8 = 26.28 m³

程序应算出 26.20 m³ (差 0.3% 为手算取整)。
"""
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from 雨污水管网工程量计算 import Calculator, Const, PipeSection, Manhole

PASS = 0
FAIL = 0


def check(name, got, exp, tol=1e-9):
    global PASS, FAIL
    if isinstance(exp, float) and isinstance(got, (int, float)):
        ok = abs(got - exp) <= tol
    else:
        ok = (got == exp)
    if ok:
        PASS += 1
        print(f"[PASS] {name}: got={got} exp={exp}")
    else:
        FAIL += 1
        print(f"[FAIL] {name}: got={got} exp={exp}")


def mk_pipe(dn, length, env_th=0.20, cush=0.30, trench=1.66):
    p = PipeSection()
    p.pipe_id = "T"
    p.diameter = dn
    p.length = length
    p.ground_elev = 10.0
    p.start_invert = 8.0
    p.end_invert = 8.0
    p.cushion_thickness = cush
    p.envelope_thickness = env_th
    p.envelope_material = "混凝土"
    p.envelope_angle = 270.0
    Calculator.calc_pipe(p, trench)
    return p


print("=" * 76)
print(" A. 管外径系列 (GB/T 11836 钢筋混凝土排水管)")
print("=" * 76)
check("DN400 外径", Const.PIPE_OUTER[400], 480)
check("DN600 外径", Const.PIPE_OUTER[600], 720)
check("DN800 外径", Const.PIPE_OUTER[800], 960)
check("DN1000 外径", Const.PIPE_OUTER[1000], 1200)
check("DN400 壁厚", Const.PIPE_WALL[400], 40)
check("DN600 壁厚", Const.PIPE_WALL[600], 60)
check("DN800 壁厚", Const.PIPE_WALL[800], 80)
check("DN1000 壁厚", Const.PIPE_WALL[1000], 100)

print("\n" + "=" * 76)
print(" B. Y001 段 (DN800) 包封量 —— 用户手算 26.28 m³")
print("=" * 76)
p = mk_pipe(800, 21.8)
check("包封体积 ≈ 用户手算", p.envelope_vol, 26.20, tol=0.05)
check("包封体积精确值", p.envelope_vol,
      ((0.96 + 0.20) * 1.66 - math.pi * 0.48 ** 2) * 21.8, 1e-9)

print("\n" + "=" * 76)
print(" C. 用户手算分解式逐项核对 (DN800)")
print("=" * 76)
# 1m 长的沟槽断面
trench_sec = (0.96 + 0.20) * 1.66
pipe_sec = math.pi * 0.48 ** 2
check("沟槽断面(1m)", trench_sec, 1.9256, 1e-9)
check("管体体积(1m)", pipe_sec, 0.7238, tol=5e-5)
check("包封断面(1m)", p.envelope_vol / 21.8, trench_sec - pipe_sec, 1e-9)

print("\n" + "=" * 76)
print(" D. 各管径包封量 (DN800 参数: 槽宽1.66, 包封0.2, 长21.8)")
print("=" * 76)
for dn in (400, 600, 800, 1000):
    pp = mk_pipe(dn, 21.8)
    d_out = Const.PIPE_OUTER[dn] / 1000.0
    exp = ((d_out + 0.20) * 1.66 - math.pi * (d_out / 2) ** 2) * 21.8
    check(f"DN{dn} 包封", pp.envelope_vol, exp, 1e-9)

print("\n" + "=" * 76)
print(" E. 土方平衡 (新口径: 挖方 = 回填 + 包封 + 垫层)")
print("=" * 76)
for dn in (400, 600, 800, 1000):
    pp = mk_pipe(dn, 21.8)
    check(f"DN{dn} 土方平衡", pp.excavation_vol,
          pp.backfill_vol + pp.envelope_vol + pp.cushion_vol, 1e-9)
    check(f"DN{dn} 回填为正", pp.backfill_vol > 0, True)

print("\n" + "=" * 76)
print(" F. 包封厚度线性性 (厚度翻倍, 包封应增加 槽宽×厚×长)")
print("=" * 76)
p10 = mk_pipe(800, 21.8, env_th=0.10)
p20 = mk_pipe(800, 21.8, env_th=0.20)
check("厚度差对应体积", p20.envelope_vol - p10.envelope_vol,
      1.66 * 0.10 * 21.8, 1e-9)

print("\n" + "=" * 76)
print(" G. 槽宽小于管外径时报错")
print("=" * 76)
try:
    mk_pipe(1000, 21.8, trench=1.0)
    check("槽宽<管外径应报错", "未报错", "ValidationError")
except Exception as e:
    check("槽宽<管外径应报错", type(e).__name__, "ValidationError")

print("\n" + "=" * 76)
print(" H. 砌筑井基坑按井身外径 (Φ2.1), 底板混凝土 Φ1.8")
print("=" * 76)
mh = Manhole()
mh.mh_id = "Y1"
mh.completion_elev = 10.0
mh.pipe_invert_elev = 8.0
mh.excavation_bottom_elev = 7.8
mh.ground_elev = 10.5
mh.method = "砌筑井"
Calculator.calc_manhole(mh)
check("砌筑井基坑面积 (Φ2.1)", mh.pit_area, math.pi * 1.05 ** 2, 1e-9)
check("砌筑井底板混凝土 (Φ1.8×0.2)", mh.cast_bottom_vol,
      math.pi * 0.9 ** 2 * 0.2, 1e-9)
check("砌筑井垫层 (Φ1.4×0.2)", mh.cushion_vol,
      math.pi * 0.7 ** 2 * 0.2, 1e-9)
check("基坑回填为正", mh.backfill_vol > 0, True)

print("\n" + "=" * 76)
print(f" 通过 {PASS} 项, 失败 {FAIL} 项")
print("=" * 76)
if FAIL:
    print("有失败项!")
    sys.exit(1)
print("包封口径专项测试全部通过 ✓")
