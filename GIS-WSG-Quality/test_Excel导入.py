"""
Excel 批量导入专项测试
验证: 导出原始数据 -> 修改 -> 导入 -> 数据一致 (往返 round-trip)
"""
import os
import sys
import tempfile
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import 雨污水管网工程量计算 as mod
from 雨污水管网工程量计算 import App, Manhole, PipeSection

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
    root = tk.Tk()
    root.withdraw()
    app = App(root)

    mod.messagebox.showwarning = lambda t, m=None, **k: None
    mod.messagebox.showinfo = lambda t, m=None, **k: None
    mod.messagebox.showerror = lambda t, m=None, **k: None

    tmp = tempfile.mkdtemp()

    # ---- 1. 造数据 ----
    m = Manhole()
    m.mh_id = "J1"; m.completion_elev = 20.00; m.excavation_bottom_elev = 18.50
    m.pipe_invert_elev = 18.50; m.method = "现浇+预制井"
    app.manholes.append(m)
    app.calc.calc_manhole(m)

    p = PipeSection()
    p.pipe_id = "G1"; p.start_mh_id = "J1"; p.end_mh_id = "J1"
    p.diameter = 800; p.length = 50.0; p.ground_elev = 20.00
    p.start_invert = 18.50; p.end_invert = 18.50
    p.cushion_thickness = 0.10; p.envelope_thickness = 0.15
    p.envelope_material = "砂石料"; p.envelope_angle = 180.0
    p.unit_length = 2500; p.soil_type = mod.Const.DEFAULT_SOIL
    p.trench_width = 2.2      # 自定义
    app.calc.calc_pipe(p, p.trench_width)
    app.pipes.append(p)

    orig = {
        "length": p.length, "trench": p.trench_width,
        "env_th": p.envelope_thickness, "env_ang": p.envelope_angle,
        "env_mat": p.envelope_material, "unit_len": p.unit_length,
        "excav": p.excavation_vol,
    }

    # ---- 2. 导出原始管段 ----
    f_pipe = os.path.join(tmp, "原始管段.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f_pipe
    app.export_raw_pipes()

    f_mh = os.path.join(tmp, "原始检查井.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f_mh
    app.export_raw_manholes()
    mod.filedialog.asksaveasfilename = lambda **k: None

    check("导出-管段文件", os.path.isfile(f_pipe), True)
    check("导出-检查井文件", os.path.isfile(f_mh), True)

    # ---- 3. 清空 ----
    app.pipes.clear()
    app.manholes.clear()
    check("清空-管段=0", len(app.pipes), 0)
    check("清空-井=0", len(app.manholes), 0)

    # ---- 4. 导入检查井 ----
    mod.filedialog.askopenfilename = lambda **k: f_mh
    app.import_manholes_excel()
    check("导入井-井数", len(app.manholes), 1)
    if app.manholes:
        m2 = app.manholes[0]
        check("导入井-编号", m2.mh_id, "J1")
        check("导入井-完成面", m2.completion_elev, 20.00, 1e-9)
        check("导入井-开挖底", m2.excavation_bottom_elev, 18.50, 1e-9)
        check("导入井-做法", m2.method, "现浇+预制井")
        check("导入井-已计算(井深>0)", m2.total_depth > 0, True)

    # ---- 5. 导入管段 ----
    mod.filedialog.askopenfilename = lambda **k: f_pipe
    app.import_pipes_excel()
    mod.filedialog.askopenfilename = lambda **k: None

    check("导入管段-管段数", len(app.pipes), 1)
    if app.pipes:
        q = app.pipes[0]
        check("导入管段-编号", q.pipe_id, "G1")
        check("导入管段-管径", q.diameter, 800)
        check("导入管段-管长", q.length, orig["length"], 1e-9)
        check("导入管段-沟槽底宽", q.trench_width, orig["trench"], 1e-9)
        check("导入管段-包封厚", q.envelope_thickness, orig["env_th"], 1e-9)
        check("导入管段-包封角度", q.envelope_angle, orig["env_ang"], 1e-9)
        check("导入管段-包封材质", q.envelope_material, orig["env_mat"])
        check("导入管段-管节长度", q.unit_length, orig["unit_len"])
        check("导入管段-已计算(挖方>0)", q.excavation_vol > 0, True)
        check("导入管段-挖方与原始一致", q.excavation_vol, orig["excav"], 1e-9)
        check("导入管段-管内底从井取得", q.start_invert, 18.50, 1e-9)
        print(f"      导入后: 底宽={q.trench_width} 包封材质={q.envelope_material} "
              f"挖方={q.excavation_vol:.3f}")

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("Excel 导入往返测试全部通过 ✓")


if __name__ == "__main__":
    main()
