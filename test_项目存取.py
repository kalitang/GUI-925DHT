"""
项目保存/加载专项测试
验证: 沟槽底宽等自定义参数能被正确持久化并在加载后重算
"""
import os
import sys
import json
import tempfile
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import 雨污水管网工程量计算 as mod
from 雨污水管网工程量计算 import App, Manhole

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

    # 造一条自定义沟槽底宽 2200mm 的管段
    mh = Manhole()
    mh.mh_id = "J1"
    mh.completion_elev = 20.00
    mh.excavation_bottom_elev = 18.50
    mh.pipe_invert_elev = 18.50
    mh.method = "现浇+预制井"
    app.manholes.append(mh)
    app.calc.calc_manhole(mh)

    from 雨污水管网工程量计算 import PipeSection
    p = PipeSection()
    p.pipe_id = "G1"
    p.start_mh_id = "J1"
    p.end_mh_id = "J1"
    p.diameter = 400
    p.length = 30.0
    p.ground_elev = 20.00
    p.start_invert = 18.50
    p.end_invert = 18.50
    p.cushion_thickness = 0.10
    p.envelope_thickness = 0.10
    p.envelope_material = "混凝土"
    p.envelope_angle = 270.0
    p.unit_length = 2000
    p.soil_type = mod.Const.DEFAULT_SOIL
    p.trench_width = 2.2          # 自定义 2200mm
    app.calc.calc_pipe(p, p.trench_width)
    app.pipes.append(p)

    excav0 = p.excavation_vol
    cush0 = p.cushion_vol
    check("初始-沟槽底宽", p.trench_width, 2.2)
    check("初始-垫层=30×2.2×0.1", cush0, 6.6, 1e-9)
    print(f"      初始: 底宽={p.trench_width}m 挖方={excav0:.3f} 垫层={cush0:.3f}")

    # ---------- 保存 ----------
    tmpdir = tempfile.mkdtemp()
    proj_path = os.path.join(tmpdir, "测试项目.json")

    # 绕过"另存为"文件对话框, 直接指定保存路径
    original_save = mod.filedialog.asksaveasfilename
    mod.filedialog.asksaveasfilename = lambda **kw: proj_path
    app.save_project()
    mod.filedialog.asksaveasfilename = original_save

    check("保存-文件已生成", os.path.isfile(proj_path), True)

    with open(proj_path, "r", encoding="utf-8") as f:
        saved = json.load(f)
    check("保存-管段数", len(saved["pipes"]), 1)
    check("保存-含沟槽底宽字段", "trench_width_mm" in saved["pipes"][0], True)
    check("保存-沟槽底宽值", saved["pipes"][0]["trench_width_mm"], 2200.0, 1e-6)
    print(f"      JSON: trench_width_mm={saved['pipes'][0].get('trench_width_mm')}")

    # ---------- 清空后加载 ----------
    app.pipes.clear()
    app.manholes.clear()
    check("清空-管段数=0", len(app.pipes), 0)

    original_open = mod.filedialog.askopenfilename
    mod.filedialog.askopenfilename = lambda **kw: proj_path
    app.load_project()
    mod.filedialog.askopenfilename = original_open

    check("加载-管段数", len(app.pipes), 1)
    check("加载-检查井数", len(app.manholes), 1)
    p2 = app.pipes[0]
    check("加载-沟槽底宽保留", p2.trench_width, 2.2, 1e-9)
    check("加载-垫层重算一致", p2.cushion_vol, cush0, 1e-9)
    check("加载-挖方重算一致", p2.excavation_vol, excav0, 1e-9)
    check("加载-管材重算", p2.pipe_material_vol > 0, True)
    check("加载-井重算", app.manholes[0].total_depth, 1.70, 1e-9)
    print(f"      加载后: 底宽={p2.trench_width}m 挖方={p2.excavation_vol:.3f}")

    # ---------- 兼容旧项目(无 trench_width_mm 字段) ----------
    legacy_path = os.path.join(tmpdir, "旧项目.json")
    with open(legacy_path, "w", encoding="utf-8") as f:
        legacy = {"version": "1.0", "pipes": [dict(saved["pipes"][0])],
                  "manholes": saved["manholes"]}
        del legacy["pipes"][0]["trench_width_mm"]
        json.dump(legacy, f, ensure_ascii=False)

    app.pipes.clear()
    app.manholes.clear()
    mod.filedialog.askopenfilename = lambda **kw: legacy_path
    app.load_project()
    mod.filedialog.askopenfilename = original_open

    check("旧项目-管段数", len(app.pipes), 1)
    check("旧项目-底宽用默认1660", app.pipes[0].trench_width, 1.66, 1e-9)

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("项目存取测试全部通过 ✓")


if __name__ == "__main__":
    main()
