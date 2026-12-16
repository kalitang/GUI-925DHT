"""
Excel 导出专项测试
验证: 4 个 xlsx 导出文件内容正确(新口径公式、材料明细、钢筋/爬梯/抹灰行)
"""
import os
import sys
import tempfile
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import 雨污水管网工程量计算 as mod
from 雨污水管网工程量计算 import App, Manhole, PipeSection
from openpyxl import load_workbook

PASS = []
FAIL = []


def check(name, got, exp):
    ok = got == exp
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got} exp={exp}")


def dump(path):
    """返回 (标题, 所有单元格文本列表)"""
    wb = load_workbook(path)
    ws = wb.active
    texts = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                texts.append(str(c.value))
    return ws.title, texts


def main():
    root = tk.Tk()
    root.withdraw()
    app = App(root)

    mod.messagebox.showwarning = lambda t, m=None, **k: None
    mod.messagebox.showinfo = lambda t, m=None, **k: None
    mod.messagebox.showerror = lambda t, m=None, **k: None

    # 造数据: 1口现浇+预制井 + 1口砌筑井, 1条管段
    m1 = Manhole()
    m1.mh_id = "J1"; m1.completion_elev = 20.00; m1.excavation_bottom_elev = 18.50
    m1.pipe_invert_elev = 18.50; m1.method = "现浇+预制井"
    app.manholes.append(m1)

    m2 = Manhole()
    m2.mh_id = "J2"; m2.completion_elev = 21.00; m2.excavation_bottom_elev = 18.00
    m2.pipe_invert_elev = 18.00; m2.method = "砌筑井"
    app.manholes.append(m2)

    p = PipeSection()
    p.pipe_id = "G1"; p.start_mh_id = "J1"; p.end_mh_id = "J2"
    p.diameter = 800; p.length = 50.0; p.ground_elev = 20.00
    p.start_invert = 18.50; p.end_invert = 18.00
    p.cushion_thickness = 0.10; p.envelope_thickness = 0.10
    p.envelope_material = "混凝土"; p.envelope_angle = 270.0
    p.unit_length = 2000; p.soil_type = mod.Const.DEFAULT_SOIL
    p.trench_width = 1.66
    app.pipes.append(p)

    app.calc.assign_manhole_ground(app.pipes, app.manholes)
    for pipe in app.pipes:
        app.calc.calc_pipe(pipe, pipe.trench_width)
    for mh in app.manholes:
        app.calc.calc_manhole(mh)

    tmp = tempfile.mkdtemp()

    # ---- 1. 汇总表 ----
    f1 = os.path.join(tmp, "汇总表.xlsx")
    orig = mod.filedialog.asksaveasfilename
    mod.filedialog.asksaveasfilename = lambda **k: f1
    app.export_summary()
    mod.filedialog.asksaveasfilename = orig
    title, txt = dump(f1)
    check("汇总表-生成", os.path.isfile(f1), True)
    check("汇总表-含计算口径说明",
          any("【计算口径】" in t for t in txt), True)
    check("汇总表-包封满浇口径",
          any("管道四周及顶部满浇" in t for t in txt), True)
    check("汇总表-管外径公式",
          any("公称直径 + 壁厚×2" in t for t in txt), True)
    print(f"      汇总表: {len(txt)} 个单元格")

    # ---- 2. 材料采购清单 ----
    f2 = os.path.join(tmp, "材料清单.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f2
    app.export_material()
    mod.filedialog.asksaveasfilename = orig
    title, txt = dump(f2)
    check("材料清单-生成", os.path.isfile(f2), True)
    check("材料清单-含材料用量明细节",
          any("六、材料用量明细" in t for t in txt), True)
    check("材料清单-含水泥(混凝土)",
          any("水泥(混凝土)" in t for t in txt), True)
    check("材料清单-含沙(混凝土)",
          any("沙(混凝土)" in t for t in txt), True)
    check("材料清单-含钢筋行",
          any("钢筋(Φ12/Φ14)" in t for t in txt), True)
    check("材料清单-含爬梯行",
          any(t == "爬梯" for t in txt), True)
    check("材料清单-含抹灰面积行",
          any(t == "抹灰面积" for t in txt), True)
    print(f"      材料清单: {len(txt)} 个单元格")

    # ---- 3. 计算书 ----
    f3 = os.path.join(tmp, "计算书.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f3
    app.export_calculation()
    mod.filedialog.asksaveasfilename = orig
    title, txt = dump(f3)
    check("计算书-生成", os.path.isfile(f3), True)
    check("计算书-包封公式为满浇",
          any("V = [(D外+δ)×B - π×R外²]×L" in t for t in txt), True)
    check("计算书-基坑350工作面",
          any("井外廓+350工作面" in t for t in txt), True)
    check("计算书-含爬梯行",
          any("ceil(井深 / 0.45)" in t for t in txt), True)
    check("计算书-含抹灰面积行",
          any("抹灰面积" in t for t in txt), True)
    check("计算书-含砌筑井Φ14底板钢筋",
          any("Φ14@150 双层双向" in t for t in txt), True)
    check("计算书-含现浇井Φ12井壁钢筋",
          any("双层双向 Φ12@150" in t for t in txt), True)
    print(f"      计算书: {len(txt)} 个单元格")

    # ---- 4. 检查井明细 ----
    f4 = os.path.join(tmp, "检查井明细.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f4
    app.export_manhole()
    mod.filedialog.asksaveasfilename = orig
    check("检查井明细-生成", os.path.isfile(f4), True)
    title, txt = dump(f4)
    check("检查井明细-含钢筋列",
          any("井壁钢筋(kg)" in t for t in txt), True)
    check("检查井明细-含爬梯列",
          any(t == "爬梯(个)" for t in txt), True)
    check("检查井明细-含抹灰面积列",
          any(t == "抹灰面积(m²)" for t in txt), True)
    check("检查井明细-含口径说明",
          any("【计算口径】" in t for t in txt), True)
    print(f"      检查井明细: {len(txt)} 个单元格")

    # ---- 5. 原始数据导出 ----
    f5 = os.path.join(tmp, "原始管段.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: f5
    app.export_raw_pipes()
    mod.filedialog.asksaveasfilename = orig
    check("原始管段-生成", os.path.isfile(f5), True)
    title, txt = dump(f5)
    check("原始管段-含沟槽底宽列",
          any("沟槽底宽" in t for t in txt), True)
    print(f"      原始管段: {len(txt)} 个单元格")

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("Excel 导出测试全部通过 ✓")


if __name__ == "__main__":
    main()
