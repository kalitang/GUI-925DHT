"""
GUI 表格列-数据对齐校验
确保 Treeview 的列定义与插入的数据项数量严格一致(否则列错位)
"""
import os
import sys
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from 雨污水管网工程量计算 import App, Manhole, PipeSection

PASS = []
FAIL = []


def check(name, got, exp):
    ok = got == exp
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got} exp={exp}")


def main():
    root = tk.Tk()
    root.withdraw()
    app = App(root)

    # ---------- 检查井表: 三种做法都要对齐 ----------
    for method in ("现浇+预制井", "现浇+砌筑井", "砌筑井"):
        app.manholes.clear()
        m = Manhole()
        m.mh_id = "J1"
        m.completion_elev = 20.0
        m.excavation_bottom_elev = 18.5
        m.pipe_invert_elev = 18.5
        m.method = method
        app.manholes.append(m)
        app.calc.calc_manhole(m)
        app._refresh_tables()

        cols = app.tree_mh["columns"]
        vals = app.tree_mh.item(app.tree_mh.get_children()[0], "values")
        check(f"检查井表[{method}]-列数=数据数", len(vals), len(cols))
        if len(vals) != len(cols):
            for i, v in enumerate(vals):
                cn = cols[i] if i < len(cols) else "?"
                print(f"     {i}: {cn} = {v}")

    # ---------- 关键列的值是否落在正确位置 ----------
    app.manholes.clear()
    m = Manhole()
    m.mh_id = "J1"
    m.completion_elev = 20.0
    m.excavation_bottom_elev = 18.5
    m.pipe_invert_elev = 18.5
    m.method = "砌筑井"
    app.manholes.append(m)
    app.calc.calc_manhole(m)
    app._refresh_tables()
    cols = list(app.tree_mh["columns"])
    vals = list(app.tree_mh.item(app.tree_mh.get_children()[0], "values"))
    d = dict(zip(cols, vals))

    check("井表-爬梯列位置正确", d["爬梯(个)"], str(m.ladder_count))
    check("井表-抹灰面积列位置正确", d["抹灰面积(m²)"],
          str(round(m.plaster_area, 2)))
    check("井表-混凝土水泥列位置正确", d["混凝土水泥(kg)"],
          str(round(m.concrete_cement, 1)))
    check("井表-砂浆沙列位置正确", d["砂浆沙(kg)"],
          str(round(m.mortar_sand, 1)))
    check("井表-钢筋总计列位置正确", d["钢筋总计(kg)"],
          str(round(m.total_rein_weight, 2)))
    check("井表-做法列位置正确", d["做法"], "砌筑井")
    check("井表-井深列位置正确", d["井深(m)"], str(round(m.total_depth, 2)))

    # ---------- 管段表 ----------
    app.pipes.clear()
    p = PipeSection()
    p.pipe_id = "G1"
    p.start_mh_id = "J1"
    p.end_mh_id = "J1"
    p.diameter = 800
    p.length = 50.0
    p.ground_elev = 20.0
    p.start_invert = 18.5
    p.end_invert = 18.5
    p.trench_width = 1.66
    app.calc.calc_pipe(p, p.trench_width)
    app.pipes.append(p)
    app._refresh_tables()

    cols = app.tree_pipe["columns"]
    vals = app.tree_pipe.item(app.tree_pipe.get_children()[0], "values")
    check("管段表-列数=数据数", len(vals), len(cols))
    d = dict(zip(cols, vals))
    check("管段表-沟槽底宽列", d["沟槽底宽(m)"], str(round(p.trench_width, 2)))
    check("管段表-包封体积列", d["包封体积(m³)"], str(round(p.envelope_vol, 2)))
    check("管段表-管节数列", d["管节数"], str(p.pipe_count))

    # ---------- 汇总表 ----------
    app._refresh_tables()
    cols = app.tree_sum["columns"]
    items = app.tree_sum.get_children()
    check("汇总表-有数据行", len(items) > 0, True)
    if items:
        vals = app.tree_sum.item(items[0], "values")
        check("汇总表-列数=数据数", len(vals), len(cols))

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("表格对齐测试全部通过 ✓")


if __name__ == "__main__":
    main()
