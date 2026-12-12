"""
管段实时联动计算专项测试
验证: 双击表格行进入编辑 -> 修改输入 -> 工程量实时自动重算
"""
import os
import sys
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from 雨污水管网工程量计算 import App, ValidationError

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

    # ---------- 屏蔽模态弹窗(避免测试阻塞) ----------
    import 雨污水管网工程量计算 as mod
    _popup_log = []
    mod.messagebox.showwarning = lambda title, msg=None, **kw: _popup_log.append(("warn", title, msg))
    mod.messagebox.showinfo = lambda title, msg=None, **kw: _popup_log.append(("info", title, msg))
    mod.messagebox.showerror = lambda title, msg=None, **kw: _popup_log.append(("error", title, msg))
    mod.messagebox.askyesno = lambda title, msg=None, **kw: True

    # ---------- 先加入两座检查井(供管段引用) ----------
    from 雨污水管网工程量计算 import Manhole
    for jid, inv in (("J1", 18.50), ("J2", 18.50)):
        mh = Manhole()
        mh.mh_id = jid
        mh.completion_elev = 20.00
        mh.excavation_bottom_elev = inv
        mh.pipe_invert_elev = inv
        mh.method = "现浇+预制井"
        app.manholes.append(mh)
        app.calc.calc_manhole(mh)
    app._refresh_mh_dropdowns()

    # ---------- 准备一条管段 ----------
    app.e_pipe_id.delete(0, tk.END)
    app.e_pipe_id.insert(0, "G1")
    app.c_start_mh.set("J1")
    app.c_end_mh.set("J2")
    app.c_diam.set("400")
    app.e_length.delete(0, tk.END)
    app.e_length.insert(0, "30")
    app.e_ground.delete(0, tk.END)
    app.e_ground.insert(0, "20.00")
    app.e_start_inv.delete(0, tk.END)
    app.e_start_inv.insert(0, "18.50")
    app.e_end_inv.delete(0, tk.END)
    app.e_end_inv.insert(0, "18.50")
    app.add_pipe()

    check("初始-管段数", len(app.pipes), 1)
    p = app.pipes[0]
    check("初始-管长", p.length, 30.0)
    v_excav0 = p.excavation_vol
    v_pipe0 = p.pipe_material_vol
    check("初始-挖方>0", v_excav0 > 0, True)
    print(f"      初始: 挖方={v_excav0:.3f} 管材={v_pipe0:.3f}")

    # ---------- 模拟双击进入编辑 ----------
    item = app.tree_pipe.get_children()[0]
    app.tree_pipe.selection_set(item)
    app._on_pipe_row_dblclick(None)
    check("双击后-进入编辑模式", app._pipe_editing, True)
    check("双击后-编辑索引", app._pipe_edit_idx, 0)

    # ---------- 修改管长 -> 实时重算 ----------
    app.e_length.delete(0, tk.END)
    app.e_length.insert(0, "60")
    app._recalc_editing_pipe()   # 直接触发(绕过防抖计时器)
    p = app.pipes[0]
    check("实时-管长已更新", p.length, 60.0)
    check("实时-挖方翻倍", p.excavation_vol, v_excav0 * 2, 1e-9)
    check("实时-管材翻倍", p.pipe_material_vol, v_pipe0 * 2, 1e-9)
    check("实时-管节数", p.pipe_count, 30)   # 60m / 2m = 30节
    print(f"      改后: 挖方={p.excavation_vol:.3f} 管材={p.pipe_material_vol:.3f}")

    # ---------- 修改管径 -> 实时重算 ----------
    app.c_diam.set("800")
    app._recalc_editing_pipe()
    p = app.pipes[0]
    check("实时-管径已更新", p.diameter, 800)
    # DN800 壁厚60 -> 外径920mm, 管材体积应大于 DN400(外径480mm)
    check("实时-管径增大管材", p.pipe_material_vol > v_pipe0 * 2, True)
    print(f"      改管径后: 管材={p.pipe_material_vol:.3f}")

    # ---------- 修改沟槽底宽 -> 实时重算 ----------
    app.e_trench.delete(0, tk.END)
    app.e_trench.insert(0, "2000")
    app._recalc_editing_pipe()
    p = app.pipes[0]
    check("实时-沟槽底宽已更新", p.trench_width, 2.0)
    check("实时-垫层随底宽变化", p.cushion_vol, 60.0 * 2.0 * 0.10, 1e-9)

    # ---------- 修改地貌标高 -> 埋深变化 ----------
    app.e_ground.delete(0, tk.END)
    app.e_ground.insert(0, "22.00")
    app._recalc_editing_pipe()
    p = app.pipes[0]
    check("实时-地貌已更新", p.ground_elev, 22.0)
    check("实时-埋深=22-18.5", p.bury_depth, 3.5, 1e-9)

    # ---------- 非法输入: 埋深为负 -> 不破坏已有结果 ----------
    old_excav = p.excavation_vol
    app.e_ground.delete(0, tk.END)
    app.e_ground.insert(0, "10.00")   # 地貌 10.00 < 管内底 18.50 -> 埋深负
    app._recalc_editing_pipe()
    p = app.pipes[0]
    check("非法输入-保留上次有效挖方", p.excavation_vol, old_excav, 1e-9)
    check("非法输入-地貌未被写入", p.ground_elev, 22.0)

    # 恢复
    app.e_ground.delete(0, tk.END)
    app.e_ground.insert(0, "22.00")
    app._recalc_editing_pipe()

    # ---------- 输入中途(半成品)不崩溃 ----------
    app.e_length.delete(0, tk.END)
    app.e_length.insert(0, "3.")     # 非法数字
    app._recalc_editing_pipe()
    p = app.pipes[0]
    check("半成品输入-长度不变", p.length, 60.0)

    # ---------- 保存修改: 点击"添加管段"应覆盖而非新增 ----------
    app.e_length.delete(0, tk.END)
    app.e_length.insert(0, "45")
    app.add_pipe()
    check("保存后-管段数仍为1", len(app.pipes), 1)
    check("保存后-长度已更新", app.pipes[0].length, 45.0)
    check("保存后-退出编辑模式", app._pipe_editing, False)
    check("保存后-编辑索引重置", app._pipe_edit_idx, -1)

    # ---------- 删除管段后编辑索引不越界 ----------
    app.tree_pipe.selection_set(app.tree_pipe.get_children()[0])
    app.delete_selected()
    check("删除后-管段数=0", len(app.pipes), 0)
    check("删除后-编辑索引重置", app._pipe_edit_idx, -1)
    check("删除后-无编辑模式", app._pipe_editing, False)

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("实时联动测试全部通过 ✓")


if __name__ == "__main__":
    main()
