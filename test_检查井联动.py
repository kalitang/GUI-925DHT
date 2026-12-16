"""
检查井实时联动计算专项测试
验证: 双击已录入井 -> 修改标高/做法 -> 工程量实时自动重算
"""
import os
import sys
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

    # 屏蔽模态弹窗
    _popup_log = []
    mod.messagebox.showwarning = lambda t, m=None, **k: _popup_log.append(("warn", t, m))
    mod.messagebox.showinfo = lambda t, m=None, **k: _popup_log.append(("info", t, m))
    mod.messagebox.showerror = lambda t, m=None, **k: _popup_log.append(("error", t, m))
    mod.messagebox.askyesno = lambda t, m=None, **k: True

    # ---------- 录入一口井 ----------
    mh = Manhole()
    mh.mh_id = "J1"
    mh.completion_elev = 20.00
    mh.excavation_bottom_elev = 18.50
    mh.pipe_invert_elev = 18.50
    mh.method = "现浇+预制井"
    app.manholes.append(mh)
    app.calc.calc_manhole(mh)
    app._refresh_mh_input_tree()
    app._refresh_mh_dropdowns()

    check("初始-井数", len(app.manholes), 1)
    check("初始-井深", mh.total_depth, 1.70, 1e-9)   # 20.00-18.50+0.20
    d0 = mh.excavation_vol
    print(f"      初始: 井深={mh.total_depth:.3f} 挖方={d0:.3f} 爬梯={mh.ladder_count}")

    # ---------- 双击载入 -> 编辑模式 ----------
    item = app.tree_mh_input.get_children()[0]
    app.tree_mh_input.selection_set(item)
    app._edit_manhole_from_tree(None)
    check("双击后-进入编辑模式", app._mh_editing, True)
    check("双击后-完成面回填", app.e_mh_finish.get(), "20.000")
    check("双击后-开挖底回填", app.e_mh_eb.get(), "18.500")

    # ---------- 修改开挖底标高 -> 井深与挖方实时重算 ----------
    app.e_mh_eb.delete(0, tk.END)
    app.e_mh_eb.insert(0, "17.50")
    app._recalc_editing_mh()
    mh = app.manholes[0]
    check("实时-井深=20-17.5+0.2", mh.total_depth, 2.70, 1e-9)
    check("实时-基坑深度增大", mh.pit_depth, 2.50, 1e-9)
    check("实时-挖方增大", mh.excavation_vol > d0, True)
    check("实时-爬梯数增加", mh.ladder_count, 6)   # ceil(2.70/0.45)=6
    print(f"      改后: 井深={mh.total_depth:.3f} 挖方={mh.excavation_vol:.3f} 爬梯={mh.ladder_count}")

    # ---------- 修改做法 -> 预制节数/体积实时重算 ----------
    app.c_mh_method.set("砌筑井")
    app._recalc_editing_mh()
    mh = app.manholes[0]
    check("实时-做法已切换", mh.method, "砌筑井")
    check("实时-砌筑井无预制圆筒", mh.precast_ring_count, 0)
    check("实时-砌筑井有砌体", mh.masonry_vol > 0, True)
    check("实时-砌筑井有底板钢筋", mh.board_rein_weight > 0, True)
    print(f"      切砌筑井后: 砌体={mh.masonry_vol:.3f} 底板钢筋={mh.board_rein_weight:.1f}kg")

    # ---------- 非法输入: 完成面 <= 开挖底 -> 保留上次有效结果 ----------
    old_depth = mh.total_depth
    app.e_mh_finish.delete(0, tk.END)
    app.e_mh_finish.insert(0, "17.00")   # 17.00 < 17.50 -> 井深负
    app._recalc_editing_mh()
    mh = app.manholes[0]
    check("非法输入-井深保留", mh.total_depth, old_depth, 1e-9)
    check("非法输入-完成面未被写入", mh.completion_elev, 20.00)

    # 恢复
    app.e_mh_finish.delete(0, tk.END)
    app.e_mh_finish.insert(0, "20.00")
    app._recalc_editing_mh()

    # ---------- 半成品输入不崩溃 ----------
    app.e_mh_eb.delete(0, tk.END)
    app.e_mh_eb.insert(0, "17.")
    app._recalc_editing_mh()
    mh = app.manholes[0]
    check("半成品-开挖底不变", mh.excavation_bottom_elev, 17.50)

    # ---------- 保存修改 ----------
    app.e_mh_eb.delete(0, tk.END)
    app.e_mh_eb.insert(0, "18.00")
    app.add_manhole()
    check("保存后-井数仍为1", len(app.manholes), 1)
    check("保存后-开挖底已更新", app.manholes[0].excavation_bottom_elev, 18.00)

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("检查井实时联动测试全部通过 ✓")


if __name__ == "__main__":
    main()
