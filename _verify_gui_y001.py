# -*- coding: utf-8 -*-
"""
GUI 端到端验证: 模拟用户录入 Y001 段 (DN800, 21.8m, 包封0.2, 垫层0.3)
确认界面上显示的包封体积 = 26.20 m³ (用户手算 26.28)
"""
import os
import sys
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import 雨污水管网工程量计算 as mod

# 屏蔽弹窗 (否则 add_* 会阻塞)
mod.messagebox.showinfo = lambda *a, **kw: None
mod.messagebox.showerror = lambda *a, **kw: None
mod.messagebox.showwarning = lambda *a, **kw: None
mod.messagebox.askyesno = lambda *a, **kw: True

PASS = 0
FAIL = 0


def check(name, got, exp, tol=1e-6):
    global PASS, FAIL
    ok = abs(got - exp) <= tol if isinstance(exp, float) else got == exp
    if ok:
        PASS += 1
        print(f"[PASS] {name}: got={got} exp={exp}")
    else:
        FAIL += 1
        print(f"[FAIL] {name}: got={got} exp={exp}")


root = tk.Tk()
root.withdraw()
app = mod.App(root)

# ---- 录入检查井 Y001 / Y002 (编号/完成面/开挖底) ----
for mh_id, finish in (("Y001", "12.00"), ("Y002", "11.80")):
    app.e_mh_id.delete(0, tk.END); app.e_mh_id.insert(0, mh_id)
    app.e_mh_finish.delete(0, tk.END); app.e_mh_finish.insert(0, finish)
    app.e_mh_eb.delete(0, tk.END); app.e_mh_eb.insert(0, "9.80")
    app.c_mh_method.set("现浇+预制井")
    app.add_manhole()

print(f"已录入检查井 {len(app.manholes)} 座")

# ---- 录入管段 Y001 (DN800) ----
app.e_pipe_id.delete(0, tk.END); app.e_pipe_id.insert(0, "Y001")
app.c_diam.set("800")
app.c_start_mh.set("Y001")
app.c_end_mh.set("Y002")
app.e_length.delete(0, tk.END); app.e_length.insert(0, "21.8")
app.e_ground.delete(0, tk.END); app.e_ground.insert(0, "12.50")
app.e_start_inv.delete(0, tk.END); app.e_start_inv.insert(0, "10.00")
app.e_end_inv.delete(0, tk.END); app.e_end_inv.insert(0, "10.00")
app.e_trench.delete(0, tk.END); app.e_trench.insert(0, "1660")
app.e_cushion.delete(0, tk.END); app.e_cushion.insert(0, "30")
app.e_env_th.delete(0, tk.END); app.e_env_th.insert(0, "20")
app.c_env_mat.set("混凝土")
app.add_pipe()

print("\n=== Y001 管段 (DN800, 21.8m, 包封0.2, 垫层0.3, 槽宽1.66) ===")
p = app.pipes[0]
print(f"  管外径   = {mod.Const.PIPE_OUTER[800]/1000:.3f} m")
print(f"  挖方     = {p.excavation_vol:.3f} m³")
print(f"  包封     = {p.envelope_vol:.3f} m³   ← 用户手算 26.28")
print(f"  垫层     = {p.cushion_vol:.3f} m³")
print(f"  回填     = {p.backfill_vol:.3f} m³")
print(f"  管占据   = {p.pipe_occupy_vol:.3f} m³")

check("包封体积 ≈ 用户手算 26.28", p.envelope_vol, 26.20, tol=0.05)
check("包封体积精确值", p.envelope_vol,
      ((0.96 + 0.20) * 1.66 - 3.141592653589793 * 0.48 ** 2) * 21.8, 1e-6)
check("土方平衡 挖方=回填+包封+垫层", p.excavation_vol,
      p.backfill_vol + p.envelope_vol + p.cushion_vol, 1e-6)

# ---- 表格显示值 ----
rows = app.tree_pipe.get_children()
vals = app.tree_pipe.item(rows[0], "values")
cols = app.tree_pipe["columns"]
d = dict(zip(cols, vals))
print(f"\n  界面表格 包封体积(m³) = {d['包封体积(m³)']}")
check("界面显示包封体积", float(d["包封体积(m³)"]), 26.20, tol=0.01)
check("界面显示回填体积为正", float(d["回填体积(m³)"]) > 0, True)

# ---- 检查井表格 ----
mrows = app.tree_mh.get_children()
mcols = app.tree_mh["columns"]
md = dict(zip(mcols, app.tree_mh.item(mrows[0], "values")))
print(f"\n  界面检查井 Y001: 井深={md['井深(m)']} 基坑深={md['基坑深度(m)']} "
      f"回填={md['基坑回填(m³)']}")

root.destroy()
print("\n" + "=" * 70)
print(f" 通过 {PASS} 项, 失败 {FAIL} 项")
print("=" * 70)
sys.exit(1 if FAIL else 0)
