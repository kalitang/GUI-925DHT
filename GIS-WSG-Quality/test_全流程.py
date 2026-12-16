"""
GUI 冒烟测试: 无需人工点击, 自动走完录入->计算->导出全流程
适配新版输入模式:
  1) 先手动添加检查井 (井号/完成面标高/开挖底标高)
  2) 再添加管段 (起始/终点检查井从下拉框选, 手动填管长/起始管内底/管径)
python test_全流程.py
"""
import os
import sys
import tkinter as tk
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import 雨污水管网工程量计算 as M


# 自动关闭弹窗, 避免模态对话框阻塞自动化测试
def _auto_close(*a, **kw):
    return "ok"


M.messagebox.showinfo = _auto_close
M.messagebox.showerror = _auto_close
M.messagebox.showwarning = _auto_close
M.messagebox.askyesno = lambda *a, **kw: True


def add_mh(app, mh_id, finish, eb, method_idx=0):
    """模拟用户手动添加一座检查井"""
    app.e_mh_id.delete(0, tk.END); app.e_mh_id.insert(0, mh_id)
    app.e_mh_finish.delete(0, tk.END); app.e_mh_finish.insert(0, str(finish))
    app.e_mh_eb.delete(0, tk.END); app.e_mh_eb.insert(0, str(eb))
    app.c_mh_method.current(method_idx)
    app.add_manhole()


def main():
    root = tk.Tk()
    root.withdraw()          # 不显示窗口
    app = M.App(root)
    ok = []

    def t(name, cond, extra=""):
        ok.append((name, bool(cond)))
        print(f"[{'PASS' if cond else 'FAIL'}] {name} {extra}")

    # ---- 1. 手动添加 3 座检查井 (各自独立选择做法) ----
    add_mh(app, "J1", "20.00", "18.30", method_idx=0)   # 现浇+预制井
    add_mh(app, "J2", "21.00", "18.00", method_idx=1)   # 现浇+砌筑井
    add_mh(app, "J3", "15.50", "13.30", method_idx=2)   # 砌筑井
    t("添加检查井3座", len(app.manholes) == 3, f"(manholes={len(app.manholes)})")
    t("检查井录入表3行",
      len(app.tree_mh_input.get_children()) == 3,
      f"(rows={len(app.tree_mh_input.get_children())})")

    # ---- 1a. 每座井做法独立 ----
    t("J1做法=现浇+预制井",
      app._find_mh("J1").method == "现浇+预制井",
      f"({app._find_mh('J1').method})")
    t("J2做法=现浇+砌筑井",
      app._find_mh("J2").method == "现浇+砌筑井",
      f"({app._find_mh('J2').method})")
    t("J3做法=砌筑井",
      app._find_mh("J3").method == "砌筑井",
      f"({app._find_mh('J3').method})")
    t("做法下拉框有3个选项",
      len(list(app.c_mh_method["values"])) == 3,
      f"({list(app.c_mh_method['values'])})")

    # ---- 1b. 下拉框已同步已录入的井 ----
    vals = list(app.c_start_mh["values"])
    t("起始井下拉框含J1", "J1" in vals, f"(values={vals})")
    t("终点井下拉框含J2", "J2" in list(app.c_end_mh["values"]))

    # ---- 2. 录入管段 P001 (J1 -> J2, DN400) ----
    app.e_pipe_id.insert(0, "P001")
    app.c_start_mh.set("J1")
    app.c_end_mh.set("J2")
    app.c_diam.current(1)          # DN400
    app.e_length.insert(0, "50")
    app.e_ground.delete(0, tk.END); app.e_ground.insert(0, "20.00")
    app.e_start_inv.delete(0, tk.END); app.e_start_inv.insert(0, "18.50")
    app.e_end_inv.delete(0, tk.END); app.e_end_inv.insert(0, "18.20")
    app.e_cushion.delete(0, tk.END); app.e_cushion.insert(0, "10")
    app.e_env_th.delete(0, tk.END); app.e_env_th.insert(0, "10")
    app.e_env_ang.delete(0, tk.END); app.e_env_ang.insert(0, "270")
    app.add_pipe()
    t("录入管段P001", len(app.pipes) == 1, f"(pipes={len(app.pipes)})")
    t("管段表格1行", len(app.tree_pipe.get_children()) == 1)
    t("检查井工程量表3行", len(app.tree_mh.get_children()) == 3)
    t("合计表有数据", len(app.tree_sum.get_children()) >= 10)

    p1 = app.pipes[0]
    t("管段起终点关联正确",
      p1.start_mh_id == "J1" and p1.end_mh_id == "J2",
      f"({p1.start_mh_id}->{p1.end_mh_id})")
    t("起始管内底=手工输入18.50", abs(p1.start_invert - 18.50) < 1e-9,
      f"({p1.start_invert})")

    # ---- 2b. 井位地貌自动取自管段 ----
    j1 = app._find_mh("J1")
    j2 = app._find_mh("J2")
    j3 = app._find_mh("J3")
    t("J1地貌=管段P001地貌", j1.ground_elev == 20.00, f"({j1.ground_elev})")
    t("J2地貌=管段P001地貌", j2.ground_elev == 20.00, f"({j2.ground_elev})")
    t("基坑深度=地貌-开挖底", abs(j1.pit_depth - (20.00 - 18.30)) < 1e-9,
      f"({j1.pit_depth})")

    # ---- 3. 录入管段 P002 (J3 -> 无终点井, 手工终点内底) ----
    app.e_pipe_id.insert(0, "P002")
    app.c_start_mh.set("J3")
    app.c_end_mh.set("(无)")
    app.e_length.delete(0, tk.END); app.e_length.insert(0, "30")
    app.e_ground.delete(0, tk.END); app.e_ground.insert(0, "15.00")
    app.e_start_inv.delete(0, tk.END); app.e_start_inv.insert(0, "13.50")
    app.e_end_inv.delete(0, tk.END); app.e_end_inv.insert(0, "13.20")
    app.add_pipe()
    t("录入管段P002", len(app.pipes) == 2, f"(pipes={len(app.pipes)})")
    t("J3地貌=管段P002地貌", j3.ground_elev == 15.00, f"({j3.ground_elev})")

    # ---- 4. 导出全流程 ----
    tmp = tempfile.mkdtemp()
    for fname, fn in (("汇总表.xlsx", app.export_summary),
                      ("检查井.xlsx", app.export_manhole),
                      ("材料清单.xlsx", app.export_material),
                      ("计算书.xlsx", app.export_calculation),
                      ("原始管段.xlsx", app.export_raw_pipes),
                      ("原始检查井.xlsx", app.export_raw_manholes)):
        path = os.path.join(tmp, fname)
        # 劫持 filedialog 返回路径
        M.filedialog.asksaveasfilename = lambda **kw: path
        try:
            fn()
            exists = os.path.exists(path)
            size = os.path.getsize(path) if exists else 0
            t(f"导出 {fname}", exists and size > 3000, f"(size={size}B)")
        except Exception as e:
            t(f"导出 {fname}", False, f"异常: {e}")

    # ---- 5. 项目保存/载入 ----
    proj = os.path.join(tmp, "proj.json")
    M.filedialog.asksaveasfilename = lambda **kw: proj
    app.save_project()
    t("保存项目", os.path.exists(proj))
    app.pipes.clear(); app.manholes.clear()
    M.filedialog.askopenfilename = lambda **kw: proj
    app.load_project()
    t("载入项目", len(app.pipes) == 2 and len(app.manholes) == 3,
      f"(pipes={len(app.pipes)}, manholes={len(app.manholes)})")

    # ---- 6. 删除检查井 (未被管段引用的 J3 已被引用, 测试删除管段) ----
    app.tree_pipe.selection_set(app.tree_pipe.get_children()[0])
    app.delete_selected()
    t("删除管段", len(app.pipes) == 1, f"(pipes={len(app.pipes)})")

    # ---- 6b. 双击修改检查井做法 ----
    rows = app.tree_mh_input.get_children()
    target = None
    for r in rows:
        if app.tree_mh_input.item(r, "values")[0] == "J3":
            target = r
            break
    if target:
        app.tree_mh_input.selection_set(target)
        app._edit_manhole_from_tree(None)
        t("载入修改-井号回填", app.e_mh_id.get() == "J3",
          f"({app.e_mh_id.get()})")
        t("载入修改-做法回填", app.c_mh_method.get() == "砌筑井",
          f"({app.c_mh_method.get()})")
        t("进入编辑模式", app._mh_editing is True)
        # 改成 现浇+预制井 后提交 -> 覆盖更新
        app.c_mh_method.current(0)
        app.add_manhole()
        t("修改后做法已更新",
          app._find_mh("J3").method == "现浇+预制井",
          f"({app._find_mh('J3').method})")
        t("井数量不变(覆盖非新增)", len(app.manholes) == 3,
          f"(manholes={len(app.manholes)})")
        t("提交后退出编辑模式", app._mh_editing is False)

    # ---- 7. 清空全部 ----
    app.clear_all()
    t("清空全部", len(app.pipes) == 0 and len(app.manholes) == 0)

    print("\n" + "=" * 60)
    npass = sum(1 for _, v in ok if v)
    print(f"通过 {npass} 项, 失败 {len(ok)-npass} 项")
    if npass != len(ok):
        for n, v in ok:
            if not v:
                print(f"  FAIL: {n}")
        sys.exit(1)
    print("GUI 全流程通过 ✓")
    print(f"导出目录: {tmp}")


if __name__ == "__main__":
    main()
