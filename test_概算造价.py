"""
概算造价专项测试
验证: 概算计算逻辑 (人工机械费 + 辅材费, 主材不计) + Excel 导出
"""
import os
import sys
import tempfile
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from 雨污水管网工程量计算 import App, Manhole, PipeSection, Const

PASS = []
FAIL = []


def check(name, got, exp):
    ok = got == exp
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got} exp={exp}")


def check_close(name, got, exp, tol=0.01):
    ok = abs(got - exp) <= tol
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got:.2f} exp={exp:.2f}")


def build_app(root):
    app = App(root)
    # 3 个检查井: 现浇+预制 / 砌筑 / 现浇+砌筑
    for jid, fin, eb, mth in [
        ("J1", 20.0, 18.5, "现浇+预制井"),
        ("J2", 21.0, 18.0, "砌筑井"),
        ("J3", 19.5, 18.2, "现浇+砌筑井"),
    ]:
        m = Manhole()
        m.mh_id = jid
        m.completion_elev = fin
        m.excavation_bottom_elev = eb
        m.pipe_invert_elev = eb
        m.method = mth
        app.manholes.append(m)
        app.calc.calc_manhole(m)

    # 2 段管
    for pid, d, ln, s_gh, s_inv, e_inv, s_mh, e_mh in [
        ("G1", 800, 50.0, 20.0, 18.5, 18.2, "J1", "J3"),
        ("G2", 600, 40.0, 20.0, 18.2, 18.0, "J3", "J2"),
    ]:
        p = PipeSection()
        p.pipe_id = pid
        p.start_mh_id = s_mh
        p.end_mh_id = e_mh
        p.diameter = d
        p.length = ln
        p.ground_elev = s_gh
        p.start_invert = s_inv
        p.end_invert = e_inv
        p.trench_width = Const.TRENCH_WIDTH_DEFAULT
        app.calc.calc_pipe(p, p.trench_width)
        app.pipes.append(p)

    app.calc.assign_manhole_ground(app.pipes, app.manholes)
    for m in app.manholes:
        app.calc.calc_manhole(m)
    return app


def main():
    root = tk.Tk()
    root.withdraw()
    app = build_app(root)

    q = app.calc_quote()

    # ---------- 1. 单价配置存在性 ----------
    check("配置-城市", q["city"], "五指山市")
    check("配置-管段单价字典非空", len(q["prices"]["pipe_install"]) > 0, True)
    check("配置-检查井单价3种做法",
          sorted(q["prices"]["manhole"].keys()),
          sorted(["现浇+预制井", "现浇+砌筑井", "砌筑井"]))
    check("配置-辅材单价含水泥沙砖爬梯",
          all(k in q["prices"]["material_helper"]
              for k in ["水泥", "沙", "砖", "爬梯"]),
          True)

    # ---------- 2. 人工+机械费计算 ----------
    hp = q["prices"]["pipe_install"]
    exp_pipe = 50.0 * hp[800] + 40.0 * hp[600]
    check_close("人工机械-管段安装费", q["pipe_cost"], exp_pipe)

    mp = q["prices"]["manhole"]
    exp_mh = mp["现浇+预制井"] + mp["砌筑井"] + mp["现浇+砌筑井"]
    check_close("人工机械-检查井安装费", q["manhole_cost"], exp_mh)

    ep = q["prices"]["earthwork"]
    exp_ew = q["exc_vol"] * ep["挖方_普通土"] + q["back_vol"] * ep["回填_原土"]
    check_close("人工机械-土方工程费", q["earthwork_cost"], exp_ew)

    check_close("人工机械-小计",
                q["labor_total"],
                q["pipe_cost"] + q["manhole_cost"] + q["earthwork_cost"])

    # ---------- 3. 辅材费 ----------
    h = q["helper"]
    mh = app.manholes
    exp_brick = sum(m.brick_count for m in mh) * q["prices"]["material_helper"]["砖"]
    check_close("辅材-砖费", h["brick"], exp_brick)

    exp_cement = sum(m.masonry_vol * 200.0 for m in mh) * q["prices"]["material_helper"]["水泥"]
    check_close("辅材-砌筑砂浆水泥费", h["cement"], exp_cement)

    exp_sand = sum(m.masonry_vol * 1500.0 for m in mh) * q["prices"]["material_helper"]["沙"]
    check_close("辅材-砌筑砂浆沙费", h["sand"], exp_sand)

    exp_plaster = sum(m.plaster_area for m in mh) * (
        q["prices"]["material_helper"]["抹灰水泥"] + q["prices"]["material_helper"]["抹灰沙"])
    check_close("辅材-抹灰材料费", h["plaster"], exp_plaster)

    exp_ladder = sum(m.ladder_count for m in mh) * q["prices"]["material_helper"]["爬梯"]
    check_close("辅材-爬梯费", h["ladder"], exp_ladder)

    check_close("辅材-小计", q["helper_cost"],
                h["brick"] + h["cement"] + h["sand"] + h["plaster"] + h["ladder"])

    # ---------- 4. 总价 ----------
    check_close("概算总价", q["total"], q["labor_total"] + q["helper_cost"])

    # ---------- 5. 主材不参与计算 ----------
    # 只有砌筑井用砖; 现浇井 brick_count 应为 0
    cast_j = [m for m in mh if m.method == "现浇+预制井"][0]
    check("主材不计-现浇井砖数为0", cast_j.brick_count, 0)
    # 混凝土用量存在但不参与费用 (无 concrete_cement 项在费用里)
    check("主材不计-费用字典无混凝土项",
          any("混凝土" in k for k in q["helper"].keys()), False)
    check("主材不计-费用字典无钢筋项",
          any("钢筋" in k for k in q["helper"].keys()), False)

    # ---------- 6. 概算导出 Excel ----------
    import 雨污水管网工程量计算 as mod
    out = os.path.join(tempfile.gettempdir(), "概算造价表_测试.xlsx")
    orig_save = mod.filedialog.asksaveasfilename
    orig_info = mod.messagebox.showinfo
    orig_err = mod.messagebox.showerror
    mod.filedialog.asksaveasfilename = lambda **kw: out
    mod.messagebox.showinfo = lambda *a, **kw: None
    mod.messagebox.showerror = lambda *a, **kw: (_ for _ in ()).throw(
        AssertionError(f"导出报错: {a}"))

    try:
        app.export_quote()
        check("导出-文件存在", os.path.exists(out), True)
        check("导出-文件非空", os.path.getsize(out) > 3000, True)

        # 读取验证内容
        from openpyxl import load_workbook
        wb = load_workbook(out)
        check("导出-工作表名", wb.sheetnames[0], "概算造价")
        ws = wb.active
        texts = []
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    texts.append(str(c.value))
        alltext = "\n".join(texts)

        check("导出-含标题", "五指山市雨污水管网工程概算造价表" in alltext, True)
        check("导出-含人工机械费章节", "一、人工+机械费" in alltext, True)
        check("导出-含辅材费章节", "二、辅材费" in alltext, True)
        check("导出-含概算总价", "概算总价（不含主材）" in alltext, True)
        check("导出-说明主材甲方提供",
              "甲方提供，不计入概算" in alltext, True)
        check("导出-含管段安装明细", "四、管段安装明细" in alltext, True)
        check("导出-含检查井安装明细", "五、检查井安装明细" in alltext, True)
        check("导出-含单价取值说明", "六、单价取值说明" in alltext, True)
        check("导出-含砖单价", "0.45" in alltext, True)
        check("导出-含水泥单价", "0.52" in alltext, True)
        check("导出-含DN800单价", "DN800=160" in alltext, True)

        # 总价数值一致
        check("导出-总价数值一致", f"{q['total']:,.2f}" in alltext
              or f"{round(q['total'], 2)}" in alltext, True)

        wb.close()
    finally:
        mod.filedialog.asksaveasfilename = orig_save
        mod.messagebox.showinfo = orig_info
        mod.messagebox.showerror = orig_err
        if os.path.exists(out):
            os.remove(out)

    # ---------- 7. 空数据保护 ----------
    app.pipes.clear()
    app.manholes.clear()
    orig_warn = mod.messagebox.showwarning
    warned = []
    mod.messagebox.showwarning = lambda *a, **kw: warned.append(a)
    try:
        app.show_quote_dialog()
        check("空数据-弹出提示", len(warned) > 0, True)
    finally:
        mod.messagebox.showwarning = orig_warn

    root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("概算造价测试全部通过 ✓")


if __name__ == "__main__":
    main()
