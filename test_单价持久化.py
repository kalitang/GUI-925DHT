"""
概算单价持久化专项测试
验证: 项目保存时写入单价, 加载时还原, JSON int-key 转 str-key 兼容
"""
import os
import sys
import json
import copy
import tempfile
import tkinter as tk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from 雨污水管网工程量计算 import App, Const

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

    import 雨污水管网工程量计算 as mod
    tmp = os.path.join(tempfile.gettempdir(), "单价持久化测试.json")

    orig_save = mod.filedialog.asksaveasfilename
    orig_open = mod.filedialog.askopenfilename
    orig_info = mod.messagebox.showinfo
    orig_warn = mod.messagebox.showwarning
    orig_err = mod.messagebox.showerror
    mod.filedialog.asksaveasfilename = lambda **kw: tmp
    mod.filedialog.askopenfilename = lambda **kw: tmp
    mod.messagebox.showinfo = lambda *a, **kw: None
    mod.messagebox.showwarning = lambda *a, **kw: None
    mod.messagebox.showerror = lambda *a, **kw: (_ for _ in ()).throw(
        AssertionError(f"弹错误框: {a}"))

    try:
        # ---------- 1. 修改单价后保存 ----------
        app.quote_city = "五指山市"
        app.quote_prices = copy.deepcopy(Const.QUOTE_PRICES_WZS)
        app.quote_prices["pipe_install"][800] = 999   # 改成特殊值便于识别
        app.quote_prices["material_helper"]["砖"] = 1.23

        app.save_project()

        # ---------- 2. 检查 JSON 内容 ----------
        check("保存-文件存在", os.path.exists(tmp), True)
        with open(tmp, "r", encoding="utf-8") as fp:
            data = json.load(fp)
        check("保存-版本号为1.1", data.get("version"), "1.1")
        check("保存-含城市字段", data.get("quote_city"), "五指山市")
        check("保存-含单价字段", "quote_prices" in data, True)
        # JSON int key -> str key
        check("保存-管段单价key为str", "800" in data["quote_prices"]["pipe_install"], True)
        check("保存-管段单价值", data["quote_prices"]["pipe_install"]["800"], 999)
        check("保存-砖单价值", data["quote_prices"]["material_helper"]["砖"], 1.23)

        # ---------- 3. 清空并重新加载 ----------
        app.quote_city = "三亚市"
        app.quote_prices = copy.deepcopy(Const.QUOTE_PRICES_WZS)
        app.quote_prices["pipe_install"][800] = 1

        app.load_project()

        check("加载-城市还原", app.quote_city, "五指山市")
        # 注意: JSON 里 key 是 str, 直接用 int 查会 miss -> 需确认兼容处理
        pipe_prices = app.quote_prices["pipe_install"]
        check("加载-管段单价key兼容str",
              pipe_prices.get(800) or pipe_prices.get("800"), 999)
        check("加载-砖单价还原",
              app.quote_prices["material_helper"]["砖"], 1.23)
        check("加载-未改动的DN600单价保留",
              pipe_prices.get(600) or pipe_prices.get("600"), 120)
        check("加载-未改动的DN800以外DN1000保留",
              pipe_prices.get(1000) or pipe_prices.get("1000"), 220)

        # ---------- 4. 概算可用 ----------
        q = app.calc_quote()
        check("加载后可概算", q["total"] >= 0, True)
        check("加载后总价使用还原后的单价", q["prices"]["pipe_install"].get(800)
              or q["prices"]["pipe_install"].get("800"), 999)

    finally:
        mod.filedialog.asksaveasfilename = orig_save
        mod.filedialog.askopenfilename = orig_open
        mod.messagebox.showinfo = orig_info
        mod.messagebox.showwarning = orig_warn
        mod.messagebox.showerror = orig_err
        if os.path.exists(tmp):
            os.remove(tmp)
        root.destroy()

    print("\n" + "=" * 60)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("单价持久化测试全部通过 ✓")


if __name__ == "__main__":
    main()
