# -*- coding: utf-8 -*-
"""
生成并初始化手工底稿 Excel 模板（manual_data.xlsx）。
用户只需在 Excel 中修改或新增行并保存，再点击网页右上角「采集最新数据」（或运行 立即更新数据.bat），
看板即可自动合并手工数据、重算信号灯与同比/环比变化。
"""
import json
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BASELINE_PATH = os.path.join(BASE_DIR, "data", "baseline_snapshot.json")
EXCEL_PATH = os.path.join(BASE_DIR, "manual_data.xlsx")


def style_sheet(ws, col_widths):
    header_fill = PatternFill(start_color="4F6C77", end_color="4F6C77", fill_type="solid")
    header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10, color="1E2622")
    thin = Side(style="thin", color="D2CDC1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.freeze_panes = "A2"
    for col_idx, width in enumerate(col_widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=len(col_widths)), start=1):
        for cell in row:
            cell.border = border
            if r_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = body_font
                cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24


def build_manual_excel(force=False):
    if os.path.exists(EXCEL_PATH) and not force:
        print(f"已存在手工底稿: {EXCEL_PATH}（如需重置请传 --force）")
        return EXCEL_PATH

    with open(BASELINE_PATH, "r", encoding="utf-8") as f:
        baseline = json.load(f)
    mods = {m["id"]: m for m in baseline["modules"]}

    wb = openpyxl.Workbook()

    # 1. 使用说明页
    ws_guide = wb.active
    ws_guide.title = "使用说明"
    guide_rows = [
        ["项目", "说明"],
        ["文件用途", "本表格用于维护看板中无法全自动获取的【非标/独家行业高频数据】，例如白酒渠道批价、餐饮茶饮月度趋势、酒店周度 RevPAR、量贩零食门店数、宠物进出口月报等。"],
        ["如何更新", "1) 直接在对应工作表中修改数值或追加新一行；2) 按 Ctrl+S 保存并关闭 Excel；3) 在看板网页点击右上角「采集最新数据」（或双击运行 立即更新数据.bat），3 秒内即生效。"],
        ["自动覆盖范围", "宏观利率(8模块)、市场筹码(4模块)、成本期货(8模块) 每天自动从东方财富/新浪财经/中证指数/申万宏源/上交所免费公开接口实时拉取，无需手工填写。"],
        ["信号灯规则", "白酒批价：较上一可比期上涨=利好、下跌=利空；酒店 RevPAR 同比转正=利好、转负=利空；餐饮茶饮趋势表：tone 填 up(红)/down(绿)/flat(灰)/na(无数据)。"],
        ["生鲜乳与生猪", "因农业农村部周报需手工或检索更新，本表提供「生鲜乳与生猪周报」页供随时填入最新一期均价，脚本会自动合并并重算利好/利空信号（价格下跌=成本下降=利好）。"],
        ["数据纪律", "缺失请留空，不要填估算值；请准确填写「数据日期」与「数据来源」，页面将原样溯源展示。"],
    ]
    for r in guide_rows:
        ws_guide.append(r)
    style_sheet(ws_guide, [18, 96])

    # 2. 白酒渠道批价
    ws_bj = wb.create_sheet("白酒渠道批价")
    ws_bj.append(["指标ID", "酒品名称", "公司", "最新批价(元/瓶)", "上期可比批价(元/瓶)", "最新日期", "上期日期", "数据来源", "备注"])
    bj_defaults = [
        ("baijiu_feitian_price", "飞天茅台（53度500ml，原箱）渠道批价", "贵州茅台", 1700, 1680, "2026-12-15", "2026-12-01", "今日酒价（渠道报价）", "原箱口径，不与散瓶混用"),
        ("baijiu_wuliangye_price", "普五（第八代五粮液 52度500ml）渠道批价", "五粮液", 780, 745, "2026-12-14", "2026-11-30", "财闻 / 渠道报价", "第八代普五渠道批价"),
        ("baijiu_guojiao_price", "国窖1573（52度500ml）渠道批价", "泸州老窖", 830, 815, "2026-12-14", "2026-11-30", "财闻 / 渠道报价", "国窖1573经典装渠道批价"),
    ]
    for r in bj_defaults:
        ws_bj.append(list(r))
    style_sheet(ws_bj, [24, 34, 12, 16, 18, 13, 13, 24, 28])

    # 3. 餐饮茶饮月度趋势（热力矩阵表）
    ws_dt = wb.create_sheet("餐饮茶饮月度趋势")
    dt_table = mods["dining_tea"]["tables"][0]
    ws_dt.append(["品牌"] + dt_table["columns"][1:] + ["数据期", "数据来源"])
    # 使用 "文本|tone" 简明语法，用户也可只写纯文本（系统会自动按“增/正/收窄/改善”→up，“滑/负/扩大/缓”→down，“持平”→flat，“—/缺块”→na 智能着色）
    for row in dt_table["rows"]:
        vals = [row["label"]] + [c["text"] for c in row["cells"]] + [dt_table.get("data_date", "2026-11"), "手工维护 / 渠道月度跟踪"]
        ws_dt.append(vals)
    style_sheet(ws_dt, [12] + [13] * (len(dt_table["columns"]) - 1) + [12, 24])

    # 4. 酒店周度跟踪
    ws_ht = wb.create_sheet("酒店周度跟踪")
    ws_ht.append(["指标ID", "指标名称", "城市线级", "最新值(%)", "上期值(%)", "周次/日期", "数据来源"])
    ht_mod = mods["hotels"]
    for m in ht_mod["metrics"]:
        ws_ht.append([
            m["id"], m["label"], m.get("entity", "全国"),
            m["value"], m.get("previous_value"), m.get("data_date", "2026-12-20"),
            m.get("source") or "酒店行业周度数据库（手工维护）"
        ])
    style_sheet(ws_ht, [30, 36, 14, 12, 12, 14, 28])

    # 5. 量贩零食门店数
    ws_sn = wb.create_sheet("量贩零食门店数")
    ws_sn.append(["集团/口径ID", "指标名称", "公司", "披露日期", "门店数(家)", "是否计入走势图(Y/N)", "数据来源"])
    sn_mod = mods["snack_stores"]
    # 导出历史走势点，方便用户不断在底部追加新日期
    for s in sn_mod.get("series", []):
        sid = s["id"]
        corp = "鸣鸣很忙集团" if "mmhm" in sid else "万辰集团"
        label = "鸣鸣很忙集团门店数（已开业）" if "mmhm" in sid else "万辰集团门店数（已开业）"
        for pt in s.get("points", []):
            ws_sn.append([sid, label, corp, pt["label"], pt["values"]["stores"], "Y", "公司公告 / 抖音官方账号 / 研报"])
    # 签约门店
    ws_sn.append(["snack_mmhm_stores_signed", "鸣鸣很忙集团签约门店数（公司公告口径）", "鸣鸣很忙集团", "2026-07-20", 30000, "N", "鸣鸣很忙公司公告（签约口径）"])
    style_sheet(ws_sn, [26, 36, 14, 13, 13, 18, 30])

    # 6. 生鲜乳与生猪周报（农业农村部）
    ws_ag = wb.create_sheet("生鲜乳与生猪周报")
    ws_ag.append(["类型(raw_milk/hog)", "监测周截止日", "主指标均价(元/公斤)", "白条肉出厂价(元/公斤,仅生猪)", "数据来源"])
    milk_pts = mods["cost_raw_milk"]["series"][0]["points"]
    for pt in milk_pts:
        ws_ag.append(["raw_milk", pt["label"], pt["values"]["raw_milk"], None, "中国农业农村部主产省生鲜乳周报"])
    hog_pts = mods["cost_hog"]["series"][0]["points"]
    for pt in hog_pts:
        ws_ag.append(["hog", pt["label"], pt["values"]["hog_spot"], pt["values"]["hog_wholesale"], "农业农村部畜牧兽医局周报"])
    style_sheet(ws_ag, [20, 15, 20, 26, 32])

    # 7. 通用单指标手工覆盖表（可用于随时覆盖任意模块的任意指标，如宠物进出口新月、快递/航空新月等）
    ws_ov = wb.create_sheet("任意指标手工覆盖")
    ws_ov.append(["模块ID", "指标ID", "新数值", "数据日期", "数据来源", "备注(留空不改)"])
    ws_ov.append(["#示例: express", "express_sf_single_ticket", "", "", "", "将第一列#去掉并填入数值即可覆盖任意模块指标"])
    style_sheet(ws_ov, [20, 30, 14, 14, 30, 42])

    wb.save(EXCEL_PATH)
    print(f"成功生成手工底稿 Excel: {EXCEL_PATH}")
    return EXCEL_PATH


if __name__ == "__main__":
    import sys
    build_manual_excel(force="--force" in sys.argv)
