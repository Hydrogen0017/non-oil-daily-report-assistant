"""
默认基础数据（脱敏演示版）：
44 个示例站点字典（跨系统编码、简称、名称映射、轻油目标、单站月度及累月目标基数）
及 2026 年 12 月示例月初参数。
实际使用时可在软件「月初参数与字典」页签中直接编辑或通过 Excel 模板一键批量导入真实业务数据。
"""

DISTRICTS_CORE = ["南湖片区", "西郊片区", "城东片区"]
DISTRICTS_ALL = ["南湖片区", "西郊片区", "城东片区", "市本部", "商客"]

_CN_NUMS = [
    "", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
    "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十", "二十一",
]


def _build_demo_stations():
    stations = []
    seq = 1

    # 1. 南湖片区（10 站）
    nh_oil = [30.0, 210.0, 42.0, 22.0, 18.0, 155.0, 96.0, 72.0, 38.0, 110.0]
    nh_bt = [7.5, 22.0, 7.8, 6.5, 6.8, 19.5, 11.0, 8.6, 9.2, 10.5]
    nh_pt = [1.25, 3.80, 1.30, 1.10, 1.15, 3.30, 1.85, 1.45, 1.55, 1.75]
    nh_cum_ratio = [0.96, 0.72, 1.05, 0.91, 1.02, 0.94, 0.89, 0.92, 0.90, 1.48]  # 第10站触发累月130%封顶
    for i in range(1, 11):
        cn = _CN_NUMS[i]
        pct = round(nh_bt[i - 1] * 8.4, 2)
        pca = round(pct * nh_cum_ratio[i - 1], 2)
        stations.append({
            "seq": seq,
            "name": f"示范市南湖{cn}站便利店",
            "short_name": f"南湖{cn}",
            "std_code": f"900100{seq:02d}",
            "org_code": f"80010{seq:02d}",
            "district": "南湖片区",
            "aliases": [f"示范南湖{cn}站", f"南湖{cn}站（含网点）"],
            "gas_target": 0.0,
            "diesel_target": 0.0,
            "oil_monthly": nh_oil[i - 1],
            "base_target": nh_bt[i - 1],
            "profit_target": nh_pt[i - 1],
            "prev_cum_target": pct,
            "prev_cum_actual": pca,
        })
        seq += 1

    # 2. 城东片区（21 站）
    cd_oil = [
        380.0, 165.0, 82.0, 58.0, 86.0, 48.0, 105.0, 245.0, 92.0, 360.0,
        70.0, 64.0, 88.0, 76.0, 94.0, 52.0, 112.0, 46.0, 128.0, 56.0, 68.0,
    ]
    cd_bt = [
        34.0, 20.5, 14.0, 9.0, 11.2, 8.0, 12.0, 25.0, 12.5, 32.0,
        9.5, 7.2, 6.8, 10.2, 9.6, 8.8, 9.2, 6.0, 11.5, 8.5, 7.5,
    ]
    cd_pt = [round(x * 0.168, 2) for x in cd_bt]
    cd_cum_ratio = [
        0.86, 0.88, 1.12, 1.46, 0.74, 0.84, 0.88, 0.89, 1.02, 0.72,
        0.95, 0.82, 0.78, 0.91, 1.04, 1.18, 1.42, 0.96, 1.08, 0.85, 0.90,
    ]  # 第4站、第17站触发累月130%封顶
    for i in range(1, 22):
        cn = _CN_NUMS[i]
        pct = round(cd_bt[i - 1] * 8.5, 2)
        pca = round(pct * cd_cum_ratio[i - 1], 2)
        stations.append({
            "seq": seq,
            "name": f"示范市城东{cn}站便利店",
            "short_name": f"城东{cn}",
            "std_code": f"900100{seq:02d}",
            "org_code": f"80010{seq:02d}",
            "district": "城东片区",
            "aliases": [f"示范城东{cn}站", f"城东片区{cn}站"],
            "gas_target": 0.0,
            "diesel_target": 0.0,
            "oil_monthly": cd_oil[i - 1],
            "base_target": cd_bt[i - 1],
            "profit_target": cd_pt[i - 1],
            "prev_cum_target": pct,
            "prev_cum_actual": pca,
        })
        seq += 1

    # 3. 西郊片区（11 站）
    xj_oil = [115.0, 125.0, 32.0, 98.0, 168.0, 112.0, 134.0, 18.0, 145.0, 26.0, 22.0]
    xj_bt = [8.2, 9.6, 5.2, 8.8, 13.5, 11.8, 11.2, 5.0, 10.6, 6.4, 4.8]
    xj_pt = [round(x * 0.17, 2) for x in xj_bt]
    xj_cum_ratio = [1.04, 0.88, 1.45, 0.95, 1.24, 0.92, 0.96, 1.52, 0.90, 1.38, 1.44]
    for i in range(1, 12):
        cn = _CN_NUMS[i]
        pct = round(xj_bt[i - 1] * 8.3, 2)
        pca = round(pct * xj_cum_ratio[i - 1], 2)
        stations.append({
            "seq": seq,
            "name": f"示范市西郊{cn}站便利店",
            "short_name": f"西郊{cn}",
            "std_code": f"900100{seq:02d}",
            "org_code": f"80010{seq:02d}",
            "district": "西郊片区",
            "aliases": [f"示范西郊{cn}站", f"西郊{cn}站（含网点）"],
            "gas_target": 0.0,
            "diesel_target": 0.0,
            "oil_monthly": xj_oil[i - 1],
            "base_target": xj_bt[i - 1],
            "profit_target": xj_pt[i - 1],
            "prev_cum_target": pct,
            "prev_cum_actual": pca,
        })
        seq += 1

    # 4. 市本部 & 商客（2 站）
    stations.append({
        "seq": seq,
        "name": "示范市本部",
        "short_name": "市本部",
        "std_code": f"900100{seq:02d}",
        "org_code": f"80010{seq:02d}",
        "district": "市本部",
        "aliases": ["市本部", "示范市公司"],
        "gas_target": 0.0,
        "diesel_target": 0.0,
        "oil_monthly": 0.0,
        "base_target": 0.0,
        "profit_target": 0.0,
        "prev_cum_target": 0.0,
        "prev_cum_actual": 0.0,
    })
    seq += 1

    stations.append({
        "seq": seq,
        "name": "示范市商客营业厅便利店",
        "short_name": "商客",
        "std_code": f"900100{seq:02d}",
        "org_code": f"80010{seq:02d}",
        "district": "商客",
        "aliases": ["商客营业厅", "示范商客"],
        "gas_target": 0.0,
        "diesel_target": 0.0,
        "oil_monthly": 0.0,
        "base_target": 0.0,
        "profit_target": 0.0,
        "prev_cum_target": 0.0,
        "prev_cum_actual": 0.0,
    })

    return stations


DEFAULT_STATIONS = _build_demo_stations()

DEFAULT_MONTHLY_CONFIG = {
    "config_month": "2026-12",
    "use_district_oil_override": True,
    "districts": {
        "南湖片区": {
            "base_target": 109.4,
            "profit_target": 18.5,
            "prev_cum_target": 918.0,
            "prev_cum_actual": 882.0,
            "district_oil_monthly": 810.0,
        },
        "西郊片区": {
            "base_target": 95.1,
            "profit_target": 16.2,
            "prev_cum_target": 790.0,
            "prev_cum_actual": 835.0,
            "district_oil_monthly": 1015.0,
        },
        "城东片区": {
            "base_target": 273.0,
            "profit_target": 45.8,
            "prev_cum_target": 2320.0,
            "prev_cum_actual": 2110.0,
            "district_oil_monthly": 2480.0,
        },
        "市本部": {
            "base_target": 0.0,
            "profit_target": 0.0,
            "prev_cum_target": 0.0,
            "prev_cum_actual": 0.0,
            "district_oil_monthly": 0.0,
        },
        "商客": {
            "base_target": 0.0,
            "profit_target": 0.0,
            "prev_cum_target": 0.0,
            "prev_cum_actual": 0.0,
            "district_oil_monthly": 0.0,
        },
    },
}

def _build_demo_monthly_ledger():
    """构建脱敏演示版 1-12 月片区及 44 站月度目标与历史实际台账（1-11月历史模拟数据，12月联动实时报表）。"""
    # 各月季节权重（1-12月）
    month_w = [1.05, 0.78, 0.62, 0.54, 0.82, 0.70, 0.68, 0.72, 1.18, 0.88, 0.72, 1.00]
    actual_factors = [0.84, 0.78, 0.94, 1.12, 0.98, 0.65, 1.08, 0.96, 0.92, 0.88, 0.91, 0.0]

    districts = {}
    for d in DISTRICTS_ALL:
        dc = DEFAULT_MONTHLY_CONFIG["districts"].get(d, {})
        bt12 = float(dc.get("base_target", 0.0))
        pt12 = float(dc.get("profit_target", 0.0))
        d_map = {}
        for m in range(1, 13):
            w = month_w[m - 1]
            af = actual_factors[m - 1]
            bt = round(bt12 * w, 2) if m < 12 else round(bt12, 2)
            pt = round(pt12 * w, 2) if m < 12 else round(pt12, 2)
            if d in ("市本部", "商客"):
                ba = round((12.5 if d == "市本部" else 0.65) * w, 2) if m < 12 else 0.0
                pa = round(ba * 0.19, 2) if m < 12 else 0.0
            else:
                ba = round(bt * af, 2) if m < 12 else 0.0
                pa = round(pt * (af * 0.88), 2) if m < 12 else 0.0
            d_map[str(m)] = {
                "base_target": bt,
                "base_actual": ba,
                "profit_target": pt,
                "profit_actual": pa,
            }
        districts[d] = d_map

    stations = {}
    for idx, st in enumerate(DEFAULT_STATIONS):
        bt12 = float(st.get("base_target", 0.0))
        pt12 = float(st.get("profit_target", 0.0))
        st_bias = 0.88 + ((idx * 7) % 11) * 0.032
        s_map = {}
        for m in range(1, 13):
            w = month_w[m - 1]
            af = actual_factors[m - 1]
            bt = round(bt12 * w, 2) if m < 12 else round(bt12, 2)
            pt = round(pt12 * w, 2) if m < 12 else round(pt12, 2)
            ba = round(bt * af * st_bias, 2) if (m < 12 and bt > 0) else 0.0
            pa = round(pt * af * st_bias * 0.90, 2) if (m < 12 and pt > 0) else 0.0
            s_map[str(m)] = {
                "base_target": bt,
                "base_actual": ba,
                "profit_target": pt,
                "profit_actual": pa,
            }
        stations[st["name"]] = s_map

    return {"year": 2026, "districts": districts, "stations": stations}


DEFAULT_MONTHLY_LEDGER = _build_demo_monthly_ledger()
