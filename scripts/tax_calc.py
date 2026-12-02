"""小规模纳税人季度/年度各税种申报草稿测算：读取 ledger.py 的结果 JSON（及可选的 invoices.py 汇总），
输出增值税及附加、企业所得税季度预缴（A200000）、印花税及文化事业建设费的填报参考数。

用法:
  python -I tax_calc.py --result 结果.json [--invoices 发票.json] [--out 税务测算.json]
                        [--vat-rate 0.01] [--vat-exempt-limit 300000]
                        [--city-tax-rate 0.07] [--no-six-tax-half]
                        [--prior-loss 0] [--cit-paid 0] [--ad-revenue 0]

说明:
  - 默认参数按财政部 税务总局公告 2023 年第 12 号、第 19 号（执行至 2027-12-31）：
    1) 小规模纳税人按季销售额 ≤ 30 万元免征增值税（不含已开具专用发票部分），3% 征收率减按 1%；
    2) 小规模纳税人“六税两费”减半征收；
    3) 小型微利企业年应纳税所得额 ≤ 300 万元，减按 25% 计入、按 20% 税率（实际 5%）。
  - 测算结果仅供申报前核对参考，实际适用政策与申报表栏次以主管电子税务局为准。
"""
import argparse
import json
from decimal import Decimal, ROUND_HALF_UP


Z = Decimal("0")


def D(x):
    return Decimal(str(x if x not in (None, "") else 0))


def q(x):
    return float(Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def calc_vat(inv_data, is_period, vat_rate, exempt_limit, city_rate, six_half):
    """测算小规模纳税人季度增值税及附加税费。"""
    special_sales = Z
    normal_sales = Z
    special_tax = Z
    has_inv = inv_data is not None

    if inv_data:
        for inv in inv_data.get("开出", []):
            amt = D(inv.get("金额", 0))
            tax = D(inv.get("税额", 0))
            kind = str(inv.get("票种", ""))
            if "专" in kind:
                special_sales += amt
                special_tax += tax
            else:
                normal_sales += amt

    # 账面本期营业收入（利润表行次 1）
    book_rev = D(is_period.get("1", is_period.get(1, 0)))
    invoiced_total = special_sales + normal_sales
    uninvoiced = max(Z, book_rev - invoiced_total) if has_inv else book_rev
    total_sales = special_sales + normal_sales + uninvoiced

    # 普票 + 未开票部分是否免税
    exempt_normal = total_sales <= exempt_limit
    taxable_normal = Z if exempt_normal else (normal_sales + uninvoiced)
    vat_normal = taxable_normal * vat_rate
    # 专票部分按票面税额或适用征收率计税
    vat_special = special_tax if special_tax > Z else (special_sales * vat_rate)
    vat_payable = vat_normal + vat_special

    # 附加税费：城建税 + 教育费附加(3%) + 地方教育附加(2%)
    # 季度销售额 ≤ 30 万免征教育费附加与地方教育附加
    half_factor = Decimal("0.5") if six_half else Decimal("1")
    city_tax = vat_payable * city_rate * half_factor
    edu_exempt = total_sales <= exempt_limit
    edu_tax = Z if edu_exempt else vat_payable * Decimal("0.03") * half_factor
    local_edu_tax = Z if edu_exempt else vat_payable * Decimal("0.02") * half_factor
    surcharge_total = city_tax + edu_tax + local_edu_tax

    notes = []
    if total_sales == Z:
        notes.append("本期无应税销售额，仍须在征期内完成增值税及附加税费零申报。")
    elif exempt_normal and special_sales == Z:
        notes.append(f"本期不含税销售额 {q(total_sales)} ≤ {q(exempt_limit)}，享受小规模纳税人免征增值税政策（须按期申报免税销售额）。")
    elif exempt_normal and special_sales > Z:
        notes.append(f"本期总销售额 ≤ {q(exempt_limit)}，普票/未开票部分免税，但已开具专票部分 {q(special_sales)} 须缴纳增值税 {q(vat_special)}。")
    else:
        notes.append(f"本期不含税销售额 {q(total_sales)} 超过免税门槛 {q(exempt_limit)}，须全额按适用征收率申报缴税。")
    if has_inv and book_rev != invoiced_total:
        notes.append(f"账面本期营业收入 {q(book_rev)} 与开票不含税额 {q(invoiced_total)} 存在差额 {q(book_rev - invoiced_total)}，请核对未开票收入或跨期收入。")

    return {
        "账面本期营业收入": q(book_rev),
        "开具专票不含税销售额": q(special_sales),
        "开具普票不含税销售额": q(normal_sales),
        "推算未开票销售额": q(uninvoiced),
        "合计应税销售额": q(total_sales),
        "是否触发免税门槛": exempt_normal,
        "应纳增值税": q(vat_payable),
        "城市维护建设税": q(city_tax),
        "教育费附加": q(edu_tax),
        "地方教育附加": q(local_edu_tax),
        "附加税费合计": q(surcharge_total),
        "增值税及附加合计": q(vat_payable + surcharge_total),
        "提示": notes,
    }


def calc_cit(is_ytd, prior_loss, cit_paid):
    """测算企业所得税季度预缴（A200000，小型微利企业口径）。"""
    rev = D(is_ytd.get("1", is_ytd.get(1, 0)))
    cost = D(is_ytd.get("2", is_ytd.get(2, 0)))
    profit = D(is_ytd.get("30", is_ytd.get(30, 0)))
    entertainment = D(is_ytd.get("16", is_ytd.get(16, 0)))
    fine = D(is_ytd.get("29", is_ytd.get(29, 0)))

    taxable = max(Z, profit - prior_loss)
    if taxable <= Z:
        cit_total = Z
        rate_desc = "本年累计亏损（应纳所得税额 0，仍须按期零申报）"
    elif taxable <= Decimal("3000000"):
        cit_total = taxable * Decimal("0.05")
        rate_desc = "小型微利企业优惠（减按 25% 计入、20% 税率，实际税负 5%）"
    else:
        cit_total = taxable * Decimal("0.25")
        rate_desc = "超过 300 万元，按 25% 税率（请核实小微条件及其他税收优惠）"

    cit_due = max(Z, cit_total - cit_paid)
    notes = [rate_desc]
    if entertainment > Z:
        notes.append(f"本年累计业务招待费 {q(entertainment)} 元：季度预缴按账面利润填报，年度汇算清缴时须按发生额 60% 与营业收入 0.5% 孰低做纳税调增。")
    if fine > Z:
        notes.append(f"本年累计滞纳金/罚款 {q(fine)} 元：年度汇算清缴时不得税前扣除，须做纳税调增。")

    return {
        "本年累计营业收入": q(rev),
        "本年累计营业成本": q(cost),
        "本年累计利润总额": q(profit),
        "拟弥补以前年度亏损": q(prior_loss),
        "预缴应纳税所得额": q(taxable),
        "本年累计应纳所得税额": q(cit_total),
        "本年已预缴所得税额": q(cit_paid),
        "本期应补退企业所得税": q(cit_due),
        "提示": notes,
    }


def calc_stamp(flows, is_period, six_half):
    """核对资金账簿印花税（实收资本/资本公积增加额）及合同印花税提醒。"""
    cap_increase = Z
    for acc, v in flows.items():
        base = acc.split("-")[0].split("—")[0].strip()
        if base in ("实收资本", "股本", "资本公积"):
            cap_increase += max(Z, D(v.get("贷", 0)) - D(v.get("借", 0)))

    half_factor = Decimal("0.5") if six_half else Decimal("1")
    fund_stamp = cap_increase * Decimal("0.00025") * half_factor
    booked_stamp = D(is_period.get("9", is_period.get(9, 0)))

    notes = []
    if cap_increase > Z:
        notes.append(f"本期实收资本/资本公积净增加 {q(cap_increase)} 元，测算资金账簿印花税 {q(fund_stamp)} 元（税率 0.025%{' × 六税两费减半' if six_half else ''}）。注意核对税务局认定的营业账簿印花税申报周期（按年或按次）。")
    else:
        notes.append("本期无实收资本/资本公积增加，资金账簿无新增应税金额。")
    if abs(fund_stamp - booked_stamp) > Decimal("0.005"):
        notes.append(f"利润表第 9 行（印花税等）本期发生额为 {q(booked_stamp)} 元，与测算资金账簿印花税 {q(fund_stamp)} 元存在差额，请核对是否含合同印花税或尚未计提。")
    notes.append("请同步核对本期新签应税合同（买卖合同 0.03%、技术合同 0.03%、租赁合同 0.1% 等，小规模纳税人减半），按税费种认定周期（通常按季）申报。")

    return {
        "本期实收资本及资本公积净增加": q(cap_increase),
        "测算资金账簿印花税": q(fund_stamp),
        "账面本期印花税等（利润表第9行）": q(booked_stamp),
        "提示": notes,
    }


def calc_culture(ad_revenue, six_half):
    """测算广告业文化事业建设费（若税务局已核定该税费种）。"""
    half_factor = Decimal("0.5") if six_half else Decimal("1")
    fee = ad_revenue * Decimal("0.03") * half_factor
    note = (
        "本期无广告发布/娱乐应税收入；如税费种认定中包含文化事业建设费，仍须按季零申报。"
        if ad_revenue == Z
        else f"按广告应税收入 {q(ad_revenue)} 元测算，实际减免比例以当地现行有效政策为准。"
    )
    return {
        "广告应税计费销售额": q(ad_revenue),
        "测算文化事业建设费": q(fee),
        "提示": [note],
    }


def main():
    ap = argparse.ArgumentParser(description="小规模纳税人季度/年度各税种申报草稿测算")
    ap.add_argument("--result", required=True, help="ledger.py 输出的结果 JSON 路径")
    ap.add_argument("--invoices", help="可选：invoices.py 输出的发票汇总 JSON 路径")
    ap.add_argument("--out", help="可选：输出测算结果 JSON 路径")
    ap.add_argument("--vat-rate", type=float, default=0.01, help="小规模增值税适用征收率（默认 0.01）")
    ap.add_argument("--vat-exempt-limit", type=float, default=300000.0, help="按季免税销售额门槛（默认 300000）")
    ap.add_argument("--city-tax-rate", type=float, default=0.07, help="城建税税率（市区 0.07 / 县镇 0.05 / 其他 0.01）")
    ap.add_argument("--no-six-tax-half", action="store_true", help="关闭小规模纳税人“六税两费”减半")
    ap.add_argument("--prior-loss", type=float, default=0.0, help="已核实的可弥补以前年度亏损")
    ap.add_argument("--cit-paid", type=float, default=0.0, help="本年度累计已预缴企业所得税")
    ap.add_argument("--ad-revenue", type=float, default=0.0, help="本期广告业文化事业建设费计费销售额")
    a = ap.parse_args()

    res = json.load(open(a.result, encoding="utf-8"))
    inv = json.load(open(a.invoices, encoding="utf-8")) if a.invoices else None
    six_half = not a.no_six_tax_half

    is_p = res.get("利润表", {}).get("本期", {})
    is_ytd = res.get("利润表", {}).get("本年累计", {})
    flows = res.get("科目发生额", {})

    out = {
        "公司": res.get("公司", {}),
        "所属期": res.get("所属期", {}),
        "增值税及附加": calc_vat(inv, is_p, D(a.vat_rate), D(a.vat_exempt_limit), D(a.city_tax_rate), six_half),
        "企业所得税季度预缴": calc_cit(is_ytd, D(a.prior_loss), D(a.cit_paid)),
        "印花税": calc_stamp(flows, is_p, six_half),
        "文化事业建设费": calc_culture(D(a.ad_revenue), six_half),
    }

    if a.out:
        json.dump(out, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    p = out["所属期"]
    print(f"== 税务申报草稿测算（{p.get('起', '')} 至 {p.get('止', '')}）")
    v = out["增值税及附加"]
    print(f"-- 增值税及附加：合计应税销售额 {v['合计应税销售额']} | 应纳增值税 {v['应纳增值税']} | 附加税费 {v['附加税费合计']} | 合计 {v['增值税及附加合计']}")
    for m in v["提示"]:
        print(f"   * {m}")
    c = out["企业所得税季度预缴"]
    print(f"-- 企业所得税预缴（A200000）：本年累计营收 {c['本年累计营业收入']} | 利润总额 {c['本年累计利润总额']} | 本期应补退 {c['本期应补退企业所得税']}")
    for m in c["提示"]:
        print(f"   * {m}")
    st = out["印花税"]
    print(f"-- 印花税：实收资本/资本公积净增 {st['本期实收资本及资本公积净增加']} | 测算资金账簿印花税 {st['测算资金账簿印花税']} | 账面第9行 {st['账面本期印花税等（利润表第9行）']}")
    for m in st["提示"]:
        print(f"   * {m}")
    cu = out["文化事业建设费"]
    print(f"-- 文化事业建设费：计费额 {cu['广告应税计费销售额']} | 测算费额 {cu['测算文化事业建设费']}")
    for m in cu["提示"]:
        print(f"   * {m}")


if __name__ == "__main__":
    main()
