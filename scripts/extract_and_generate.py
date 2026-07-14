#!/usr/bin/env python3
"""
公司数据BI看板 - 数据提取与看板生成脚本（v2 演讲版）
从Excel产品周汇报跟踪表提取数据，生成单文件可转发的HTML BI看板。
支持两种Excel格式：
  - 旧格式：整体/二级品类/各国家子表
  - 新格式：YYYYMM-二级/YYYYMM-三级/主要问题-抓手

用法: python extract_and_generate.py <excel_path> [output_dir] [--title "标题"] [--date "日期范围"]
"""
import sys, os, json, re, hashlib
from datetime import datetime
import openpyxl

# ============================================================
# 列名别名配置（用于表头自动匹配）
# ============================================================
COLUMN_ALIASES = {
    'region':         ['区域', '国家', 'Region', '国家2'],
    'category':       ['品类', '产品', '产品名', 'Category', '三级品类', '二级品类'],
    'sales':          ['销量', 'Sales', '周销量'],
    'orders':         ['订单', 'Orders'],
    'sales2025':      ['2025年销售额', '2025销售额', 'Sales2025'],
    'sales2026':      ['2026年销售额', '2026销售额', '2026年销售额-实际', 'Sales2026'],
    'yoyGrowth':      ['同比增速', 'YoY', '增速'],
    'profitRate':     ['利润率', 'ProfitRate'],
    'acoas':          ['ACOAS', 'acoas', 'Acoas'],
    'headFreightRate':['头程费率', '头程'],
    'storageRate':    ['仓储费率', '仓储'],
    'fbaRate':        ['FBA费率', 'FBA'],
    'costRate':       ['成本费率', '成本'],
    'returnRate':     ['退货率', 'ReturnRate'],
    'refundRate':     ['退款率', 'RefundRate'],
    'commissionRate': ['佣金费率', '佣金'],
    'ctr':            ['CTR', 'ctr', '广告CTR', '周点击率'],
    'cvr':            ['CVR', 'cvr', '广告CVR', '周转化率'],
    'acos':           ['ACOS', 'acos', '广告ACOS'],
    'tacos':          ['TACOS', 'tacos', '周Tacos'],
    'pledgeRate':     ['质押率', '滞压率', '实际质押率', '实际滞压率', '实际滞压率近7天', 'PledgeRate'],
    'budgetPledgeRate':['预算质押率', '预算质押', '预算滞压率', '未来预算滞压率', '未来预算滞压率120天'],
    'stockDays':      ['库存可售天数', '库存天数', 'StockDays', '备货可售天数'],
    'productRole':    ['产品角色'],
    'businessPosition':['业务定位'],
    'productGrade':   ['产品定级'],
    'weeklyImpression':['周曝光'],
    'weeklyClicks':   ['周点击'],
    'weeklyAdSales':  ['周广告销量'],
    'budgetTarget':   ['预算销售额目标', '预算目标'],
    'achievementRate':['实际达成%', '达成率'],
    'owner':          ['负责人'],
    'northStar':      ['北极星指标'],
    'strategy':       ['策略'],
    'operationAction':['运营抓手'],
    'marketingAction':['营销抓手'],
    'inventoryPlan':  ['库存处理方案'],
}

# 默认列索引 fallback（当表头匹配失败时使用）
DEFAULT_COLS = {
    'region': 0, 'category': 1, 'sales': 2, 'orders': 3,
    'sales2025': 5, 'sales2026': 6, 'yoyGrowth': 7, 'profitRate': 8,
    'acoas': 9, 'headFreightRate': 10, 'storageRate': 11,
    'fbaRate': 12, 'costRate': 13, 'returnRate': 14, 'refundRate': 15,
    'commissionRate': 16, 'ctr': 28, 'cvr': 29, 'acos': 31, 'tacos': 32,
    'pledgeRate': 22, 'budgetPledgeRate': 21,
    'stockDays': 34, 'productRole': 35, 'businessPosition': 36, 'productGrade': 37,
    'weeklyImpression': 26, 'weeklyClicks': 27, 'weeklyAdSales': 30,
    'budgetTarget': 24, 'achievementRate': 25, 'owner': 39,
    'northStar': 41, 'strategy': 45, 'operationAction': 42, 'marketingAction': 43,
}

# 已知的非数据 sheet
NON_DATA_SHEETS = {
    '整体', '二级品类', '三级品类', '汇总', '说明', 'Summary',
    '模版', '预算表', '订单利润', '预算-汇总',
    '2026年5月原始数据', '2025周报原始数据', '2026周报原始数据',
    '主要问题-抓手',
}


def sf(v):
    """Safe float conversion"""
    if v is None:
        return None
    s = str(v).strip()
    if s in ('', '#DIV/0!', '#REF!', '#VALUE!', 'None', '#N/A', '-'):
        return None
    try:
        return float(s)
    except:
        return None


def ss(v):
    """Safe string"""
    return str(v).strip() if v else ''


def pct(v, digits=1):
    """Format decimal ratio as percentage string."""
    if v is None:
        return '/'
    try:
        return f"{float(v) * 100:.{digits}f}%"
    except Exception:
        return '/'


def num(v, digits=0):
    """Format number for decision text."""
    if v is None:
        return '/'
    try:
        return f"{float(v):,.{digits}f}"
    except Exception:
        return str(v)


def get_quadrant_id(profit_rate, yoy_growth):
    """Return H0/H1/H2/H3 quadrant id using dashboard rules."""
    pr = profit_rate if profit_rate is not None else None
    gr = yoy_growth if yoy_growth is not None else None
    if pr is None or gr is None:
        return 'H3'
    if pr >= 0.15 and gr >= 0:
        return 'H2'
    if pr < 0.10 and gr < 0:
        return 'H0'
    if gr < 0:
        return 'H1'
    if pr >= 0 and gr >= 0:
        return 'H3'
    return 'H3'


def classify_issues(p):
    """Classify product issues into stable AI-readable enums."""
    issues = []
    profit = p.get('profitRate')
    acos = p.get('acos')
    cvr = p.get('cvr')
    yoy = p.get('yoyGrowth')
    ret = p.get('returnRate')
    pledge = p.get('pledgeRate')
    budget_pledge = p.get('budgetPledgeRate')

    if profit is not None and profit < 0.18:
        issues.append('profit_low')
    if acos is not None and acos > 0.30:
        issues.append('acos_high')
    if cvr is not None and cvr < 0.06:
        issues.append('cvr_low')
    if yoy is not None and yoy < 0:
        issues.append('yoy_negative')
    if ret is not None and ret > 0.08:
        issues.append('return_high')
    if (pledge is not None and pledge > 0) or (budget_pledge is not None and budget_pledge > 0):
        issues.append('pledge_high')
    stock_days = p.get('stockDays')
    if stock_days is not None and stock_days > 120:
        issues.append('inventory_slow')
    return issues


def strip_playbook_refs(text):
    """Remove internal playbook/reference IDs from user-facing strategy text."""
    if text is None:
        return text
    s = str(text)
    s = re.sub(r'\s*\[[^\]]*(?:PLAY|AMZ)-[A-Z0-9_-]+[^\]]*\]', '', s, flags=re.I)
    s = re.sub(r'\b(?:PLAY|AMZ)-[A-Z0-9_-]+\b', '', s, flags=re.I)
    s = re.sub(r'[ \t]{2,}', ' ', s)
    s = re.sub(r' *，', '，', s)
    s = re.sub(r' *；', '；', s)
    return s.strip()


def build_actions(p, issues):
    """Build executable action objects for decision modules; internal references are never shown in HTML."""
    actions = []
    acos = p.get('acos')
    profit = p.get('profitRate')
    yoy = p.get('yoyGrowth')
    ret = p.get('returnRate')
    pledge = p.get('pledgeRate')
    budget_pledge = p.get('budgetPledgeRate')
    sales2026 = p.get('sales2026') or 0

    if 'acos_high' in issues:
        if acos is not None and acos > 0.45:
            actions.append({'type': 'bid_down', 'param': '-15% ~ -20%', 'reviewDays': 7})
            actions.append({'type': 'budget_guardrail', 'param': '高ACOS活动预算 -10% ~ -20%，先拆出达标词', 'reviewDays': 7})
        else:
            actions.append({'type': 'bid_down', 'param': '-8% ~ -12%', 'reviewDays': 7})
        actions.append({'type': 'negative_check', 'param': '搜索词花费≥1.5×目标CPA且0转化 → 否定候选', 'reviewDays': 7})

    if profit is not None and profit < 0.10:
        actions.append({'type': 'stop_loss', 'param': '暂停/压缩低效广告；只保留有订单且ACOS达标词', 'reviewDays': 7})
    elif 'profit_low' in issues and 'acos_high' not in issues:
        actions.append({'type': 'profit_repair', 'param': '复核头程/FBA/佣金费率；广告预算向利润率≥18%产品转移≤15%', 'reviewDays': 14})

    if 'yoy_negative' in issues:
        actions.append({'type': 'growth_repair', 'param': '保留自然位核心词；出单词迁移Exact并原组Negative Exact', 'reviewDays': 14})

    if 'pledge_high' in issues or 'inventory_slow' in issues:
        actions.append({'type': 'inventory_clearance', 'param': '优先促销/降价去化；新增广告预算冻结，直到滞压率转负', 'reviewDays': 14})

    if ret is not None and ret > 0.08:
        actions.append({'type': 'return_repair', 'param': '按差评/退货原因复核尺码、材质、包装与Listing承诺', 'reviewDays': 30})

    if not actions:
        quadrant = get_quadrant_id(profit, yoy)
        if quadrant == 'H2':
            actions.append({'type': 'scale_up', 'param': 'Exact收割预算 +15%；扩展属性/场景词', 'reviewDays': 14})
            actions.append({'type': 'keyword_expand', 'param': '出单词词根建Phrase/Broad探索组，预算=账户日预算5%~10%', 'reviewDays': 14})
        else:
            actions.append({'type': 'observe', 'param': '保持当前结构，积累7-14天数据后复查', 'reviewDays': 14})

    return actions[:4]


def build_evidence_text(p):
    """Generate evidence text with concrete product metrics."""
    return (
        f"销售额 {num(p.get('sales2026'))}，销量 {num(p.get('sales'))}；"
        f"利润率 {pct(p.get('profitRate'))}，ACOS {pct(p.get('acos'))}，同比 {pct(p.get('yoyGrowth'))}；"
        f"退货率 {pct(p.get('returnRate'))}，实际滞压率 {pct(p.get('pledgeRate'))}，未来预算滞压率 {pct(p.get('budgetPledgeRate'))}。"
    )


def build_judgement_text(p, issues, matched=None):
    """Generate diagnosis text from metrics and optional strategy sheet note."""
    bits = []
    profit = p.get('profitRate')
    acos = p.get('acos')
    yoy = p.get('yoyGrowth')
    ret = p.get('returnRate')
    quadrant = get_quadrant_id(profit, yoy)

    if quadrant == 'H2':
        bits.append('四象限为 H2 明星：利润和增长同时成立，优先扩量并保护核心词。')
    elif quadrant == 'H3':
        bits.append('四象限为 H3 创新：增长仍在，但利润率未进入明星区，应先提效再扩量。')
    elif quadrant == 'H1':
        bits.append('四象限为 H1 现金流：增长转弱，策略重点是守利润、保自然位、减少无效消耗。')
    else:
        bits.append('四象限为 H0 删除：低利润且负增长，优先止损、去库存和评估下架。')

    if 'acos_high' in issues:
        bits.append(f"ACOS {pct(acos)} 高于健康线，广告侧优先降低低效出价，并清理浪费搜索词。")
    if profit is not None and profit < 0.10:
        bits.append(f"利润率仅 {pct(profit)}，不适合继续无差别扩量，应压缩低效广告和库存占用。")
    elif 'profit_low' in issues:
        bits.append(f"利润率 {pct(profit)} 低于18%管理线，需要同时处理广告效率和费率结构。")
    if 'yoy_negative' in issues:
        bits.append(f"同比 {pct(yoy)} 为负，说明需求或竞争位出现压力，需区分自然下滑与广告失效。")
    if ret is not None and ret > 0.08:
        bits.append(f"退货率 {pct(ret)} 偏高，单纯调广告不能解决利润问题，必须同步排查Listing承诺、尺码/材质和履约体验。")
    if matched and matched.get('problems'):
        bits.append(f"原表问题记录：{matched.get('problems')}。")

    return ''.join(bits)


def build_action_text(actions, matched=None):
    """Convert action objects into human-readable execution text."""
    if matched and matched.get('growthPlan'):
        return strip_playbook_refs(matched.get('growthPlan'))
    lines = []
    for idx, action in enumerate(actions, 1):
        lines.append(f"{idx}. {action.get('type')}：{strip_playbook_refs(action.get('param'))}，{action.get('reviewDays')}天复查。")
    return '\n'.join(strip_playbook_refs(line) for line in lines)


def build_acceptance_text(actions):
    """Build 7/14/30-day acceptance criteria."""
    has_bid = any(a.get('type') in ('bid_down', 'budget_guardrail', 'stop_loss') for a in actions)
    has_expand = any(a.get('type') in ('scale_up', 'keyword_expand', 'growth_repair') for a in actions)
    has_inventory = any(a.get('type') == 'inventory_clearance' for a in actions)
    criteria = []
    if has_bid:
        criteria.append('7天：花费下降且ACOS环比下降≥10%，订单不下滑超过15%。')
        criteria.append('14天：ACOS回到目标带或至少低于当前水平15%，浪费搜索词占比下降。')
    if has_expand:
        criteria.append('14天：新增Exact/探索组产生稳定曝光，达标词ACOS≤目标×1.2。')
        criteria.append('30天：自然位或总订单改善，TACOS不恶化。')
    if has_inventory:
        criteria.append('14天：滞压率下降或库存周转改善，促销消耗不挤占健康产品预算。')
        criteria.append('30天：库存压力显著缓解，若仍无改善则进入停投/下架评估。')
    if not criteria:
        criteria.append('7天：核心指标无异常波动。')
        criteria.append('14天：利润率、ACOS、销量保持稳定。')
        criteria.append('30天：复盘是否进入扩量或止损路径。')
    return '\n'.join(criteria)


def _clean_strat_val(v):
    """清理策略字段值：'0'/'-'/'None'/空 均视为空，返回 ''"""
    if v is None:
        return ''
    s = str(v).strip()
    if s in ('', '0', '-', 'None', 'none', 'NULL', 'null', '#N/A', '#REF!'):
        return ''
    return s


def build_decision_module(p, matched=None):
    """Build V2 decision module with evidence, judgement, actions and acceptance."""
    key = f"low_{p.get('country','')}_{p.get('product','')}".replace(' ', '_')
    title = f"{p.get('country', '')} {p.get('product', '')}".strip()
    issues = classify_issues(p)
    actions = build_actions(p, issues)
    quadrant = get_quadrant_id(p.get('profitRate'), p.get('yoyGrowth'))
    play_refs = []
    # V4：直接从三级品类记录读取北极星/策略/运营抓手/营销抓手，原封不动填入；空值不填
    north_star = _clean_strat_val(p.get('northStar'))
    strategy_val = _clean_strat_val(p.get('strategy'))
    operation_action = _clean_strat_val(p.get('operationAction'))
    marketing_action = _clean_strat_val(p.get('marketingAction'))
    return {
        'key': key,
        'title': title,
        'northStar': north_star,
        'strategy': strategy_val,
        'operationAction': operation_action,
        'marketingAction': marketing_action,
        'problems': matched.get('problems', '') if matched else '',
        'action': '',
        'evidence': '',
        'judgement': '',
        'actionParams': '',
        'acceptance': '',
        'quadrant': quadrant,
        'issues': issues,
        'actions': actions,
        'playRefs': play_refs,
        'metrics': {
            'country': p.get('country'),
            'product': p.get('product'),
            'sales2026': p.get('sales2026'),
            'sales': p.get('sales'),
            'profitRate': p.get('profitRate'),
            'acos': p.get('acos'),
            'yoyGrowth': p.get('yoyGrowth'),
            'returnRate': p.get('returnRate'),
            'pledgeRate': p.get('pledgeRate'),
            'budgetPledgeRate': p.get('budgetPledgeRate')
        }
    }


def build_ai_data_layer(data, title, date_range, owner):
    """Build machine-readable summary for downstream AI analysis."""
    region_data = data.get('regionData', [])
    cat3_data = data.get('cat3Data', [])
    modules = data.get('lowProfitModules', [])
    budget_data = data.get('budgetData', {})
    inventory_data = data.get('inventoryData', [])
    total_sales = sum((r.get('sales2026') or 0) for r in region_data)
    total_units = sum((r.get('sales') or 0) for r in region_data)
    profit_values = [r.get('profitRate') for r in region_data if r.get('profitRate') is not None]
    acos_values = [r.get('acos') for r in region_data if r.get('acos') is not None]
    tacos_values = [r.get('tacos') or r.get('acoas') for r in region_data if (r.get('tacos') or r.get('acoas')) is not None]
    high_risk = [m for m in modules if 'acos_high' in m.get('issues', []) or 'profit_low' in m.get('issues', [])]
    products = []
    for p in cat3_data:
        issues = classify_issues(p)
        actions = build_actions(p, issues)
        products.append({
            'name': p.get('product'),
            'country': p.get('country'),
            'profitRate': p.get('profitRate'),
            'acos': p.get('acos'),
            'tacos': p.get('tacos'),
            'yoy': p.get('yoyGrowth'),
            'quadrant': get_quadrant_id(p.get('profitRate'), p.get('yoyGrowth')),
            'issues': issues,
            'actions': actions,
            'owner': p.get('owner', ''),
            'productRole': p.get('productRole', '')
        })
    budget_summary = budget_data.get('summary', {}) if budget_data else {}
    return {
        'meta': {
            'title': title,
            'dateRange': date_range or data.get('dateRange') or '',
            'owner': owner,
            'generatedAt': datetime.now().isoformat(timespec='seconds'),
            'version': 'V4'
        },
        'kpis': {
            'totalSales2026': total_sales,
            'totalUnits': total_units,
            'avgProfitRate': sum(profit_values) / len(profit_values) if profit_values else None,
            'avgAcos': sum(acos_values) / len(acos_values) if acos_values else None,
            'avgTacos': sum(tacos_values) / len(tacos_values) if tacos_values else None,
            'overallBudgetRate': budget_summary.get('overallRate'),
            'productCount': len(cat3_data),
            'decisionModuleCount': len(modules),
            'highRiskModuleCount': len(high_risk),
            'inventoryRecordCount': len(inventory_data)
        },
        'budgetSummary': budget_summary,
        'products': products,
        'decisionModules': modules,
        'summary': f"本期共识别 {len(cat3_data)} 个产品×国家记录，生成 {len(modules)} 张决策卡，其中 {len(high_risk)} 张含高ACOS或低利润风险；预算达成率 {pct(budget_summary.get('overallRate')) if budget_summary.get('overallRate') else '未知'}；库存滞压记录 {len(inventory_data)} 条。"
    }


def detect_column_mapping(header_row):
    """从表头行自动检测列索引映射"""
    mapping = {}
    if not header_row:
        return mapping
    for idx, cell in enumerate(header_row):
        if cell is None:
            continue
        cell_str = str(cell).strip()
        for field, aliases in COLUMN_ALIASES.items():
            if cell_str in aliases and field not in mapping:
                mapping[field] = idx
    return mapping


def get_col(mapping, field):
    """从映射中获取列索引，fallback 到默认"""
    return mapping.get(field, DEFAULT_COLS.get(field, 0))


def find_sheet_by_pattern(sheets, patterns):
    """通过模式匹配查找sheet名"""
    for s in sheets:
        for pat in patterns:
            if pat in s:
                return s
    return None


def detect_excel_format(sheets):
    """检测Excel格式：返回 'old' 或 'new'"""
    # 新格式特征：YYYYMM-二级 / YYYYMM-三级 / 主要问题-抓手
    has_new_cat2 = any(re.match(r'\d{6}-二级', s) for s in sheets)
    has_new_cat3 = any(re.match(r'\d{6}-三级', s) for s in sheets)
    if has_new_cat2 and has_new_cat3:
        return 'new'
    # 旧格式特征：整体 / 二级品类
    if '整体' in sheets or '二级品类' in sheets:
        return 'old'
    # 默认按新格式处理
    return 'new'


def extract_date_range(sheets, wb):
    """从Excel中提取日期范围"""
    # 尝试从新格式的二级sheet row1 col6 获取
    cat2_sheet = find_sheet_by_pattern(sheets, ['-二级'])
    if cat2_sheet:
        try:
            ws = wb[cat2_sheet]
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 1:
                    vals = list(row)
                    if len(vals) > 6 and vals[6]:
                        return ss(vals[6])
                if i > 2:
                    break
        except:
            pass
    # 尝试从旧格式的整体sheet获取
    if '整体' in sheets:
        try:
            ws = wb['整体']
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 1:
                    vals = list(row)
                    for v in vals:
                        if v and '20' in str(v) and '~' in str(v):
                            return ss(v)
                if i > 3:
                    break
        except:
            pass
    return ''


def extract_data(excel_path):
    """Extract all data from Excel workbook"""
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    except Exception as e:
        raise RuntimeError(f"无法打开Excel文件: {e}")

    sheets = wb.sheetnames
    fmt = detect_excel_format(sheets)
    date_range = extract_date_range(sheets, wb)
    result = {'dateRange': date_range, 'format': fmt}
    warnings = []

    if fmt == 'new':
        result.update(_extract_new_format(wb, sheets))
    else:
        result.update(_extract_old_format(wb, sheets))

    result['_warnings'] = warnings
    wb.close()
    return result


def _extract_new_format(wb, sheets):
    """提取新格式Excel（YYYYMM-二级/YYYYMM-三级/主要问题-抓手）"""
    result = {}

    # 1. 从 YYYYMM-二级 提取区域和品类聚合
    cat2_sheet = find_sheet_by_pattern(sheets, ['-二级'])
    cat2_data = []
    region_agg = {}
    cat_agg = {}
    date_range = ''

    if cat2_sheet:
        ws = wb[cat2_sheet]
        all_rows = list(ws.iter_rows(values_only=True))
        header_row = all_rows[2] if len(all_rows) > 2 else None
        col_map = detect_column_mapping(header_row)

        for i, row in enumerate(all_rows):
            vals = list(row)[:35]
            if i == 1 and len(vals) > 6 and vals[6]:
                date_range = ss(vals[6])
            if i < 3:
                continue
            if all(v is None for v in vals[:5]):
                continue
            country = ss(vals[get_col(col_map, 'region')])
            category = ss(vals[get_col(col_map, 'category')])
            if not country or not category:
                continue

            rec = {
                'country': country, 'category': category,
                'sales': sf(vals[get_col(col_map, 'sales')]),
                'orders': sf(vals[get_col(col_map, 'orders')]),
                'sales2025': sf(vals[get_col(col_map, 'sales2025')]),
                'sales2026': sf(vals[get_col(col_map, 'sales2026')]),
                'yoyGrowth': sf(vals[get_col(col_map, 'yoyGrowth')]),
                'profitRate': sf(vals[get_col(col_map, 'profitRate')]),
                'acoas': sf(vals[get_col(col_map, 'acoas')]),
                'returnRate': sf(vals[get_col(col_map, 'returnRate')]),
                'acos': sf(vals[get_col(col_map, 'acos')]),
                'ctr': sf(vals[get_col(col_map, 'ctr')]),
                'cvr': sf(vals[get_col(col_map, 'cvr')]),
            }
            cat2_data.append(rec)

            # 聚合 by country
            if country not in region_agg:
                region_agg[country] = {'region': country, 'sales': 0, 'sales2025': 0, 'sales2026': 0,
                    'profitRate_sum': 0, 'profitRate_n': 0,
                    'yoyGrowth_sum': 0, 'yoyGrowth_n': 0,
                    'acos_sum': 0, 'acos_n': 0,
                    'ctr_sum': 0, 'ctr_n': 0,
                    'cvr_sum': 0, 'cvr_n': 0}
            r = region_agg[country]
            r['sales'] += (rec['sales'] or 0)
            r['sales2025'] += (rec['sales2025'] or 0)
            r['sales2026'] += (rec['sales2026'] or 0)
            for f in ['profitRate', 'yoyGrowth', 'acos', 'ctr', 'cvr']:
                if rec[f] is not None:
                    r[f'{f}_sum'] += rec[f]
                    r[f'{f}_n'] += 1

            # 聚合 by category
            if category not in cat_agg:
                cat_agg[category] = {'category': category, 'sales': 0, 'sales2025': 0, 'sales2026': 0,
                    'profitRate_sum': 0, 'profitRate_n': 0,
                    'yoyGrowth_sum': 0, 'yoyGrowth_n': 0,
                    'acos_sum': 0, 'acos_n': 0}
            ca = cat_agg[category]
            ca['sales'] += (rec['sales'] or 0)
            ca['sales2025'] += (rec['sales2025'] or 0)
            ca['sales2026'] += (rec['sales2026'] or 0)
            for f in ['profitRate', 'yoyGrowth', 'acos']:
                if rec[f] is not None:
                    ca[f'{f}_sum'] += rec[f]
                    ca[f'{f}_n'] += 1

        result['cat2Data'] = cat2_data
        result['dateRange'] = date_range

    # Build region_data from aggregation
    region_data = []
    for k, r in region_agg.items():
        region_data.append({
            'region': r['region'],
            'sales': r['sales'],
            'sales2025': r['sales2025'],
            'sales2026': r['sales2026'],
            'yoyGrowth': r['yoyGrowth_sum'] / r['yoyGrowth_n'] if r['yoyGrowth_n'] > 0 else None,
            'profitRate': r['profitRate_sum'] / r['profitRate_n'] if r['profitRate_n'] > 0 else None,
            'acos': r['acos_sum'] / r['acos_n'] if r['acos_n'] > 0 else None,
            'pledgeRate': None,
            'ctr': r['ctr_sum'] / r['ctr_n'] if r['ctr_n'] > 0 else None,
            'cvr': r['cvr_sum'] / r['cvr_n'] if r['cvr_n'] > 0 else None,
        })
    result['regionData'] = region_data

    # Build cat_summary from aggregation
    cat_summary = []
    for k, ca in cat_agg.items():
        cat_summary.append({
            'category': ca['category'],
            'sales': ca['sales'],
            'sales2025': ca['sales2025'],
            'sales2026': ca['sales2026'],
            'yoyGrowth': ca['yoyGrowth_sum'] / ca['yoyGrowth_n'] if ca['yoyGrowth_n'] > 0 else None,
            'profitRate': ca['profitRate_sum'] / ca['profitRate_n'] if ca['profitRate_n'] > 0 else None,
            'acos': ca['acos_sum'] / ca['acos_n'] if ca['acos_n'] > 0 else None,
            'pledgeRate': None,
        })
    result['catSummary'] = cat_summary

    # 2. 从 YYYYMM-三级 提取三级品类（含费率指标和质押率）
    cat3_sheet = find_sheet_by_pattern(sheets, ['-三级'])
    cat3_data = []
    if cat3_sheet:
        ws = wb[cat3_sheet]
        all_rows = list(ws.iter_rows(values_only=True))
        header_row = all_rows[2] if len(all_rows) > 2 else None
        col_map = detect_column_mapping(header_row)

        for i, row in enumerate(all_rows):
            vals = list(row)
            if i < 3:
                continue
            if all(v is None for v in vals[:5]):
                continue
            product = ss(vals[get_col(col_map, 'category')])
            country = ss(vals[get_col(col_map, 'region')])
            if not product or product in ('三级品类', '合计'):
                continue
            rec = {
                'country': country, 'product': product,
                'sales': sf(vals[get_col(col_map, 'sales')]),
                'orders': sf(vals[get_col(col_map, 'orders')]),
                'sales2025': sf(vals[get_col(col_map, 'sales2025')]),
                'sales2026': sf(vals[get_col(col_map, 'sales2026')]),
                'yoyGrowth': sf(vals[get_col(col_map, 'yoyGrowth')]),
                'profitRate': sf(vals[get_col(col_map, 'profitRate')]),
                'acoas': sf(vals[get_col(col_map, 'acoas')]),
                'headFreightRate': sf(vals[get_col(col_map, 'headFreightRate')]),
                'storageRate': sf(vals[get_col(col_map, 'storageRate')]),
                'fbaRate': sf(vals[get_col(col_map, 'fbaRate')]),
                'costRate': sf(vals[get_col(col_map, 'costRate')]),
                'returnRate': sf(vals[get_col(col_map, 'returnRate')]),
                'refundRate': sf(vals[get_col(col_map, 'refundRate')]) if len(vals) > get_col(col_map, 'refundRate') else None,
                'commissionRate': sf(vals[get_col(col_map, 'commissionRate')]),
                'ctr': sf(vals[get_col(col_map, 'ctr')]) if len(vals) > get_col(col_map, 'ctr') else None,
                'cvr': sf(vals[get_col(col_map, 'cvr')]) if len(vals) > get_col(col_map, 'cvr') else None,
                'acos': sf(vals[get_col(col_map, 'acos')]) if len(vals) > get_col(col_map, 'acos') else None,
                'tacos': sf(vals[get_col(col_map, 'tacos')]) if len(vals) > get_col(col_map, 'tacos') else None,
                'weeklyImpression': sf(vals[get_col(col_map, 'weeklyImpression')]) if len(vals) > get_col(col_map, 'weeklyImpression') else None,
                'weeklyClicks': sf(vals[get_col(col_map, 'weeklyClicks')]) if len(vals) > get_col(col_map, 'weeklyClicks') else None,
                'weeklyAdSales': sf(vals[get_col(col_map, 'weeklyAdSales')]) if len(vals) > get_col(col_map, 'weeklyAdSales') else None,
                'pledgeRate': sf(vals[get_col(col_map, 'pledgeRate')]) if len(vals) > get_col(col_map, 'pledgeRate') else None,
                'budgetPledgeRate': sf(vals[get_col(col_map, 'budgetPledgeRate')]) if len(vals) > get_col(col_map, 'budgetPledgeRate') else None,
                'budgetTarget': sf(vals[get_col(col_map, 'budgetTarget')]) if len(vals) > get_col(col_map, 'budgetTarget') else None,
                'achievementRate': sf(vals[get_col(col_map, 'achievementRate')]) if len(vals) > get_col(col_map, 'achievementRate') else None,
                'stockDays': sf(vals[get_col(col_map, 'stockDays')]) if len(vals) > get_col(col_map, 'stockDays') else None,
                'productRole': ss(vals[get_col(col_map, 'productRole')]) if len(vals) > get_col(col_map, 'productRole') else '',
                'businessPosition': ss(vals[get_col(col_map, 'businessPosition')]) if len(vals) > get_col(col_map, 'businessPosition') else '',
                'productGrade': ss(vals[get_col(col_map, 'productGrade')]) if len(vals) > get_col(col_map, 'productGrade') else '',
                'owner': ss(vals[get_col(col_map, 'owner')]) if len(vals) > get_col(col_map, 'owner') else '',
                'northStar': ss(vals[get_col(col_map, 'northStar')]) if len(vals) > get_col(col_map, 'northStar') else '',
                'strategy': ss(vals[get_col(col_map, 'strategy')]) if len(vals) > get_col(col_map, 'strategy') else '',
                'marketingAction': ss(vals[get_col(col_map, 'marketingAction')]) if len(vals) > get_col(col_map, 'marketingAction') else '',
                'operationAction': ss(vals[get_col(col_map, 'operationAction')]) if len(vals) > get_col(col_map, 'operationAction') else '',
            }
            cat3_data.append(rec)
    result['cat3Data'] = cat3_data

    # 3. 从 主要问题-抓手 提取策略
    strategies = []
    if '主要问题-抓手' in sheets:
        ws = wb['主要问题-抓手']
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            vals = list(row)[:10]
            if i < 3:
                continue
            if all(v is None for v in vals[:3]):
                continue
            product = ss(vals[0])
            if not product:
                continue
            strategies.append({
                'product': product,
                'positioning': ss(vals[1]),
                'problems': ss(vals[2]),
                'classification': ss(vals[3]),
                'growthPlan': ss(vals[4]),
            })
    result['strategies'] = strategies

    # 4. 构建 V2 决策策略模块（优先利润率<18%，并补充高ACOS/负增长/库存风险产品）
    decision_candidates = []
    seen_candidate_keys = set()
    for r in cat3_data:
        issues = classify_issues(r)
        if not issues:
            continue
        q = get_quadrant_id(r.get('profitRate'), r.get('yoyGrowth'))
        should_include = (
            'profit_low' in issues or 'acos_high' in issues or 'yoy_negative' in issues
            or 'pledge_high' in issues or q in ('H0', 'H1')
        )
        if not should_include:
            continue
        ckey = f"{r.get('country','')}|{r.get('product','')}"
        if ckey in seen_candidate_keys:
            continue
        seen_candidate_keys.add(ckey)
        decision_candidates.append(r)

    # 风险排序：低利润/高ACOS/负增长/滞压优先，其次按销售额降序
    def _risk_score(r):
        issues = classify_issues(r)
        score = 0
        score += 40 if 'profit_low' in issues else 0
        score += 35 if 'acos_high' in issues else 0
        score += 25 if 'yoy_negative' in issues else 0
        score += 20 if 'pledge_high' in issues else 0
        score += 15 if 'return_high' in issues else 0
        return (score, r.get('sales2026') or 0)

    decision_candidates.sort(key=_risk_score, reverse=True)
    low_profit_modules = []
    for p in decision_candidates:
        matched = None
        for s in strategies:
            sp = s['product'].lower().replace(' ', '')
            pp = p['product'].lower().replace(' ', '')
            cp = p['country'].lower().replace(' ', '')
            if pp in sp or sp in pp:
                if cp in sp or ('法意西' in sp and cp in ('法国', '意大利', '西班牙')) or ('法意' in sp and cp in ('法国', '意大利')):
                    matched = s
                    break
        low_profit_modules.append(build_decision_module(p, matched))

    # 至少5个模块；空白模块也使用 V2 四段式字段，便于人工补充
    while len(low_profit_modules) < 5:
        idx = len(low_profit_modules) + 1
        low_profit_modules.append({
            'key': f'module_{idx}', 'title': f'模块 {idx}',
            'northStar': '', 'strategy': '', 'operationAction': '', 'marketingAction': '',
            'problems': '', 'action': '',
            'evidence': '', 'judgement': '', 'actionParams': '', 'acceptance': '',
            'quadrant': '', 'issues': [], 'actions': [], 'playRefs': [], 'metrics': {}
        })
    result['lowProfitModules'] = low_profit_modules
    result['strategyModuleCount'] = len(low_profit_modules)

    # === V3新增：预算-汇总sheet ===
    budget_data = _extract_budget_summary(wb, sheets)
    if budget_data:
        result['budgetData'] = budget_data

    # === V3新增：库存滞压sheet ===
    inventory_data = _extract_inventory_data(wb, sheets)
    if inventory_data:
        result['inventoryData'] = inventory_data

    return result


def _extract_budget_summary(wb, sheets):
    """V3新增：提取预算-汇总sheet，直接读取Excel原值不自算"""
    if '预算-汇总' not in sheets:
        return None
    ws = wb['预算-汇总']
    rows = list(ws.iter_rows(values_only=True))
    by_owner = []
    by_product = []
    # Excel总计行原值
    total_budget = None
    total_actual = None
    overall_rate = None
    cat_section = False
    for i, row in enumerate(rows):
        vals = list(row)
        if i < 4:
            continue
        name = ss(vals[1]) if len(vals) > 1 else ''
        if not name:
            continue
        if name == '三级品类':
            cat_section = True
            continue
        if name == '总计':
            # 直接读取Excel总计行，不自算
            total_budget = sf(vals[2]) if len(vals) > 2 else None
            total_actual = sf(vals[3]) if len(vals) > 3 else None
            overall_rate = sf(vals[4]) if len(vals) > 4 else None
            break
        if cat_section and len(vals) > 4 and vals[2] is not None:
            by_product.append({
                'product': name,
                'budgetTarget': sf(vals[2]),
                'actualSales': sf(vals[3]),
                'achievementRate': sf(vals[4])
            })
        elif not cat_section and len(vals) > 5 and vals[2] is not None:
            by_owner.append({
                'owner': name,
                'budgetTarget': sf(vals[2]),
                'actualSales': sf(vals[3]),
                'achievementRate': sf(vals[4]),
                'profitRate': sf(vals[5])
            })
    return {
        'byOwner': by_owner,
        'byProduct': by_product,
        'summary': {
            'totalBudget': total_budget,
            'totalActual': total_actual,
            'overallRate': overall_rate
        }
    }


def _extract_inventory_data(wb, sheets):
    """V3新增：提取库存滞压sheet"""
    if '库存滞压' not in sheets:
        return None
    ws = wb['库存滞压']
    rows = list(ws.iter_rows(values_only=True))
    inv_data = []
    for i, row in enumerate(rows):
        if i < 2:
            continue
        vals = list(row)
        if all(v is None for v in vals[:3]):
            continue
        country = ss(vals[0]) if len(vals) > 0 else ''
        product = ss(vals[1]) if len(vals) > 1 else ''
        if not country or not product:
            continue
        inv_data.append({
            'country': country, 'product': product,
            'productGrade': ss(vals[3]) if len(vals) > 3 else '',
            'productPosition': ss(vals[4]) if len(vals) > 4 else '',
            'fbaStock': sf(vals[5]) if len(vals) > 5 else None,
            'budgetPledgeRate': sf(vals[10]) if len(vals) > 10 else None,
            'actualPledgeRate30d': sf(vals[12]) if len(vals) > 12 else None,
            'inventoryPlan': ss(vals[13]) if len(vals) > 13 else '',
            'futureBudgetPledgeRate': sf(vals[16]) if len(vals) > 16 else None,
            'actualPledgeRate7d': sf(vals[18]) if len(vals) > 18 else None,
            'owner': ss(vals[21]) if len(vals) > 21 else '',
            'northStar': ss(vals[22]) if len(vals) > 22 else '',
            'operationAction': ss(vals[23]) if len(vals) > 23 else '',
            'marketingAction': ss(vals[24]) if len(vals) > 24 else ''
        })
    return inv_data


def _extract_old_format(wb, sheets):
    """提取旧格式Excel（整体/二级品类/各国家子表）"""
    result = {}

    # 1. 整体 sheet
    if '整体' in sheets:
        ws = wb['整体']
        region_data, cat_summary = [], []
        section = 0
        all_rows = list(ws.iter_rows(values_only=True))
        header_row = all_rows[2] if len(all_rows) > 2 else None
        col_map = detect_column_mapping(header_row)

        for i, row in enumerate(all_rows):
            vals = list(row[:30])
            if i < 3:
                continue
            if all(v is None for v in vals[:5]):
                section += 1
                continue
            if vals[0] and ss(vals[0]) not in ('品类', '区域', '总计'):
                c_region = get_col(col_map, 'region')
                c_cat = get_col(col_map, 'category')
                rec = {
                    'sales': sf(vals[get_col(col_map, 'sales')]),
                    'orders': sf(vals[get_col(col_map, 'orders')]),
                    'sales2025': sf(vals[get_col(col_map, 'sales2025')]),
                    'sales2026': sf(vals[get_col(col_map, 'sales2026')]),
                    'yoyGrowth': sf(vals[get_col(col_map, 'yoyGrowth')]),
                    'profitRate': sf(vals[get_col(col_map, 'profitRate')]),
                    'acoas': sf(vals[get_col(col_map, 'acoas')]),
                    'ctr': sf(vals[get_col(col_map, 'ctr')]),
                    'cvr': sf(vals[get_col(col_map, 'cvr')]),
                    'acos': sf(vals[get_col(col_map, 'acos')]),
                    'pledgeRate': sf(vals[get_col(col_map, 'pledgeRate')]),
                }
                if section == 0:
                    rec['region'] = ss(vals[c_region])
                    region_data.append(rec)
                elif section >= 1:
                    rec['category'] = ss(vals[c_cat])
                    cat_summary.append(rec)
        result['regionData'] = region_data
        result['catSummary'] = cat_summary

    # 2. 二级品类 sheet
    if '二级品类' in sheets:
        ws = wb['二级品类']
        cat2_data = []
        all_rows = list(ws.iter_rows(values_only=True))
        header_row = all_rows[2] if len(all_rows) > 2 else None
        col_map = detect_column_mapping(header_row)
        for i, row in enumerate(all_rows):
            vals = list(row[:35])
            if i < 3:
                continue
            if all(v is None for v in vals[:5]):
                continue
            country = ss(vals[get_col(col_map, 'region')])
            category = ss(vals[get_col(col_map, 'category')])
            if not country or not category:
                continue
            cat2_data.append({
                'country': country, 'category': category,
                'sales': sf(vals[get_col(col_map, 'sales')]),
                'orders': sf(vals[get_col(col_map, 'orders')]),
                'sales2025': sf(vals[get_col(col_map, 'sales2025')]),
                'sales2026': sf(vals[get_col(col_map, 'sales2026')]),
                'yoyGrowth': sf(vals[get_col(col_map, 'yoyGrowth')]),
                'profitRate': sf(vals[get_col(col_map, 'profitRate')]),
                'acoas': sf(vals[get_col(col_map, 'acoas')]),
                'returnRate': sf(vals[get_col(col_map, 'returnRate')]),
                'acos': sf(vals[get_col(col_map, 'acos')]),
                'stockDays': sf(vals[get_col(col_map, 'stockDays')]),
            })
        result['cat2Data'] = cat2_data

    # 3. 国家子表 -> cat3
    country_sheets = [s for s in sheets if s not in NON_DATA_SHEETS and s not in ('整体', '二级品类')]
    cat3_data = []
    for co in country_sheets:
        try:
            ws = wb[co]
            all_rows = list(ws.iter_rows(values_only=True))
            header_row = all_rows[1] if len(all_rows) > 1 else None
            col_map = detect_column_mapping(header_row)
            for i, row in enumerate(all_rows):
                vals = list(row[:35])
                if i < 2:
                    continue
                if all(v is None for v in vals[:5]):
                    continue
                product = ss(vals[get_col(col_map, 'category')])
                if not product or product == '三级品类':
                    continue
                cat3_data.append({
                    'country': co, 'product': product,
                    'sales': sf(vals[get_col(col_map, 'sales')]),
                    'orders': sf(vals[get_col(col_map, 'orders')]),
                    'sales2025': sf(vals[get_col(col_map, 'sales2025')]),
                    'sales2026': sf(vals[get_col(col_map, 'sales2026')]),
                    'yoyGrowth': sf(vals[get_col(col_map, 'yoyGrowth')]),
                    'profitRate': sf(vals[get_col(col_map, 'profitRate')]),
                    'acoas': sf(vals[get_col(col_map, 'acoas')]),
                    'returnRate': sf(vals[get_col(col_map, 'returnRate')]),
                    'acos': sf(vals[get_col(col_map, 'acos')]),
                    'pledgeRate': sf(vals[get_col(col_map, 'pledgeRate')]) if len(vals) > get_col(col_map, 'pledgeRate') else None,
                    'headFreightRate': sf(vals[get_col(col_map, 'headFreightRate')]) if len(vals) > get_col(col_map, 'headFreightRate') else None,
                    'storageRate': sf(vals[get_col(col_map, 'storageRate')]) if len(vals) > get_col(col_map, 'storageRate') else None,
                    'fbaRate': sf(vals[get_col(col_map, 'fbaRate')]) if len(vals) > get_col(col_map, 'fbaRate') else None,
                    'costRate': sf(vals[get_col(col_map, 'costRate')]) if len(vals) > get_col(col_map, 'costRate') else None,
                    'commissionRate': sf(vals[get_col(col_map, 'commissionRate')]) if len(vals) > get_col(col_map, 'commissionRate') else None,
                })
        except:
            pass
    result['cat3Data'] = cat3_data

    # 策略模块（旧格式：基于风险产品生成 V2 决策卡；无风险时保留至少10个空白模块）
    candidates = []
    seen_candidate_keys = set()
    for r in cat3_data:
        issues = classify_issues(r)
        q = get_quadrant_id(r.get('profitRate'), r.get('yoyGrowth'))
        if issues or q in ('H0', 'H1'):
            ckey = f"{r.get('country','')}|{r.get('product','')}"
            if ckey not in seen_candidate_keys:
                seen_candidate_keys.add(ckey)
                candidates.append(r)
    candidates.sort(key=lambda r: (len(classify_issues(r)), r.get('sales2026') or 0), reverse=True)
    modules = [build_decision_module(r) for r in candidates]
    module_count = max(len(result.get('catSummary', [])), 10)
    while len(modules) < module_count:
        idx = len(modules) + 1
        modules.append({
            'key': f'module_{idx}', 'title': f'模块 {idx}',
            'northStar': '', 'problems': '', 'strategy': '', 'action': '',
            'evidence': '', 'judgement': '', 'actionParams': '', 'acceptance': '',
            'quadrant': '', 'issues': [], 'actions': [], 'playRefs': [], 'metrics': {}
        })
    result['lowProfitModules'] = modules
    result['strategyModuleCount'] = len(modules)

    return result


# ============================================================
# HTML 模板（演讲版 - 亮色主题）
# ============================================================
HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>__TITLE__</title>
    <style>
        :root{
            --bg:#f0f4f9;--bg2:#ffffff;--card:#ffffff;
            --bdr:#e2e8f0;--bdr2:#c4b5fd;
            --t1:#1e293b;--t2:#475569;--t3:#94a3b8;--t4:#64748b;
            --ac:#6366f1;--acb:#4f46e5;--acd:rgba(99,102,241,.08);--acl:rgba(99,102,241,.15);
            --gn:#10b981;--gnd:rgba(16,185,129,.08);--gnl:rgba(16,185,129,.15);
            --yl:#f59e0b;--yld:rgba(245,158,11,.08);--yll:rgba(245,158,11,.15);
            --rd:#ef4444;--rdd:rgba(239,68,68,.08);--rdl:rgba(239,68,68,.15);
            --pr:#8b5cf6;--prd:rgba(139,92,246,.08);
            --sk:#0ea5e9;--skd:rgba(14,165,233,.08);
            --r:16px;--rl:20px;--rxl:24px;
            --sh:0 1px 3px rgba(0,0,0,.04),0 4px 12px rgba(0,0,0,.06);
            --sh2:0 4px 16px rgba(0,0,0,.08),0 8px 32px rgba(0,0,0,.06);
            --shk:0 4px 20px rgba(99,102,241,.15),0 1px 4px rgba(0,0,0,.04);
        }
        *{margin:0;padding:0;box-sizing:border-box}
        body{font-family:'Inter',-apple-system,BlinkMacSystemFont,'Segoe UI','PingFang SC','Microsoft YaHei',sans-serif;background:var(--bg);background-image:radial-gradient(ellipse 80% 60% at 20% 0%,rgba(99,102,241,.06),transparent),radial-gradient(ellipse 60% 70% at 80% 100%,rgba(14,165,233,.04),transparent),radial-gradient(ellipse 40% 40% at 50% 50%,rgba(139,92,246,.03),transparent);color:var(--t1);min-height:100vh;line-height:1.6;overflow-x:hidden;font-size:15px}
        .container{max-width:1640px;margin:0 auto;padding:32px 40px}
        .dashboard-header{background:linear-gradient(135deg,#1e1b4b 0%,#312e81 40%,#3730a3 70%,#4338ca 100%);border-radius:var(--rxl);padding:36px 48px;margin-bottom:32px;display:flex;justify-content:space-between;align-items:center;box-shadow:0 8px 40px rgba(79,70,229,.25);position:relative;overflow:hidden}
        .dashboard-header::before{content:'';position:absolute;top:-50%;right:-20%;width:400px;height:400px;background:radial-gradient(circle,rgba(255,255,255,.08),transparent 70%);border-radius:50%}
        .dashboard-header::after{content:'';position:absolute;bottom:-40%;left:-10%;width:300px;height:300px;background:radial-gradient(circle,rgba(139,92,246,.15),transparent 70%);border-radius:50%}
        .header-title{position:relative;z-index:1}
        .header-title h1{font-size:36px;font-weight:900;color:#fff;letter-spacing:-1.5px}
        .header-title h1 span{color:#c4b5fd}
        .header-title p{font-size:16px;color:rgba(255,255,255,.7);margin-top:8px;font-weight:500}
        .header-meta{position:relative;z-index:1;display:flex;flex-direction:column;align-items:flex-end;gap:12px}
        .date-badge{background:rgba(255,255,255,.15);backdrop-filter:blur(8px);border:1px solid rgba(255,255,255,.2);padding:10px 20px;border-radius:50px;font-size:14px;color:#fff;font-weight:700}
        .date-badge.owner{background:rgba(196,181,253,.25);border-color:rgba(196,181,253,.4);color:#e0e7ff}
        .main-tabs{display:flex;gap:6px;padding:6px;background:var(--bg2);border-radius:var(--rxl);border:1px solid var(--bdr);margin-bottom:28px;box-shadow:var(--sh)}
        .main-tab-btn{padding:14px 28px;border-radius:14px;border:2px solid transparent;background:transparent;color:var(--t3);font-size:15px;font-weight:700;cursor:pointer;transition:all .25s;display:flex;align-items:center;gap:10px}
        .main-tab-btn:hover{border-color:var(--bdr2);color:var(--ac);background:var(--acd)}
        .main-tab-btn.active{background:linear-gradient(135deg,var(--ac),var(--acb));border-color:var(--ac);color:#fff;box-shadow:0 4px 16px rgba(99,102,241,.3)}
        .main-tab-btn .tab-icon{font-size:20px}
        .main-tab-content{display:none;animation:fadeIn .35s ease}.main-tab-content.active{display:block}
        @keyframes fadeIn{from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:translateY(0)}}
        .kpi-row{display:grid;grid-template-columns:repeat(5,1fr);gap:20px;margin-bottom:28px}
        .kpi-card{background:var(--bg2);border-radius:var(--rxl);padding:28px 28px 24px;box-shadow:var(--sh);transition:box-shadow .35s,border-color .35s;position:relative;overflow:hidden;cursor:default;border:1px solid var(--bdr)}
        .kpi-card:hover{box-shadow:var(--sh2);border-color:var(--bdr2)}
        .kpi-card::before{content:'';position:absolute;top:0;left:0;right:0;height:4px}
        .kpi-card.kpi-ac::before{background:linear-gradient(90deg,var(--ac),var(--pr))}
        .kpi-card.kpi-gn::before{background:linear-gradient(90deg,var(--gn),#34d399)}
        .kpi-card.kpi-yl::before{background:linear-gradient(90deg,var(--yl),#fbbf24)}
        .kpi-card.kpi-sk::before{background:linear-gradient(90deg,var(--sk),var(--ac))}
        .kpi-card.kpi-pr::before{background:linear-gradient(90deg,var(--pr),#a78bfa)}.kpi-card.kpi-pr .kpi-icon{background:var(--prd);color:var(--pr)}
        .kpi-card-header{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:16px}
        .kpi-title{font-size:13px;font-weight:700;color:var(--t3);text-transform:uppercase;letter-spacing:2px}
        .kpi-icon{width:46px;height:46px;border-radius:14px;display:flex;align-items:center;justify-content:center;font-size:22px}
        .kpi-card.kpi-ac .kpi-icon{background:var(--acd);color:var(--ac)}
        .kpi-card.kpi-gn .kpi-icon{background:var(--gnd);color:var(--gn)}
        .kpi-card.kpi-yl .kpi-icon{background:var(--yld);color:var(--yl)}
        .kpi-card.kpi-sk .kpi-icon{background:var(--skd);color:var(--sk)}
        .kpi-value{font-size:38px;font-weight:900;color:var(--t1);margin-bottom:8px;font-variant-numeric:tabular-nums;line-height:1.1;letter-spacing:-1px}
        .kpi-sub{font-size:13px;font-weight:700;display:flex;align-items:center;gap:6px}
        .kpi-sub.positive{color:var(--gn)}.kpi-sub.negative{color:var(--rd)}.kpi-sub.neutral{color:var(--t3)}
        .table-container{background:var(--bg2);border:1px solid var(--bdr);border-radius:var(--rxl);overflow:hidden;box-shadow:var(--sh);margin-bottom:24px}
        .table-header{display:flex;justify-content:space-between;align-items:center;padding:18px 24px;background:linear-gradient(180deg,var(--bg2),var(--bg));border-bottom:1px solid var(--bdr)}
        .table-title{font-size:17px;font-weight:800;color:var(--t1)}
        .table-wrap{overflow-x:auto;max-height:620px;overflow-y:auto}
        table{width:100%;border-collapse:collapse;font-size:14px}
        thead th{text-align:left;padding:14px 16px;color:var(--t3);font-weight:700;font-size:12px;text-transform:uppercase;letter-spacing:1.2px;border-bottom:2px solid var(--bdr);background:var(--bg);white-space:nowrap}
        thead th.group-fin{background:linear-gradient(180deg,rgba(16,185,129,.06),rgba(16,185,129,.02));color:var(--gn);font-weight:800}
        thead th.group-biz{background:linear-gradient(180deg,rgba(99,102,241,.06),rgba(99,102,241,.02));color:var(--ac);font-weight:800}
        thead th.group-hl{background:linear-gradient(180deg,rgba(139,92,246,.08),rgba(139,92,246,.02));color:var(--pr);font-weight:800}
        thead th.group-warn{background:linear-gradient(180deg,rgba(239,68,68,.06),rgba(239,68,68,.02));color:var(--rd);font-weight:800}
        thead th.group-fee{background:linear-gradient(180deg,rgba(86,171,47,.08),rgba(168,224,99,.04));color:#2d6a2d;font-weight:800}
        thead th.group-pr{background:linear-gradient(180deg,rgba(139,92,246,.08),rgba(139,92,246,.02));color:var(--pr);font-weight:800}
        tbody td{padding:13px 16px;border-bottom:1px solid var(--bdr);color:var(--t2);vertical-align:middle}
        tbody tr{transition:all .15s}tbody tr:hover{background:rgba(99,102,241,.03)}
        tbody tr:last-child td{border-bottom:none}
        .num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
        .cg{color:var(--gn);font-weight:700}.cr{color:var(--rd);font-weight:700}.cy{color:var(--yl);font-weight:700}.cd{color:var(--t3)}.cb{font-weight:800;color:var(--t1)}
        .tag{display:inline-flex;align-items:center;padding:5px 10px;border-radius:8px;font-size:12px;font-weight:800}
        .tg{background:var(--gnd);color:var(--gn)}.tm{background:var(--yld);color:var(--yl)}.tb{background:var(--rdd);color:var(--rd)}
        .sortable{cursor:pointer;user-select:none;transition:color .15s;position:relative;padding-right:26px!important}
        .sortable:hover{color:var(--ac)!important}
        .sortable::after{content:'\21d5';position:absolute;right:10px;top:50%;transform:translateY(-50%);font-size:13px;opacity:.25}
        .sortable.asc::after{content:'\2191';opacity:1;color:var(--ac)}
        .sortable.desc::after{content:'\2193';opacity:1;color:var(--ac)}
        .summary-row td{font-weight:800;color:var(--t1);background:linear-gradient(180deg,rgba(99,102,241,.04),rgba(99,102,241,.01));border-top:2px solid var(--ac);font-size:14px}
        .table-wrap thead tr:first-child th{position:sticky;top:0;z-index:11;background:var(--bg);box-shadow:0 1px 0 var(--bdr)}
        .table-wrap thead tr:nth-child(2) th{position:sticky;top:40px;z-index:12;background:var(--bg);box-shadow:0 2px 0 var(--bdr)}
        #tab-cat3 thead tr:first-child th{position:sticky;top:0;z-index:11;background:var(--bg);box-shadow:0 1px 0 var(--bdr)}
        #tab-cat3 thead tr:nth-child(2) th{position:sticky;top:40px;z-index:12;background:var(--bg);box-shadow:0 2px 0 var(--bdr)}
        #tab-cat3 thead th.sticky-country-head,#tab-cat3 tbody td:first-child{position:sticky;left:0;box-shadow:2px 0 0 var(--bdr);min-width:88px}
        #tab-cat3 thead th.sticky-country-head{top:40px;z-index:15;background:var(--bg)}
        #tab-cat3 thead th.sticky-product-head,#tab-cat3 tbody td.cb2{position:sticky;left:88px;box-shadow:2px 0 0 var(--bdr);min-width:140px;z-index:9}
        #tab-cat3 thead th.sticky-product-head{top:40px;z-index:15;background:var(--bg)}
        #tab-cat3 tbody td:first-child{z-index:9;background:var(--bg2)}
        #tab-cat3 tbody tr.quad-h0 td:first-child{background:var(--rdd)}
        #tab-cat3 tbody tr.quad-h1 td:first-child{background:var(--yld)}
        #tab-cat3 tbody tr.quad-h2 td:first-child{background:var(--gnd)}
        #tab-cat3 tbody tr.quad-h3 td:first-child{background:var(--acd)}
        .hint-bar{display:flex;align-items:center;gap:12px;padding:14px 20px;background:var(--acd);border:1px solid var(--acl);border-radius:var(--r);margin-bottom:20px;font-size:13px;color:var(--ac);font-weight:600}
        .btn{padding:10px 20px;border-radius:12px;border:2px solid var(--bdr);background:var(--bg2);color:var(--t3);font-size:13px;font-weight:700;cursor:pointer;transition:all .2s;display:flex;align-items:center;gap:8px}
        .btn:hover{border-color:var(--ac);color:var(--ac);background:var(--acd)}
        .btn-danger{border-color:rgba(239,68,68,.3);color:var(--rd)}.btn-danger:hover{border-color:var(--rd);background:var(--rdd)}
        .btn-primary{border-color:rgba(99,102,241,.35);color:var(--ac);background:var(--acd)}.btn-primary:hover{border-color:var(--ac);background:var(--acl)}
        .btn-success{border-color:rgba(16,185,129,.35);color:var(--gn);background:var(--gnd)}.btn-success:hover{border-color:var(--gn);background:var(--gnl)}
        .strategy-toolbar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:20px}
        .strategy-toolbar-note{font-size:12px;color:var(--t4);font-weight:600;line-height:1.6;flex:1;min-width:260px}
        .hidden-file-input{display:none}
        .editable{cursor:pointer;position:relative;min-width:80px;max-width:100%;line-height:1.5;padding:8px 12px;border-radius:10px;border:2px dashed var(--bdr);transition:all .15s;font-size:14px;color:var(--t2)}
        .editable:hover{border-color:var(--ac);border-style:solid;background:var(--acd)}
        .editable .eh{display:none;font-size:11px;color:var(--ac);position:absolute;top:-22px;left:0;white-space:nowrap;background:var(--bg2);padding:4px 10px;border-radius:6px;font-weight:700;box-shadow:var(--sh)}
        .editable:hover .eh{display:block}
        .editable.editing .eh{display:none}
        .editable input,.editable textarea{width:100%;min-width:140px;background:var(--bg);border:2px solid var(--ac);color:var(--t1);padding:8px 12px;border-radius:10px;font-size:14px;font-family:inherit;outline:none;resize:vertical}
        .editable textarea{min-height:64px;line-height:1.6}
        .quad-h0{background:var(--rdd)}.quad-h1{background:var(--yld)}.quad-h2{background:var(--gnd)}.quad-h3{background:var(--acd)}
        .quad-h0:hover{background:var(--rdl)}.quad-h1:hover{background:var(--yll)}.quad-h2:hover{background:var(--gnl)}.quad-h3:hover{background:var(--acl)}
        .quad-tag{display:inline-flex;align-items:center;padding:4px 10px;border-radius:8px;font-size:11px;font-weight:800;white-space:nowrap}
        .quad-h0 .quad-tag{background:var(--rdd);color:var(--rd)}
        .quad-h1 .quad-tag{background:var(--yld);color:var(--yl)}
        .quad-h2 .quad-tag{background:var(--gnd);color:var(--gn)}
        .quad-h3 .quad-tag{background:var(--acd);color:var(--ac)}
        .module-card{background:var(--bg2);border:1px solid var(--bdr);border-radius:var(--rxl);padding:28px;margin-bottom:20px;box-shadow:var(--sh);transition:all .3s;position:relative;overflow:hidden}
        .module-card:hover{box-shadow:var(--sh2);border-color:var(--bdr2)}
        .module-card::before{content:'';position:absolute;top:0;left:0;right:0;height:4px;background:linear-gradient(90deg,var(--rd),var(--yl))}
        .module-card-header{font-size:18px;font-weight:800;color:var(--t1);margin-bottom:20px;display:flex;align-items:center;gap:12px}
        .module-card-header .num-badge{width:32px;height:32px;border-radius:10px;background:linear-gradient(135deg,var(--rd),var(--yl));color:#fff;display:flex;align-items:center;justify-content:center;font-size:14px;font-weight:900}
        .module-meta{display:flex;gap:12px;margin-bottom:20px;flex-wrap:wrap}
        .module-meta-tag{padding:6px 14px;border-radius:8px;font-size:12px;font-weight:700;display:flex;align-items:center;gap:6px}
        .module-meta-tag.profit{background:var(--rdd);color:var(--rd)}
        .module-meta-tag.country{background:var(--acd);color:var(--ac)}
        .module-meta-tag.ns{background:var(--yld);color:var(--yl)}
        .strategy-grid{display:grid;grid-template-columns:1fr 1fr;gap:20px}
        .strategy-field{background:var(--bg);border:1px solid var(--bdr);border-radius:var(--r);padding:18px 20px;min-height:96px;transition:border-color .2s,box-shadow .2s;position:relative;overflow:hidden}
        .strategy-field::before{content:'';position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--ac)}
        .strategy-field:hover{border-color:var(--bdr2);box-shadow:0 4px 16px rgba(15,23,42,.06)}
        .strategy-field.full{grid-column:1/-1}
        .strategy-field.evidence::before,.strategy-field.strategy::before{background:var(--sk)}
        .strategy-field.evidence .strategy-field-label,.strategy-field.strategy .strategy-field-label{color:var(--sk)}
        .strategy-field.judgement::before{background:var(--yl)}
        .strategy-field.judgement .strategy-field-label{color:var(--yl)}
        .strategy-field.action::before,.strategy-field.operation::before{background:var(--yl)}
        .strategy-field.action .strategy-field-label,.strategy-field.operation .strategy-field-label{color:var(--yl)}
        .strategy-field.marketing::before{background:var(--pr)}
        .strategy-field.marketing .strategy-field-label{color:var(--pr)}
        .strategy-field.acceptance::before{background:var(--pr)}
        .strategy-field.acceptance .strategy-field-label{color:var(--pr)}
        .strategy-field-label{font-size:13px;font-weight:800;color:var(--ac);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px;display:flex;align-items:center;gap:8px}
        .strategy-field .editable{max-width:100%;min-width:100%;background:rgba(255,255,255,.65)}
        .strategy-field .editable textarea{min-height:76px;width:100%}
        .strategy-field .editable input{width:100%}
        .strategy-field-content{font-size:14px;color:var(--t1);line-height:1.8;white-space:pre-line;font-weight:500}
        .strategy-field-content:empty::before{content:'无内容';color:var(--t3);font-style:italic}
        .module-meta-tag.play{background:var(--acd);color:var(--ac)}
        .module-meta-tag.issue{background:var(--rdd);color:var(--rd)}
        .save-toast{position:fixed;bottom:32px;right:32px;background:linear-gradient(135deg,var(--gn),#34d399);color:#fff;padding:14px 28px;border-radius:14px;font-size:14px;font-weight:800;z-index:9999;opacity:0;transform:translateY(20px);transition:all .35s;pointer-events:none;box-shadow:0 8px 30px rgba(16,185,129,.35);display:flex;align-items:center;gap:10px}
        .save-toast.show{opacity:1;transform:translateY(0)}
        .footer{text-align:center;padding:28px;color:var(--t3);font-size:13px;font-weight:600;border-top:1px solid var(--bdr);margin-top:36px;background:var(--bg2);border-radius:var(--rxl)}
        .legend-bar{display:flex;gap:20px;padding:14px 20px;font-size:12px;color:var(--t4);flex-wrap:wrap;background:var(--bg2);border:1px solid var(--bdr);border-radius:var(--r);margin-bottom:20px;font-weight:600}
        .legend-bar span{display:flex;align-items:center;gap:6px}
        .legend-dot{width:12px;height:12px;border-radius:4px;display:inline-block}
        .problems-box{background:var(--yld);border:1px solid var(--yll);border-radius:var(--r);padding:16px;margin-bottom:16px;font-size:13px;line-height:1.7;white-space:pre-line;color:var(--t1);font-weight:500}
        @media(max-width:1400px){.kpi-row{grid-template-columns:repeat(3,1fr)}}
        @media(max-width:1200px){.kpi-row{grid-template-columns:repeat(2,1fr)}}
        @media(max-width:900px){.dashboard-header{flex-direction:column;text-align:center;padding:28px 24px}.header-meta{align-items:center;margin-top:16px}.kpi-row{grid-template-columns:1fr}.main-tabs{flex-wrap:wrap}.strategy-grid{grid-template-columns:1fr}.container{padding:20px}.kpi-value{font-size:30px}.header-title h1{font-size:26px}}
        @media print{.main-tabs,.save-toast,.btn{display:none!important}.main-tab-content{display:block!important;page-break-after:always}.main-tab-content:last-child{page-break-after:auto}body{background:#fff!important;color:#000!important}.dashboard-header{-webkit-print-color-adjust:exact;print-color-adjust:exact}.table-wrap{max-height:none!important;overflow:visible!important}}
    </style>
</head>
<body>
<div class="container">
    <header class="dashboard-header">
        <div class="header-title">
            <h1>__TITLE_HTML__</h1>
            <p>__DATE_RANGE__</p>
        </div>
        <div class="header-meta">
            <div class="date-badge">__DATE_RANGE__</div>
            <div class="date-badge owner">__OWNER__</div>
        </div>
    </header>
    <div class="main-tabs">
        <button class="main-tab-btn active" onclick="switchTab('overview',this)"><span class="tab-icon">&#x1F4CA;</span> 整体看板</button>
        <button class="main-tab-btn" onclick="switchTab('cat2',this)"><span class="tab-icon">&#x1F4C1;</span> 二级品类看板</button>
        <button class="main-tab-btn" onclick="switchTab('cat3',this)"><span class="tab-icon">&#x1F30D;</span> 三级品类看板</button>
        <button class="main-tab-btn" onclick="switchTab('inventory',this)"><span class="tab-icon">&#x1F4E6;</span> 库存质押</button>
        <button class="main-tab-btn" onclick="switchTab('strategy',this)"><span class="tab-icon">&#x1F3AF;</span> 策略与抓手</button>
    </div>
    <div id="tab-overview" class="main-tab-content active"></div>
    <div id="tab-cat2" class="main-tab-content"></div>
    <div id="tab-cat3" class="main-tab-content"></div>
    <div id="tab-inventory" class="main-tab-content"></div>
    <div id="tab-strategy" class="main-tab-content"></div>
</div>
<footer class="footer">__TITLE__ &middot; __DATE_RANGE__</footer>
<div class="save-toast" id="save-toast"><span>&#x2705;</span> 已保存</div>
<script>
const DATA = __DATA_JSON__;
const REGION_DATA = DATA.regionData || [];
const CAT_SUMMARY = DATA.catSummary || [];
const CAT2_DATA = DATA.cat2Data || [];
const CAT3_DATA = DATA.cat3Data || [];
const LOW_PROFIT = DATA.lowProfitModules || [];
const MODULE_COUNT = DATA.strategyModuleCount || LOW_PROFIT.length || 5;
const DEFAULT_STRATEGIES = {};
const STRAT_KEY = '__STORAGE_KEY__';

function loadEdits(){try{return JSON.parse(localStorage.getItem(STRAT_KEY))||{}}catch(e){return{}}}
function saveEdits(e){localStorage.setItem(STRAT_KEY,JSON.stringify(e))}
function showToast(msg){const t=document.getElementById('save-toast');if(msg)t.innerHTML='<span>&#x2705;</span> '+escHtml(String(msg));t.classList.add('show');setTimeout(()=>t.classList.remove('show'),1800)}
function stripPlaybookRefs(s){if(s==null)return'';return String(s).replace(/\s*\[[^\]]*(?:PLAY|AMZ)-[A-Z0-9_-]+[^\]]*\]/gi,'').replace(/\b(?:PLAY|AMZ)-[A-Z0-9_-]+\b/gi,'').replace(/[ \t]{2,}/g,' ').replace(/ *，/g,'，').replace(/ *；/g,'；').trim()}
function getVal(k,f){const e=loadEdits();let d=DEFAULT_STRATEGIES[k]||{};if(!d||Object.keys(d).length===0){d=(LOW_PROFIT||[]).find(x=>x.key===k)||{}}const ev=(e[k]&&e[k][f]!==undefined)?e[k][f]:undefined;const val=(ev!==undefined)?ev:(d[f]||'');return STRAT_FIELDS&&STRAT_FIELDS.includes(f)?stripPlaybookRefs(val):val}
function setVal(k,f,v){const e=loadEdits();if(!e[k])e[k]={};e[k][f]=stripPlaybookRefs(v);saveEdits(e);showToast()}
function compactLines(){return Array.from(arguments).map(v=>stripPlaybookRefs(v||'')).filter(v=>v&&v.trim()).join('\n')}
function getStrategyText(k){return compactLines(getVal(k,'strategy'),getVal(k,'evidence'),getVal(k,'judgement'))}
function getActionText(k){return compactLines(getVal(k,'action'),getVal(k,'actionParams'),getVal(k,'acceptance'))}
function escHtml(s){return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/\n/g,'<br>')}
function mkEditable(key,field,ph,isTA,displayVal){const val=displayVal!==undefined?stripPlaybookRefs(displayVal):getVal(key,field);const id='ec_'+btoa(unescape(encodeURIComponent(key+'|'+field))).replace(/=/g,'');const disp=val?escHtml(val):'<span style="color:var(--t3)">'+ph+'</span>';return '<div class="editable" id="'+id+'" onclick="startEdit(\''+id+'\',\''+key+'\',\''+field+'\','+(isTA?'true':'false')+')"><span class="eh">点击编辑</span><span class="ct">'+disp+'</span></div>'}
function startEdit(id,key,field,isTA){const el=document.getElementById(id);if(el.classList.contains('editing'))return;el.classList.add('editing');const cur=getVal(key,field);if(isTA){el.innerHTML='<textarea id="'+id+'_i" onblur="finishEdit(\''+id+'\',\''+key+'\',\''+field+'\')">'+escHtml(cur)+'</textarea>'}else{el.innerHTML='<input type="text" id="'+id+'_i" value="'+cur.replace(/"/g,'&quot;')+'" onblur="finishEdit(\''+id+'\',\''+key+'\',\''+field+'\')" onkeydown="if(event.key===\'Enter\'){this.blur()}">'}const i=document.getElementById(id+'_i');i.focus();if(i.select)i.select()}
function finishEdit(id,key,field){const el=document.getElementById(id);const i=document.getElementById(id+'_i');if(!i)return;const v=i.value.trim();setVal(key,field,v);el.classList.remove('editing');el.innerHTML='<span class="eh">点击编辑</span><span class="ct">'+(v?escHtml(v):'<span style="color:var(--t3)">点击填写</span>')+'</span>'}
const STRAT_FIELDS=['title','northStar','strategy','operationAction','marketingAction','evidence','judgement','actionParams','acceptance','problems','action'];
function baseStrategyModules(){const blank=Array.from({length:MODULE_COUNT},(_,i)=>({key:'mod'+(i+1),title:'模块 '+(i+1),northStar:'',strategy:'',operationAction:'',marketingAction:'',problems:'',action:'',evidence:'',judgement:'',actionParams:'',acceptance:'',issues:[],playRefs:[],actions:[],metrics:{}}));return LOW_PROFIT.length>0?LOW_PROFIT:blank}
function blankStrategyModules(){const base=baseStrategyModules();return base.map((m,i)=>({key:m.key||('module_'+(i+1)),title:'',northStar:'',strategy:'',operationAction:'',marketingAction:'',problems:'',action:'',evidence:'',judgement:'',actionParams:'',acceptance:'',issues:[],playRefs:[],actions:[],metrics:m.metrics||{},quadrant:''}))}
function isStrategyCleared(){const e=loadEdits();return !!(e&&e.__cleared===true)}
function cloneJson(v){return JSON.parse(JSON.stringify(v==null?{}:v))}
function collectCurrentStrategyModules(){const modules=baseStrategyModules();return modules.map((m,i)=>{const key=m.key||('module_'+(i+1));const out=cloneJson(m);out.key=key;STRAT_FIELDS.forEach(f=>{out[f]=getVal(key,f)});return out})}
function collectExportStrategyModules(){const modules=baseStrategyModules();const edits=loadEdits();return modules.map((m,i)=>{const key=m.key||('module_'+(i+1));const out=cloneJson(m);out.key=key;STRAT_FIELDS.forEach(f=>{const ev=edits&&edits[key]&&edits[key][f]!==undefined?edits[key][f]:undefined;if(ev!==undefined&&String(ev).trim()!==''){out[f]=stripPlaybookRefs(ev)}else{out[f]=stripPlaybookRefs(out[f]||'')}});out.playRefs=[];if(Array.isArray(out.actions)){out.actions=out.actions.map(a=>{const b=cloneJson(a);delete b.playRef;return b})}return out})}
function buildSolidifiedData(){const d=cloneJson(DATA);const modules=collectExportStrategyModules();d.lowProfitModules=modules;d.strategyModuleCount=modules.length;return d}
function readAiLayer(){try{const el=document.getElementById('ai-data-layer');return el?JSON.parse(el.textContent||'{}'):{} }catch(e){return{}}}
function buildSolidifiedAiLayer(data){const ai=readAiLayer();const modules=data.lowProfitModules||[];ai.meta=ai.meta||{};ai.meta.exportedAt=new Date().toISOString();ai.meta.storageMode='embedded_html';ai.kpis=ai.kpis||{};ai.kpis.decisionModuleCount=modules.length;ai.decisionModules=modules;ai.summary=stripPlaybookRefs((ai.summary||'')+'；当前文件已固化页面策略编辑，转发后不依赖本机 localStorage。');return ai}
function jsonForScript(obj){return JSON.stringify(obj,null,2).replace(/</g,'\\u003c').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029')}
function jsSingleQuote(s){return String(s).replace(/\\/g,'\\\\').replace(/'/g,"\\'").replace(/\r/g,'\\r').replace(/\n/g,'\\n')}
function safeFileName(s){return String(s||'BI看板').replace(/[\\/:*?"<>|]+/g,'_').replace(/\s+/g,'_').slice(0,120)||'BI看板'}
function downloadText(text,fileName,mime){const blob=new Blob([text],{type:mime||'text/plain;charset=utf-8'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=fileName;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500)}
function exportStrategyJson(){const payload={type:'company-bi-dashboard-strategies',version:1,exportedAt:new Date().toISOString(),storageKey:STRAT_KEY,title:document.title,dateRange:(DATA&&DATA.dateRange)||'',edits:loadEdits(),modules:collectExportStrategyModules(),note:'edits为本机草稿；modules为导出用完整策略卡，空白覆盖不会抹掉原始策略。'};downloadText(jsonForScript(payload),safeFileName(document.title)+'_策略备份.json','application/json;charset=utf-8');showToast('已导出策略JSON')}
function exportSolidifiedHtml(){if(document.activeElement&&document.activeElement.blur)document.activeElement.blur();const solidData=buildSolidifiedData();const solidAi=buildSolidifiedAiLayer(solidData);const newKey=STRAT_KEY+'_solid_'+Date.now();const root=document.documentElement.cloneNode(true);root.querySelectorAll('script').forEach(sc=>{if(sc.id==='ai-data-layer'){sc.textContent=jsonForScript(solidAi);return;}if(!sc.type||sc.type==='text/javascript'){let code=sc.textContent||'';code=code.replace(/const DATA = [\s\S]*?;\nconst REGION_DATA =/,'const DATA = '+jsonForScript(solidData)+';\nconst REGION_DATA =');code=code.replace(/const STRAT_KEY = '[^']*';/,"const STRAT_KEY = '"+jsSingleQuote(newKey)+"';");sc.textContent=code;}});downloadText('<!DOCTYPE html>\n'+root.outerHTML,safeFileName(document.title)+'_已保存策略版.html','text/html;charset=utf-8');showToast('已导出固化HTML')}
function importStrategyPayload(payload){let edits=payload&&payload.edits;if((!edits||typeof edits!=='object')&&Array.isArray(payload&&payload.modules)){edits={};payload.modules.forEach(m=>{if(!m||!m.key)return;edits[m.key]={};STRAT_FIELDS.forEach(f=>{if(m[f]!==undefined)edits[m.key][f]=m[f]})})}if(!edits||typeof edits!=='object'||Array.isArray(edits))throw new Error('JSON中未找到可导入的策略数据');saveEdits(edits)}
function importStrategyJsonFile(file){if(!file)return;const reader=new FileReader();reader.onload=function(){try{importStrategyPayload(JSON.parse(reader.result));alert('策略JSON导入完成，页面将重新加载。');location.reload()}catch(e){alert('导入失败：'+e.message)}};reader.readAsText(file,'utf-8')}
function clearLocalStrategyDraft(){Object.keys(localStorage).forEach(k=>{if(k===STRAT_KEY||k.indexOf('bi_dashboard_edits_')===0)localStorage.removeItem(k)});const blanks={__cleared:true};blankStrategyModules().forEach(m=>{blanks[m.key]={title:'',northStar:'',strategy:'',operationAction:'',marketingAction:'',evidence:'',judgement:'',actionParams:'',acceptance:'',problems:'',action:''}});saveEdits(blanks);showToast('已清空草稿与预填策略');setTimeout(()=>location.reload(),350)}
function fp(v){return v!=null&&isFinite(v)?(v*100).toFixed(2)+'%':'/'}
function fps(v){return v!=null&&isFinite(v)?(v*100).toFixed(1)+'%':'/'}
function fm(v){return v!=null?'\u00a5'+Number(v).toLocaleString('zh-CN',{minimumFractionDigits:0,maximumFractionDigits:0}):'/'}
function gc(v){return v>0?'cg':v<0?'cr':''}
function pc(v){if(v==null||!isFinite(v))return'tm';return v>=.18?'tg':v>=.1?'tm':'tb'}
function switchTab(id,btn){document.querySelectorAll('.main-tab-btn').forEach(b=>b.classList.remove('active'));document.querySelectorAll('.main-tab-content').forEach(c=>c.classList.remove('active'));document.getElementById('tab-'+id).classList.add('active');if(btn)btn.classList.add('active')}
function getQuadrant(pr,gr){pr=pr!=null&&isFinite(pr)?pr:null;gr=gr!=null&&isFinite(gr)?gr:null;if(pr==null||gr==null)return{id:'h3',label:'H3 \u521b\u65b0',cls:'quad-h3'};if(pr>=.15&&gr>=0)return{id:'h2',label:'H2 \u660e\u661f',cls:'quad-h2'};if(pr<.1&&gr<0)return{id:'h0',label:'H0 \u5220\u9664',cls:'quad-h0'};if(gr<0)return{id:'h1',label:'H1 \u73b0\u91d1\u6d41',cls:'quad-h1'};if(pr>=0&&gr>=0)return{id:'h3',label:'H3 \u521b\u65b0',cls:'quad-h3'};return{id:'h3',label:'H3 \u521b\u65b0',cls:'quad-h3'}}
function quadTag(pr,gr){const q=getQuadrant(pr,gr);return'<span class="quad-tag">'+q.label+'</span>'}
function legendBar(){return'<div class="legend-bar"><span><span class="legend-dot" style="background:var(--gn)"></span>H2 \u660e\u661f\uff08\u5229\u6da6\u7387\u226515% \u4e14 \u589e\u901f\u22650%\uff09</span><span><span class="legend-dot" style="background:var(--ac)"></span>H3 \u521b\u65b0\uff08\u5229\u6da6\u7387\u22650% \u4e14 \u589e\u901f\u22650%\uff09</span><span><span class="legend-dot" style="background:var(--yl)"></span>H1 \u73b0\u91d1\u6d41\uff08\u5229\u6da6\u738710%-15% \u4e14 \u589e\u901f<0%\uff09</span><span><span class="legend-dot" style="background:var(--rd)"></span>H0 \u5220\u9664\uff08\u5229\u6da6\u7387<10% \u4e14 \u589e\u901f<0%\uff09</span></div>'}
const _sortState={};
function doSort(data,tid,key,dir){return[...data].sort((a,b)=>{let va=a[key],vb=b[key];if(va==null)va=-9999;if(vb==null)vb=-9999;if(typeof va==='string')return dir==='asc'?va.localeCompare(vb,'zh'):vb.localeCompare(va,'zh');return dir==='asc'?va-vb:vb-va})};
function _sort(tid,key,fn){const s=_sortState[tid]||{key:null,dir:'asc'};if(s.key===key)s.dir=s.dir==='asc'?'desc':'asc';else{s.key=key;s.dir='asc'}_sortState[tid]=s;fn()}
function _si(tid,key){const s=_sortState[tid];if(!s||s.key!==key)return'';return s.dir==='asc'?' asc':' desc'}
function _sd(tid,data){const s=_sortState[tid];if(!s||!s.key)return[...data];return doSort(data,tid,s.key,s.dir)}
function _th(tid,key,label,fn,cls){return'<th class="'+(cls||'')+' sortable'+_si(tid,key)+'" onclick="_sort(\''+tid+'\',\''+key+'\','+fn.name+')" style="cursor:pointer">'+label+'</th>'}
function _thn(tid,key,label,fn,cls){return'<th class="num '+(cls||'')+' sortable'+_si(tid,key)+'" onclick="_sort(\''+tid+'\',\''+key+'\','+fn.name+')" style="cursor:pointer">'+label+'</th>'}

function buildOverview(){
    const c=document.getElementById('tab-overview');
    const ts=REGION_DATA.reduce((s,r)=>s+(r.sales2026||0),0);
    const tu=REGION_DATA.reduce((s,r)=>s+(r.sales||0),0);
    const ap=REGION_DATA.length?REGION_DATA.reduce((s,r)=>s+(r.profitRate||0),0)/REGION_DATA.length:0;
    const aa=REGION_DATA.length?REGION_DATA.reduce((s,r)=>s+(r.acos||0),0)/REGION_DATA.length:0;
    const bdData=DATA.budgetData||{byOwner:[],byProduct:[],summary:{}};
    const br=bdData.summary.overallRate||0;
    let h='<div class="kpi-row"><div class="kpi-card kpi-ac"><div class="kpi-card-header"><div class="kpi-title">总GMV</div><div class="kpi-icon">&#x1F4B0;</div></div><div class="kpi-value">'+fm(ts)+'</div><div class="kpi-sub neutral">'+REGION_DATA.length+'个区域</div></div><div class="kpi-card kpi-gn"><div class="kpi-card-header"><div class="kpi-title">总销量</div><div class="kpi-icon">&#x1F4E6;</div></div><div class="kpi-value">'+tu.toLocaleString()+'</div><div class="kpi-sub neutral">周销量</div></div><div class="kpi-card kpi-yl"><div class="kpi-card-header"><div class="kpi-title">平均利润率</div><div class="kpi-icon">&#x1F4CA;</div></div><div class="kpi-value">'+fps(ap)+'</div><div class="kpi-sub '+(ap>=.18?'positive':ap>=.1?'neutral':'negative')+'">'+(ap>=.18?'健康':'需关注')+'</div></div><div class="kpi-card kpi-sk"><div class="kpi-card-header"><div class="kpi-title">平均ACOS</div><div class="kpi-icon">&#x1F4E2;</div></div><div class="kpi-value">'+fps(aa)+'</div><div class="kpi-sub neutral">广告花费占比</div></div><div class="kpi-card kpi-gn"><div class="kpi-card-header"><div class="kpi-title">预算达成率</div><div class="kpi-icon">&#x1F3AF;</div></div><div class="kpi-value">'+fps(br)+'</div><div class="kpi-sub '+(br>=1?'positive':'negative')+'">'+(br>=1?'达标':'未达标')+'</div></div></div>';
    h+=legendBar();
    // === V3.2：负责人预算达成表（移到区域概览上方，表头用Excel原列名，colgroup固定列宽确保对齐 ===
    if((bdData.byOwner||[]).length){
        h+='<div class="table-container"><div class="table-header"><div class="table-title">&#x1F4B0; 负责人预算达成</div></div><div class="table-wrap"><table style="table-layout:fixed;width:100%"><colgroup><col style="width:12%"><col style="width:20%"><col style="width:20%"><col style="width:14%"><col style="width:14%"><col style="width:20%"></colgroup><thead><tr>';
        h+='<th>负责人</th><th class="num group-fin">预算销售额目标</th><th class="num group-fin">2026年销售额-实际</th><th class="num group-fin">实际达成%</th><th class="num group-biz">利润率</th><th class="group-hl" style="text-align:center">状态</th>';
        h+='</tr></thead><tbody>';
        (bdData.byOwner||[]).forEach(o=>{const rate=o.achievementRate||0;const rateCls=rate>=1?'cg':(rate>=0.8?'cy':'cr');const status=rate>=1?'达标':'未达标';const statusCls=rate>=1?'tg':'tb';h+='<tr><td class="cb">'+o.owner+'</td><td class="num">'+fm(o.budgetTarget)+'</td><td class="num">'+fm(o.actualSales)+'</td><td class="num '+rateCls+'">'+fp(rate)+'</td><td class="num">'+fp(o.profitRate)+'</td><td style="text-align:center"><span class="tag '+statusCls+'">'+status+'</span></td></tr>'});
        const s=bdData.summary||{};const sRate=s.overallRate||0;
        h+='<tr class="summary-row"><td>总计</td><td class="num">'+fm(s.totalBudget)+'</td><td class="num">'+fm(s.totalActual)+'</td><td class="num '+(sRate>=1?'cg':'cr')+'">'+fp(sRate)+'</td><td class="num">-</td><td style="text-align:center"><span class="tag '+(sRate>=1?'tg':'tb')+'">'+(sRate>=1?'达标':'未达标')+'</span></td></tr>';
        h+='</tbody></table></div></div>';
    }
    const rs=_sd('ov_region',REGION_DATA);
    h+='<div class="table-container"><div class="table-header"><div class="table-title">&#x1F4CA; 区域概览</div></div><div class="table-wrap"><table><thead><tr><th></th><th class="group-fin" colspan="2" style="text-align:center">财务指标</th><th class="group-biz" colspan="4" style="text-align:center">业务指标</th><th class="group-hl" style="text-align:center">四象限</th></tr><tr>';
    h+=_th('ov_region','region','区域',buildOverview)+_thn('ov_region','sales2026','GMV',buildOverview,'group-fin')+_thn('ov_region','profitRate','利润率',buildOverview,'group-fin')+_thn('ov_region','sales','销量',buildOverview,'group-biz')+_thn('ov_region','yoyGrowth','同比增速',buildOverview,'group-biz')+_thn('ov_region','acos','ACOS',buildOverview,'group-biz')+_thn('ov_region','cvr','CVR',buildOverview,'group-biz')+'<th class="group-hl">四象限</th></tr></thead><tbody>';
    rs.forEach(r=>{const q=getQuadrant(r.profitRate,r.yoyGrowth);h+='<tr class="'+q.cls+'"><td class="cb">'+r.region+'</td><td class="num">'+fm(r.sales2026)+'</td><td class="num"><span class="tag '+pc(r.profitRate)+'">'+fp(r.profitRate)+'</span></td><td class="num">'+(r.sales||'/')+'</td><td class="num '+gc(r.yoyGrowth)+'">'+fp(r.yoyGrowth)+'</td><td class="num">'+fp(r.acos)+'</td><td class="num">'+fp(r.cvr)+'</td><td>'+quadTag(r.profitRate,r.yoyGrowth)+'</td></tr>'});
    h+='</tbody></table></div></div>';
    const cs2=_sd('ov_cat',CAT_SUMMARY);
    h+='<div class="table-container"><div class="table-header"><div class="table-title">&#x1F4C1; 品类概览</div></div><div class="table-wrap"><table><thead><tr><th></th><th class="group-fin" colspan="2" style="text-align:center">财务指标</th><th class="group-biz" colspan="3" style="text-align:center">业务指标</th><th class="group-hl" style="text-align:center">四象限</th></tr><tr>';
    h+=_th('ov_cat','category','品类',buildOverview)+_thn('ov_cat','sales2026','GMV',buildOverview,'group-fin')+_thn('ov_cat','profitRate','利润率',buildOverview,'group-fin')+_thn('ov_cat','sales','销量',buildOverview,'group-biz')+_thn('ov_cat','yoyGrowth','同比增速',buildOverview,'group-biz')+_thn('ov_cat','acos','ACOS',buildOverview,'group-biz')+'<th class="group-hl">四象限</th></tr></thead><tbody>';
    cs2.forEach(r=>{const q=getQuadrant(r.profitRate,r.yoyGrowth);h+='<tr class="'+q.cls+'"><td class="cb">'+r.category+'</td><td class="num">'+fm(r.sales2026)+'</td><td class="num"><span class="tag '+pc(r.profitRate)+'">'+fp(r.profitRate)+'</span></td><td class="num">'+(r.sales||'/')+'</td><td class="num '+gc(r.yoyGrowth)+'">'+fp(r.yoyGrowth)+'</td><td class="num">'+fp(r.acos)+'</td><td>'+quadTag(r.profitRate,r.yoyGrowth)+'</td></tr>'});
    const cv=CAT_SUMMARY.filter(r=>r.profitRate!=null);
    h+='<tr class="summary-row"><td>汇总（'+CAT_SUMMARY.length+'个品类）</td><td class="num">'+fm(CAT_SUMMARY.reduce((s,r)=>s+(r.sales2026||0),0))+'</td><td class="num">'+(cv.length?fps(cv.reduce((s,r)=>s+r.profitRate,0)/cv.length):'/')+'</td><td class="num">'+CAT_SUMMARY.reduce((s,r)=>s+(r.sales||0),0)+'</td><td class="num">-</td><td class="num">-</td><td>-</td></tr>';
    h+='</tbody></table></div></div>';
    c.innerHTML=h;
}

function buildCat2(){
    const c=document.getElementById('tab-cat2');
    const sorted=_sd('cat2',CAT2_DATA);
    let h='<div class="hint-bar"><span>&#x1F4A1;</span> 二级品类明细 · 点击列头可排序  |  共 '+CAT2_DATA.length+' 项</div>'+legendBar();
    h+='<div class="table-container"><div class="table-header"><div class="table-title">&#x1F4C1; 二级品类明细</div></div><div class="table-wrap"><table><thead><tr><th></th><th></th><th class="group-fin" colspan="2" style="text-align:center">财务指标</th><th class="group-biz" colspan="5" style="text-align:center">业务指标</th><th class="group-hl" style="text-align:center">四象限</th></tr><tr>';
    h+=_th('cat2','country','国家',buildCat2)+_th('cat2','category','二级品类',buildCat2)+_thn('cat2','sales2026','GMV',buildCat2,'group-fin')+_thn('cat2','profitRate','利润率',buildCat2,'group-fin')+_thn('cat2','sales','销量',buildCat2,'group-biz')+_thn('cat2','yoyGrowth','同比增速',buildCat2,'group-biz')+_thn('cat2','acos','ACOS',buildCat2,'group-biz')+_thn('cat2','returnRate','退货率',buildCat2,'group-biz')+'<th class="group-biz">库存可售天数</th><th class="group-hl">四象限</th></tr></thead><tbody>';
    sorted.forEach(r=>{const q=getQuadrant(r.profitRate,r.yoyGrowth);h+='<tr class="'+q.cls+'"><td class="cb">'+r.country+'</td><td>'+r.category+'</td><td class="num">'+fm(r.sales2026)+'</td><td class="num"><span class="tag '+pc(r.profitRate)+'">'+fp(r.profitRate)+'</span></td><td class="num">'+(r.sales||'/')+'</td><td class="num '+gc(r.yoyGrowth)+'">'+fp(r.yoyGrowth)+'</td><td class="num">'+fp(r.acos)+'</td><td class="num">'+fp(r.returnRate)+'</td><td class="num">'+(r.stockDays!=null?Math.round(r.stockDays)+'天':'/')+'</td><td>'+quadTag(r.profitRate,r.yoyGrowth)+'</td></tr>'});
    const v=CAT2_DATA.filter(r=>r.profitRate!=null);
    h+='<tr class="summary-row"><td colspan="2">汇总（'+CAT2_DATA.length+'项）</td><td class="num">'+fm(CAT2_DATA.reduce((s,r)=>s+(r.sales2026||0),0))+'</td><td class="num">'+(v.length?fps(v.reduce((s,r)=>s+r.profitRate,0)/v.length):'/')+'</td><td class="num">'+CAT2_DATA.reduce((s,r)=>s+(r.sales||0),0)+'</td><td class="num">-</td><td class="num">-</td><td class="num">-</td><td class="num">-</td><td>-</td></tr>';
    h+='</tbody></table></div></div>';
    c.innerHTML=h;
}

function buildCat3(){
    const c=document.getElementById('tab-cat3');
    const sorted=_sd('cat3',CAT3_DATA);
    let parts=[];
    parts.push(`<div class="hint-bar"><span>&#x1F4A1;</span> 三级品类明细 · 共 ${CAT3_DATA.length} 个产品 · 点击列头可排序</div>`);
    parts.push(legendBar());
    // 检测是否有费率指标数据（V3：质押率已移至独立库存Tab，此处不再展示）
    const hasFeeRates = CAT3_DATA.some(r => r.headFreightRate != null || r.fbaRate != null || r.commissionRate != null);

    let feeHeader = '';
    let feeCols = '';
    if (hasFeeRates) {
        feeHeader = '<th class="group-fee" colspan="5" style="text-align:center">费率指标</th>';
        feeCols = _thn('cat3','headFreightRate','头程费率',buildCat3,'group-fee')
            + _thn('cat3','storageRate','仓储费率',buildCat3,'group-fee')
            + _thn('cat3','fbaRate','FBA费率',buildCat3,'group-fee')
            + _thn('cat3','costRate','成本费率',buildCat3,'group-fee')
            + _thn('cat3','commissionRate','佣金费率',buildCat3,'group-fee');
    }

    parts.push(`<div class="table-container"><div class="table-header"><div class="table-title">&#x1F30D; 三级品类明细（产品×国家）</div></div><div class="table-wrap"><table><thead><tr>
        <th></th><th></th>
        <th class="group-pr" colspan="3" style="text-align:center">预算达成</th>
        <th class="group-fin" colspan="3" style="text-align:center">财务指标</th>
        <th class="group-biz" colspan="5" style="text-align:center">业务指标</th>
        ${feeHeader}
        <th class="group-hl" style="text-align:center">四象限</th>
        <th style="text-align:center">负责人</th>
    </tr><tr>
        ${_th('cat3','country','国家',buildCat3,'sticky-country-head')}
        ${_th('cat3','product','三级品类',buildCat3,'sticky-product-head')}
        ${_thn('cat3','budgetTarget','预算销售额目标',buildCat3,'group-pr')}
        ${_thn('cat3','actualSales','2026年销售额-实际',buildCat3,'group-pr')}
        ${_thn('cat3','achievementRate','实际达成%',buildCat3,'group-pr')}
        ${_thn('cat3','sales2026','GMV',buildCat3,'group-fin')}
        ${_thn('cat3','profitRate','利润率',buildCat3,'group-fin')}
        ${_thn('cat3','tacos','TACOS',buildCat3,'group-fin')}
        ${_thn('cat3','sales','销量',buildCat3,'group-biz')}
        ${_thn('cat3','yoyGrowth','同比增速',buildCat3,'group-biz')}
        ${_thn('cat3','acos','ACOS',buildCat3,'group-biz')}
        ${_thn('cat3','returnRate','退货率',buildCat3,'group-biz')}
        ${_thn('cat3','cvr','CVR',buildCat3,'group-biz')}
        ${hasFeeRates ? _thn('cat3','headFreightRate','头程费率',buildCat3,'group-fee') + _thn('cat3','storageRate','仓储费率',buildCat3,'group-fee') + _thn('cat3','fbaRate','FBA费率',buildCat3,'group-fee') + _thn('cat3','costRate','成本费率',buildCat3,'group-fee') + _thn('cat3','commissionRate','佣金费率',buildCat3,'group-fee') : ''}
        <th>负责人</th>
    </tr></thead><tbody>`);

    // 预算达成数据：优先从预算-汇总sheet的byProduct匹配
    const bdProdMap={};
    ((DATA.budgetData||{}).byProduct||[]).forEach(p=>{bdProdMap[p.product]=p});

    sorted.forEach(r=>{
        const q=getQuadrant(r.profitRate,r.yoyGrowth);
        let feeCellsStr = '';
        if (hasFeeRates) {
            feeCellsStr = `<td class="num">${fp(r.headFreightRate)}</td><td class="num">${fp(r.storageRate)}</td><td class="num">${fp(r.fbaRate)}</td><td class="num">${fp(r.costRate)}</td><td class="num">${fp(r.commissionRate)}</td>`;
        }
        // 预算达成：优先用预算-汇总sheet的数据
        const bp=bdProdMap[r.product]||{};
        const bt=bp.budgetTarget!=null?bp.budgetTarget:r.budgetTarget;
        const as=bp.actualSales!=null?bp.actualSales:r.sales2026;
        const ar=bp.achievementRate!=null?bp.achievementRate:r.achievementRate;
        const arCls=ar!=null?(ar>=1?'cg':(ar>=0.8?'cy':'cr')):'';
        parts.push(`<tr class="${q.cls}">
            <td class="cb">${r.country}</td>
            <td class="cb2">${r.product}</td>
            <td class="num">${bt!=null?fm(bt):'/'}</td>
            <td class="num">${as!=null?fm(as):'/'}</td>
            <td class="num ${arCls}">${ar!=null?fp(ar):'/'}</td>
            <td class="num">${fm(r.sales2026)}</td>
            <td class="num"><span class="tag ${pc(r.profitRate)}">${fp(r.profitRate)}</span></td>
            <td class="num">${fp(r.tacos||r.acoas)}</td>
            <td class="num">${r.sales!=null?r.sales:'/'}</td>
            <td class="num ${gc(r.yoyGrowth)}">${fp(r.yoyGrowth)}</td>
            <td class="num">${fp(r.acos)}</td>
            <td class="num">${fp(r.returnRate)}</td>
            <td class="num">${fp(r.cvr)}</td>
            ${feeCellsStr}
            <td>${quadTag(r.profitRate,r.yoyGrowth)}</td>
            <td>${r.owner||'/'}</td>
        </tr>`);
    });
    parts.push('</tbody></table></div></div>');
    c.innerHTML=parts.join('');
}

function buildInventory(){
    const c=document.getElementById('tab-inventory');
    const inv=DATA.inventoryData||[];
    let parts=[];
    parts.push('<div class="hint-bar"><span>&#x1F4A1;</span> 库存质押看板 · 30天 vs 7天 vs 未来预算滞压率对比 · 库存处理方案原样取自库存滞压表（完全展示不截断）</div>');
    if(inv.length===0){
        parts.push('<div class="hint-bar" style="background:var(--yld);border-color:var(--yll);color:var(--yl)"><span>&#x26A0;</span> 本期无库存滞压数据。</div>');
        c.innerHTML=parts.join('');
        return;
    }
    const is=_sd('inv',inv);
    parts.push('<div class="table-container"><div class="table-header"><div class="table-title">&#x1F4E6; 库存滞压对比表（30天 vs 7天 vs 未来预算）</div></div><div class="table-wrap"><table style="table-layout:fixed;width:100%"><colgroup><col style="width:8%"><col style="width:14%"><col style="width:6%"><col style="width:9%"><col style="width:9%"><col style="width:10%"><col style="width:8%"><col style="width:36%"></colgroup><thead><tr>'+_th('inv','country','国家',buildInventory)+_th('inv','product','三级品类',buildInventory)+_th('inv','productGrade','定级',buildInventory)+_thn('inv','actualPledgeRate30d','30天滞压率',buildInventory,'group-warn')+_thn('inv','actualPledgeRate7d','7天滞压率',buildInventory,'group-warn')+_thn('inv','futureBudgetPledgeRate','未来预算滞压率',buildInventory,'group-warn')+_th('inv','owner','负责人',buildInventory)+'<th>库存处理方案</th></tr></thead><tbody>');
    is.forEach(r=>{
        const c7=r.actualPledgeRate7d!=null&&r.actualPledgeRate7d>=0.5?'cr':(r.actualPledgeRate7d!=null&&r.actualPledgeRate7d>=0.2?'cy':'cg');
        const c30=r.actualPledgeRate30d!=null&&r.actualPledgeRate30d>=0.5?'cr':(r.actualPledgeRate30d!=null&&r.actualPledgeRate30d>=0.2?'cy':'cg');
        const cf=r.futureBudgetPledgeRate!=null&&r.futureBudgetPledgeRate>=0.5?'cr':(r.futureBudgetPledgeRate!=null&&r.futureBudgetPledgeRate>=0.2?'cy':'cg');
        const planTxt=r.inventoryPlan&&r.inventoryPlan.trim()&&r.inventoryPlan.trim()!=='0'&&r.inventoryPlan.trim()!=='-'?escHtml(r.inventoryPlan):'/';
        parts.push('<tr><td class="cb">'+r.country+'</td><td>'+r.product+'</td><td>'+(r.productGrade||'/')+'</td><td class="num '+c30+'">'+fp(r.actualPledgeRate30d)+'</td><td class="num '+c7+'">'+fp(r.actualPledgeRate7d)+'</td><td class="num '+cf+'">'+fp(r.futureBudgetPledgeRate)+'</td><td>'+(r.owner||'/')+'</td><td style="font-size:13px;line-height:1.7;white-space:pre-line;word-break:break-all;overflow-wrap:break-word">'+planTxt+'</td></tr>');
    });
    parts.push('</tbody></table></div></div>');
    c.innerHTML=parts.join('');
}

function buildStrategy(){
    const c=document.getElementById('tab-strategy');
    let parts=[];
    const modules = isStrategyCleared()?blankStrategyModules():baseStrategyModules();
    // V4：过滤掉 northStar/strategy/operationAction/marketingAction 均为空的模块
    const filledModules = modules.filter(m=>{
        const ns=getVal(m.key,'northStar')||'';
        const st=getVal(m.key,'strategy')||'';
        const oa=getVal(m.key,'operationAction')||'';
        const ma=getVal(m.key,'marketingAction')||'';
        return ns.trim()!=='' || st.trim()!=='' || oa.trim()!=='' || ma.trim()!=='';
    });
    parts.push(`<div class="hint-bar"><span>&#x1F4A1;</span> 策略与抓手 · 共 ${filledModules.length} 个产品有策略内容 · 北极星指标(col41)/策略(col45)/运营抓手(col42)/营销抓手(col43) 原样取自三级品类表 · 空字段不显示 · 三模块分开展示</div>`);
    parts.push(`<div class="strategy-toolbar">
        <button class="btn btn-success" id="exportSolidHtmlBtn"><span>&#x1F4E6;</span> 导出已保存策略版HTML</button>
        <button class="btn btn-primary" id="exportStrategyJsonBtn"><span>&#x1F4E4;</span> 导出策略JSON</button>
        <button class="btn" id="importStrategyJsonBtn"><span>&#x1F4E5;</span> 导入策略JSON</button>
        <button class="btn btn-danger" id="resetStratBtn"><span>&#x1F5D1;&#xFE0F;</span> 清空本机草稿</button>
        <input class="hidden-file-input" type="file" id="strategyJsonInput" accept="application/json,.json">
        <div class="strategy-toolbar-note">说明：北极星指标(col41)、策略(col45)、运营抓手(col42)、营销抓手(col43)来自三级品类表，原样展示，三模块分开。本机编辑会保存为草稿；转发前请导出"已保存策略版HTML"。</div>
    </div>`);
    if(filledModules.length===0){
        parts.push('<div class="hint-bar" style="background:var(--yld);border-color:var(--yll);color:var(--yl)"><span>&#x26A0;</span> 本期三级品类表中未填写北极星指标/策略/运营抓手/营销抓手，无策略内容可展示。</div>');
    }
    filledModules.forEach((m,i)=>{
        const key=m.key;
        const nsVal=getVal(key,'northStar')||'';
        const stVal=getVal(key,'strategy')||'';
        const oaVal=getVal(key,'operationAction')||'';
        const maVal=getVal(key,'marketingAction')||'';
        const issues=(m.issues||[]).map(x=>`<span class="module-meta-tag issue">${x}</span>`).join('');
        const q=m.quadrant?`<span class="module-meta-tag country">${m.quadrant}</span>`:'';
        // 北极星非空才显示
        const nsBlock = nsVal.trim()!=='' ? `<span class="module-meta-tag ns">&#x2B50; 北极星：${escHtml(nsVal)}</span>` : '';
        // V4：策略/运营抓手/营销抓手 三个模块分开，各自非空才显示
        const hasSt=stVal.trim()!=='';
        const hasOa=oaVal.trim()!=='';
        const hasMa=maVal.trim()!=='';
        const cnt=(hasSt?1:0)+(hasOa?1:0)+(hasMa?1:0);
        // 只有一个有内容时占满整行
        const stCls=cnt===1&&hasSt?'full':'';
        const oaCls=cnt===1&&hasOa?'full':'';
        const maCls=cnt===1&&hasMa?'full':'';
        const stBlock = hasSt ? `<div class="strategy-field strategy ${stCls}"><div class="strategy-field-label">&#x1F4CC; 策略</div><div class="strategy-field-content">${mkEditable(key,'strategy','点击填写策略',true,stVal)}</div></div>` : '';
        const oaBlock = hasOa ? `<div class="strategy-field operation ${oaCls}"><div class="strategy-field-label">&#x1F527; 运营抓手</div><div class="strategy-field-content">${mkEditable(key,'operationAction','点击填写运营抓手',true,oaVal)}</div></div>` : '';
        const maBlock = hasMa ? `<div class="strategy-field marketing ${maCls}"><div class="strategy-field-label">&#x1F4E2; 营销抓手</div><div class="strategy-field-content">${mkEditable(key,'marketingAction','点击填写营销抓手',true,maVal)}</div></div>` : '';
        parts.push(`<div class="module-card">
            <div class="module-card-header"><span class="num-badge">${i+1}</span> ${escHtml(m.title||('模块 '+(i+1)))}</div>
            <div class="module-meta">
                ${q}
                ${nsBlock}
                ${issues}
            </div>
            <div class="strategy-grid">
                ${stBlock}
                ${oaBlock}
                ${maBlock}
            </div>
        </div>`);
    });
    c.innerHTML=parts.join('');
    const btn=document.getElementById('resetStratBtn');
    if(btn)btn.addEventListener('click',function(){if(confirm('确认清空当前页面所有策略草稿和预填策略显示？清空后页面策略字段会变为空白；已另行导出的固化HTML不受影响。')){clearLocalStrategyDraft();}});
    const exportHtmlBtn=document.getElementById('exportSolidHtmlBtn');
    if(exportHtmlBtn)exportHtmlBtn.addEventListener('click',exportSolidifiedHtml);
    const exportJsonBtn=document.getElementById('exportStrategyJsonBtn');
    if(exportJsonBtn)exportJsonBtn.addEventListener('click',exportStrategyJson);
    const importBtn=document.getElementById('importStrategyJsonBtn');
    const importInput=document.getElementById('strategyJsonInput');
    if(importBtn&&importInput){importBtn.addEventListener('click',()=>importInput.click());importInput.addEventListener('change',()=>importStrategyJsonFile(importInput.files&&importInput.files[0]));}
}

document.addEventListener('DOMContentLoaded',()=>{buildOverview();buildCat2();buildCat3();buildInventory();buildStrategy()});
</script>
<script type="application/json" id="ai-data-layer">__AI_DATA_JSON__</script>
</body>
</html>'''


def generate_html(data, title='产品周报BI看板', date_range='', owner='产品运营', storage_key='bi_dashboard_edits'):
    """Generate standalone HTML dashboard with embedded data"""
    resolved_date = date_range or data.get('dateRange', '')
    ai_data = build_ai_data_layer(data, title, resolved_date, owner)
    data_json = json.dumps(data, ensure_ascii=False, default=str)
    ai_data_json = json.dumps(ai_data, ensure_ascii=False, default=str)
    title_html = title.replace('BI看板', '<span>BI看板</span>')
    if '<span>' not in title_html:
        title_html = title + ' <span>BI看板</span>'

    html = HTML_TEMPLATE
    html = html.replace('__TITLE__', title)
    html = html.replace('__TITLE_HTML__', title_html)
    html = html.replace('__DATA_JSON__', data_json)
    html = html.replace('__AI_DATA_JSON__', ai_data_json)
    html = html.replace('__STORAGE_KEY__', storage_key)
    html = html.replace('__DATE_RANGE__', resolved_date or '日期待确认')
    html = html.replace('__OWNER__', owner)
    return html


def main():
    if len(sys.argv) < 2:
        print('用法: python extract_and_generate.py <excel_path> [output_dir] [--title "标题"] [--date "日期范围"] [--owner "负责人"]')
        sys.exit(1)

    excel_path = sys.argv[1]
    args = sys.argv[2:]
    output_dir = None
    title = '产品周报 BI看板'
    date_range = ''
    owner = '产品运营'

    i = 0
    while i < len(args):
        if args[i] == '--title' and i+1 < len(args):
            title = args[i+1]; i += 2
        elif args[i] == '--date' and i+1 < len(args):
            date_range = args[i+1]; i += 2
        elif args[i] == '--owner' and i+1 < len(args):
            owner = args[i+1]; i += 2
        elif not args[i].startswith('--'):
            output_dir = args[i]; i += 1
        else:
            i += 1

    if not output_dir:
        output_dir = os.path.dirname(excel_path) or '.'

    if not os.path.exists(excel_path):
        print(f'错误: 文件不存在 {excel_path}')
        sys.exit(1)

    print(f'读取Excel: {excel_path}')
    data = extract_data(excel_path)
    fmt = data.get('format', 'unknown')
    print(f'  Excel格式: {fmt}')
    print(f'  日期范围: {data.get("dateRange", "")}')
    print(f'  区域数据: {len(data.get("regionData", []))} 条')
    print(f'  品类概览: {len(data.get("catSummary", []))} 条')
    print(f'  二级品类: {len(data.get("cat2Data", []))} 条')
    print(f'  三级品类: {len(data.get("cat3Data", []))} 条')
    print(f'  策略模块: {len(data.get("lowProfitModules", []))} 个')
    for w in data.get('_warnings', []):
        print(f'  [WARN] {w}')

    if not date_range:
        date_range = data.get('dateRange', '')

    file_hash = hashlib.md5(os.path.abspath(excel_path).encode('utf-8')).hexdigest()[:12]
    storage_key = f'bi_dashboard_edits_{file_hash}'

    print(f'生成HTML看板...')
    html = generate_html(data, title=title, date_range=date_range, owner=owner, storage_key=storage_key)

    base_name = os.path.splitext(os.path.basename(excel_path))[0]
    # 清理文件名中的特殊字符
    base_name = re.sub(r'[~]', '-', base_name)
    output_path = os.path.join(output_dir, f'{base_name}_BI看板.html')

    os.makedirs(output_dir, exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html)

    size_kb = os.path.getsize(output_path) / 1024
    print(f'[OK] 生成完成: {output_path} ({size_kb:.1f} KB)')


if __name__ == '__main__':
    main()
