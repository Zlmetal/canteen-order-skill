"""
食堂采购平台批量下单脚本

通过浏览器CDP在贵州省校园采购全链监管平台上按照"一顿一单"的方式批量创建订单。
依赖 procurement-login 技能完成登录后，直接调用下单API。

使用方法:
    from batch_order import parse_order_sheet, batch_submit_orders
    inst, tab = ...  # 已登录的浏览器实例和tab
    orders = parse_order_sheet("下单表路径.xlsx")
    results = batch_submit_orders(inst, tab, orders)

依赖:
    - procurement-login 技能（登录）
    - browser 技能（CDP通信）
    - 已登录的浏览器会话
"""

import json
import re
import time
import math
import pandas as pd
import nodriver.cdp.runtime as cdp_runtime
import json
from pathlib import Path

# 本地映射缓存（与 generate_order.py 共享同一文件）
CACHE_FILE = Path.home() / "Desktop" / "食堂下单" / "食材映射缓存.json"


def load_mapping_cache():
    """从本地JSON文件加载食材→商品映射缓存。"""
    if not CACHE_FILE.exists():
        return {}
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except (json.JSONDecodeError, OSError):
        pass
    return {}


def save_mapping_cache(cache):
    """将映射缓存保存到本地JSON文件。"""
    CACHE_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def _extract_base_name(name):
    """从商品名/食材名中提取基础食材名（去掉【加工方式】和（规格））。"""
    clean = re.sub(r'[【][^】]+[】]', '', name)
    clean = re.sub(r'[（(][^)）]*[)）]', '', clean).strip()
    return clean


def _fuzzy_match_items(item_names, goods_map):
    """对精确匹配失败的食材名进行模糊匹配，返回建议映射。
    
    匹配策略：
    1. 基础名完全匹配（唯一）
    2. 食材名是商品名前缀（唯一）
    3. 商品基础名包含食材基础名，长度比>=50%（唯一）
    4. 子串包含匹配（唯一）
    
    返回: dict, {食材名: 建议商品名}  仅包含有唯一候选的情况
    """
    goods_base_map = {name: _extract_base_name(name) for name in goods_map}
    suggestions = {}
    
    for food_name in item_names:
        food_base = _extract_base_name(food_name)
        
        # 基础名完全匹配
        exact = [n for n, b in goods_base_map.items() if b == food_base]
        if len(exact) == 1:
            suggestions[food_name] = exact[0]
            continue
        
        # 前缀匹配
        prefix = [n for n in goods_map if n.startswith(food_name)]
        if len(prefix) == 1:
            suggestions[food_name] = prefix[0]
            continue
        
        # 商品基础名包含食材基础名，长度比>=50%
        contains = [n for n, b in goods_base_map.items() 
                    if food_base in b and food_base != b and len(food_base) >= len(b) * 0.5]
        if len(contains) == 1:
            suggestions[food_name] = contains[0]
            continue
        
        # 子串匹配
        substr = [n for n in goods_map if food_name in n]
        if len(substr) == 1:
            suggestions[food_name] = substr[0]
            continue
    
    return suggestions





# ========== 平台常量 ==========

# 平台地址
PLATFORM_URL = "https://your-procurement-platform.example.com/"

# 餐别映射（下单表餐别 → API MealCategoryID）
MEAL_CATEGORY_MAP = {
    "营养餐": 1,
    "非营养餐": 2,
}

# 餐次映射（下单表餐次 → API MealNumberID）
MEAL_TYPE_MAP = {
    "早餐": 3,
    "午餐": 1,   # 营养餐午餐
    "5+X": 11,
    "晚餐": 12,
}

# 商品列表固定路径
DEFAULT_PRODUCT_LIST_PATH = r"桌面\食堂下单\采购平台商品列表.xlsx"


# ========== 下单表解析 ==========

def parse_delivery_time(time_str):
    """将期望送达时间转换为datetime字符串。
    
    格式: "2026年5月18日8:00" → "2026-05-18 08:00:00"
    """
    m = re.match(r'(\d+)年(\d+)月(\d+)日(\d+):(\d+)', str(time_str))
    if m:
        return f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)} {m.group(4).zfill(2)}:{m.group(5).zfill(2)}:00"
    return str(time_str)


def parse_order_sheet(order_sheet_path):
    """解析采购下单表Excel，返回结构化的订单列表。
    
    参数:
        order_sheet_path: 下单表Excel文件路径
        
    返回: list[dict], 每个元素包含:
        - weekday: 星期几
        - meal_cat: 餐别（营养餐/非营养餐）
        - meal_type: 餐次（早餐/午餐/5+X/晚餐）
        - delivery_time: 原始期望送达时间字符串
        - remark: 备注
        - items: list[dict], 食材列表，每个包含:
            - name: 食材名称（下单表中已校正为商品名）
            - qty: 采购数量（数值）
            - unit: 单位（斤/瓶/板等）
    """
    df = pd.read_excel(order_sheet_path, header=2)
    
    # 列名: 星期, 餐别, 餐次, 期望送达时间, 备注, 食材名称, ..., 采购量
    # 筛选食材行
    df_items = df[df['食材名称'].notna()].copy()
    
    # 向前填充分组字段
    df_items['星期'] = df_items['星期'].ffill()
    df_items['餐别'] = df_items['餐别'].ffill()
    df_items['餐次'] = df_items['餐次'].ffill()
    df_items['期望送达时间'] = df_items['期望送达时间'].ffill()
    df_items['备注'] = df_items['备注'].ffill()
    
    # 按餐别+餐次+期望送达时间分组构建订单
    orders = []
    for (weekday, meal_cat, meal_type, delivery_time, remark), group in df_items.groupby(
        ['星期', '餐别', '餐次', '期望送达时间', '备注'], sort=False
    ):
        items = []
        for _, row in group.iterrows():
            qty_str = str(row['采购量']).strip()
            m = re.match(r'([\d.]+)(斤|瓶|板|个|包|袋|件)', qty_str)
            if m:
                items.append({
                    'name': str(row['食材名称']).strip(),
                    'qty': float(m.group(1)),
                    'unit': m.group(2),
                })
        
        if items:
            orders.append({
                'weekday': weekday,
                'meal_cat': meal_cat,
                'meal_type': meal_type,
                'delivery_time': delivery_time,
                'remark': remark,
                'items': items,
            })
    
    return orders


# ========== 商品数据获取 ==========

def fetch_goods_list(inst, tab):
    """通过浏览器CDP调用平台API获取完整商品列表。
    
    返回: dict, {商品名称: 商品完整信息字典}
    商品信息包含: ID, Name, GoodsNo, Price, CompanyID, CategoryID,
                   SpecificationID, SpecificationName, Status, Sort,
                   ParentGoodsID, SourceID, GroupID, ManufacturerID,
                   SupplierID, CompanyName, ManufacturerName,
                   CategoryName, ParentGoodsName, Image
    """
    js = """(function() {
        return new Promise(async function(resolve) {
            try {
                const allEls = document.querySelectorAll('*');
                let proxy = null;
                for (const el of allEls) {
                    if (el.__vueParentComponent) {
                        const p = el.__vueParentComponent.proxy || el.__vueParentComponent.ctx;
                        if (p && typeof p.requestPrecompute === 'function') {
                            proxy = p;
                            break;
                        }
                    }
                }
                if (!proxy) { resolve(JSON.stringify({error: 'component not found'})); return; }
                
                const resp = await proxy.$http.post('/goods/order/goodsList', {
                    pageIndex: 1, pageSize: 300, keyWords: ''
                });
                const list = resp.data ? resp.data.list : resp.list;
                if (list) {
                    resolve(JSON.stringify(list.map(function(g) {
                        return {
                            ID: g.ID, Name: g.Name, GoodsNo: g.GoodsNo,
                            Price: g.Price, CompanyID: g.CompanyID,
                            CategoryID: g.CategoryID,
                            SpecificationID: g.SpecificationID,
                            SpecificationName: g.SpecificationName,
                            Image: g.Image, Status: g.Status, Sort: g.Sort,
                            ParentGoodsID: g.ParentGoodsID, SourceID: g.SourceID,
                            GroupID: g.GroupID, ManufacturerID: g.ManufacturerID,
                            SupplierID: g.SupplierID, CompanyName: g.CompanyName,
                            ManufacturerName: g.ManufacturerName,
                            CategoryName: g.CategoryName,
                            ParentGoodsName: g.ParentGoodsName
                        };
                    })));
                } else {
                    resolve(JSON.stringify({error: 'empty list', raw: JSON.stringify(resp).substring(0, 500)}));
                }
            } catch(e) {
                resolve(JSON.stringify({error: e.message}));
            }
        });
    })()"""
    
    r = inst._async_run(tab.send(cdp_runtime.evaluate(expression=js, return_by_value=True, await_promise=True)))
    result = json.loads(r[0].value)
    
    if 'error' in result:
        raise RuntimeError(f"获取商品列表失败: {result['error']}")
    
    goods_map = {}
    for g in result:
        goods_map[g['Name']] = g
    
    return goods_map


def verify_items_against_goods(orders, goods_map, use_cache=True, use_fuzzy=True):
    """验证下单表中的所有食材是否都能在商品列表中找到。
    
    四层匹配策略：
    1. 精确匹配（下单表食材名 == 商品名）
    2. 本地缓存匹配（历史确认的映射）
    3. 模糊匹配（基础名、前缀、包含关系等，仅唯一候选时自动采用）
    4. 未匹配项报告（需人工确认）
    
    参数:
        orders: parse_order_sheet返回的订单列表
        goods_map: fetch_goods_list返回的商品映射
        use_cache: 是否使用本地映射缓存
        use_fuzzy: 是否使用模糊匹配
        
    返回: dict
        - matched_count: 精确匹配成功数
        - cache_matched: dict, 缓存匹配成功的映射 {食材名: 商品名}
        - fuzzy_matched: dict, 模糊匹配成功的映射 {食材名: 商品名}
        - unmatched: list, 最终未匹配的食材名
        - total_count: 食材总数
    """
    all_item_names = set()
    for o in orders:
        for item in o['items']:
            all_item_names.add(item['name'])
    
    # 第1层：精确匹配
    exact_matched = set()
    missing = set()
    for name in all_item_names:
        if name in goods_map:
            exact_matched.add(name)
        else:
            missing.add(name)
    
    result = {
        'matched_count': len(exact_matched),
        'total_count': len(all_item_names),
        'cache_matched': {},
        'fuzzy_matched': {},
        'unmatched': list(missing),
    }
    
    if not missing:
        return result
    
    # 第2层：本地缓存匹配
    if use_cache:
        cache = load_mapping_cache()
        cache_hit = set()
        cache_matched_map = {}
        for name in list(missing):
            if name in cache:
                cached_product = cache[name]
                if cached_product in goods_map:
                    cache_hit.add(name)
                    cache_matched_map[name] = cached_product
        missing -= cache_hit
        result['cache_matched'] = cache_matched_map
    
    if not missing:
        return result
    
    # 第3层：模糊匹配
    if use_fuzzy:
        fuzzy_suggestions = _fuzzy_match_items(list(missing), goods_map)
        # 只采用有唯一候选的模糊匹配结果
        fuzzy_hit = set()
        for name, suggested in fuzzy_suggestions.items():
            if name in missing:
                fuzzy_hit.add(name)
        missing -= fuzzy_hit
        result['fuzzy_matched'] = fuzzy_suggestions
    
    result['unmatched'] = list(missing)
    return result


def build_goods_name_mapping(verify_result):
    """根据验证结果构建完整的 食材名→商品名 映射字典。
    
    用于在提交前统一替换下单表中的食材名。
    
    返回: dict, {食材名: 商品名}  包含缓存和模糊匹配的所有映射
    """
    mapping = {}
    mapping.update(verify_result.get('cache_matched', {}))
    mapping.update(verify_result.get('fuzzy_matched', {}))
    return mapping


def apply_name_mapping_to_orders(orders, name_mapping):
    """将食材名映射应用到订单列表中（in-place修改）。"""
    for order in orders:
        for item in order['items']:
            if item['name'] in name_mapping:
                item['name'] = name_mapping[item['name']]


def save_confirmed_mappings(name_mapping):
    """将确认的映射追加到本地缓存文件。
    
    用于下单成功后持久化学习到的映射关系。
    
    参数:
        name_mapping: dict, {食材名: 商品名}
    """
    if not name_mapping:
        return
    cache = load_mapping_cache()
    cache.update(name_mapping)
    save_mapping_cache(cache)


# ========== 单笔订单构建与提交 ==========

def _build_cart_item(item, goods):
    """将下单表食材项转换为平台cartList项格式。
    
    关键字段:
        - GoodsNo: 商品编号（服务端必填，错误提示 "Undefined index: GoodsNo"）
        - CategoryID: 分类ID（错误提示 "Undefined index: CategoryID"）
        - SpecificationID: 规格ID（错误提示 "Undefined index: SpecificationID"）
        - 以及其他完整商品字段
    """
    return {
        'GoodsID': goods['ID'],
        'ID': goods['ID'],
        'BuyNumber': item['qty'],
        'Price': goods['Price'],
        'Name': goods['Name'],
        'GoodsNo': goods['GoodsNo'],
        'CategoryID': goods['CategoryID'],
        'SpecificationID': goods['SpecificationID'],
        'SpecificationName': goods['SpecificationName'],
        'Status': goods['Status'],
        'Sort': goods['Sort'],
        'ParentGoodsID': goods['ParentGoodsID'],
        'SourceID': goods['SourceID'],
        'GroupID': goods['GroupID'],
        'ManufacturerID': goods['ManufacturerID'],
        'SupplierID': goods['SupplierID'],
        'CompanyName': goods['CompanyName'],
        'ManufacturerName': goods['ManufacturerName'],
        'CategoryName': goods['CategoryName'],
        'ParentGoodsName': goods['ParentGoodsName'],
        'Image': goods['Image'],
        'line_amount_norm': '0.000',
    }


def submit_single_order(inst, tab, order, goods_map):
    """提交单笔订单到采购平台。
    
    流程:
        1. 清空购物车（手动设置，不调用clearCart避免$refs.resetFields报错）
        2. 设置form字段（餐别、餐次、送达时间、备注）
        3. 构建cartList（每个食材需包含完整商品字段）
        4. 调用requestPrecompute预计算金额
        5. 调用/goods/order/add提交订单
        
    参数:
        inst: Browser实例
        tab: CDP tab对象
        order: parse_order_sheet返回的订单字典
        goods_map: fetch_goods_list返回的商品映射
        
    返回: (success: bool, message: str)
    """
    cat_id = MEAL_CATEGORY_MAP.get(order['meal_cat'])
    type_id = MEAL_TYPE_MAP.get(order['meal_type'])
    dt = parse_delivery_time(order['delivery_time'])
    
    if cat_id is None or type_id is None:
        return False, f"无效的餐别/餐次: {order['meal_cat']} {order['meal_type']}"
    
    # 构建cartList
    cart_items = []
    for item in order['items']:
        goods = goods_map.get(item['name'])
        if goods is None:
            return False, f"食材 '{item['name']}' 在商品列表中未找到"
        cart_items.append(_build_cart_item(item, goods))
    
    cart_json = json.dumps(cart_items, ensure_ascii=False)
    # 转义备注中的特殊字符
    remark_safe = order['remark'].replace("'", "\\'").replace('"', '\\"')
    
    js = f"""(function() {{
        return new Promise(async function(resolve) {{
            try {{
                const allEls = document.querySelectorAll('*');
                let proxy = null;
                for (const el of allEls) {{
                    if (el.__vueParentComponent) {{
                        const p = el.__vueParentComponent.proxy || el.__vueParentComponent.ctx;
                        if (p && typeof p.requestPrecompute === 'function') {{
                            proxy = p;
                            break;
                        }}
                    }}
                }}
                if (!proxy) {{ resolve('error: Vue component not found'); return; }}
                
                // 手动清空（不调用clearCart，因为$refs.form可能不存在导致resetFields报错）
                proxy.form.cartList = [];
                proxy.form.totalCartAmount = "0.000";
                proxy.form.totalCartAmountDisplay = "0.00";
                proxy.form.totalCartNumber = "0.0";
                proxy.form.totalCartKinds = 0;
                proxy.form.ID = 0;
                
                // 设置form字段
                proxy.form.CompanyID = localStorage.getItem('dc_CompanyID');
                proxy.form.ExpectedDeliveryTime = '{dt}';
                proxy.form.MealNumberID = {type_id};
                proxy.form.MealCategoryID = {cat_id};
                proxy.form.Remarks = '{remark_safe}';
                proxy.form.Status = 1;
                proxy.form.SupplierID = "";
                
                // 设置cartList
                proxy.form.cartList = {cart_json};
                
                // 预计算（调用后form.cartList会自动填充计算后的金额字段）
                await proxy.requestPrecompute();
                
                // 提交（解构去掉totalCartAmountDisplay，服务端不需要该字段）
                const {{totalCartAmountDisplay, ...formData}} = proxy.form;
                const result = await proxy.$http.post('/goods/order/add', formData);
                resolve('success: ' + JSON.stringify(result));
            }} catch(e) {{
                let info = e.message || String(e);
                if (e.response) {{
                    info += ' | status:' + e.response.status;
                    info += ' | data:' + JSON.stringify(e.response.data);
                }}
                resolve('error: ' + info);
            }}
        }});
    }})()"""
    
    r = inst._async_run(tab.send(cdp_runtime.evaluate(expression=js, return_by_value=True, await_promise=True)))
    result_text = r[0].value
    
    if result_text.startswith('success'):
        return True, 'success'
    else:
        return False, result_text


# ========== 批量下单 ==========

def batch_submit_orders(inst, tab, orders, goods_map=None, dry_run=False, 
                                     use_cache=True, use_fuzzy=True, auto_apply_mapping=True):
    """批量提交订单（四层动态匹配版）。
    
    匹配流程：
    1. 精确匹配（下单表食材名 == 商品名）
    2. 本地缓存匹配（历史确认的映射，自动应用）
    3. 模糊匹配（唯一候选时自动应用，多候选时报告）
    4. 未匹配项：终止提交，报告需人工确认的食材
    
    参数:
        inst: Browser实例
        tab: CDP tab对象
        orders: parse_order_sheet返回的订单列表
        goods_map: 可选，商品映射。为None时自动从平台获取
        dry_run: 为True时只验证不提交
        use_cache: 是否使用本地映射缓存（第2层）
        use_fuzzy: 是否使用模糊匹配（第3层）
        auto_apply_mapping: 是否自动应用缓存和模糊匹配结果到orders
        
    返回: dict
        - verify: verify_result字典（含匹配详情）
        - results: 订单提交结果列表
        - applied_mapping: 实际应用到orders的映射 {食材名: 商品名}
    """
    if goods_map is None:
        goods_map = fetch_goods_list(inst, tab)
    
    # 四层验证
    verify_result = verify_items_against_goods(
        orders, goods_map, use_cache=use_cache, use_fuzzy=use_fuzzy
    )
    
    # 检查是否有未匹配项
    if verify_result['unmatched']:
        return {
            'verify': verify_result,
            'results': [{
                'index': 0,
                'error': f'有 {len(verify_result["unmatched"])} 种食材未匹配到商品，需人工确认: {", ".join(verify_result["unmatched"])}',
                'success': False,
            }],
            'applied_mapping': {},
        }
    
    # 构建映射并应用
    applied_mapping = build_goods_name_mapping(verify_result)
    if auto_apply_mapping and applied_mapping:
        apply_name_mapping_to_orders(orders, applied_mapping)
    
    if dry_run:
        return {
            'verify': verify_result,
            'results': [{
                'index': i + 1,
                'weekday': o['weekday'],
                'meal_cat': o['meal_cat'],
                'meal_type': o['meal_type'],
                'remark': o['remark'],
                'item_count': len(o['items']),
                'success': True,
                'message': 'dry_run',
            } for i, o in enumerate(orders)],
            'applied_mapping': applied_mapping,
        }
    
    # 确保页面在订单创建页
    js_nav = "(function() { window.location.href = '#/goods/ordercreate'; return 'ok'; })()"
    inst._async_run(tab.send(cdp_runtime.evaluate(expression=js_nav, return_by_value=True)))
    time.sleep(2)
    
    results = []
    all_success = True
    for i, order in enumerate(orders):
        success, message = submit_single_order(inst, tab, order, goods_map)
        results.append({
            'index': i + 1,
            'weekday': order['weekday'],
            'meal_cat': order['meal_cat'],
            'meal_type': order['meal_type'],
            'remark': order['remark'],
            'item_count': len(order['items']),
            'success': success,
            'message': message,
        })
        if not success:
            all_success = False
        time.sleep(0.5)
    
    # 下单全部成功后，将应用的映射持久化到缓存（学习机制）
    if all_success and applied_mapping:
        save_confirmed_mappings(applied_mapping)
    
    return {
        'verify': verify_result,
        'results': results,
        'applied_mapping': applied_mapping,
    }


def print_results(batch_result):
    """打印批量下单结果摘要（适配四层动态匹配版返回格式）。
    
    参数:
        batch_result: batch_submit_orders返回的dict，含verify/results/applied_mapping
    """
    verify = batch_result.get('verify', {})
    results = batch_result.get('results', [])
    applied_mapping = batch_result.get('applied_mapping', {})
    
    # 打印匹配摘要
    if verify:
        print(f"  匹配: 精确 {verify.get('matched_count', 0)}/{verify.get('total_count', 0)}, "
              f"缓存命中 {len(verify.get('cache_matched', {}))}, "
              f"模糊匹配 {len(verify.get('fuzzy_matched', {}))}, "
              f"未匹配 {len(verify.get('unmatched', []))}")
    
    if applied_mapping:
        print(f"  自动应用的映射:")
        for food, product in applied_mapping.items():
            print(f"    {food} → {product}")
    
    success = sum(1 for r in results if r.get('success'))
    fail = sum(1 for r in results if not r.get('success'))
    
    for r in results:
        if 'error' in r:
            print(f"  [ERROR] {r['error']}")
            continue
        icon = "OK" if r['success'] else "FAIL"
        print(f"  [{icon}] 第{r['index']}单: {r['weekday']} {r['meal_cat']} {r['meal_type']} | "
              f"{r['remark']} | {r.get('message', '')[:80]}")
    
    print(f"\n总计: 成功 {success}, 失败 {fail}, 共 {success + fail} 单")
    if applied_mapping and success == len(results) - fail:
        print(f"  (已将 {len(applied_mapping)} 条映射追加到本地缓存)")
    return success, fail
