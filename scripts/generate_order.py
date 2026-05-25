"""
食堂带量食谱 -> 采购下单表生成脚本

使用方法:
    from scripts.generate_order import generate_order_sheet
    generate_order_sheet(src_path, save_path, meal_persons, week_start_date)

参数:
    src_path: 带量食谱 Excel 文件路径
    save_path: 输出文件路径
    meal_persons: dict, 各餐次就餐人数，如 {"早餐": 110, "午餐": 160, "5+X": 110, "晚餐": 110}
                 如果用户只提供早/晚餐和午餐人数，则5+X默认与早晚餐相同
    week_start_date: str, 食谱周的周一日期，格式 "YYYY-MM-DD"，用于推算送达时间和备注
    product_list_path: str, 可选，采购平台商品列表 Excel 路径
    custom_mappings: dict, 可选，用户手动指定的食材名称映射 {原食材名: 商品名}
"""

import json
import math
import re
from datetime import datetime, timedelta
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


# ========== 本地映射缓存 ==========

# 缓存文件路径（桌面\食堂下单\食材映射缓存.json）
CACHE_FILE = Path.home() / "Desktop" / "食堂下单" / "食材映射缓存.json"


# 不统计的食材
EXCLUDE_FOODS = ["盐", "味精", "菜籽油", "大米", "主食"]

# 食材名以=开头的视为公式残留，直接跳过
EXCLUDE_PATTERNS = ["="]


def load_mapping_cache():
    """从本地JSON文件加载食材→商品映射缓存。
    
    缓存格式: {"食材名": "商品名", ...}
    文件不存在或格式错误时返回空dict。
    """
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


def add_to_mapping_cache(food_name, product_name):
    """向缓存追加一条映射。如果食材名已存在则更新。"""
    cache = load_mapping_cache()
    cache[food_name] = product_name
    save_mapping_cache(cache)


def batch_add_to_mapping_cache(mappings):
    """批量追加映射到缓存。"""
    cache = load_mapping_cache()
    cache.update(mappings)
    save_mapping_cache(cache)


# 已明确标注的肉类（不合并为中段肉（标猪））
KNOWN_MEATS = ["三黄鸡", "牛肉", "鹅块", "白条鸭", "鸡翅"]

# 中段肉（标猪）关键词
PORK_KEYWORDS = ["五花肉", "肉片", "肉丁", "肉沫", "肉丝", "猪肉"]

# 午点别名映射
MEAL_ALIAS = {"午点": "5+X"}

# 餐别映射
MEAL_CATEGORY = {
    "早餐": "非营养餐",
    "午餐": "营养餐",
    "5+X": "非营养餐",
    "晚餐": "非营养餐",
    "早餐水果": "非营养餐",
}

# 牛奶固定采购数量
MILK_FIXED_QTY = 159

# 晚餐额外固定鸡蛋（day_index: 板数）
EXTRA_EGGS = {0: 17, 2: 12}  # 周一晚餐17板，周三晚餐12板

# 固定早餐菜单（不从食谱解析）
# 格式: {商品名称: 固定采购量(斤)}
# 周三/周五菜单
FIXED_BREAKFAST_A = {
    "米粉（圆）（500g）": 35,
    "中段肉（标猪）（500g）": 6,
    "青线椒（500g）（净菜）": 6,
    "西红柿（新鲜一级）（500g）（净菜）": 2,
    "外地小葱（500g）（净菜）": 1,
    "生姜（500g）（净菜）": 1,
}
# 周二/周四菜单
FIXED_BREAKFAST_B = {
    "土豆【丁】": 6,
    "中段肉（标猪）（500g）": 6,
    "青线椒（500g）（净菜）": 5,
    "鸡蛋面条（500g）": 23,
    "外地小葱（500g）（净菜）": 1,
    "生姜（500g）（净菜）": 1,
}

# 早餐排除的星期（当前无排除）
EXCLUDED_BREAKFAST_DAYS = set()

# 早餐菜单分组：day_index → 对应菜单
# 0=周一, 1=周二, 2=周三, 3=周四, 4=周五
BREAKFAST_MENU_MAP = {0: "A", 1: "B", 2: "A", 3: "B", 4: "A"}

# 食材名中的加工方式后缀 → 商品名中的【加工方式】
PROCESS_SUFFIX_MAP = {
    "丝": "丝", "片": "片", "丁": "丁", "块": "块",
    "节": "节", "沫": "沫", "条": "丝",  # 莲花白条→丝
    "段": "节",  # 瓢儿白段→节
}

# 特殊食材别名：食材名 → 商品名（None 表示需用户确认）
FOOD_ALIAS_MAP = {
    "牛奶（200ml）": "纯牛奶（200ml,蛋白质含量3.2）",
    "鸡蛋": "鸡蛋（48-50#）（30个)",
    "大白菜": "大白菜【丝】",
    "大青椒丁": "大青椒【块】",
    "大青椒丝": "大青椒【块】",
    "洋葱丁": "洋葱【块】",
    "青椒片": "大青椒【块】",
    "面条": "鸡蛋面条（500g）",
    "米粉": "米粉（圆）（500g）",
    "鹅块": "白条鹅块（无内脏）（500g）",
    "蒜沫": "白蒜【沫】",
    "蒜泥": "白蒜【沫】",
    "大蒜沫": "白蒜【沫】",
    "海带节": "干海带（节）（500g）",
    "糯米": "金稻江糯米（500g）",
    "葱花": "外地小葱（500g）（净菜）",
    "瓢儿白段": "瓢儿菜【块】",
    "红小米辣": "红小米椒【沫】",
    "红小米辣节": "红小米椒【沫】",
    "青泡椒丁": "青小米辣泡椒（1kg）",
    "千页豆腐": "千叶豆腐（500g）",
    "花菜块": "白花菜【块】",
    "水发鸡翅豆腐": "豆翅（500g）",
    "丝瓜": None,       # 商品列表中不存在，需用户确认
    "筒子骨": "中段肉（标猪）（500g）",  # 筒子骨统计为中段肉
}


def normalize_meal(meal_name):
    return MEAL_ALIAS.get(meal_name, meal_name)


def normalize_food(food_name):
    for km in KNOWN_MEATS:
        if km in food_name:
            return food_name
    for kw in PORK_KEYWORDS:
        if kw in food_name:
            return "中段肉（标猪）"
    if "鸡蛋" in food_name or "鸡蛋个" in food_name:
        return "鸡蛋"
    return food_name


def calc_jin(total_g):
    return math.ceil(total_g / 500)


def calc_egg_board(total_g):
    return math.ceil(total_g / (30 * 50))


def format_date_cn(dt):
    return f"{dt.year}年{dt.month}月{dt.day}日"


def get_delivery_time(day_index, meal, week_start):
    """
    计算期望送达时间。
    - 早餐：前一天8:00
    - 早餐水果：当天8:00（特殊）
    - 其他（午餐、5+X、晚餐）：当天8:00
    """
    day_date = week_start + timedelta(days=day_index)
    if meal == "早餐":
        delivery_date = day_date - timedelta(days=1)
    else:
        delivery_date = day_date
    return f"{format_date_cn(delivery_date)}8:00"


def get_remark(day_index, meal, week_start):
    day_date = week_start + timedelta(days=day_index)
    remark_meal = "早餐" if meal == "早餐水果" and day_index == 4 else meal
    return f"{format_date_cn(day_date)}{remark_meal}"


def _detect_day_cols(ws):
    """
    从 row3 检测各星期的列位置。
    星期一在 Col1（同时是餐次列），偏移 +1。
    返回: dict, {day_index: (recipe_col, food_col, per_capita_col)}
    """
    day_name_to_index = {
        "星期一": 0, "星期二": 1, "星期三": 2,
        "星期四": 3, "星期五": 4, "星期六": 5, "星期日": 6
    }
    day_cols = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(3, c).value
        if v is not None and str(v).strip() in day_name_to_index:
            day = str(v).strip()
            idx = day_name_to_index[day]
            if c == 1:
                day_cols[idx] = (c + 1, c + 2, c + 4)
            else:
                day_cols[idx] = (c, c + 1, c + 3)
    return day_cols


def _detect_meal_rows(ws):
    """
    检测各餐次的行范围。
    返回: dict, {meal_name: (r_start, r_end)}
    """
    meal_start_rows = {}
    meal_order = []
    current_meal = None

    for r in range(5, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v is not None and str(v).strip() in ["早餐", "午餐", "午点", "5+X", "晚餐"]:
            meal_name = normalize_meal(str(v).strip())
            if current_meal is not None:
                meal_order.append(current_meal)
            meal_start_rows[meal_name] = r
            current_meal = meal_name

    if current_meal is not None:
        meal_order.append(current_meal)

    meal_rows = {}
    for i, meal in enumerate(meal_order):
        start = meal_start_rows[meal]
        if i + 1 < len(meal_order):
            end = meal_start_rows[meal_order[i + 1]] - 1
        else:
            end = ws.max_row
        meal_rows[meal] = (start, end)

    return meal_rows


def _parse_normal_meals(ws, day_cols, meal_rows):
    """
    解析常规餐次（早餐、午餐、晚餐）的数据。
    5+X 区域由专用函数处理，此函数不处理。

    返回: dict, {(day_index, meal, std_food): {per_capita, recipes}}
    """
    all_items = {}
    for day_idx, (rc, fc, pc) in day_cols.items():
        for meal, (r_start, r_end) in meal_rows.items():
            if meal == "5+X":
                continue
            if meal == "早餐":
                # 早餐使用固定菜单，不从食谱解析
                continue
            current_recipe = ""
            for r in range(r_start, r_end + 1):
                recipe_val = ws.cell(r, rc).value
                food_val = ws.cell(r, fc).value
                amt_val = ws.cell(r, pc).value

                if recipe_val is not None and str(recipe_val).strip():
                    current_recipe = str(recipe_val).strip()

                if food_val is not None and amt_val is not None:
                    food = str(food_val).strip()
                    try:
                        amt = float(amt_val)
                    except (ValueError, TypeError):
                        continue
                    if food and amt > 0 and food not in EXCLUDE_FOODS and not any(food.startswith(p) for p in EXCLUDE_PATTERNS):
                        std_name = normalize_food(food)
                        key = (day_idx, meal, std_name)
                        if key not in all_items:
                            all_items[key] = {"per_capita": 0, "recipes": set()}
                        all_items[key]["per_capita"] += amt
                        all_items[key]["recipes"].add(current_recipe)
    return all_items


def _parse_wucan(ws, day_cols):
    """
    解析5+X（午点）区域，使用专用逻辑。

    午点区域固定两行：
    - 第一行（wucan_row）：食谱名标识(rc) + 食物(fc) + 均量(pc) → 牛奶
    - 第二行（wucan_row+1）：食谱名标识(rc) + 食物(fc) + 均量(pc) → 水果

    规则：
    - 周一、三、五：牛奶→5+X(159瓶)；水果→合并到当天晚餐
    - 周五：水果同时单独生成"早餐水果"餐次（与晚餐不互斥，两处都输出）
    - 周二、四：只保留水果到5+X，跳过牛奶
    - 周六、日：跳过

    返回: dict, {(day_index, meal, std_food): {per_capita, recipes, [fixed_qty, unit]}}
    """
    all_items = {}

    wucan_row = None
    for r in range(5, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v is not None and str(v).strip() in ["午点", "5+X"]:
            wucan_row = r
            break
    if wucan_row is None:
        return all_items

    fruit_row = wucan_row + 1

    for day_idx, (rc, fc, pc) in day_cols.items():
        if day_idx >= 5:
            continue

        milk_label = ws.cell(wucan_row, rc).value
        fruit_label = ws.cell(fruit_row, rc).value
        fruit_food = ws.cell(fruit_row, fc).value
        fruit_amt = ws.cell(fruit_row, pc).value

        if day_idx in (0, 2, 4):
            # === 周一、三、五 ===
            if milk_label is not None and str(milk_label).strip() == "牛奶":
                key = (day_idx, "5+X", "牛奶（200ml）")
                all_items[key] = {
                    "per_capita": 0, "recipes": set(),
                    "fixed_qty": MILK_FIXED_QTY, "unit": "瓶"
                }
                all_items[key]["recipes"].add("牛奶")

            if fruit_label is not None and str(fruit_label).strip() == "水果":
                if fruit_food is not None and fruit_amt is not None:
                    fname = str(fruit_food).strip()
                    try:
                        famt = float(fruit_amt)
                    except (ValueError, TypeError):
                        famt = 0
                    if fname and famt > 0:
                        key = (day_idx, "晚餐", fname)
                        all_items[key] = {
                            "per_capita": famt, "recipes": set()
                        }
                        all_items[key]["recipes"].add("5+X水果")

            if day_idx == 4:
                if fruit_label is not None and str(fruit_label).strip() == "水果":
                    if fruit_food is not None and fruit_amt is not None:
                        fname = str(fruit_food).strip()
                        try:
                            famt = float(fruit_amt)
                        except (ValueError, TypeError):
                            famt = 0
                        if fname and famt > 0:
                            key = (day_idx, "早餐水果", fname)
                            all_items[key] = {
                                "per_capita": famt, "recipes": set()
                            }
                            all_items[key]["recipes"].add("5+X水果")

        elif day_idx in (1, 3):
            # === 周二、四：只保留水果到5+X ===
            if fruit_label is not None and str(fruit_label).strip() == "水果":
                if fruit_food is not None and fruit_amt is not None:
                    fname = str(fruit_food).strip()
                    try:
                        famt = float(fruit_amt)
                    except (ValueError, TypeError):
                        famt = 0
                    if fname and famt > 0:
                        key = (day_idx, "5+X", fname)
                        all_items[key] = {
                            "per_capita": famt, "recipes": set()
                        }
                        all_items[key]["recipes"].add("水果")

    return all_items


def parse_recipe(wb):
    """解析带量食谱 Excel，返回结构化数据。"""
    ws = wb["Sheet1"]
    day_cols = _detect_day_cols(ws)
    meal_rows = _detect_meal_rows(ws)

    all_items = _parse_normal_meals(ws, day_cols, meal_rows)
    wucan_items = _parse_wucan(ws, day_cols)

    for key, info in wucan_items.items():
        all_items[key] = info

    return all_items


# ========== 商品匹配功能 ==========

def _extract_base_name(name):
    """从商品名/食材名中提取基础食材名（去掉【加工方式】和（规格））"""
    clean = re.sub(r'【[^】]+】', '', name)
    clean = re.sub(r'[（(][^)）]*[)）]', '', clean).strip()
    return clean


def _strip_process_suffix(food_name):
    """去掉食材名末尾的加工方式后缀，返回(基础名, 加工方式)"""
    for suffix in sorted(PROCESS_SUFFIX_MAP.keys(), key=len, reverse=True):
        if food_name.endswith(suffix) and len(food_name) > len(suffix):
            return food_name[:-len(suffix)], suffix
    return food_name, ""


def _get_process_bracket(food_name):
    """根据食材名推断对应的商品【加工方式】"""
    _, process = _strip_process_suffix(food_name)
    return PROCESS_SUFFIX_MAP.get(process, "")


def load_product_list(product_list_path):
    """从采购平台商品列表 Excel 中加载所有商品名称。"""
    wb = openpyxl.load_workbook(product_list_path)
    ws = wb["商品列表"]
    products = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        name = row[1]
        if name:
            products.append(str(name).strip())
    return products


def match_food_to_product(food_name, product_list, product_base_map, cache=None):
    """
    将下单表中的食材名称匹配到采购平台商品名称。

    匹配策略（按优先级，四层动态匹配）：
    0. 特殊别名映射（FOOD_ALIAS_MAP）
    0.5 本地缓存匹配（mapping_cache）—— 从历史确认结果中学习
    1. 精确匹配
    2. 构造"基础名【加工方式】"精确匹配
    3. 基础名完全匹配 + 加工方式也匹配
    4. 基础名完全匹配（唯一时）
    5. 食材名是商品名前缀
    6. 食材基础名包含商品基础名（食材更具体）
    7. 商品基础名包含食材基础名，长度比>=50%
    8. 子串匹配
    9. 唯一候选

    参数:
        food_name: 食材名
        product_list: 商品名列表
        product_base_map: {商品名: 商品基础名}
        cache: dict, 可选，本地映射缓存 {食材名: 商品名}

    返回: 匹配成功返回商品名(str)，失败返回None
    """
    """
    将下单表中的食材名称匹配到采购平台商品名称。

    匹配策略（按优先级）：
    0. 特殊别名映射（FOOD_ALIAS_MAP）
    1. 精确匹配
    2. 构造"基础名【加工方式】"精确匹配
    3. 基础名完全匹配 + 加工方式也匹配
    4. 基础名完全匹配（唯一时）
    5. 食材名是商品名前缀
    6. 食材基础名包含商品基础名（食材更具体）
    7. 商品基础名包含食材基础名，长度比>=50%
    8. 子串匹配
    9. 唯一候选

    返回: 匹配成功返回商品名(str)，失败返回None
    """
    food_base_raw = _extract_base_name(food_name)
    food_base, food_process = _strip_process_suffix(food_base_raw)
    process_bracket = _get_process_bracket(food_name)

    # 0. 特殊别名
    if food_name in FOOD_ALIAS_MAP:
        product = FOOD_ALIAS_MAP[food_name]
        if product and product in product_list:
            return product
        if product is None:
            return None

    # 0.5 本地缓存匹配（历史确认结果优先）
    if cache is not None and food_name in cache:
        cached_product = cache[food_name]
        if cached_product in product_list:
            return cached_product

    # 1. 精确匹配
    if food_name in product_list:
        return food_name

    # 2. 构造"基础名【加工方式】"精确匹配
    if process_bracket and f"{food_base}【{process_bracket}】" in product_list:
        return f"{food_base}【{process_bracket}】"

    # 收集候选
    candidates = set()
    for p, base in product_base_map.items():
        if (food_name in p or p in food_name or
            food_base_raw in base or base in food_base_raw or
            food_base in base or base in food_base):
            candidates.add(p)
    if not candidates:
        return None

    # 3. 基础名完全匹配 + 加工方式也匹配
    if process_bracket:
        exact_with_process = [p for p in candidates
                              if product_base_map[p] == food_base
                              and f"【{process_bracket}】" in p]
        if len(exact_with_process) == 1:
            return exact_with_process[0]

    # 4. 基础名完全匹配
    exact = [p for p in candidates if product_base_map[p] == food_base]
    if len(exact) == 1:
        return exact[0]

    # 5. 食材名是商品名前缀
    prefix_full = [p for p in candidates if p.startswith(food_name)]
    if len(prefix_full) == 1:
        return prefix_full[0]

    # 6. 食材基础名包含商品基础名
    food_contains_base = {p: base for p, base in product_base_map.items()
                          if base in food_base and base != food_base and p in candidates}
    if food_contains_base:
        if len(food_contains_base) == 1:
            return list(food_contains_base.keys())[0]
        sorted_fc = sorted(food_contains_base.items(), key=lambda x: len(x[1]), reverse=True)
        if len(sorted_fc) >= 2:
            ratio = len(sorted_fc[0][1]) / max(len(sorted_fc[1][1]), 1)
            if ratio >= 1.3:
                return sorted_fc[0][0]

    # 7. 商品基础名包含食材基础名，长度比>=50%
    base_contains_food = {p: base for p, base in product_base_map.items()
                          if food_base in base and base != food_base and p in candidates
                          and len(food_base) >= len(base) * 0.5}
    if len(base_contains_food) == 1:
        return list(base_contains_food.keys())[0]

    # 8. 子串匹配
    sub_matches = [p for p in candidates if food_name in p]
    if len(sub_matches) == 1:
        return sub_matches[0]

    # 9. 唯一候选
    if len(candidates) == 1:
        return list(candidates)[0]

    return None


def check_foods_against_products(food_names, product_list, product_base_map=None, cache=None):
    """
    批量检查食材名称与商品列表的匹配情况。

    返回: tuple
        - matched: dict, {食材名: 商品名}  匹配成功的映射
        - unmatched: list[str]  匹配失败的食材名列表
    """
    if product_base_map is None:
        product_base_map = {p: _extract_base_name(p) for p in product_list}

    matched = {}
    unmatched = []

    for food in food_names:
        product = match_food_to_product(food, product_list, product_base_map, cache=cache)
        if product is not None:
            if product != food:
                matched[food] = product
        else:
            unmatched.append(food)

    return matched, unmatched


def apply_food_name_mapping(organized, name_mapping):
    """将食材名称映射应用到已整理的下单数据中。"""
    for day_idx in organized:
        for meal in organized[day_idx]:
            for item in organized[day_idx][meal]:
                if item["food"] in name_mapping:
                    item["food"] = name_mapping[item["food"]]
    return organized


def generate_order_sheet(src_path, save_path, meal_persons, week_start_date="2026-05-11",
                         product_list_path=None, custom_mappings=None):
    """
    生成采购下单总表。

    参数:
        src_path: 带量食谱 Excel 文件路径
        save_path: 输出文件路径
        meal_persons: dict, 各餐次就餐人数
        week_start_date: str, 食谱周的周一日期，格式 "YYYY-MM-DD"
        product_list_path: str, 可选，采购平台商品列表 Excel 路径。
        custom_mappings: dict, 可选，用户手动指定的食材名称映射 {原食材名: 商品名}。

    返回: tuple (save_path, data_row_count, unmatched_foods)
        - unmatched_foods: list[str]，未匹配到商品的食材名
    """
    wb = openpyxl.load_workbook(src_path)
    all_items = parse_recipe(wb)

    week_start = datetime.strptime(week_start_date, "%Y-%m-%d")

    day_names = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]
    meals_list = ["早餐", "午餐", "5+X", "晚餐", "早餐水果"]

    # 计算每条数据
    organized = {}
    for (day_idx, meal, food_name), info in all_items.items():
        if day_idx < 0 or day_idx > 6:
            continue

        if meal == "早餐水果":
            persons = meal_persons.get("晚餐", meal_persons.get("早餐", 110))
        else:
            persons = meal_persons.get(meal, meal_persons.get("早餐", 110))

        fixed_qty = info.get("fixed_qty")
        fixed_unit = info.get("unit")

        if fixed_qty is not None:
            order_qty = fixed_qty
            order_unit = fixed_unit
            total_g = 0
            total_kg = 0
            per_capita = 0
        else:
            total_g = info["per_capita"] * persons
            is_egg = (food_name == "鸡蛋")

            if is_egg:
                order_qty = calc_egg_board(total_g)
                order_unit = "板（30个）"
            else:
                order_qty = calc_jin(total_g)
                order_unit = "斤"

            total_kg = round(total_g / 1000, 2)
            per_capita = info["per_capita"]

        organized.setdefault(day_idx, {}).setdefault(meal, []).append({
            "food": food_name,
            "per_capita": per_capita,
            "persons": persons,
            "total_g": total_g,
            "total_kg": total_kg,
            "order_qty": order_qty,
            "order_unit": order_unit,
            "delivery_time": get_delivery_time(day_idx, meal, week_start),
            "remark": get_remark(day_idx, meal, week_start),
            "recipes": ", ".join(sorted(info["recipes"]))
        })

    # 插入固定早餐菜单数据（周二至周五，排除EXCLUDED_BREAKFAST_DAYS中的天数）
    for day_idx in range(5):
        if day_idx in EXCLUDED_BREAKFAST_DAYS:
            continue
        menu_key = BREAKFAST_MENU_MAP.get(day_idx, "A")
        bf_menu = FIXED_BREAKFAST_A if menu_key == "A" else FIXED_BREAKFAST_B
        bf_items = []
        for food_name, qty_jin in bf_menu.items():
            bf_items.append({
                "food": food_name,
                "per_capita": 0,
                "persons": 0,
                "total_g": 0,
                "total_kg": 0,
                "order_qty": qty_jin,
                "order_unit": "斤",
                "delivery_time": get_delivery_time(day_idx, "早餐", week_start),
                "remark": get_remark(day_idx, "早餐", week_start),
                "recipes": "固定早餐"
            })

        organized[day_idx]["早餐"] = bf_items


    # 叠加晚餐额外固定鸡蛋
    for day_idx, extra_boards in EXTRA_EGGS.items():
        dinner_items = organized.get(day_idx, {}).get("晚餐", [])
        egg_found = False
        for item in dinner_items:
            if item["food"] == "鸡蛋":
                item["order_qty"] += extra_boards
                egg_found = True
                break
        if not egg_found:
            organized.setdefault(day_idx, {}).setdefault("晚餐", []).append({
                "food": "鸡蛋",
                "per_capita": 0,
                "persons": 0,
                "total_g": 0,
                "total_kg": 0,
                "order_qty": extra_boards,
                "order_unit": "板（30个）",
                "delivery_time": get_delivery_time(day_idx, "晚餐", week_start),
                "remark": get_remark(day_idx, "晚餐", week_start),
                "recipes": "固定额外"
            })

    # === 食材名称校正：与采购平台商品列表匹配 ===
    unmatched_foods = []
    # 加载本地映射缓存（历史确认结果）
    mapping_cache = load_mapping_cache()
    if product_list_path:
        product_list = load_product_list(product_list_path)
        product_base_map = {p: _extract_base_name(p) for p in product_list}

        # 收集所有去重食材名（含固定早餐）
        all_food_names = []
        seen = set()
        for day_idx in organized:
            for meal in organized[day_idx]:
                for item in organized[day_idx][meal]:
                    if item["food"] not in seen:
                        all_food_names.append(item["food"])
                        seen.add(item["food"])

        # 自动匹配
        matched, unmatched = check_foods_against_products(all_food_names, product_list, product_base_map, cache=mapping_cache)

        # 合并用户手动指定的映射
        if custom_mappings:
            for food, product in custom_mappings.items():
                matched[food] = product
                if food in unmatched:
                    unmatched.remove(food)

        # 应用映射
        apply_food_name_mapping(organized, matched)
        unmatched_foods = unmatched


    # 创建输出工作簿
    out_wb = openpyxl.Workbook()
    ws = out_wb.active
    ws.title = "采购下单总表"

    col_widths = {
        "A": 10, "B": 12, "C": 12, "D": 22, "E": 22,
        "F": 18, "G": 14, "H": 12, "I": 14, "J": 16, "K": 40,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    title_font = Font(name="微软雅黑", bold=True, size=16)
    normal_font = Font(name="微软雅黑", size=11)
    header_font_white = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    # 标题
    week_end = week_start + timedelta(days=6)
    title = f"{format_date_cn(week_start)}-{format_date_cn(week_end)} 采购下单总表"
    ws.merge_cells("A1:K1")
    c = ws["A1"]
    c.value = title
    c.font = title_font
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 40

    # 人数说明
    bp = meal_persons.get("早餐", 110)
    lp = meal_persons.get("午餐", 160)
    desc = (f"早/5+X/晚餐：{bp}人  |  午餐：{lp}人  |  "
            f"未注明肉类统一为中段肉（标猪）  |  鸡蛋按板采购(1板30个)  |  "
            f"其他食材按斤采购，向上取整")
    ws.merge_cells("A2:K2")
    c = ws["A2"]
    c.value = desc
    c.font = Font(name="微软雅黑", size=10, color="666666")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 25

    # 表头
    headers = [
        "星期", "餐别", "餐次", "期望送达时间", "备注",
        "食材名称", "人均用量(g)", "就餐人数", "下单总量(g)",
        "下单总量(kg)", "采购量", "用于菜品"
    ]
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=ci, value=h)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[3].height = 30

    row = 4
    data_row_count = 0
    for day_idx in range(7):
        day = day_names[day_idx]
        if day_idx not in organized:
            continue
        day_start_row = row

        for meal in meals_list:
            if meal not in organized.get(day_idx, {}):
                continue
            items_list = organized[day_idx][meal]
            meal_start_row = row

            category = MEAL_CATEGORY.get(meal, "非营养餐")

            # 周五早餐水果显示为"早餐"
            display_meal = "早餐" if (meal == "早餐水果" and day_idx == 4) else meal

            for item in items_list:
                order_display = f"{item['order_qty']}{item['order_unit']}"
                vals = [
                    day, category, display_meal, item["delivery_time"], item["remark"],
                    item["food"], item["per_capita"], item["persons"], item["total_g"],
                    item["total_kg"], order_display, item["recipes"]
                ]
                for ci, v in enumerate(vals, 1):
                    cell = ws.cell(row=row, column=ci, value=v)
                    cell.font = normal_font
                    cell.border = thin_border
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if ci in [6, 12]:
                        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                ws.row_dimensions[row].height = 25
                row += 1
                data_row_count += 1

            if row > meal_start_row:
                ws.merge_cells(f"B{meal_start_row}:B{row-1}")
                bc = ws.cell(row=meal_start_row, column=2)
                bc.alignment = Alignment(horizontal="center", vertical="center")
                bc.font = Font(name="微软雅黑", bold=True, size=11)
                bc.border = thin_border
                ws.merge_cells(f"C{meal_start_row}:C{row-1}")
                mc = ws.cell(row=meal_start_row, column=3)
                mc.alignment = Alignment(horizontal="center", vertical="center")
                mc.font = Font(name="微软雅黑", bold=True, size=11)
                mc.border = thin_border
                ws.merge_cells(f"D{meal_start_row}:D{row-1}")
                dc = ws.cell(row=meal_start_row, column=4)
                dc.alignment = Alignment(horizontal="center", vertical="center")
                dc.border = thin_border
                ws.merge_cells(f"E{meal_start_row}:E{row-1}")
                rc = ws.cell(row=meal_start_row, column=5)
                rc.alignment = Alignment(horizontal="center", vertical="center")
                rc.border = thin_border

        if row > day_start_row:
            ws.merge_cells(f"A{day_start_row}:A{row-1}")
            dc = ws.cell(row=day_start_row, column=1)
            dc.alignment = Alignment(horizontal="center", vertical="center")
            dc.font = Font(name="微软雅黑", bold=True, size=12)
            dc.border = thin_border

    out_wb.save(save_path)
    return save_path, data_row_count, unmatched_foods
