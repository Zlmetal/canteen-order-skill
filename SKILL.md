---
name: canteen-order
description: "School canteen procurement automation skill. Two capabilities: (1) Generate order sheets from recipe Excel files via multi-layer ingredient-product matching; (2) Batch submit orders on procurement platform via browser CDP automation. Supports four-layer dynamic matching (exact -> cache -> fuzzy -> manual confirmation) with auto-learning from confirmed mappings. Keywords: canteen order, procurement automation, recipe parsing, batch ordering, food-product matching."
---

# Canteen Procurement Automation

This skill covers two phases of school canteen procurement: **Order Sheet Generation** and **Platform Batch Ordering**.

## Phase 1: Generate Order Sheet

```python
from generate_order import generate_order_sheet

save_path, data_rows, unmatched = generate_order_sheet(
    src_path="recipe_file.xlsx",
    save_path="output.xlsx",
    meal_persons={"Breakfast": 110, "Lunch": 160, "5+X": 110, "Dinner": 110},
    week_start_date="2026-05-11",
    product_list_path="product_list.xlsx"
)
```

Returns `(save_path, data_rows, unmatched_foods)`. When `unmatched_foods` is not empty, **must confirm with user one by one** before regenerating with `custom_mappings`.

**Local mapping cache**: `generate_order_sheet` auto-loads `food_mapping_cache.json`. Historically confirmed mappings auto-match on next run.

```python
from generate_order import add_to_mapping_cache, batch_add_to_mapping_cache
add_to_mapping_cache("loofah", "Premium Loofah (500g)")
batch_add_to_mapping_cache({"loofah": "Premium Loofah (500g)"})
```

For detailed business rules, see [references/generate_order_rules.md](references/generate_order_rules.md).

**After generating the order sheet, it MUST be presented to the user for confirmation. Do NOT skip the confirmation step.**

## Phase 2: Platform Batch Ordering

> **Prerequisite: User has confirmed the order sheet content and explicitly agreed to proceed.**

Prerequisite: Login completed via `procurement-login` skill, with `(inst, tab)` available.

### Full Workflow

```python
from batch_order import (parse_order_sheet, fetch_goods_list, batch_submit_orders,
                          print_results, build_goods_name_mapping, apply_name_mapping_to_orders,
                          save_confirmed_mappings)

# 1. Parse confirmed order sheet
orders = parse_order_sheet("order_sheet.xlsx")

# 2. Navigate to order page (via CDP, not browser.navigate)
import nodriver.cdp.runtime as cdp_runtime
inst._async_run(tab.send(cdp_runtime.evaluate(
    expression="(function(){ window.location.href='#/goods/ordercreate'; return 'ok'; })()",
    return_by_value=True
)))
import time; time.sleep(2)

# 3. Fetch product list (real-time from platform API)
goods_map = fetch_goods_list(inst, tab)

# 4. Batch submit (four-layer matching: exact -> cache -> fuzzy -> manual)
batch_result = batch_submit_orders(inst, tab, orders, goods_map=goods_map)
print_results(batch_result)
```

### API Reference

> Platform is based on Vue 3 + Element Plus.

**Key API Endpoints:**

| Endpoint | Method | Purpose |
|----------|--------|---------|
| `/goods/order/goodsList` | POST | Fetch product list |
| `/goods/order/precompute` | POST | Pre-calculate order amounts |
| `/goods/order/add` | POST | Create order |

**Meal Category Mapping:**

| Order Sheet Value | API Field | ID |
|--------------------|-----------|-----|
| Nutritious Meal | MealCategoryID | 1 |
| Non-Nutritious Meal | MealCategoryID | 2 |

**Meal Type Mapping:**

| Order Sheet Value | API Field | ID |
|--------------------|-----------|-----|
| Lunch | MealNumberID | 1 |
| Breakfast | MealNumberID | 3 |
| 5+X | MealNumberID | 11 |
| Dinner | MealNumberID | 12 |

## Four-Layer Dynamic Product Matching

| Layer | Method | Automation | Description |
|-------|--------|------------|-------------|
| 1 | Exact match | Full auto | Ingredient name == Product name |
| 2 | Local cache | Full auto | Confirmed mappings from `food_mapping_cache.json` |
| 3 | Fuzzy match | Semi-auto | Base name/prefix/contains matching, auto-apply only on unique candidate |
| 4 | Manual confirm | Manual | Multiple or zero candidates -> halt and report |

**Cache file**: `food_mapping_cache.json`
- Format: `{"ingredient_name": "product_name", ...}`
- Write timing: Auto-persisted after all orders succeed
- Can be manually edited

## Time Format Conversion

- Order sheet format: `"2026-05-18 8:00"`
- API format: `"2026-05-18 08:00:00"`

## Order Form Object Structure

```javascript
{
    ID: 0,
    CompanyID: localStorage.getItem('dc_CompanyID'),
    ExpectedDeliveryTime: "2026-05-18 08:00:00",
    MealNumberID: 3,
    MealCategoryID: 2,
    SupplierID: "",
    Remarks: "Remarks text",
    Status: 1,
    cartList: [{
        GoodsID: 2428, ID: 2428,
        BuyNumber: 35,
        Price: "2.63",
        Name: "Product Name",
        GoodsNo: "SP...", CategoryID: 29, SpecificationID: 3,
        SpecificationName: "斤",
        Status: 1, Sort: 1,
        ParentGoodsID: 90, SourceID: 34, GroupID: 4,
        ManufacturerID: 38539, SupplierID: null,
        CompanyName: "...", ManufacturerName: "...",
        CategoryName: "...", ParentGoodsName: "...",
        Image: "...",
        line_amount_norm: "0.000", unit_price_norm: "2.630",
        qty_norm: "35.0", line_amount_display: "92.050",
    }],
    totalCartAmount: "212.630",
    totalCartNumber: "51.0",
    totalCartKinds: 6
}
```

> Each cart item must include ALL fields (GoodsNo, CategoryID, SpecificationID are required by server).
> Do NOT submit `totalCartAmountDisplay` field.

## Known Issues & Solutions

| Issue | Cause | Solution |
|-------|-------|----------|
| `clearCart()` error | `$refs.form` not rendered yet | Manually clear form fields instead |
| `Undefined index: GoodsNo` | Missing GoodsNo in cart item | Include all product fields |
| `totalCartAmountDisplay` error | Server doesn't recognize this field | Destructure it out before submit |
| `requests` returns HTML | Axios interceptor adds custom headers | Must call via in-browser `$http.post` |
| `browser.navigate()` loses session | Navigate destroys and recreates tab | Use `window.location.href` for in-page navigation |

## File Management

- Recipes: `canteen/recipes/`
- Order sheets: `canteen/orders/`
- Product list: `canteen/product_list.xlsx`
- Mapping cache: `canteen/food_mapping_cache.json` (auto-generated)
