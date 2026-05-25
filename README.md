# Canteen Order Skill

> AI Agent skill for school canteen procurement automation.

## Overview

This project contains a complete AI Agent skill for automating school canteen procurement workflows, consisting of two main capabilities:

### 1. Order Sheet Generation (`scripts/generate_order.py`)

Automatically generates procurement order sheets from recipe Excel files:

- Parses recipe plans and calculates ingredient quantities per meal
- Maps ingredient names to platform product names (multi-layer fuzzy matching)
- Handles fixed breakfast menus (Menu A/B rotation by weekday)
- Supports milk fixed quantity and 5+X snack rules
- Outputs formatted Excel with 12-column order table

**Matching strategy (7 layers):**
1. Special alias mapping (hardcoded corrections)
2. Local cache (historical confirmed mappings)
3. Exact match
4. Processing method match (e.g., "potato dice" -> "potato [diced]")
5. Base name + processing method match
6. Prefix / substring match
7. Unique candidate fallback

### 2. Platform Batch Ordering (`scripts/batch_order.py`)

Automatically submits orders on the procurement platform via browser CDP:

- Parses generated order sheets into structured order data
- Fetches real-time product list from platform API
- Four-layer dynamic product matching (exact -> cache -> fuzzy -> manual)
- Submits orders one-meal-per-order via platform API
- Auto-persists confirmed mappings to local cache

## Tech Stack

- **Python 3.12+**
- `openpyxl` - Excel file generation
- `pandas` - Data parsing
- `nodriver` (CDP) - Browser automation for platform interaction
- `PyGithub` - GitHub API integration

## File Structure

```
canteen-order-skill/
├── README.md
├── SKILL.md                    # Agent skill definition (WPS Lingxi format)
├── scripts/
│   ├── generate_order.py       # Order sheet generation module
│   └── batch_order.py          # Platform batch ordering module
└── references/
    └── generate_order_rules.md # Detailed business rules reference
```

## Key Features

- **Smart food-product matching**: Handles product name variations, processing methods, and new products
- **Cache-based learning**: Automatically learns from confirmed mappings, reducing manual intervention over time
- **Fixed menu support**: Built-in breakfast menu rotation with fixed quantities
- **Batch processing**: One-click submission of all weekly orders
- **Human-in-the-loop**: Unmatched items are flagged for manual confirmation before proceeding

## License

MIT
