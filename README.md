# poco-shopify-products-csv-builder

Codex skill for generating a Shopify Products CSV for Poco seasonal catalogs by merging a cargo workbook, ERP inventory workbook, and optionally an existing Shopify export.

## Install

Use Codex's GitHub installer against the repo root:

```bash
python3 ~/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo chuang1203/poco-shopify-products-csv-builder \
  --path . \
  --name poco-shopify-products-csv-builder
```

Restart Codex after installation.

## Repository layout

- `SKILL.md`: trigger description and workflow
- `agents/openai.yaml`: UI metadata
- `scripts/build_shopify_products.py`: generator script
