# Kamp Live Stream Dashboard

One script turns a raw orders CSV from a live stream into a formatted Excel dashboard. It cleans the data, separates the rows that shouldn't count, and builds every summary sheet and chart.

> **Note:** This process is replicable. Run the same script on a new orders file to get the same cleaning rules, calculations and layout, which automates much of the manual spreadsheet work. The next step planned is an **interactive dashboard**.

## Quick start

```bash
pip install pandas openpyxl
python clean_and_build.py orders.csv [output_folder] [--csv]
```

- `orders.csv`: your input file. If left out, the script looks for `kamp-live-orders-sample.csv`.
- `output_folder`: where to save the results. The default is the current folder.
- `--csv`: also saves `clean_orders.csv`, `gmv_by_10min.csv`, `excluded_cancelled_refunded.csv` and `excluded_other.csv`.

The output is `kamp_dashboard.xlsx`. Running again in the same folder overwrites it, so save a copy first if you have edited it by hand.

## Input columns

`order_id`, `timestamp`, `buyer_id`, `product_id`, `product_name`, `qty`, `unit_price`, `discount`, `status`

- `timestamp` is ISO 8601 with an offset, or `MM/DD/YYYY hh:mm AM` (read as US Eastern).
- `unit_price` may include `$` and commas.
- `discount` is a dollar amount for the whole order line.
- `status` is `completed`, `cancelled` or `refunded` (capitals and extra spaces are fine).

## How the data is cleaned

| Rule | Where the row goes |
|---|---|
| "test order" in the product name, or "TEST" in the order ID | `Removed_Other` |
| Repeated order ID (the first one is kept) | `Removed_Other` |
| Missing value or unreadable timestamp | `Removed_Other` |
| Cancelled or refunded | `Cancelled_Refunded` |
| Everything else | `Data` |

## Definitions

- **GMV** = quantity × unit price − discount
- **Net GMV** counts completed orders only.
- **Before cancel / refund** = net GMV + lost to cancel + lost to refund
- **Cancel rate** = cancelled orders ÷ all valid orders (completed, cancelled and refunded)
- **10-minute block** is labelled by its start time: `19:10` covers 19:10 to 19:19, US Eastern.

## Sheets in the workbook

| Sheet | What it shows |
|---|---|
| `Dashboard` | Headline numbers, GMV by product, top 3, GMV by 10-minute block, losses by product, charts |
| `Cancellation_Review` | Products ranked by cancelled orders, with cancel rate, units, value and a chart |
| `Discount Review` | Discounts by product, level and 10-minute block, with charts |
| `GMV_by_10min` | Net GMV, orders and losses for each block |
| `GMV_by_Product` | Net GMV, units, losses, discount and share for each product |
| `Discounted_Orders` | Every valid order with a discount, including cancelled and refunded ones |
| `Data` | Clean completed orders |
| `Cancelled_Refunded` | Cancelled and refunded orders |
| `Removed_Other` | Test, duplicate and incomplete rows, with the reason |

## Results from the current data

| Measure | Value |
|---|---|
| Rows in | 2,002 |
| Completed orders | 1,800 |
| Cancelled / refunded orders | 111 / 88 |
| Other rows removed | 3 |
| Net GMV | $42,124.45 |
| Best 10-minute block | 20:30 ($3,213.55) |
| Top 3 products by GMV | Watercolor Pan Kit ($12,142), Glitter Gel Pen Set ($6,299), Mini Easel Bundle ($6,287) |
| Most cancelled product | Watercolor Pan Kit (24 orders) |
| Highest cancel rate | Embroidery Starter Kit (10.2%) |
| Discounted completed orders | 270 (15% of completed) |
| Total discount given | $892.55 |

All 25% discounts on completed orders were on Paint Marker 12 Pack, between about 20:35 and 20:45 ($300 in total). This looks like a flash deal.

## Things to know

- **Rerun the script for new data.** Totals are Excel formulas, but the lists of products and time blocks, and the rows in `Discounted_Orders`, are written when the script runs.
- **Built for a single-day stream.** Blocks are grouped by time of day, so several days would be added together, and a stream crossing midnight would not display correctly.
- **Other statuses count as completed.** A value such as `pending` would be included in net GMV.
- **Bad numbers stop the script.** Text in `qty` or `discount` causes an error instead of removing the row.
- **Blank formula cells in a preview?** Open the workbook in Excel so it can calculate them.

## Future work that could be implemented: interactive dashboard

Not built yet. Ideas for it:

- Upload a CSV and see the results without running Python
- Filter by product, time block and status
- Hover over charts for details and click a product to see its orders
- Update during the stream as orders come in
- Compare one stream with another
