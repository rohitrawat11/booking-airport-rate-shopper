# Airport transfer rate shopper

A Python tool that pulls live Booking.com airport transfer prices for a list of routes and turns them into one Excel sheet with a target rate for each quote.

Pricing and sourcing teams often check competitor transfer rates by hand, route by route. This tool does that step from a spreadsheet of routes.

## What it does

1. Reads your routes (airport to hotel) from `route_list.xlsx`.
2. Shows the estimated cost and asks before spending anything.
3. Fetches every quote for each route through the Apify actor [voyager/booking-airport-taxis-scraper](https://apify.com/voyager/booking-airport-taxis-scraper).
4. Flags routes where the dropoff that was found does not match the one you asked for.
5. Writes all quotes to Excel with editable Commission % and Margin % columns and a Target Rate formula.

**Target Rate = Price / (1 + Commission %) / (1 + Margin %)**

This removes the two markups one after the other to estimate the supplier rate you would need. The default values (20% and 10%) are examples, so set your own.

## Files

| File | Purpose |
| --- | --- |
| `bcom_rateshop.py` | the tool |
| `route_list_template.xlsx` | route list to copy and fill in |
| `sample_output.xlsx` | example output: five quotes for one Berlin route |
| [`USAGE.md`](USAGE.md) | setup, columns, costs and troubleshooting |

## Quick start

```bash
pip install -r requirements.txt
export APIFY_TOKEN="your_token"      # macOS or Linux
setx APIFY_TOKEN "your_token"        # Windows, then reopen the terminal
python bcom_rateshop.py
```

Copy `route_list_template.xlsx` to `route_list.xlsx` and fill it in before the first run.

## Limits

- Each run is a snapshot. It does not store price history.
- Booking.com matches the address text, so check any row flagged in the `Match?` column.
- A zone is priced by the single dropoff point you give, not by the whole area.
- Check the Booking.com terms of use and the laws that apply to you before using it.

For hotel rates, see [hotel-rate-shopper](https://github.com/rohitrawat11/hotel-rate-shopper).

## Licence

[MIT](LICENSE)
