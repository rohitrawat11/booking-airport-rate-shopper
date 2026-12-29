# Usage guide

## Setup (once)

1. Install Python 3.10 or later.
2. Run `pip install -r requirements.txt` in this folder.
3. Create a free account at [console.apify.com](https://console.apify.com) and copy your API token from **Settings > API & Integrations**.
4. Save it as an environment variable called `APIFY_TOKEN`. Never put the token in a file in this repository.

```bash
export APIFY_TOKEN="your_token"      # macOS or Linux
setx APIFY_TOKEN "your_token"        # Windows, then reopen the terminal
```

## Fill the route list

Copy `route_list_template.xlsx` to `route_list.xlsx` and fill one row per route.

| Column | What to enter | Example |
| --- | --- | --- |
| RouteID | your own ID (optional) | 1 |
| City | label for your reference | Berlin |
| From Polygon | your pickup zone name, copied to the output only | Berlin Brandenburg Airport |
| To Polygon | your dropoff zone name, copied to the output only | Berlin city center |
| From | pickup searched on Booking.com | Berlin Brandenburg Airport |
| To | dropoff searched on Booking.com | Hotel Adlon Kempinski Berlin |
| Date | pickup date, YYYY-MM-DD (use a future date) | 2027-07-15 |
| Time | pickup time, HH:MM | 12:00 |
| Currency | ISO code, default EUR | EUR |
| Passengers | default 2 | 2 |
| ExpectedDropoffId | optional: `Dropoff locationId` from an earlier checked run | |

## Run

```bash
python bcom_rateshop.py
python bcom_rateshop.py my_routes.xlsx my_output.xlsx
```

The tool prints the estimated cost and waits for `y` before it starts. By default the output is saved as `Rateshopping extract/bcom_rates_YYYYMMDD_HHMM.xlsx`.

## Read the output

| Column | Meaning |
| --- | --- |
| Vehicle Class, Car Model | type of car quoted |
| Supplier, Supplier Tier | who offers it |
| Price | live Booking.com price |
| Match? | `OK`, or a flag to check `Dropoff (resolved)` |
| Commission %, Margin % | editable assumptions (blue) |
| Target Rate | Price / (1 + Commission %) / (1 + Margin %) |

## Cost and spend cap

Apify charges about $0.005 per quote (check the actor page for current pricing). A route usually returns about 9 quotes, so 50 routes cost about $2.25.

The script stops before a run passes its cap: $0.055 per route plus a small buffer, and never more than $10. The settings are at the top of `bcom_rateshop.py`. You can also set a monthly limit in the Apify console.

## Troubleshooting

| Message or problem | What to do |
| --- | --- |
| `set APIFY_TOKEN environment variable first` | save the token and reopen the terminal |
| `route list not found` | create `route_list.xlsx` from the template |
| `CHECK name` or `ID MISMATCH` | make the `To` text more specific, such as full hotel name and city |
| no quotes returned | use a future date that is not too far ahead |
