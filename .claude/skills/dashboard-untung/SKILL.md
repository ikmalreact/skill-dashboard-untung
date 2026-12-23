---
name: dashboard-untung
description: Build a profit dashboard in the user's own Google Sheet from their sales and costs. Works out jualan minus kos barang, iklan, pos dan fi, and shows the untung per month, per sales channel and per product. Use whenever the user says "buat dashboard untung", "kira untung", "dashboard jualan", "berapa untung aku", "profit dashboard", drops a sales export (Shopee, TikTok Shop, Shopify, Excel, CSV) and wants to know the profit, or asks to add a new month to the dashboard.
---

# Dashboard untung

The user is a beginner and may write in Malay, English or both. Reply in their language, in short plain sentences. Never show them code or JSON. Run every command yourself, from the folder the user is working in.

The dashboard is a Google Sheet that a script builds by itself. Your job: collect the numbers, make the script, and walk the user through pasting it once. Everything goes through `alat.py`, which sits next to this file. Below, `ALAT` means `uv run .claude/skills/dashboard-untung/alat.py` (if the skill was installed somewhere else, use that path). Don't write your own calculations, HTML pages or scripts.

## First time on a laptop

Run `uv --version`. If it is missing, tell the user you need to install one free tool called uv, and after they agree:

- Mac: `curl -LsSf https://astral.sh/uv/install.sh | sh`
- Windows (PowerShell): `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`

If `uv` is still not found after that, use the full path: `~/.local/bin/uv` (Windows: `$env:USERPROFILE\.local\bin\uv.exe`).

Then run `ALAT sedia`. It ends with `SEDIA` and makes the folders `data/` and `siap/`.

## Steps

1. **Ask what they have**, in one short message: where they sell, and whether they can download a sales file. Files go in `data/`. No file? They can tell you the numbers, or start from the example (step 5 with `"contoh"`, see below).
2. **Look at each file:** `ALAT tengok "data/NAME.csv"`. Customer names, phones and addresses are hidden on purpose. Don't open the raw file to see them. For a status column, also run `ALAT tengok "data/NAME.csv" "Order Status"`: it lists every value with its number of lines and its totals, so you can see what to leave out (see **Cancelled and refunded** below).
3. **Ask for the costs you don't have.** One message, a short list, only what is missing:
   - for each place they sell: the fee in % of sales, postage per order that **the seller** pays, and packaging per order. If they only say "pos RM8", ask who pays it: "RM8 tu kau yang bayar, atau pembeli?" Paid by the buyer on top of the price means 0.
   - cost of one unit for each product (or a cost column in the file)
   - ads, and fixed costs per month such as rent, salary and apps
   - for each place, the sales total their seller app shows for one month, to check against yours
4. **Write `kedai.json`** in the working folder (fields below).
5. **Run `ALAT bina kedai.json`.** Read what it prints. `MASALAH` means it stopped: fix the cause and run it again. `PERHATIAN` needs an answer from the user. Lines left out: tell them the line, the column and what is written there, and ask what it should be. They correct their own file (then run `bina` again) or say to leave it out. Sales maybe counted twice: see **One amount for the whole order** below. Then compare the sales of one place in one month with what the seller app shows. If they differ, find out why before going on. It makes `siap/Dashboard Untung.gs` and copies it to the clipboard.
6. **Guide the user to paste it**, one step per line, and wait for them:
   1. Open `sheets.new` in the browser, signed in to their own Google account.
   2. Menu **Extensions**, then **Apps Script**. A new tab opens.
   3. Click in the code, select all, paste. Press **Save**. If something else gets pasted, they copied another thing in between: open `siap/Dashboard Untung.gs`, select all, copy, and paste again.
   4. Next to **Run**, it should say **mula**. Press **Run**.
   5. The first time, Google says "Authorisation required". Tell them why: the script needs to fill in this one sheet, and it sends nothing out. They press **Review permissions**, choose their account, and allow it themselves. Never press it for them. If Google warns that the app is not verified, that is because this is their own copy and not a published app: **Advanced**, then **Go to** the project. Only for the script you just made.
   6. Wait about 15 seconds for "Execution completed", then go back to the Google Sheet tab. The **Dashboard** tab is ready.
7. **Check together.** Ask them to choose a month and read out the Untung. It must equal the number `bina` printed. If not, stop and find out why.

## kedai.json

```json
{
  "kedai": "Nama kedai",
  "kos_tetap_sebulan": 0,
  "tempat_jual": [{"nama": "Shopee", "fi_persen": null, "pos_seorder": null, "bungkus_seorder": null}],
  "produk": [{"nama": "Nama produk", "kos_seunit": null}],
  "fail": [{"fail": "data/shopee.csv", "tempat": "Shopee", "tarikh": "Order date", "jualan": "Total", "unit": "Qty", "produk": "Product", "order_id": "Order ID", "abaikan": {"Status": ["Cancelled"]}}],
  "baris": [{"tarikh": "2027-01-05", "tempat": "Shopee", "produk": "", "unit": 3, "order": 2, "jualan": 90, "kos": null, "iklan": 10}]
}
```

- `null` means "not known yet". `0` means "really zero". Never swap them.
- `fi_persen`: write 8.5 for 8.5%. At most 8 places and 200 products.
- `fail`: the values are the column names exactly as `tengok` shows them. Only `fail`, `tarikh`, a place and `jualan` (or `iklan`) are required. Others you can use: `unit`, `produk`, `order_id`, `abaikan` (column name and the values to leave out), `kos` (total cost of the line), `iklan`, `tempat_lajur` (a column with the place, instead of `tempat`), `satu_baris_satu_order` (true when there is no order ID and each line is one order; ask first, because an order split over two lines would be charged postage twice), `helaian` (Excel sheet name), `baris_tajuk` (header row, if it guessed wrong), `susunan_tarikh` ("dmy" or "mdy").
- `jualan` must be what the customer paid for the goods, before the platform takes its fees. If the file shows the payout after fees, the fee is already gone: set `fi_persen` to 0 and tell the user.
- **One amount for the whole order.** Some exports have one line per item but repeat the total of the whole order on each line, so adding the lines counts the sale twice. Use the column with the subtotal of each item, if there is one (often called something like "SKU Subtotal" or "Product Subtotal"). If there is only an order total, ask the user to check one order with two items. If the amount is for the whole order, add `"jualan_seorder": true` (needs `order_id`): it counts the amount once and shares it over the items by quantity.
- Can't tell if the amount includes postage paid by the buyer? Ask. If it does, put what the courier charges in `pos_seorder`.
- A cost column in the file: ask if it is for one unit or for the whole line. For one unit, leave `kos` out and write the cost in `produk`. An empty cost cell uses `kos_seunit`.
- **Cancelled and refunded.** Put cancelled and unpaid orders in `abaikan`. For refunds, look at the totals `tengok` gives for that status. Negative amount: keep it, it takes the sale and its fee back, and the goods cost if the unit is negative too. Ask if the item really came back; if not, add `"barang_balik": false` to that file, so the cost stays. Positive amount: the sale did not happen, so add that status to `abaikan`. Not sure, or only part was refunded: ask the user.
- An ads file is its own entry in `fail`, with `iklan` and no `jualan`. It needs a place too: the place the ads send people to. Ads for several places, such as Meta: ask, or make a place called "Iklan umum" with fee, postage and packaging 0.
- `baris` is for numbers the user told you in chat. Leave it out if there is a file.
- `"contoh": true` next to `kedai` marks made-up numbers: the title then says "data contoh".

## Adding a new month later

Put the new file in `data/`, add it to `fail`, then `ALAT baris kedai.json 2027-02-01` (the first new date). It copies only the new rows. Tell the user: open the **Data** tab, click the first empty cell in column A, paste. New products go in the **Tetapan** tab with their unit cost. They can also type a row by hand in **Data**. Don't run `bina` again for this: it is only for a new sheet.

To change a cost, they edit the pink boxes in **Tetapan**. Everything recalculates.

## If something goes wrong

- Yellow box on the dashboard, or a yellow **Semak** cell in **Data**: something is missing. Menu **Untung**, **Semak data** lists the rows. The untung is not right until this is gone, so say so.
- Dashboard looks broken: menu **Untung**, **Bina semula dashboard**. It never touches **Data** or **Tetapan**.
- Menu **Untung** is not there: reload the Google Sheet and wait a few seconds.
- The log shows a red error: ask them to copy the red line to you. Running **mula** again is safe, it keeps **Data** and **Tetapan**.
- They only want to try it: put `"contoh": true` with made-up numbers, or paste `Kod.gs` as it is. The title then says "data contoh". Menu **Untung**, **Padam data contoh** clears it.
- Work or school Google account that blocks scripts: use a personal account.

## Honesty

- Never guess a cost or a fee. Platform fees change and differ by category, so don't use a figure you remember. Ask for the user's own seller statement. Leave `null` if they don't know, and tell them the untung is not complete.
- This is a tool for running a shop, not an accountant's report or a tax figure. Say so if they want to use it for tax or a loan.
- `data/`, `siap/` and `kedai.json` hold their business numbers. Never upload or publish them.
