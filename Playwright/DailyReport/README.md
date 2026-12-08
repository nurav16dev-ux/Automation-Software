# DailyReport scripts

Shared files stay in this folder:

- `.env` holds every provider login (managed from Settings > Provider Credentials; never commit it).
- `provider_progress.py` writes the live per-account progress the hub shows.

| Folder | Script | What it downloads | Hub button |
| --- | --- | --- | --- |
| `MROBO/` | `mrobo_all.py` | Statistics report | MROBO > Download Statistics |
| `MROBO/` | `Export_mrobo.py` | Export report | MROBO > Download Export Report |
| `MROBO/` | `Download_Purchase_MROBO.py` | Purchase report | MROBO > Download Purchase Report |
| `MROBO/` | `MROBO_Update_Purchase.py` | Updates purchases | MROBO > Update Purchase |
| `RealRobo/` | `RR_all.py` | Statistics report | RealROBO > Download Statistics |
| `RealRobo/` | `Export_realrobo.py` | Export report | RealROBO > Download Export Report |
| `RealRobo/` | `Download_Purchase_RealRobo.py` | Purchase report | RealROBO > Download Purchase Report |
| `RealRobo/` | `RealRobo_Update_Purchase.py` | Updates purchases | RealROBO > Update Purchase |
| `APIs/` | `Download_Kohinoor_Transactions.py` | Kohinoor Transaction History Details | APIs > Kohinoor API |
| `APIs/` | `Download_A2Z_Transactions.py` | A2Z Payments Transaction History Details | APIs > A2Z Payments |
| `APIs/` | `Download_InstantRecharge24_Transactions.py` | InstantRecharge24 Recharge Report | APIs > InstantRecharge24 |
| `APIs/` | `Download_RRRecharge_Transactions.py` | rrrecharge.org Recharge Report (Top = ALL) | APIs > RR Recharge |
| `APIs/` | `Download_Nexora_Transactions.py` | nexoradigitel.com Reports > Transaction History | APIs > Nexora Digitel |
| `APIs/` | `Download_RechargePee_Transactions.py` | rechargepee.co.in Reports > Recharge Report | APIs > RechargePee |
| `APIs/` | `Download_AllBills_Transactions.py` | allbills.in Reports > Orders (Download Excel) | APIs > AllBills |
| `APIs/` | `Download_NewBansal_Transactions.py` | newbansalrecharge.com Recharge Report (one workbook per ID) | APIs > New Bansal Recharge |
| `APIs/` | `Download_DigitalBiz_Transactions.py` | digitalbiz.co.in Transaction History Details (same software as Kohinoor) | APIs > DigitalBiz |
| `APIs/` | `Download_KaiRecharge_Transactions.py` | kairecharge.in Recharge Report (Export Type EXCEL + Search) | APIs > KaiRecharge |
| `APIs/` | `Download_Marvalpay_Transactions.py` | marvalpay.in Recharge Report (same software as RR Recharge; uses your Chrome session) | APIs > Marvalpay |
| `APIs/` | `Download_MRecharge_Transactions.py` | mrecharge.live Recharge Report (same software as RR Recharge; uses your Chrome session) | APIs > MRecharge |
| `APIs/` | `Download_O2Pay_Transactions.py` | o2pay.in Transaction Report (dates, then Export without Search) | APIs > O2Pay |
| `APIs/` | `Download_RDP_Transactions.py` | rdprecharge.com New-Recharge Report (Show/Hide, dates, Search, Export) | APIs > RDP Recharge |
| `APIs/` | `Download_RechargeExchange_Transactions.py` | rechargeexchange.com Downloads CSV > Purchase Report, one file per date, 3 IDs combined (you type each ID's email OTP) | APIs > Recharge Exchange |
| `APIs/` | `Download_RechargePayAPI_Transactions.py` | rechargepayapi.in Recharge Report (Days = Custom, dates, Search, Excel) | APIs > RechargePayAPI |
| `APIs/` | `Download_YePe_Transactions.py` | ye-pe.in Live Recharge Report (same software as RechargePee) | APIs > YePe |
| `APIs/` | `Download_AllInOne_Transactions.py` | allinonepaymentsolution.com Live Recharge Report (same software as RechargePee) | APIs > All In One Payment |
| `APIs/` | `Download_Ambika_Transactions.py` | ambikamultiservices.com Recharge Report (same software as RR Recharge; uses your Chrome session) | APIs > Ambika |
| `APIs/` | `Download_FriendsRecharge_Transactions.py` | friendsrechrage.in Transaction History Details (same software as Kohinoor) | APIs > Friends Recharge |
| `APIs/` | `Download_BrotherGroup_Transactions.py` | brothersgroup.live Recharge Report (same software as RR Recharge; uses your Chrome session) | APIs > Brother Group |
| `APIs/` | `Download_GoyalPay_Transactions.py` | goyalpay.com Live Recharge Report (same software as RechargePee) | APIs > GoyalPay |
| `APIs/` | `Download_YTCPay_Transactions.py` | ytcpay.co.in Transaction History Details (same software as Kohinoor) | APIs > YTCPay |
| `APIs/` | `api_transactions.py` | Shared logic for all API portals (not run directly) | — |

Run a script by hand from its folder, for example:

```
cd Playwright\DailyReport\APIs
..\..\..\.runtime\Scripts\python.exe Download_A2Z_Transactions.py
```

Chrome must be running with remote debugging on port 9222 (`run.bat` starts it).

To add another API portal built on the same software, add it to `PORTALS` in
`APIs/api_transactions.py`, copy a `Download_*_Transactions.py` entry file, and
register it in `hub_api.py` (`PROVIDER_TRANSACTION_JOBS`), `provider_credentials.py`
(`_API_PORTAL_SLOTS`) and `index.html` (APIs page).

## Where reports are saved

Reports are saved in `<Provider>_Reports` folders on the Desktop of whoever runs the hub,
found from Windows itself (a Desktop moved into OneDrive is found too). No PC name or user
name is written in the code, so the hub works the same on another laptop.
To use a different folder, add `RUPEEBIZ_REPORTS_DIR=D:\Reports` (any folder) to the `.env` file next to `hub_api.py`.

## Using the hub on another laptop

Copy the folder and double-click `run.bat`. It checks the `.runtime` Python environment;
if it was copied from another PC it is rebuilt for this laptop, and the packages in
`requirements.txt` (including Playwright) are installed. The bots use that same Python,
so there is no `C:\Playwright\venv` or user-name path to fix by hand. Only Python 3 and
Google Chrome need to be installed on the laptop.
