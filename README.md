# M Royal app

The installable phone app for M Royal Apartments. This repository holds only the app's screens and the
code for the data link.

**Never save these here:** guest details, money figures, sheet links, the data link address, access keys,
or the private `Figures.gs` file.

## Put it online
1. In this repository open **Settings → Pages**.
2. Under **Branch** choose `main` and `/ (root)`, then **Save**.
3. Open the address GitHub shows. On Android choose **Install app**. On iPhone open it in Safari and choose
   **Share → Add to Home Screen**.

## First time on a phone
Paste the data link and your own access key. Both stay on that phone only.

## Files
| File | What it does |
|---|---|
| `index.html` | The app's screens |
| `manifest.webmanifest`, `sw.js`, icons | Let the app install and open quickly |
| `apps-script/DataApi.gs` | Data link and access checks |
| `apps-script/Profit.gs` | Profit calculation, for when the new sheets are live |

Staff can record power cuts, maintenance problems and one daily report for each hotel day: rooms sold and their
prices, bar, kitchen, money collected and expenses. The manager or front desk sends the report, and only the CEO can
approve it. After that, only the CEO can change it. A changed line is marked Void, never deleted.

Those records are saved in a private Google Sheet that the data link creates. Bookings and balances are for viewing
only in this version.
