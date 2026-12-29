# Lunch benefit calculator

**Case study demo by Ricardo Ramirez Gutierrez. Not an official Bella&Bona page.**

"Was kostet ein Essenszuschuss für Ihr Team?" A German page that shows the monthly cost of a lunch subsidy at once. Visitors can get the breakdown by email; the request is saved in a private Google Sheet with a task for sales.

| File | What it is |
|---|---|
| `index.html` | the whole page: no packages, no fonts, nothing loaded from elsewhere |
| `Code.gs` | the Google Apps Script behind the form |
| `test.mjs` | tests, run with `node --test` (Node 20 or newer) |

## Setup

1. Create a Google Sheet, open **Extensions > Apps Script** and paste `Code.gs`.
2. Run `setup` once and allow the permissions. It creates the tab `Leads`.
3. **Deploy > New deployment > Web app**, execute as **Me**, access **Anyone**. Copy the address that ends in `/exec`.
4. Put it into `const ENDPOINT = ''` in `index.html`. Without it the calculator works and the form is switched off.
5. Publish `index.html` with GitHub Pages.

After a change of `Code.gs`: **Deploy > Manage deployments > Edit > New version**. The address stays the same.

## Rules

- Values for 2027, in one block with their source. The same block is in `index.html` and `Code.gs`; a test checks that they are equal. The script never uses costs sent by the page, it calculates them again.
- Protection: a honeypot field, checks on the server, at most 3 emails per address, 30 emails and 200 saved requests per day. Only name and company from the form get into the email, without links or special characters.
- Tasks, the first rule that fits: no consent to contact, no contact; under 50 people, breakdown only; own canteen in use, later; otherwise offer a tasting on the next working day (public holidays in Nuremberg are skipped).
- `?src=name` in the link is saved as `source`, to compare ads.
- No personal data belongs in this repo. Requests are only in the private Sheet.

Simplified calculation, no tax advice.
