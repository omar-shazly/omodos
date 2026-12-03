# Synthetic data

Everything in this folder is synthetic, generated for the Omodos Markets Ltd case. Omodos is a fictional company; no row describes a real person or business. Share CFDs are on fictional companies, and the payment providers and identity-check vendor are fictional too.

The data covers 1 January 2025 to 30 November 2026.

| Folder | Source it stands for | What's in it |
|---|---|---|
| `postgres/` | The trading platform's reporting database | Nine CSV files and `load_omodos.sql`, which builds the `platform` schema in the PostgreSQL database `omodos` |
| `payments/` | Monthly exports from three payment providers | One CSV per provider per month, each provider in its own layout: `pelorus/`, `tidewell/` (semicolon-separated, day-first dates), `corvex/` |
| `excel/` | The marketing and finance workbook | `omodos_marketing_and_budget.xlsx`: marketing spend by channel and month, the budget by month, and 2026 KPI targets, all with months across the columns |
| `onboarding/` | The identity-check vendor's export | `identity_checks.json`: one case per client, with nested events and checks |
| `fx/` | Daily exchange rates | `eur_reference_rates.csv`: units of USD, PLN and SEK per euro, business days only |
| `generator/` | | `generate.py`, the script that produced all of the above (fixed random seed, so it reproduces exactly) |

## The trading database

| Table | Rows | Grain |
|---|---:|---|
| `desks` | 3 | One account-management desk |
| `account_managers` | 12 | One account manager |
| `countries` | 16 | One country Omodos serves |
| `instruments` | 32 | One tradable instrument |
| `clients` | 2,407 | One client, as synced from the CRM |
| `accounts` | 2,447 | One trading account |
| `trades` | 69,332 | One position |
| `transactions` | 4,490 | One deposit or withdrawal |
| `account_balances_daily` | 141,013 | One account at the end of one trading day |

Like many reporting replicas, the database enforces no foreign keys, and the CRM client table has no primary key. Money columns are in each account's base currency (`accounts.base_currency`), except `trades.notional_usd`. Times are in UTC.

### Load it

1. Create an empty database called `omodos` (pgAdmin: right-click **Databases** › **Create** › **Database…**).
2. Open psql on it (pgAdmin: right-click **omodos** › **PSQL Tool**) and run:

   ```
   \cd 'C:/PowerBI/Omodos/data/postgres'
   \i load_omodos.sql
   \password pbi_reader
   ```

The script can be run again: it drops and rebuilds the `platform` schema. It also creates `pbi_reader`, a login that can only read the `platform` tables, which Power BI uses. The script sets no password, so none is stored here; `\password` sets one.

## Planted defects

Real exports are messy, so these are too, on purpose: missing and inconsistent country values, duplicate client rows, text in a numeric column, dates in two formats, trailing spaces, an account with no client, and a few impossible amounts. The [Client Analytics page](https://omar-shazly.github.io/omodos/client-analytics/) shows how each one is found and fixed in Power Query.
