-- =====================================================================
-- Omodos Markets Ltd (fictional): load the synthetic trading-platform data
-- into the PostgreSQL database "omodos", schema "platform".
--
-- Every name, client and amount is made up. The CSV files in this folder
-- were produced by ../generator/generate.py.
--
-- How to run (psql, for example pgAdmin > right-click omodos > PSQL Tool):
--     \cd 'C:/PowerBI/Omodos/data/postgres'
--     \i load_omodos.sql
-- Safe to run again: it drops and rebuilds the platform schema.
--
-- The tables copy a broker's reporting replica: no foreign keys are
-- enforced, and the CRM client table has no primary key. Some defects are
-- planted on purpose (see ../README.md) for the data-cleaning step.
-- =====================================================================

\set ON_ERROR_STOP on
\echo Loading the Omodos platform schema into database :DBNAME ...

BEGIN;

DROP SCHEMA IF EXISTS platform CASCADE;
CREATE SCHEMA platform;
COMMENT ON SCHEMA platform IS 'Omodos Markets Ltd (fictional) trading platform reporting replica. Synthetic data.';

-- ------------------------------------------------------------- reference tables
CREATE TABLE platform.desks (
    desk_id          smallint     NOT NULL,
    desk_name        varchar(40)  NOT NULL,
    head_manager_id  smallint
);
COMMENT ON TABLE platform.desks IS 'Account-management desks. head_manager_id points to account_managers.';

CREATE TABLE platform.account_managers (
    manager_id  smallint      NOT NULL,
    full_name   varchar(60)   NOT NULL,
    email       varchar(100)  NOT NULL,
    desk_id     smallint      NOT NULL,
    start_date  date          NOT NULL
);
COMMENT ON TABLE platform.account_managers IS 'Account managers. Clients get a manager at their first deposit.';

CREATE TABLE platform.countries (
    country_code  char(2)      NOT NULL,
    country_name  varchar(40)  NOT NULL,
    region        varchar(40)  NOT NULL
);
COMMENT ON TABLE platform.countries IS 'Reference list of the countries Omodos serves (ISO 3166-1 alpha-2 codes).';

CREATE TABLE platform.instruments (
    instrument_id    smallint     NOT NULL,
    symbol           varchar(10)  NOT NULL,
    instrument_name  varchar(60)  NOT NULL,
    asset_class      varchar(20)  NOT NULL,
    quote_currency   char(3)      NOT NULL,
    contract_size    integer      NOT NULL
);
COMMENT ON TABLE platform.instruments IS 'Tradable CFD instruments. Share CFDs are on fictional companies.';

-- ------------------------------------------------------------- clients and accounts
CREATE TABLE platform.clients (
    client_id            integer       NOT NULL,
    first_name           varchar(40),
    last_name            varchar(60),
    email                varchar(120),
    date_of_birth        date,
    country              varchar(40),
    acquisition_channel  varchar(30),
    registered_at        timestamp(0)  NOT NULL
);
COMMENT ON TABLE platform.clients IS 'Clients, synced from the CRM. No key is enforced; country is free text as typed at registration.';

CREATE TABLE platform.accounts (
    account_id     integer       NOT NULL,
    client_id      integer       NOT NULL,
    account_type   varchar(20)   NOT NULL,
    base_currency  char(3)       NOT NULL,
    leverage       smallint      NOT NULL,
    manager_id     smallint,
    status         varchar(25)   NOT NULL,
    opened_at      timestamp(0)  NOT NULL,
    closed_at      timestamp(0)
);
COMMENT ON TABLE platform.accounts IS 'Trading accounts. Amounts in other tables are in the account base_currency. manager_id is empty until the first deposit.';

-- ------------------------------------------------------------- activity
CREATE TABLE platform.trades (
    trade_id       bigint         NOT NULL,
    account_id     integer        NOT NULL,
    instrument_id  smallint       NOT NULL,
    side           varchar(4)     NOT NULL,
    volume_lots    numeric(10,2)  NOT NULL,
    notional_usd   numeric(14,2)  NOT NULL,
    open_time      timestamp(0)   NOT NULL,
    close_time     timestamp(0),
    profit         numeric(14,2),
    commission     numeric(12,2)  NOT NULL,
    swap           numeric(12,2),
    spread_cost    numeric(12,2)  NOT NULL
);
COMMENT ON TABLE platform.trades IS 'One row per position. Money in the account base currency: profit is the client''s result (empty while open); commission, swap and spread_cost are charges the broker earns. Times in UTC.';

CREATE TABLE platform.transactions (
    transaction_id      bigint         NOT NULL,
    account_id          integer        NOT NULL,
    transaction_type    varchar(12)    NOT NULL,
    amount              numeric(14,2)  NOT NULL,
    currency            char(3)        NOT NULL,
    payment_method      varchar(20)    NOT NULL,
    payment_provider    varchar(30)    NOT NULL,
    provider_reference  varchar(24)    NOT NULL,
    status              varchar(12)    NOT NULL,
    created_at          timestamp(0)   NOT NULL
);
COMMENT ON TABLE platform.transactions IS 'Deposits and withdrawals. provider_reference matches the merchant reference in the payment-provider exports. Times in UTC.';

CREATE TABLE platform.account_balances_daily (
    balance_date    date           NOT NULL,
    account_id      integer        NOT NULL,
    balance         numeric(14,2)  NOT NULL,
    equity          numeric(14,2)  NOT NULL,
    open_positions  smallint       NOT NULL
);
COMMENT ON TABLE platform.account_balances_daily IS 'End-of-day snapshot per account, trading days only, while the account holds money or open positions. Equity = balance + floating profit.';

-- ------------------------------------------------------------- load the CSV files
\copy platform.desks                  FROM 'desks.csv'                  WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.account_managers       FROM 'account_managers.csv'       WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.countries              FROM 'countries.csv'              WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.instruments            FROM 'instruments.csv'            WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.clients                FROM 'clients.csv'                WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.accounts               FROM 'accounts.csv'               WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.trades                 FROM 'trades.csv'                 WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.transactions           FROM 'transactions.csv'           WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')
\copy platform.account_balances_daily FROM 'account_balances_daily.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8')

-- ------------------------------------------------------------- keys and indexes (added after the load, which is faster)
ALTER TABLE platform.desks                  ADD PRIMARY KEY (desk_id);
ALTER TABLE platform.account_managers       ADD PRIMARY KEY (manager_id);
ALTER TABLE platform.countries              ADD PRIMARY KEY (country_code);
ALTER TABLE platform.instruments            ADD PRIMARY KEY (instrument_id);
ALTER TABLE platform.instruments            ADD UNIQUE (symbol);
ALTER TABLE platform.accounts               ADD PRIMARY KEY (account_id);
ALTER TABLE platform.trades                 ADD PRIMARY KEY (trade_id);
ALTER TABLE platform.transactions           ADD PRIMARY KEY (transaction_id);
ALTER TABLE platform.account_balances_daily ADD PRIMARY KEY (balance_date, account_id);

CREATE INDEX ON platform.clients (client_id);
CREATE INDEX ON platform.accounts (client_id);
CREATE INDEX ON platform.trades (account_id);
CREATE INDEX ON platform.trades (open_time);
CREATE INDEX ON platform.transactions (account_id);
CREATE INDEX ON platform.account_balances_daily (account_id);

COMMIT;

-- ------------------------------------------------------------- read-only login for Power BI
-- The role gets no password here, so none is stored in this file.
-- Set one afterwards in psql with:  \password pbi_reader
DO $$
BEGIN
    IF NOT EXISTS (SELECT FROM pg_roles WHERE rolname = 'pbi_reader') THEN
        CREATE ROLE pbi_reader LOGIN;
    END IF;
END
$$;
GRANT USAGE  ON SCHEMA platform TO pbi_reader;
GRANT SELECT ON ALL TABLES IN SCHEMA platform TO pbi_reader;

ANALYZE platform.desks, platform.account_managers, platform.countries, platform.instruments, platform.clients,
        platform.accounts, platform.trades, platform.transactions, platform.account_balances_daily;

-- ------------------------------------------------------------- check
\echo Rows loaded:
SELECT 'desks' AS table_name, count(*) AS row_count FROM platform.desks
UNION ALL SELECT 'account_managers', count(*) FROM platform.account_managers
UNION ALL SELECT 'countries', count(*) FROM platform.countries
UNION ALL SELECT 'instruments', count(*) FROM platform.instruments
UNION ALL SELECT 'clients', count(*) FROM platform.clients
UNION ALL SELECT 'accounts', count(*) FROM platform.accounts
UNION ALL SELECT 'trades', count(*) FROM platform.trades
UNION ALL SELECT 'transactions', count(*) FROM platform.transactions
UNION ALL SELECT 'account_balances_daily', count(*) FROM platform.account_balances_daily;
