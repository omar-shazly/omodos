# Power BI project source

Power BI Desktop projects (.pbip) for the portfolio, saved as plain-text folders: a `.Report` folder for the report and a `.SemanticModel` folder for the semantic model, whose tables, parameters and relationships are TMDL files under `definition/`.

- `ClientAnalytics.pbip`: the Client Analytics project, updated as each part is built. A `.pbix` copy, for anyone who just wants to open the file, is added once the data preparation is complete.

Opening a project needs Power BI Desktop and the `omodos` PostgreSQL database (see `../data/`). The data cache and local settings are left out (see `.gitignore`), so the first refresh loads the data.

All data behind these projects is synthetic. Omodos Markets Ltd is a fictional company.
