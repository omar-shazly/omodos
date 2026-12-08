# Power BI project source

Power BI Desktop projects (.pbip) for the portfolio, saved as plain-text folders: a `.Report` folder for the report and a `.SemanticModel` folder for the semantic model, whose tables, parameters and relationships are TMDL files under `definition/`. The DAX queries run in DAX query view are saved with the model under `DAXQueries/`.

- `ClientAnalytics.pbip`: the Client Analytics project, updated as each part is built.
- `ClientAnalytics.pbix`: a single-file copy for anyone who just wants to open it, updated at the end of each part, most recently after the calculation group and the performance tuning (Day 9). It holds the imported synthetic data, so it opens without the database; a refresh needs the database.

Opening a project needs Power BI Desktop and the `omodos` PostgreSQL database (see `../data/`). The data cache and local settings are left out (see `.gitignore`), so the first refresh loads the data.

All data behind these projects is synthetic. Omodos Markets Ltd is a fictional company.
