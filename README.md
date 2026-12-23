Setup
1. Start PostgreSQL server; I would suggest using the extension in VSCode. From there, add a connection on Port 3005.
  - Create the database; this can be done in a query, or when you connect to the server in the VSCode extension. If using the query, use:
    ```sql
    CREATE DATABASE vertigo_icd OWNER vertigo;
    ```
    if using the extension, the username is vertigo, database name is vertigo_icd, and the password is frl2026. See note below about this login information.
2. Fill in .env next to pyproject.toml. It also needs to be in the .gitignore file if it isn't already
   ```sql
   PGHOST=localhost
   PGPORT=3005
   PGDATABASE=vertigo_icd
   PGUSER=vertigo
   PGPASSWORD=frl2026
   ```
3. Install dependencies!
   ```
   uv sync
   uv add openpyxl
   ```
Running the program:
  To test the connection:
  ```
  uv run python -m database.postgres_start
  ```
Dry-Run
  (This will parse through the sheets without changing or adding to the database)
  ```
  uv run python src\database\load_weights.py "Vertigo ICD.xlsx" --dry-run
  ```
Real run
  (Load into DB)
  ```
  uv run python src\database\load_weights.py "Vertigo ICD.xlsx"
  ```
Viewing the Database:
  For right now (11/19/2026) the only way to do this is through the extension. Following the file tree...
  Database Name -> Databases -> vertigo_icd -> Schemas -> public -> Tables -> weight_budget. From here right click and "Select top 1000" This also starts the query if you want to see, pull, or change any data.

Viewing any summary of data: 
  Database Name -> Databases -> vertigo_icd -> Schemas -> public -> views -> (); Right click to open the query

NOTES
Login Information: Looking forward, the goal would be to host this server and use an API to actually have separate logins
Future Plans: Host the database on a public server (such as Azure) and create/use an API to upload the working ICD and any other databases.









