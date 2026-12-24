# External Table Creator

A Windows GUI (PowerShell) that creates Azure SQL Database elastic query external tables in one database from the columns of tables or views in another. It is for database developers who would otherwise write many `CREATE EXTERNAL TABLE` statements by hand.

Microsoft lists elastic query as a preview feature. Check its current status before you depend on it.

![A dry run for four sample tables, with the SQL in the log](docs/screenshots/window.png)

*Sample data.*

## Requirements

- Windows with Windows PowerShell 5.1.
- For Entra ID sign-in: the `Az.Accounts` and `Az.Sql` modules. SQL login works without them.
- A server firewall rule that allows your computer's IP address.
- An external data source of type `RDBMS` in the destination database (see below).

## Permissions

- Destination database: create external tables (`CREATE TABLE`, `ALTER` on the schema, `ALTER ANY EXTERNAL DATA SOURCE`), and `CREATE SCHEMA` if you want the tool to create the schema.
- Source database: see the metadata of the objects you pick. For wrapper views, also `CREATE VIEW` and `ALTER` on the source schema.
- The login stored in the data source's credential needs `SELECT` on the source tables and wrapper views.
- Listing databases uses Azure permissions, or access to `master` if that fails. You can also type database names.

## Create the external data source (once per destination)

Run this in the **destination** database, with your own names and a strong password:

```sql
CREATE MASTER KEY ENCRYPTION BY PASSWORD = '<a strong password>';

CREATE DATABASE SCOPED CREDENTIAL ElasticCred
WITH IDENTITY = '<sql user in the source database>', SECRET = '<its password>';

CREATE EXTERNAL DATA SOURCE SourceDb
WITH (TYPE = RDBMS,
      LOCATION = 'myserver.database.windows.net',
      DATABASE_NAME = '<source database>',
      CREDENTIAL = ElasticCred);
```

Skip the first statement if the database already has a master key.

## Install

1. Press the Windows key, type `PowerShell`, and click **Windows PowerShell**.
2. For Entra ID sign-in, paste this and press Enter. Type `Y` and press Enter if asked.

```powershell
Install-Module Az.Accounts, Az.Sql -Scope CurrentUser
```

3. On this repository's page, click **Code**, then **Download ZIP**.
4. Right-click the ZIP, click **Properties**, tick **Unblock** if shown, and click **OK**.
5. Right-click the ZIP and click **Extract All**.

## Usage

1. Open the extracted folder, click the File Explorer address bar, type `powershell` and press Enter.
2. Run:

```powershell
powershell -ExecutionPolicy Bypass -File .\ExternalTableCreator.ps1
```

**1. Connect**

3. For Entra ID: leave **Auth** as is, click **Sign in**, and finish signing in. **Switch account** forces a new sign-in.
4. Pick a **Subscription**, then pick a **Server** from the list or type its name.
5. For SQL login instead: set **Auth** to **SQL login**, type the server, **SQL user** and **Password**.
6. Click **Load databases**.

**2. Destination**

7. Pick the **Database** where the external tables go (or type it and press Tab).
8. Pick a **Schema**, or type a new name. Keep **Create destination schema if missing** ticked for a new one.
9. Pick the **Data source**.

**3. Source**

10. Pick the source **Database** (it is filled in when it matches the data source) and **Schema**.
11. Tick **Include views** if you want views. Use **Filter** to narrow the list (`*` and `?` work).
12. Tick the objects, or click **Check all shown**. **Uncheck all** clears them.

**4. Options and run**

13. Choose **drop and recreate** or **skip it** for external tables that already exist.
14. Optionally type a **Name prefix** or **Name suffix**.
15. Tick **Dry run**, click **Execute**, and read the SQL in the log. Nothing is changed.
16. Untick **Dry run**, click **Execute**, check the server and names in the confirmation box, and click **Yes**.
17. Read the summary at the bottom of the log. **Cancel** stops after the current object.

## Parameters and options

| Name | Default | Meaning |
|---|---|---|
| `-TenantId` | empty (your default tenant) | Microsoft Entra tenant ID or domain to sign in to. |
| If the external table exists | drop and recreate | Or skip it. |
| Name prefix / suffix | empty | Added to each destination table name. |
| Dry run | off | Log the SQL only. |
| Auto-create wrapper views | on | For `xml`, `json`, `text`, `ntext`, `geography`, `geometry` and `hierarchyid` columns. |
| Create destination schema if missing | on | Runs `CREATE SCHEMA`. |

## Safety notes

- **Drop and recreate drops the external table.** External tables hold no data, so no rows are lost, but queries that use the table fail until it exists again.
- The new definition is built first. If `CREATE` fails after the drop, the tool re-creates the old one and re-applies its permissions. If that also fails, it prints the SQL in the log. Copy it at once: the log is cleared by the next run.
- The drop and create are not one transaction. If the program or computer stops between them, the table is gone and must be created again.
- Wrapper views are created or altered in the **source** database. The tool only alters a view it created earlier. It never removes them.
- A destination object that is not an external table is left alone.
- The tool writes no files. The log exists only in the window. The Az modules may save your sign-in context according to their own settings; `Disconnect-AzAccount` removes it.
- The SQL password is kept in the window while it is open and is not logged.

## Known limitations

- Only `RDBMS` data sources; no sharded or file-based sources.
- New external tables use the destination database's default collation for text columns.
- `image` columns have no automatic conversion. Other types that elastic query rejects and are not listed above make that table fail.
- Restoring covers columns, data source, remote schema and object names, and permissions. It does not restore ownership or extended properties.
- With **Include views** ticked, wrapper views created earlier appear in the list like any other view.
- Changing the source schema clears your ticks.
- The window can pause during long queries, and it needs a screen at least about 1125 by 800 pixels.

## Troubleshooting

- **No RDBMS external data sources**: create one (see above).
- **CREATE works but queries fail**: check the credential's user and its `SELECT` permission in the source, and that the server allows Azure services to connect.
- **"already exists ... (not an external table)"**: use a prefix, suffix or another schema.
- **Sign-in finishes but the window cannot see it**: run `Enable-AzContextAutosave -Scope CurrentUser`, then start the tool again.
- **Az modules not available**: run the install command in Windows PowerShell 5.1.

## Tests

- `pwsh -NoProfile -File ./tests/Test-ExternalTableCreator.ps1` runs offline tests with a made-up database.

External tables of type `RDBMS` exist only in Azure SQL, so the tool has not been tested against a real database. Try it on a test database first.

## License

MIT. See `LICENSE`.
