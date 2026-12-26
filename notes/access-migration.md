# Retail sales database: Access → Azure SQL (side job)

A separate job from the Promo Sell-Through tool: where the retail sales data lives after 2026. Jennifer first raised it on the first call ([v1 1:28], `sell-through-overview.md` › 8, `timeline/v1-c_0110-end.md` › Size and limits). Patrick and Claude explored the options in chat from 2026-11-16, and Patrick discussed Azure SQL with Jennifer on 2026-12-04 (`timeline/v4_2026-12-04.md` › 16:20–24:10). Questions: Q84–Q87 and Q89–Q91 (section I of `open-questions.md`), plus Q4 and Q65.

## What Jennifer said (2026-12-04)

- She is for it if it's free and everyone who uses the data now can still get at it through Access (Q84).
- She wants **one** database for all retailers, with one item list, instead of today's separate files, and would add Coast Guard (CGX) and Veterans Canteen Service (VCS, monthly data) to it (Q90). So Option B becomes "one consolidated database", not just "the same files' tables moved to the cloud".
- Timing: the retail year starts in February, but each database runs January to January and she is about to start the 2027 one (Q87).
- Her worry is upkeep: she doesn't know SQL. When a retailer adds a field she adds a column in Access today, and wants to know how that would work (Q89). She expects Claude to write the procedure.
- She plans more AAFES fields for 2027 and will send sample raw load files once she has decided which (Q90).

## Today

- Two Access files per year, one per retailer group, with no relationships between them: `2026 Retail Sales\z_Databases\2026_MPM Sales_Beauty_Fragrance.accdb` (AAFES + Navy, 889 MB for ~43 weeks) and `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` (83 MB). Where they live: `corporate-files.md`.
- Access caps a file at 2 GB, and Jennifer gets nervous past 1.5 GB. So each database holds one year (January to January, 56 weeks), and old years are archived. A multi-year view means opening several files.
- The files sit on SharePoint and are too big to open there. Users download a copy and run it locally. To update, Jennifer downloads to her OneDrive, makes the changes and uploads the whole file back (slow at this size). Two people update: one loads the weekly data; Jennifer adds new items and keeps item lists and brand names consistent across the databases (Q65, Q91).
- Weekly loads go through Excel load templates (`{AAFES,NAVY} Load Template*.xlsx`). How MCX is loaded is still open (Q65).
- Each file keeps its own item list, so there is no single item master (the sell-through tool works around this with `data/master/promo_items.xlsx`; see E5, Q24).
- Sharing with Power BI: from a file on SharePoint/OneDrive, Power BI needs an always-on gateway PC to refresh from Access.

## Options

Patrick narrowed the choice (2026-11-17) to two options:

- **Leave Access as it is.** No cost and no change for Jennifer. Keeps every limit above.
- **Option B: tables in Azure SQL Database, Access stays the front end.** The tables move to Azure SQL, and Jennifer's queries, forms and load steps stay in Access over linked tables. This is Microsoft's documented upsizing path, and SQL Server Migration Assistant (SSMA) for Access does the move.

Dropped: rebuilding in Access, SQL Server Express on a PC, a file-based store, Microsoft Fabric, Dataverse, Postgres/MySQL, and SQL Managed Instance or a VM.

## Option B in more detail

- **Size:** AAFES + Navy is ~889 MB for ~43 weeks and MCX is 83 MB, so even several years together stay in single-digit GB. The Azure SQL Database free offer allows 32 GB per database plus a monthly compute allowance, and small paid tiers cost tens of dollars a month. Check current pricing before quoting a figure.
- **What it fixes:** the 2 GB limit (several years can sit in one database), the slow whole-file uploads, and the Power BI gateway (Power BI connects to Azure SQL directly). A single item master can be enforced with relationships across retailers.
- **What it costs:** heavy Access queries that scan whole tables get slow over linked tables. Rewrite those as views on the server or as pass-through queries. Someone at MPM has to own the Azure subscription and its bill (Q85), and staff sign in with their Microsoft 365 accounts.
- **Power BI licences:** Patrick says MPM's Microsoft 365 plan doesn't include Power BI, so anyone who views shared reports needs Pro (~$14 per user per month). There is no sign that Acosta gives its RBMs Pro. Licences for outside viewers were the blocker Jennifer named on the first call (Q86).
- **Timing:** Jennifer sets up the 2027 database in January. That is the natural moment to move, and the multi-year table design should be settled before it (Q87).
- **Free offer, checked 2026-12-15** ([Microsoft Learn: free offer](https://learn.microsoft.com/en-us/azure/azure-sql/database/free-offer)): per database, each month, 100,000 vCore seconds, 32 GB of data and 32 GB of backup storage. Up to 10 such databases per subscription, with no time limit. At the monthly limit you choose either auto-pause until the 1st or pay for the overage. A database converted to a paid tier can't go back. Auto-pause would lock everyone out mid-month, so set it to bill overage with a budget alert.
- **Things to plan for:**
  - Linked tables need a primary key to be editable from Access. SSMA adds one or flags the table.
  - Access-only column types (Attachment, multi-valued, Hyperlink, Yes/No null handling) and Access functions in queries don't carry over as they are. SSMA moves tables and simple select queries; parameter, action and crosstab queries stay in Access and may need rewriting.
  - Each PC needs the Microsoft ODBC Driver for SQL Server (version 18), the free connector Access uses to reach the database. On 64-bit Windows the x64 installer includes the 32-bit driver that 32-bit Access uses.
  - Sign-in: use Entra ID (Microsoft 365) accounts rather than a shared SQL password.
  - Network: the Azure SQL server firewall is separate from sign-in and blocks every IP address until a rule allows it. Choose between listing known IPs (an office; home IPs change), allowing all IPs and relying on Entra ID sign-in with MFA, or a VPN / private endpoint (more cost and setup). Some networks (hotels, possibly on-base) block outbound port 1433.
  - Keep the `.accdb` files read-only for a few weeks after the move, as a fallback and to compare totals.
- **For the sell-through tool:** `src/sellthrough/sources/mcx.py` reads MCX sales from a copy of the `.accdb` through 32-bit DAO. With Azure SQL it would query the database directly. That would be a code change for later, nothing now.

## Reading

- Product overview: [What is Azure SQL Database?](https://learn.microsoft.com/en-us/azure/azure-sql/database/sql-database-paas-overview)
- Free offer: [Deploy Azure SQL Database for free](https://learn.microsoft.com/en-us/azure/azure-sql/database/free-offer) and its [FAQ](https://learn.microsoft.com/en-us/azure/azure-sql/database/free-offer-faq)
- Migration guide: [Access to Azure SQL Database](https://learn.microsoft.com/en-us/azure/azure-sql/migration-guides/database/access-to-sql-database-guide)
- The tool: [SQL Server Migration Assistant for Access](https://learn.microsoft.com/en-us/sql/ssma/access/sql-server-migration-assistant-for-access-accesstosql) and [Migrating Access databases with SSMA](https://learn.microsoft.com/en-us/sql/ssma/access/migrating-access-databases-to-sql-server-azure-sql-db-accesstosql)
- Access side: [Migrate an Access database to SQL Server](https://support.microsoft.com/en-gb/access/migrate-an-access-database-to-sql-server) (Office support)
- No guide treats "the `.accdb` is on SharePoint" as its own case: download a copy, migrate from that, then link the users' front ends to Azure SQL.

## Before deciding

1. Whether the retail data contracts allow cloud storage (Q4).
2. How the weekly loads work, MCX especially (Q65). The loads have no date check today: Parlux's MCX sales have been the same June week since July (Q88). A consolidated database should reject a file whose date range isn't the week being loaded.
3. The structure of the AAFES + Navy database: not copied or dumped yet (only the MCX DB is, in `data/snapshot-1031/_structure/`). Patrick decides whether to copy it. Also which is the third database she mentioned (Q91).
4. Her sample load files and the 2027 field list (Q90), so the consolidated tables are designed once.
5. An upkeep plan she can follow without SQL (Q89).
6. Who owns the Azure subscription, and the Power BI licence plan (Q85, Q86).

### Patrick's comments:

What doesn't move cleanly:
  - The migration tool moves tables and simple queries. Parameter, update and crosstab queries stay in Access and may need rewriting.
  - Some Access field types (attachments, multi-value fields) and Access functions used in queries don't carry over as they are.
  - Each table needs a primary key, or it can't be edited from Access.

How many people will need access to it? And who?
- They need the OBDC driver
- Have to decide which addresses to let in. a list of known addresses? (but home addresses changes now and then). Or all addresses, signed in with 2FA.
- Some networks block port 1433...

What queries are used:
- Some queries Access can't hand to the server. This happens when a query uses Access-only functions (`Nz`, `IIf`, `Format`, `VBA` functions) or joins a linked table to a local one. Access then downloads the whole table over the internet and works it out on the PC. The AAFES sales table is hundreds of MB, so a query like that can take minutes.
  - The fix for those few slow queries is to rewrite them in the server's own SQL dialect (T-SQL) 

