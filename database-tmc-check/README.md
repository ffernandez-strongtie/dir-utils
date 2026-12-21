# CSDirector TMC check (DIR-7201)

`csdirector-database-tmc-check.ps1` tells you which projects conform: for every truss, the project files must agree with the database, both now and at the backup. The TMC comes from the `TrussMatchCode` field of `Trusses/generated/<name>.json` (the same field the project insights report compares), and the checksum from the MD5 of `Trusses/<name>.tdlTruss`.

It only reads. It does not change either database or any project file.

## Run

1. In File Explorer, open the folder that holds the script, click the address bar, type `powershell` and press Enter.
2. Run:

```powershell
.\csdirector-database-tmc-check.ps1
```

If PowerShell says running scripts is disabled, paste this into the same window, press Enter, and run the command again:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

3. Answer the prompts. Press Enter to accept a default in brackets:
   - Projects folder `[C:\SST\Server\Projects]`
   - SQL server / instance `[.\SST]`
   - Current database name `[CSDatabaseServer]`
   - Backup database name (required), for example `CSDatabaseServer1025`. It can be the same as the current database; both sides then show the same database.
   - Project numbers, comma separated `[all]`
   - Output folder base
4. Open `index.html` in the new `output-tmc-check-<timestamp>` folder.

Any prompt can be skipped by passing its value:

```powershell
.\csdirector-database-tmc-check.ps1 -BackupDatabase CSDatabaseServer1025 -ProjectId S-1054,S-1193
```

## The summary (index.html)

One row per project: **State**, **What's off**, **Trusses** and **Hidden now**. Projects that don't conform are listed first. Click a card to show one state, or tick "Only projects that don't conform".

| State | Meaning |
|---|---|
| Inconsistent now | At least one truss in the current archive disagrees with the current database: TMC, file checksum, or a truss missing on one side. |
| Inconsistent at backup | At least one truss in the archive from the backup check-in had a different TMC than the backup database (the A65 pattern). |
| Not comparable | The check could not be made. What's off says why: no archive matches a check-in, the project is missing from a database, or the TMC could not be read from the files. |
| Conform | Every truss in the archives agrees with its database (TMC and checksum), now and at the backup. |

**Hidden now** counts trusses whose engineering Director hides today (sent TMC differs from DB TMC). It does not affect the state.

## Project pages (`projects\<project>.html`)

One row per truss, with the backup and current values side by side:

| Column | Meaning |
|---|---|
| File TMC | `TrussMatchCode` from `Trusses/generated/<name>.json`. Green when it equals the DB TMC on the same side, red when it differs. |
| DB TMC | `ComponentTruss.TrussMatchCode`. Blue on the current side when it changed since the backup. |
| Sent TMC | `Component.SentToEngineeringTrussMatchCode`, recorded when the truss was sent and sealed. Green when it equals the DB TMC (engineering shown), amber when it differs (engineering hidden). |
| Engineering | Transaction ID, sequence number and sent date. |
| File checksum | MD5 of the `.tdlTruss` against `ComponentHeader.TrussFileCheckSum`, the check that starts Refresh Trusses. |

Then the DB TMC change since the backup, the latest `EngRestoreLog_*` row for the truss, and notes. The filter list offers: problems only, engineering hidden now, TMC changed since backup, and restored by script. Tick **Full TMC** to see whole codes.

`all-trusses.csv` has every truss and value, for Excel or for comparing two runs.

## Which archives

- **Backup:** the `.csdproj` whose timestamp equals the backup database's `Project.FilesCheckInId`.
- **Current:** the one whose timestamp equals the current database's `FilesCheckInId`.

Without an exact match the project is **Not comparable**. On the project page the latest archive is still shown for the current side, so you can look.

## Good to know

- **Where the file TMC comes from.** Only the top-level `TrussMatchCode` field of the generated JSON. A truss counts as in the archive when its `.tdlTruss` is there; a truss whose JSON is missing or has no `TrussMatchCode` makes the project Not comparable, and the report counts them.
- **Old trusses.** Trusses with an analysis version below 2024.7.2.7 are not expected to have a `.tdlTruss` and are not flagged as missing (`-LegacyCutoffVersion` changes this).
- **SQL login:** set `$env:CSD_SQL_PASSWORD` and pass `-SqlUser <login>`.
- **Limit a run:** `-Limit 20` checks the first 20 projects.
- Run it before the baseline submit and again after each step; `all-trusses.csv` then shows what each step changed.
