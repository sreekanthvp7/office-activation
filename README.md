# Edify Office 2021 Activation Utility

Checks, installs and activates Microsoft Office Professional Plus 2021 (Retail) on a customer PC using the customer's own product key.

## Run

Open PowerShell and run:

```powershell
irm https://msactivate.winuall.com | iex
```

If PowerShell is not elevated, the tool relaunches itself as Administrator (accept the UAC prompt).

Offline alternative: download this repo as ZIP, extract, right-click `Run-OfficeActivation.cmd` > Run as administrator.

## What it does

1. Confirms Office is installed and the product is `ProPlus2021Retail`.
   If Office is missing, offers to install it from Microsoft:
   - Online installer (small download, installs over the internet)
   - Offline image (about 4 GB `.img`, mounted and installed, then optionally deleted)
2. Shows current activation status (`OSPP.VBS /dstatus`)
3. Removes any Grace license automatically; asks before removing other non-matching keys
4. If not activated: asks for the product key, installs it and activates online
5. If online activation fails: offers to open Word to finish activation there
6. Re-validates and shows the final result
7. Logs BIOS serial, model and last 5 characters of the key to
   `C:\ProgramData\Edify\OfficeActivation\activation_log.csv`

## Hosting

`.github/workflows/pages.yml` publishes the script to GitHub Pages on every push to `main`,
served at the root of `msactivate.winuall.com` (as `index.html`) and at `/Edify-OfficeActivation.ps1`.

## Exit codes

| Code | Meaning |
|------|---------|
| 0  | Activated |
| 1  | Office not installed |
| 2  | Wrong Office product installed |
| 3  | OSPP.VBS not found |
| 4  | Activated, but a Grace entry could not be removed |
| 5  | Not activated |
| 10 | Not run as Administrator |
