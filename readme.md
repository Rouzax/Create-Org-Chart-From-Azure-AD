# Create Org Chart from Azure AD (PowerShell)

Generate a versioned Excel workbook that maps manager hierarchies from Azure AD into a master **All Team Members** sheet **and** one sheet per team. The workbook preserves your edits to **Expertise** and **Role**, applies wrap + vertical centering, and sets stable column widths so it’s readable out-of-the-box.

---

## ✨ Features

- **Azure AD → Excel**: Pulls managers and their full hierarchies (direct + indirect reports).
- **Master + team sheets**: Builds **All Team Members** and one worksheet per team.
- **Carries forward edits**: Preserves **Expertise** and **Role** values from previous workbook(s).
- **Team naming**: Optional **Team Names** sheet maps manager emails → friendly team names.
- **Email-based matching**: Matches rows by **Email Address** (falls back to UPN if Mail is empty). Mailto hyperlinks are cleaned automatically.
- **Versioned output**: Writes a new file each run (`<name> - vX.Y - yyyy.MM.dd.xlsx`).
- **Formatting defaults**: Global wrap + vertical centering; deterministic column widths.
- **Lock-resistant I/O**: Builds in a temp file and then replaces the destination with retry logic.

---

## 🧩 Requirements

* **Windows PowerShell** (Desktop/Full).

  > The script uses `Connect-AzureAD` from the **AzureAD** module; it isn’t available in PowerShell Core.
* **Modules**

  * [`AzureAD`](https://www.powershellgallery.com/packages/AzureAD)
  * [`ImportExcel`](https://www.powershellgallery.com/packages/ImportExcel)

Install (admin or current user):

```powershell
Install-Module AzureAD     -Scope CurrentUser
Install-Module ImportExcel -Scope CurrentUser
```

Sign in permission in Azure AD must allow reading users, their managers, and direct reports.

---

## 📦 Installation

1. Copy the script into this repository as `Create-Org-Chart-From-Azure-AD.ps1`.
2. Ensure modules above are installed.
3. Open **Windows PowerShell** (not Core) and run from this repo folder.

---

## ▶️ Usage

```powershell
.\Create-Org-Chart-From-Azure-AD.ps1 `
  -ExcelFilePath "D:\Administration\Product Managers.xlsx" `
  -Managers "alice@contoso.com","bob@contoso.com"
```

### Parameters

* `-ExcelFilePath` *(string, required)*
  Path to an existing workbook (to carry forward values & config) or a new path.
  Also used as the **base name** for the versioned output.

* `-Managers` *(string[], required)*
  One or more **emails or UPNs** of managers to use as **root** nodes.

---

## 📄 Output

A new Excel file is created next to your input, with automatic versioning:

```
<Team Org Chart> - v0.4 - 2025.09.30.xlsx
```

### Worksheet order

1. **README**
2. **All Team Members** (master list)
3. **Team sheets** (one per team)
4. **Team Names** (manager email → friendly team name)
5. **Product Abbreviations** (last)

> The script writes to a **temporary file** first and then replaces the destination to minimize OneDrive/Excel lock issues.

---

## 🧠 How it works

* **Hierarchy**
  For each root manager, the script queries Azure AD for their manager, direct reports, and recursively all sub-reports.

* **Team name resolution**

  * If **Team Names** maps the manager’s email, that friendly name is used for the team & sheet name.
  * Else, if the AAD user object has `Team`, it’s used.
  * Else, we use the manager’s `DisplayName`.

* **Carry-over values**
  The script collects previous **Expertise** and **Role** from existing team sheets and merges them into the new export **by Email Address** (fallback to UPN).

  > This ensures your manual curation of Expertise/Roles is **never overwritten**.

* **Sheet names**
  Team sheet names are sanitized (Excel-safe, max 31 chars) and made unique (`" (2)"`, `" (3)"`, …) if necessary.

---

## 🧷 Formatting

* **Wrap + vertical center** on all used cells.
* **Auto-grow row height** on open (forces full recalculation and clears custom row heights).
* **Column widths** (applied wherever headers exist):

| Header               | Width |
| -------------------- | ----: |
| Section              |    20 |
| Details              |    50 |
| Display Name         |    25 |
| Email Address        |    33 |
| Expertise            |    40 |
| Role                 |    30 |
| Team                 |    25 |
| Manager Display Name |    25 |
| Manager Email        |    33 |
| Manager Country      |    20 |

---

## 🔐 Permissions & Security

* You will be prompted to **Connect-AzureAD**. Use an account with permission to read users, managers, and direct reports.
* The workbook may contain internal names/emails. Handle and store it according to your org’s data policies.

---

## 🧯 Troubleshooting

* **“Run this script in Windows PowerShell”**
  You’re in PowerShell Core. Launch *Windows PowerShell* (5.1).

* **“AzureAD module not found”**
  `Install-Module AzureAD -Scope CurrentUser`, then restart your session.

* **Save/lock errors (OneDrive/Excel open)**
  The script already retries transient I/O and writes via a temp file. If you still see errors:

  * Close the workbook in Excel.
  * Pause OneDrive sync briefly or try again a moment later.

* **Rows don’t expand for wrapped text**
  The script sets `Workbook.FullCalcOnLoad = $true` and clears `CustomHeight`. If a view still looks off, press **Ctrl+A → Home → Format → AutoFit Row Height** in Excel.

* **Team sheet names look odd**
  Excel limits names to 31 characters and disallows some characters; the script sanitizes and deduplicates automatically.

---

## 🧪 Example

```powershell
# One root manager
.\Create-Org-Chart-From-Azure-AD.ps1 `
  -ExcelFilePath "C:\Charts\Product Managers.xlsx" `
  -Managers "pm-lead@contoso.com"

# Multiple roots (two independent orgs in the same workbook)
.\Create-Org-Chart-From-Azure-AD.ps1 `
  -ExcelFilePath "C:\Charts\Product Managers.xlsx" `
  -Managers "pm-lead@contoso.com","design-head@contoso.com"
```

---

## 📚 Sheet details

### README

Quick guide: what to edit, what not to edit, where values are carried over, and the final sheet order.

### All Team Members (master)

All rows (manager + reports). **Do not edit** here; instead, use team sheets for **Products** and **Role**.

### Team sheets

Per team lists. **Edit here**:

* **Expertise** — e.g., skills, products, scopes
* **Role** — e.g., PM, TPM, Lead PM

### Team Names

Optional mapping to set friendly names for teams and team sheet names.
Columns: **Manager Email**, **Team Name**.

### Product Abbreviations

Free-form helper for your own abbreviation references (2 columns: **Abbreviation**, **Full Name**).

---

## 🙋 FAQ

**Q: Will my edits be overwritten?**
A: Edits to **Products** and **Role** on team sheets are preserved and merged into each new run.

**Q: Can I use UPNs instead of emails?**
A: Yes. The script keys by Mail, falling back to UPN when Mail is empty.

**Q: Can I run this on macOS/Linux?**
A: Not this version. It relies on Windows PowerShell and the **AzureAD** module.

**Q: Where do I change column widths?**
A: Inside `Optimize-ExcelLayout` in the `$HeaderWidth` map.

**Q: The sheet order is wrong after a rerun.**
A: The script reconstructs sheets in this order: **README → All Team Members → Team sheets → Team Names → Product Abbreviations**. If you manually move sheets, they may be repositioned on the next run.
