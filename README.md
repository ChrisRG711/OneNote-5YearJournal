# OneNote-5YearJournal
Create a 5 Year Journal in OneNote
# Five-Year Journal for OneNote (PowerShell + Microsoft Graph)

Create a OneNote notebook with 12 month sections and a dated page for **every day** over a five-year span. Pages can be generated in two flavors:

* **clean** – simple quote + five-year lines
* **christian** – same quote + devotional prompts (gratitude, prayer)

The script talks to OneNote via **Microsoft Graph**.

---

## Quick start

```powershell
# 1) Install Microsoft Graph PowerShell (once)
Install-Module Microsoft.Graph -Scope CurrentUser

# 2) Sign in with the right scopes (delegated)
Connect-MgGraph -Scopes "Notes.ReadWrite.All"

# 3) Run the script
.\Create-FiveYearJournal.ps1 `
  -NotebookName "Five-Year Journal (2025–2029)" `
  -Variant clean,christian `
  -StartYear 2025 `
  -Years 5
```

> You **must** be signed in (`Connect-MgGraph`) before running the script, otherwise Graph calls will fail.

---

## What it creates

* A OneNote **Notebook** named like `Five-Year Journal (2025–2029)`
* **12 Sections** (January … December)
* **365/366 Pages per section** (one per day), each titled e.g. `January 1`
* Each page includes:

  * A verse (for January) or a placeholder (other months)
  * For each year (e.g., 2025–2029): a header line and writing space
    • **clean**: simple lines
    • **christian**: adds “Gratitude” and “Prayer/Surrender” prompts

---

## Parameters

| Name           | Type                             |                           Default | Description                                            |
| -------------- | -------------------------------- | --------------------------------: | ------------------------------------------------------ |
| `NotebookName` | `string`                         | `"Five-Year Journal (2025–2029)"` | Name of the new OneNote notebook                       |
| `Variant`      | `string[]` (`clean`,`christian`) |          `@("clean","christian")` | Which page styles to create. You can pass one or both. |
| `StartYear`    | `int`                            |                            `2025` | First year to show on each page                        |
| `Years`        | `int`                            |                               `5` | Number of years (lines/blocks) per page                |

**Examples**

```powershell
# Only clean pages
.\Create-FiveYearJournal.ps1 -Variant clean

# Only christian pages, custom notebook and date range
.\Create-FiveYearJournal.ps1 -NotebookName "My Devotional 2026–2030" -Variant christian -StartYear 2026 -Years 5
```

---

## Requirements & permissions

* PowerShell 7+ recommended (Windows PowerShell works too).
* Microsoft Graph PowerShell module:

  * `Install-Module Microsoft.Graph`
* Graph delegated permission scope:

  * `Notes.ReadWrite.All` (prompted at `Connect-MgGraph`)
* You need a OneNote account (Microsoft 365/consumer) with permission to create notebooks.

> If your tenant admin enforces consent, they may need to approve the `Notes.ReadWrite.All` scope.

---

## How it works (under the hood)

* Uses `Invoke-MgGraphRequest` to call:

  * `POST /me/onenote/notebooks` (create notebook)
  * `POST /me/onenote/notebooks/{id}/sections` (create sections)
  * `POST /me/onenote/sections/{id}/pages` (create pages via `multipart/form-data` with HTML)
* HTML for each page is generated in PowerShell, then posted as the page content.
* A small delay (`Start-Sleep -Milliseconds 150`) is used to avoid throttling when creating lots of pages.

---

## Troubleshooting

* **“You must call the Connect-MgGraph cmdlet before calling any other cmdlets.”**
  Run `Connect-MgGraph -Scopes "Notes.ReadWrite.All"` first.

* **Graph throttling / intermittent failures while creating pages**
  Re-run the script; the built-in `Start-Sleep` helps. You can increase the delay (e.g., 250–300 ms) if needed.

* **Parser errors (Unexpected token / hash literal incomplete)**
  If you modify the verse text, prefer **single-quoted here-strings**:

  ```powershell
  @{ t = @'
  Your verse “with quotes” and apostrophes ’ are fine here.
  '@; r = 'Reference' }
  ```

  Here-strings avoid issues with curly quotes/apostrophes copied from the web.

* **Pages/sections created but content looks odd**
  OneNote clients sometimes need a manual **Sync**. Also check in OneNote Online to confirm content rendered.

---

## Customize

* **Add more verses**: Copy the January pattern (`$JanuaryVerses`) and/or add month arrays. The script currently provides January verses and uses placeholders for other months.
* **Change prompts/style**: Edit `MakeHtml-Clean` and `MakeHtml-Christian` to tweak layout, labels, or add more sections.
* **Change year span**: Adjust `-StartYear` and `-Years`.

---

## Safety notes

* The script **creates** new content; it won’t delete existing notebooks/sections/pages.
* Running the script multiple times will create multiple notebooks with the provided name (Graph allows duplicates). Choose a unique name if you want to avoid confusion.
