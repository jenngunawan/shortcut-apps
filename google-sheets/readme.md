# Shared Tabs to Child Files (2-way Sync)

## Disclaimer:

* Not affiliated with Google. All errors are my own.
* Written for personal use, but please feel free to use it at your own risk.

---

## What this Script Does:

* Shares **specific tabs** from a **master** Google Sheet into **one child file per group** (eg., “Partial Sheet 1”).
* Keeps data **in sync both ways**:
  **Master-Child** and **Child A-Master-Child B** (for overlapping tabs).
* Preserves and rewrites **internal links** (HYPERLINK + rich-text links) so they point to the right tab in each child.
  If a linked tab isn’t shared to a child, the link becomes `#N/A` (formula) or plain text with “(tab not shared)”.
* Avoids trigger overload by resetting triggers on each `setup()` run.
* This approach **does not** hide master tabs; it creates **separate child files** that only include allowed tabs.
* People with child links **cannot** see other master tabs unless you explicitly share them.


## Quick Start (~2 minutes):

1. **Bind the script to your master Sheet**
   Extensions → Apps Script → paste the full code (you already have it).
2. **Configure** `ACCESS_GROUPS` on top:
   * `title`: child file name (optional)
   * `sheets`: master tab names to include
   * `emails`: who gets access
   * `role`: `"editor"` or `"viewer"`
   * `childTabNames`: optional per-tab rename in the child
3. **Save and Run** `setup()` from the Apps Script editor and approve permissions.
4. Open the created child files (Drive root by default) and verify tabs/ data.

---

## How it Works on Sheets:

* **Edit anywhere** (master or a child): changes sync across all files that includes the specific tab.
  
* **Internal tab links**:
  * Works in master and any child sheet that has the target tab.
  * Shows a user-friendly “not shared” behavior in any children sheets that are missing the target tab.

* **Add / remove people or tabs later**:
  * Update `ACCESS_GROUPS` and re-run the script; it reconciles children, contents, sharing, and triggers.


## What Syncs vs. Not:

**Syncs**

* Values, formulas, rich-text (without breaking links)
* Internal tab links (HYPERLINK + rich-text links)

**Not (by default)**

* Column widths / row heights
* Filter views, slicers, protected ranges
* Any changes in formatting after the initial share (eg., background fill, number formats, alignment, wrap, most cell-level styles, etc.)
  * Update formatting on children sheets by re-running the App Script from the master sheet.

---

## Modifications to the Script:

* **Rename tabs in a child**:
  Use `childTabNames`, eg., `childTabNames: {readme: "README", Sheet1: "Sheet One" }`
* **Rename a child file**:
  Set `title` in its group; re-run `setup()`.
* **Check status**:
  Run `listStatus()` to print the current master ID, maps, and installed triggers.
* **Rebuild a child from scratch**:
  Remove it from Drive (or change its `title`), then run `setup()`.


## Permissions and Triggers it Installs:

Running `setup()` for the first time requires the following:
* Drive (create/open child files)
* Spreadsheets (read/write)
* Script properties
* Triggers.

Installed per run:
* Master: `onMasterEdit`, `onMasterChange`
* Each child: `onChildEdit`, `onChildChange`
The script **deletes old triggers** and reinstalls fresh ones to avoid “too many triggers” errors.
