# kyc-compliance-tracker

**KYC Compliance & Assignment Tracker**  
> **Author:** John Rañeses  
> **Platform:** Google Sheets / Google Apps Script
> _(Made using Gemini)_

[Sample](https://docs.google.com/spreadsheets/d/12HjgANYaklB2a91AI2GMXHMLcN7KKY7-LGXUONnQZHg/edit?usp=sharing "KYC Compliance Tracker")

## Overview
This Google Apps Script automates row-level KYC compliance highlighting, cross-sheet status syncing, and live pending-task counters across multiple tracking tabs.

### Key Capabilities
* **Automated Highlighting:** Evaluates missing or invalid KYC fields across `FZCO Client Data` and `LLC Client Data`.
* **Live Counters:** Outputs real-time pending task counts to the `Info` tab (`E1` for FZCO, `I1` for LLC).
* **Cross-Sheet Sync:** Links `LLC Client List` (TL checkbox in **Col I**) directly to `LLC Client Data` (Company flag in **Col G**).

---

## Row Evaluation Logic (Priority Order)
Rows are evaluated from top to bottom using the following strict hierarchy:

1. **Header Protection:** Rows `1–5` are frozen headers; all compliance checks begin at **Row 6**.
2. **Activity Trigger (`Col D`):** If `Col D` is empty (and `Col E` is unticked), all highlights on the row are cleared.
3. **Experimental Declaration Alert:** If enabled (and `Col E` is unticked), unexpected answers in `BD/BE/BF` (FZCO) or `BG/BH/BI` (LLC) highlight the entire row **RED**.
4. **Standard Flag Groups:** Checks `important` (**RED** if missing) and `semiImportant` (**ORANGE** if missing) columns, coloring the group's flag column by severity (`Red > Orange > Green`).
5. **External Cross-Sheet Checks (`LLC Client Data` ↔ `LLC Client List`):**
   * Matches entries by evaluated `#` (`Col A` in both sheets, including formulas like `='LLC Client Data'!A6`; `LLC Client List` starts at Row 2).
   * Any row in `LLC Client List` with `outlineUncheckedRed: true` and an unchecked TL checkbox (`Col I`) forces `Col G` (Company) **RED** on its matching `#` row in `LLC Client Data`.
   * Unchecked TL checkboxes (`Col I`) in `LLC Client List` receive a **RED** border; ticking them removes the border and automatically refreshes `Col G`.
6. **Conditional Paired Groups (LLC Passport `[M]` & Emirates ID `[O]`):**

| Passport (`Col M`) | Emirates ID (`Col O`) | Result (`M` / `O`) | Missing Cell Highlight |
| :--- | :--- | :--- | :--- |
| Complete | Complete | **GREEN** / **GREEN** | None |
| Complete | Missing | **GREEN** / **ORANGE** | Missing `O` cells turn **ORANGE** |
| Missing | Complete | **ORANGE** / **GREEN** | Missing `M` cells turn **ORANGE** |
| Missing | Missing | **RED** / **RED** | Missing cells in both turn **RED** |

   *(Note: `Col CZ` is semi-important on LLC and does not block `M` from turning Green.)*

7. **Green Row Override (`Col E`):** If the checkbox in `Col E` is ticked (`TRUE`), the row is excluded from the pending counter and turns **GREEN**, *except* for:
   * Columns `F:P` (which preserve their evaluated Red/Orange/Green signals)
   * Any monitored column currently flagged **RED** or **ORANGE** for missing data

---

## Triggers & Custom Menu

* **Custom Menu (`KYC Tools`):** Appears on spreadsheet open, providing manual full-sheet scan and counter refresh buttons.
* **`onEdit(e)`:** Built-in simple trigger that automatically updates edited rows, `LLC Client List` outlines, cross-sheet `Col G` sync, and assignment counters.
* **`onChange(e)`:** Pre-configured for an installable *"On change"* trigger (via **Apps Script Sidebar → Triggers**) to support external data pushes from Google Forms, APIs, or Zapier.

---

## AI Maintenance Prompt
If a future maintainer needs to debug or modify this script, copy the prompt below and paste it into an AI assistant (Gemini, ChatGPT, Claude) alongside the full `.gs` code:

```text
I just inherited this Google Apps Script that manages KYC compliance flagging and assignment counters across "FZCO Client Data", "LLC Client Data", "LLC Client List", and a summary tab ("Info").

Please review the script I am pasting below and:
1. Give me a plain-English walkthrough of how the CONFIG object, row priority rules, cross-sheet LLC Client List TL check, conditional paired flags (Passport vs. Emirates ID), and assignment counters work.
2. Point out which exact lines in CONFIG I should touch if I ever need to add/remove monitored columns, change flag colors, or toggle the experimental YES/YES/NO declaration check.
3. Wait for my instructions on what changes I want to make next, and always output the full, ready-to-paste script when making edits.
```
