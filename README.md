# HOA Management Schema (Google Sheets + Apps Script)

A no-script-formula-driven HOA and multi-domain workspace schema that uses Google Contacts exports as a staging layer (`Stage_Google_Contacts`), normalizes records via `LET`/`BYROW`/`MATCH` preview tabs (`Import_*_Ready`), and persists data into relational tables using natural keys.

## Repository Structure

* `apps-script/Code.gs` — `SchemaBuilder`, menu actions, validations, dynamic `MATCH` import formulas, and `auditUnmappedLabels()`
* `apps-script/appsscript.json` — Apps Script project manifest
* `docs/schema-notes.md` — Natural-key conventions, governance vs. label boundaries, and migration notes
* `releases/CHANGELOG.md` — Milestone tags and companion Google Drive template snapshots

## Core Architecture

* **Staging & Preview Layer:** `Stage_Google_Contacts` feeds `Import_Contacts_Ready`, `Import_Emails_Ready`, `Import_Phones_Ready`, `Import_Addresses_Ready`, and `Import_Labels_Ready`.
* **Dynamic Column Bindings:** Formula generation resolves CSV columns by header name via `MATCH` with `GOOGLE_CONTACTS_HEADERS` fallbacks.
* **Optional Address Labels:** `Import_Addresses_Ready` preserves blank `Address_Type` values and filters on address content rather than requiring a label.
* **Label vs. Governance Boundary:** Contact tags map through `Ref_Labels` and `Ref_Label_Aliases`; officer/governance roles (such as `President`) belong in `Property_Roles` and `Ref_Governance_Roles`.

## Milestone Workflow

1. Export Google Contacts to `Stage_Google_Contacts` (keep real resident PII out of Git).
2. Run **HOA Schema > Refresh Import Formulas** (or **Build / Sync Schema** for a full sync).
3. Run **HOA Schema > Audit Unmapped Labels** to review unmapped tags and governance-role candidates.
4. Review and **Copy -> Paste values only** into the core `Contact_*` and `Property_Roles` tables.
5. Tag code milestones in Git (`v1.0.0`, etc.) and pair them with a dated Google Drive spreadsheet copy for release snapshots.
