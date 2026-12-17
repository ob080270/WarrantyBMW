# WarrantyBMW

**In-house warranty and technical-campaign system for the official BMW and Rolls-Royce importer in Ukraine (AWT Bavaria Ltd., Kyiv), 2004–2017.**

Designed, built and maintained by Oleh Bondarenko, the importer's warranty engineer, alongside his daily warranty work. Built with MS Access and VBA, integrated with MS Excel, Word and Outlook.

| | |
|---|---|
| Dealers served | up to 21 dealer workshops |
| Warranty claims | on average 330–550 per month, peaks up to 727 |
| Warranty reimbursements | approx. €1–2.3 million per year |
| In production | 2004–2017, extended continuously |

---

## What the system did

The system covered the full warranty data flow **dealer → importer → BMW AG → manufacturer response → dealer settlement**:

1. **Claim import.** Dealers submitted claims as Excel forms. One click imported them into the importer's database, with field validation and a first plausibility check. The import itself takes seconds. Only a visual check and specialist comments remain manual. Typing and format errors from manual entry are gone.
2. **Weekly submission to BMW.** The system generates the encrypted weekly batch file in BMW's required layout (`GLGLGL20`) for upload to BMW's warranty system. This replaced manual re-entry of every claim on the manufacturer's website.
3. **Manufacturer response.** It imports BMW's response file (.csv) with approved, returned and suspended claims, line by line for labour and parts, and matches the results to each dealer automatically. Rejected positions can be copied into a new claim for resubmission in one click.
4. **Reconciliation.** It detects and resolves discrepancies in labour values (AW) and parts quantities, and imports BMW credit notes.
5. **Dealer settlement.** It produces print-ready, multi-page reimbursement invoices and dealer statistics. Outlook e-mails to each dealer are generated with recipient, subject, text and attachments filled in, so only "Send" is left.
6. **BMW Service Inclusive (BSI).** It produces compensation reports, recalculating parts and material prices at the current EUR exchange rate.
7. **Data quality.** It validates and corrects VINs, checks mandatory fields, ensures order numbers are unique, warns on implausible repair dates and logs which user changed what and when.
8. **Integrations.** It reads data from the workshop DMS "AutoPlus", performs file-based import of ICS data and CSV import from dealer systems.

### Technical Campaigns module (from 2008)

- Registers a new campaign with its description, affected models and vehicles, including vehicles in the importer's stock.
- Calculates the parts required per vehicle and in total, generates parts orders (Word + Outlook) and tracks deliveries.
- Generates customer notification letters via Word mail merge with personalised salutations, and stores scans of postal delivery receipts in the database, giving the importer legal evidence.
- Sends a weekly completion report per dealer.

---

## Screenshots

The user interface is in Russian, as it was built for internal use. The screenshots carry English annotations.

**Warranty claim form (lead specialist workstation)**
![Warranty claim main form](WarrantyWorkPlace1%20/Forms/0_MainForm.jpg)

**Technical Campaigns – main form**
![Technical Campaigns main form](TechnicalCampaigns/Forms/1_TechnicalCampaignsMainForm.jpg)

More screenshots: [`WarrantyWorkPlace1 /Forms`](WarrantyWorkPlace1%20/Forms) · [`TechnicalCampaigns/Forms`](TechnicalCampaigns/Forms)

---

## Architecture

- **Multi-user MS Access solution** with separate workstations:
  - warranty specialist – dealer claims (Ukraine)
  - warranty specialist – dealer claims (Kyiv)
  - lead warranty engineer / database administrator
- **Shared VBA library** `libOB.mda` (progress meter and common routines), used across all workstations. It is not published yet.
- **VBA** with form modules, standard modules, class modules and custom events. Office automation (Word mail merge and templates, Outlook e-mail). DAO/ADO data access.

---

## Repository contents

| Folder | Content | Status |
|---|---|---|
| [`TechnicalCampaigns/`](TechnicalCampaigns) | `bmwActionTbl.mdb`, Word templates, exported VBA modules, form screenshots, own [README](TechnicalCampaigns/README.md) | published |
| [`WarrantyWorkPlace1 /`](WarrantyWorkPlace1%20) | exported VBA modules of the main claim form and its dialogs, form screenshots | partly published (no database file) |
| further workstations, `libOB.mda` | — | not published |

The published code is an excerpt: over 4,500 lines of VBA. Module headers were documented in English for this repository. Some inline comments are still in Russian.

---

## How to open

Requirements: Microsoft Access (Office XP or later) with VBA enabled.

1. Download `TechnicalCampaigns/bmwActionTbl.mdb` together with the Word files in the same folder.
2. Place the folder in a trusted location in MS Access.
3. Enable the references listed in [TechnicalCampaigns/README.md](TechnicalCampaigns/README.md) (Alt+F11 → Tools → References).
4. Open the database. The main form `frTA` starts automatically.

---

## Author

**Oleh Bondarenko** – Ingenieur (Ingenieurkammer Niedersachsen), warranty engineer with 20+ years in automotive aftersales (BMW, Rolls-Royce, Land Rover, Jaguar).
Contact: ob080270@gmail.com · Wilhelmshaven, Germany
