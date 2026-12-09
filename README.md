# Dermalogica — Internet Price Monitoring (UiPath REFramework D+P)

Enterprise RPA solution developed in **UiPath Studio (Windows / .NET)** using the **Robotic Enterprise Framework (REFramework)** with a **Dispatcher + Performer (D+P)** architecture, **Orchestrator Assets & Queues**, **dynamic multi-site configuration**, **Daily & Consolidated Excel reporting**, and **Outlook Integration Service** notifications.

---

## 1. Business Overview

Dermalogica's Finance Department monitors retail prices of 21 core skincare SKUs across multiple regional storefronts (segmented by currency: USD, GBP, and EUR). This automation replaces manual browser lookup and spreadsheet entry with a daily, auditable, scalable RPA pipeline that:

1. Reads the configurable product list directly from `RPA_InternetPriceMonitoring_Report.xlsx` (preserving row order).
2. Reads a dynamic list of regional Dermalogica URLs (extensible via Orchestrator Asset or `Data/SitesConfig.json` without code changes).
3. Clears Chrome browser cache prior to execution per business requirements.
4. Extracts **regular (non-promotional, one-time purchase) prices** with each country's currency symbol (`$`, `£`, `€`) and explicitly flags exceptions (`Not Found`, `Size Not Available`, `Out of Stock`, `Invalid Price`, `Site Error`).
5. Produces:
   - A **Daily Timestamped Report** (`RPA_InternetPriceMonitoring_Report_yyyyMMdd_HHmmss.xlsx`).
   - A **Single-Sheet Historical Consolidated Report** (`RPA_InternetPriceMonitoring_Consolidated.xlsx`) with a `Date` column and AutoFilter enabled for Finance analysis.
6. Sends an HTML summary email with attachments via **UiPath Integration Service (Microsoft Outlook 365)** — automatically attaching a **partial report and detailed alert** if any exceptions prevent full completion.

> **Important Regional URL Discovery:** The legacy 2018 domain `dermalogicaskincare.it` is expired and no longer belongs to Dermalogica. The verified official Italian storefront (`https://www.dermalogica.it`) is configured as the default Italy target.

---

## 2. Repository Structure

```text
Dermalogica_PriceMonitoring/
├── .gitignore
├── README.md
├── Docs/
│   ├── Dermalogica_InternetPriceMonitoring_PDD.docx
│   └── Dermalogica_InternetPriceMonitoring_SDD.docx
├── SampleData/
│   └── RPA_InternetPriceMonitoring_Report.xlsx
├── Output/
│   ├── Daily/
│   └── Consolidated/
├── Dermalogica_PriceMonitoring_Dispatcher/   # REFramework Dispatcher (Excel + Sites -> Orchestrator Queue)
│   ├── project.json
│   ├── Main.xaml
│   ├── Data/
│   │   ├── Config.json
│   │   ├── SitesConfig.json
│   │   └── Input/RPA_InternetPriceMonitoring_Report.xlsx
│   ├── Framework/
│   └── Workflows/
│       ├── LoadOrchestratorAssets.xaml
│       ├── Config_LoadSitesConfiguration.xaml
│       ├── Excel_ReadInputProducts.xaml
│       ├── Queue_EnqueueProductSiteItems.xaml
│       └── Mail_SendAlertEmail.xaml
└── Dermalogica_PriceMonitoring_Performer/    # REFramework Performer (Queue -> Extract -> Reports -> Outlook)
    ├── project.json
    ├── Main.xaml
    ├── Data/
    │   ├── Config.json
    │   ├── SitesConfig.json
    │   └── Input/RPA_InternetPriceMonitoring_Report.xlsx
    ├── Framework/
    └── Workflows/
        ├── LoadOrchestratorAssets.xaml
        ├── Browser_ClearChromeCache.xaml
        ├── Shopify_GetProductPrice.xaml
        ├── Performer_RecordResult.xaml
        ├── Performer_FinalizeAndNotify.xaml
        ├── Excel_GenerateDailyReport.xaml
        ├── Excel_AppendConsolidatedReport.xaml
        └── Mail_SendReportEmail.xaml
```

---

## 3. Orchestrator Setup

Create the following resources in your target Orchestrator folder (configured via `OrchestratorFolderPath` in `Data/Config.json`, default: `Dermalogica`):

### Queue
- **Name:** `Dermalogica_PriceMonitoring_Queue`
- **Enforce Unique References:** `Yes` (Reference format: `{RunDate}_{SKU}_{SiteCode}`, e.g., `20261204_111051_US`)
- **Auto Retry:** `Yes` (`Max # of retries: 2`)

### Assets
| Asset Name | Type | Description / Example Value |
| :--- | :--- | :--- |
| `Dermalogica_QueueName` | Text | `Dermalogica_PriceMonitoring_Queue` |
| `Dermalogica_InputReportPath` | Text | Full path to `RPA_InternetPriceMonitoring_Report.xlsx` |
| `Dermalogica_OutputFolder` | Text | Full path to Daily reports output directory |
| `Dermalogica_ConsolidatedReportPath` | Text | Full path to `RPA_InternetPriceMonitoring_Consolidated.xlsx` |
| `Dermalogica_SitesConfigJson` | Text | Optional JSON array of target websites (overrides local `Data/SitesConfig.json`) |
| `Dermalogica_EmailRecipients` | Text | Semicolon-separated Finance recipient emails |
| `Dermalogica_AlertRecipients` | Text | Semicolon-separated IT/Support alert recipient emails |
| `Dermalogica_EnableEmail` | Bool | `True` to send Outlook emails, `False` for dry-run local testing |

### Outlook Email Configuration
- **Active Delivery (Outlook Desktop):** Both `Mail_SendReportEmail.xaml` (Performer) and `Mail_SendAlertEmail.xaml` (Dispatcher) are pre-configured to send via the local Microsoft Outlook desktop app using `OutlookAccount = "Alejandro.Lupian@accelirate.com"` (`SendOutlookMail` with High importance on partial-run alerts).
- **Optional Integration Service Migration (Microsoft Outlook 365):** `UiPath.MicrosoftOffice365.Activities [2.8.23]` is already installed in `project.json` so the process can be switched to Cloud Integration Service (`Send Email`) anytime without dependency changes.

---

## 4. Adding New Websites Dynamically

To monitor an additional regional Dermalogica store (e.g., Germany `https://www.dermalogica.de`), simply append an entry to the `Dermalogica_SitesConfigJson` Orchestrator Asset (or `Data/SitesConfig.json`):

```json
{
  "SiteCode": "DE",
  "SiteName": "Dermalogica Germany",
  "CurrencyGroup": "EURO",
  "CurrencyCode": "EUR",
  "CurrencySymbol": "€",
  "UnitType": "ml",
  "BaseUrl": "https://www.dermalogica.de",
  "Enabled": true
}
```

Both the Dispatcher (queueing) and Performer (scraping + Daily/Consolidated report column creation) pick up the new site automatically with **zero code changes**.

---

## 5. Git Workflow

- Configured locally with corporate author identity (`Alejandro Lupian <Alejandro.Lupian@accelirate.com>`).
- Branches: `main` (release-ready), `develop` (integration), and `feature/*` branches for isolated workstreams.
- To connect to a remote GitHub/Azure DevOps repository once created:
  ```bash
  git remote add origin <your-remote-repo-url>
  git push -u origin main develop
  ```
