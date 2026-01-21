# Architecture Documentation

## Overview

This document describes the technical architecture of the Commercial Cleaning Quote Tool, including the current implementation and planned enhancements for modular PDF assembly.

## Current Architecture (v1.0)

### Data Flow

```
┌─────────────┐     ┌─────────────┐     ┌─────────────┐
│ Rate Tables │────▶│ Quote Input │────▶│PDF Template │
│   (Sheet)   │     │   (Sheet)   │     │   (Sheet)   │
└─────────────┘     └─────────────┘     └──────┬──────┘
                                               │
                                               ▼
                                    ┌─────────────────┐
                                    │  Apps Script    │
                                    │  - Generate PDF │
                                    │  - Send Email   │
                                    └────────┬────────┘
                                             │
                              ┌──────────────┴──────────────┐
                              ▼                              ▼
                    ┌─────────────────┐           ┌─────────────────┐
                    │  Google Drive   │           │  Customer Email │
                    │  (PDF storage)  │           │  (with PDF)     │
                    └─────────────────┘           └─────────────────┘
```

### Sheet Relationships

```
RATE TABLES                          QUOTE INPUT
┌────────────────────────┐          ┌────────────────────────────────┐
│ Building Type │ Rate   │          │ Client Info                    │
│───────────────┼────────│          │ ─────────────                  │
│ Office        │ $0.12  │◀─────────│ Square Ft: [5000]              │
│ Medical       │ $0.20  │ VLOOKUP  │ Type: [Office ▼]               │
│ Retail        │ $0.11  │          │                                │
└────────────────────────┘          │ Calculated: $600/visit         │
                                    └────────────────────────────────┘
                                                  │
                                                  │ Cell References
                                                  ▼
                                    ┌────────────────────────────────┐
                                    │ PDF TEMPLATE                   │
                                    │ ─────────────                  │
                                    │ Client: ='Quote Input'!B8      │
                                    │ Total: ='Quote Input'!G33      │
                                    └────────────────────────────────┘
```

### Limitations of Current Architecture

1. **Single frequency** - All services use the same cleaning frequency
2. **Fixed PDF layout** - Cannot adapt to variable number of service groups
3. **Limited flexibility** - Adding new service tiers requires sheet restructuring

---

## Planned Architecture (v2.0) - Modular Assembly

### Design Goals

1. Support multiple service frequencies in a single quote
2. Dynamic PDF that adapts to quote complexity
3. Clean separation of data input and presentation
4. Easy customization of PDF appearance

### Modular PDF Assembly

```
┌─────────────────────────────────────────────────────────────────────┐
│                         INPUT SHEETS                                │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│  ┌─────────────┐  ┌─────────────┐  ┌─────────────┐                 │
│  │ Client Info │  │Service Group│  │Service Group│  ... (up to 6)  │
│  │   Sheet     │  │   1 Sheet   │  │   2 Sheet   │                 │
│  └─────────────┘  └─────────────┘  └─────────────┘                 │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
                                │
                                ▼
┌─────────────────────────────────────────────────────────────────────┐
│                      APPS SCRIPT ENGINE                             │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│  1. Read client data                                                │
│  2. Identify active service groups (non-empty)                      │
│  3. Assemble HTML from templates:                                   │
│     - Header template (once)                                        │
│     - Service group template (repeated N times)                     │
│     - Footer template (once)                                        │
│  4. Convert HTML to PDF                                             │
│  5. Save/Email                                                      │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
                                │
                                ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     HTML TEMPLATE SECTIONS                          │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│  ┌──────────────────────────────────────────────────────────────┐  │
│  │ HEADER TEMPLATE                                               │  │
│  │ ────────────────                                              │  │
│  │ <div class="header">                                          │  │
│  │   <h1>{{companyName}}</h1>                                    │  │
│  │   <p>Quote #{{quoteNumber}}</p>                               │  │
│  │   <div class="client-info">{{clientName}}, {{address}}</div>  │  │
│  │ </div>                                                        │  │
│  └──────────────────────────────────────────────────────────────┘  │
│                                                                     │
│  ┌──────────────────────────────────────────────────────────────┐  │
│  │ SERVICE GROUP TEMPLATE (repeated for each active group)       │  │
│  │ ───────────────────────                                       │  │
│  │ <div class="service-group">                                   │  │
│  │   <h2>{{frequency}} Services</h2>                             │  │
│  │   <table>                                                     │  │
│  │     {{#each services}}                                        │  │
│  │     <tr><td>{{name}}</td><td>{{price}}</td></tr>              │  │
│  │     {{/each}}                                                 │  │
│  │   </table>                                                    │  │
│  │   <p>Subtotal: {{subtotal}}/month</p>                         │  │
│  │ </div>                                                        │  │
│  └──────────────────────────────────────────────────────────────┘  │
│                                                                     │
│  ┌──────────────────────────────────────────────────────────────┐  │
│  │ FOOTER TEMPLATE                                               │  │
│  │ ───────────────                                               │  │
│  │ <div class="footer">                                          │  │
│  │   <h2>Total: {{monthlyTotal}}/month</h2>                      │  │
│  │   <div class="terms">{{termsAndConditions}}</div>             │  │
│  │   <div class="signature">                                     │  │
│  │     Signature: _______________ Date: ___________              │  │
│  │   </div>                                                      │  │
│  │ </div>                                                        │  │
│  └──────────────────────────────────────────────────────────────┘  │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
                                │
                                ▼
┌─────────────────────────────────────────────────────────────────────┐
│                      ASSEMBLED PDF OUTPUT                           │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│  Simple Quote (1 group):        Complex Quote (4 groups):           │
│  ┌─────────────────┐            ┌─────────────────┐                │
│  │ Header          │            │ Header          │                │
│  │─────────────────│            │─────────────────│                │
│  │ Service Group 1 │            │ Service Group 1 │                │
│  │─────────────────│            │─────────────────│                │
│  │ Footer          │            │ Service Group 2 │                │
│  └─────────────────┘            │─────────────────│                │
│       (1 page)                  │ Service Group 3 │                │
│                                 │─────────────────│                │
│                                 │ Service Group 4 │                │
│                                 │─────────────────│                │
│                                 │ Footer          │                │
│                                 └─────────────────┘                │
│                                      (2-3 pages)                    │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
```

### Service Group Data Model

Each service group contains:

```javascript
{
  id: 1,
  name: "Daily Services",
  frequency: "Daily (5x/week)",
  visitsPerMonth: 20,
  services: [
    { name: "Restroom Cleaning", quantity: 2, unitPrice: 35, enabled: true },
    { name: "Trash Removal", quantity: 1, unitPrice: 15, enabled: true },
    { name: "High-Touch Sanitization", quantity: 1, unitPrice: 20, enabled: false }
  ],
  subtotalPerVisit: 85,
  subtotalMonthly: 1700
}
```

### Apps Script Pseudocode (v2.0)

```javascript
function generateModularPDF() {
  // 1. Gather all data
  const quoteData = {
    company: getCompanyInfo(),
    client: getClientInfo(),
    facility: getFacilityInfo(),
    serviceGroups: getActiveServiceGroups(),  // Only non-empty groups
    totals: calculateTotals(),
    terms: getTermsAndConditions()
  };

  // 2. Build HTML document
  let html = getHTMLStyles();  // CSS for professional appearance

  html += renderTemplate('header', quoteData);

  for (const group of quoteData.serviceGroups) {
    html += renderTemplate('serviceGroup', group);
  }

  html += renderTemplate('footer', quoteData);

  // 3. Convert to PDF
  const pdf = HtmlService.createHtmlOutput(html)
    .setTitle(`Quote_${quoteData.quoteNumber}`)
    .getAs('application/pdf');

  // 4. Save and optionally email
  saveToGoogleDrive(pdf);

  return pdf;
}

function getActiveServiceGroups() {
  const allGroups = [];

  for (let i = 1; i <= 6; i++) {
    const group = readServiceGroup(i);
    if (group.hasActiveServices()) {
      allGroups.push(group);
    }
  }

  return allGroups;
}
```

---

## Sheet Structure (v2.0)

### Main Sheets

| Sheet Name | Purpose | Visible to User |
|------------|---------|-----------------|
| Quote Input | Client & facility info | Yes |
| Service Group 1 | Daily/high-frequency services | Yes |
| Service Group 2 | Weekly services | Yes |
| Service Group 3 | Bi-weekly services | Yes |
| Service Group 4 | Monthly services | Yes |
| Service Group 5 | Quarterly services | Yes |
| Service Group 6 | One-time/custom services | Yes |
| Rate Tables | Configurable pricing | Yes (protected) |
| HTML Templates | Template fragments | Hidden |
| Config | System settings | Hidden |

### Service Group Sheet Layout

```
┌─────────────────────────────────────────────────────────────────┐
│ A              │ B        │ C      │ D          │ E             │
├─────────────────────────────────────────────────────────────────┤
│ SERVICE GROUP 1                                                 │
├─────────────────────────────────────────────────────────────────┤
│ Frequency:     │ [Daily (5x/week) ▼]           │ Visits/Mo: 20 │
├─────────────────────────────────────────────────────────────────┤
│                │          │        │            │               │
│ Service        │ Include? │ Qty    │ Unit Price │ Extended      │
│────────────────┼──────────┼────────┼────────────┼───────────────│
│ Restroom Clean │ [✓]      │ 2      │ $35.00     │ $70.00        │
│ Trash Removal  │ [✓]      │ 1      │ $15.00     │ $15.00        │
│ Entry Sweep    │ [ ]      │ 1      │ $25.00     │ $0.00         │
│ Breakroom Wipe │ [✓]      │ 1      │ $20.00     │ $20.00        │
│ Custom Service │ [ ]      │        │            │               │
│ Custom Service │ [ ]      │        │            │               │
├─────────────────────────────────────────────────────────────────┤
│                │          │        │ Per Visit: │ $105.00       │
│                │          │        │ Monthly:   │ $2,100.00     │
└─────────────────────────────────────────────────────────────────┘
```

---

## Future Enhancements

### iPad Signature Capture (v3.0)

```
┌─────────────────────────────────────────────────────────────────┐
│                     WEB APP (PWA)                               │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  ┌─────────────────────┐    ┌─────────────────────────────┐    │
│  │   Quote Form        │    │   Signature Capture         │    │
│  │   (Same fields)     │───▶│   (Canvas-based)            │    │
│  └─────────────────────┘    └──────────────┬──────────────┘    │
│                                            │                    │
│                                            ▼                    │
│                              ┌─────────────────────────────┐    │
│                              │   Submit to Google Sheets   │    │
│                              │   + Generate/Email PDF      │    │
│                              └─────────────────────────────┘    │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘
```

Components:
- HTML/CSS/JavaScript web app
- Signature Pad library (open source)
- Google Sheets API for data submission
- Apps Script for PDF generation
- Can be "installed" on iPad home screen as PWA

### Quote Tracking Dashboard (v4.0)

```
┌─────────────────────────────────────────────────────────────────┐
│                    DASHBOARD SHEET                              │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  Quote # │ Client      │ Amount   │ Status   │ Created  │ Won? │
│  ────────┼─────────────┼──────────┼──────────┼──────────┼───── │
│  Q-001   │ ABC Corp    │ $2,700   │ Sent     │ 01/15/26 │      │
│  Q-002   │ XYZ LLC     │ $1,850   │ Accepted │ 01/18/26 │ ✓    │
│  Q-003   │ Acme Inc    │ $4,200   │ Pending  │ 01/20/26 │      │
│                                                                 │
│  ┌─────────────────────────────────────────────────────────┐   │
│  │ Metrics                                                  │   │
│  │ ─────────                                                │   │
│  │ Total Quoted: $8,750    │  Conversion Rate: 33%         │   │
│  │ Won Value: $1,850       │  Avg Quote Size: $2,916       │   │
│  └─────────────────────────────────────────────────────────┘   │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘
```

---

## Security Considerations

### Data in Transit
- All Google Sheets/Drive communication uses HTTPS
- Apps Script runs in Google's secure environment

### Data at Rest
- Quotes stored in user's Google Drive (user controls access)
- No data sent to external servers

### Customer Data
- Customer email addresses used only for sending quotes
- No data retention beyond Google Drive storage

### API Considerations (if using for clients)
- If processing customer data through Claude/AI: see main README for security discussion
- This tool itself does NOT use external AI - pure Google Sheets/Apps Script

---

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 1.0 | Jan 2026 | Initial release - single frequency model |
| 2.0 | Planned | Modular service groups, HTML-based PDF |
| 3.0 | Planned | iPad signature capture |
| 4.0 | Planned | Quote tracking dashboard |
