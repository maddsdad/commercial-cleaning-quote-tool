# Commercial Cleaning Quote Tool

A Google Sheets-based quote generation tool for commercial cleaning businesses. Generate professional PDF quotes and email them directly to customers.

## Features

- **Easy quote creation** - Simple form-based input for client and facility details
- **Flexible service groups** - Multiple frequency-based service modules (daily, weekly, monthly, etc.)
- **Automatic calculations** - Prices calculate automatically based on configurable rate tables
- **PDF generation** - Professional quotes generated as PDF
- **Email integration** - Send quotes directly to customers from the tool
- **Customizable rates** - Adjust all pricing to match your local market

## Architecture

This tool uses a **modular template assembly** approach for maximum flexibility:

```
┌─────────────────────────────────────────────────────────────────┐
│                         DATA INPUT                              │
│  Google Sheets for entering quote information                   │
│  - Client details                                               │
│  - Facility specifications                                      │
│  - Service groups with different frequencies                    │
│  - Add-on services                                              │
└─────────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────────┐
│                    GOOGLE APPS SCRIPT                           │
│  Processes data and assembles the PDF                           │
│  - Reads input data from sheets                                 │
│  - Builds HTML document from modular templates                  │
│  - Converts to PDF                                              │
│  - Handles email delivery                                       │
└─────────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────────┐
│                      PDF OUTPUT                                 │
│  Modular sections assembled based on quote needs:               │
│  - Header (company info, client info) - once                    │
│  - Service Groups (repeated per frequency tier)                 │
│  - Footer (totals, terms, signature) - once                     │
└─────────────────────────────────────────────────────────────────┘
```

### Why Modular Assembly?

Different quotes need different structures:
- **Simple quote**: 1 service frequency → 1-page PDF
- **Complex quote**: 5 service frequencies → 2-3 page PDF

The modular approach assembles only the sections needed, creating clean, professional output regardless of complexity.

## File Structure

```
Commercial Cleaning Quote Tool/
├── Commercial_Cleaning_Quote_Tool.xlsx  # Main spreadsheet (upload to Google Drive)
├── GoogleAppsScript.js                  # Apps Script code for PDF/email
├── README.md                            # This file
├── SETUP_INSTRUCTIONS.txt               # Step-by-step setup guide
├── ARCHITECTURE.md                      # Technical architecture details
└── build_quote_tool.py                  # Python script that generates the Excel file
```

## Quick Start

### 1. Upload to Google Drive
- Upload `Commercial_Cleaning_Quote_Tool.xlsx` to Google Drive
- Open it with Google Sheets (auto-converts)

### 2. Add the Apps Script
- Go to **Extensions > Apps Script**
- Delete existing code, paste contents of `GoogleAppsScript.js`
- Save and close

### 3. Authorize (first time only)
- Refresh the Google Sheet
- Click **Quote Tools > Generate PDF**
- Follow authorization prompts

### 4. Customize
- Update company name/info in the sheets
- Adjust rates in the "Rate Tables" sheet
- Update CONFIG section in Apps Script

See `SETUP_INSTRUCTIONS.txt` for detailed walkthrough.

## Usage

### Creating a Quote

1. **Enter client information**
   - Company name, contact, email, phone, address

2. **Enter facility details**
   - Square footage
   - Building type (dropdown)
   - Number of restrooms, breakrooms, floors

3. **Configure service groups**
   - Select frequency for each service tier
   - Check applicable services
   - Prices calculate automatically

4. **Generate & send**
   - Click **Quote Tools > Generate PDF** to save PDF
   - Click **Quote Tools > Email Quote** to send to customer

### Service Group Concept

Real commercial cleaning quotes often have multiple frequencies:

| Frequency | Example Services |
|-----------|-----------------|
| Daily (5x/week) | Restrooms, trash, high-touch surfaces |
| Weekly | Vacuuming, mopping, dusting |
| Monthly | Window cleaning, high dusting |
| Quarterly | Floor waxing, deep carpet cleaning |

Each service group calculates independently, then rolls up to a single monthly total.

## Customization

### Adjusting Rates

Edit the "Rate Tables" sheet:
- **Building type rates** - Base price per square foot by facility type
- **Frequency multipliers** - Adjustments for cleaning frequency
- **Additional charges** - Per-restroom, per-breakroom rates
- **Add-on services** - Window cleaning, carpet shampooing, etc.

### Branding

1. Update company name in "Quote Input" sheet (cells A3-A5)
2. Update company name in "PDF Template" sheet (cells A1-A3)
3. Update CONFIG section in Apps Script with your company details
4. Optionally add your logo image to the PDF Template sheet

### Adding Services

To add new services to the rate tables:
1. Go to "Rate Tables" sheet
2. Add new row in appropriate section
3. Update formulas in "Quote Input" to reference new rates

## Technical Details

### Google Sheets Structure

| Sheet | Purpose |
|-------|---------|
| Quote Input | Main data entry form with calculations |
| Rate Tables | Configurable pricing (hidden from customers) |
| PDF Template | Formatted layout for PDF generation |

### Apps Script Functions

| Function | Purpose |
|----------|---------|
| `onOpen()` | Creates "Quote Tools" menu |
| `generatePDF()` | Creates PDF and saves to Drive |
| `emailQuote()` | Sends PDF to customer email |
| `generateAndEmail()` | Combined generate + email |
| `createPDFFromSheet()` | Core PDF generation logic |
| `getOrCreateFolder()` | Manages Drive folder for quotes |

### PDF Generation

PDFs are generated using Google's built-in export:
- Exports the "PDF Template" sheet
- Configured for letter size, portrait, no gridlines
- Saved to "Cleaning Quotes" folder in Google Drive

## Roadmap / Future Enhancements

- [ ] **Modular HTML-based PDF** - Dynamic assembly of service groups
- [ ] **iPad signature capture** - On-site customer signatures
- [ ] **Quote tracking dashboard** - View all quotes, status, conversion rates
- [ ] **CRM integration** - Sync with common CRM platforms
- [ ] **Multi-location quotes** - Quote multiple facilities at once

## Requirements

- Google Account (free)
- Google Sheets (free)
- Google Drive (free)

No additional software or subscriptions required.

## License

MIT License - Free to use and modify for your business.

## Support

For questions or customization requests, open an issue in this repository.

---

Built with Claude Code
