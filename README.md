# DataWise

DataWise is a browser-based data analysis workspace that turns a CSV or Excel spreadsheet into an exploratory dashboard. It automatically classifies columns, identifies useful metrics and dimensions, builds relevant visualizations, highlights data-quality issues, and generates a shareable business report.

All analysis runs in the browser. DataWise does not require an account, API, database, or server-side data pipeline.

https://datawise-ecru.vercel.app/

## Features

- Upload `.csv`, `.xls`, and `.xlsx` files.
- Automatically detect date, numeric, categorical, boolean, and identifier columns.
- Generate KPI cards, trends, segment comparisons, distributions, and scatter plots.
- Review missing values, duplicate rows, completeness, and columns that may need attention.
- Search, sort, and filter the data explorer by text, category, number range, or date range.
- Ask natural-language questions about trends, categories, totals, averages, and unusual values.
- Build and save custom bar, horizontal bar, line, area, donut, scatter, histogram, and table charts.
- Generate focused business reports with findings, areas to watch, data quality, and suggested actions.
- Download dashboard summaries and report summaries as CSV.
- Print dashboards and reports to PDF using the browser print dialog.
- Try built-in sample datasets for E-commerce, Marketing, Finance, and HR.

## Requirements

- Node.js 18 or newer
- npm 9 or newer

## Getting Started

```bash
git clone <repository-url>
cd DataWiseApp
npm install
npm run dev
```

Open the local URL shown by Vite, usually `http://localhost:5173`.

To create a production build:

```bash
npm run build
npm run preview
```

## Using DataWise

1. Select **Upload your file** and choose a CSV, XLS, or XLSX file. Alternatively, load one of the sample datasets.
2. Wait for DataWise to profile the columns and build the dashboard.
3. Review the KPI cards, automatically generated charts, insights, and data-quality summary.
4. Use the filter bar and data explorer to narrow the rows used by the dashboard.
5. Ask a question in **Explore your data** or create a visualization with **Create Chart**.
6. Generate a business report, then download its CSV summary or print it to PDF.

### Input behavior

- CSV files are parsed with headers and empty lines skipped.
- For Excel workbooks, DataWise reads the first worksheet.
- Columns are inferred from their values and names. For example, fields containing `revenue`, `sales`, `profit`, `amount`, or `cost` are preferred as the primary metric when they are numeric.
- Automatic trends require a usable date column and numeric metric.
- Files are processed in memory in the browser. The application does not upload them to a backend.

## Technology

- React 19
- Vite
- TypeScript configuration with JSX support
- Tailwind CSS 4
- Recharts for visualizations
- Papa Parse for CSV parsing
- SheetJS (`xlsx`) for Excel parsing
- Lucide React for icons
- Oxlint for linting

## Available Scripts

| Command | Description |
| --- | --- |
| `npm run dev` | Start the Vite development server with hot reload. |
| `npm run build` | Type-check the project and create a production build. |
| `npm run preview` | Serve the production build locally. |
| `npm run lint` | Run Oxlint. |

## Project Structure

```text
.
├── public/             # Static assets
├── src/
│   ├── App.jsx         # Data ingestion, analysis, dashboard, reports, and UI
│   ├── index.css       # Global styles and Tailwind entrypoint
│   ├── main.tsx        # React application entrypoint
│   └── assets/         # Application assets
├── index.html
├── package.json
└── vite.config.ts
```

## Privacy and Limitations

DataWise is designed for a fast first read of tabular data, not as a replacement for a governed analytics or reporting system. Column detection and generated insights are heuristic and should be validated before being used for operational or financial decisions.

Because processing is client-side, very large files may be limited by the browser's available memory and performance. Generated reports and answers are based only on the currently loaded and filtered dataset.

## Development Notes

The main application currently lives in `src/App.jsx`. Analysis helpers, sample-data builders, chart configuration, report generation, and UI components are kept together so the complete client-side workflow is easy to prototype and iterate on.
