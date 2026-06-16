# Enterprise Budget Portal

A Next.js-based financial dashboard designed for managing real-time profit and loss (P&L) statements across business segments. This application features a robust real-time math engine, role-based access controls, and a pixel-perfect Excel export system.

## ✨ Features

* **Interactive Data Entry:** Manage monthly budgets across complex, nested categories (Products, Parts, KD, CBU).
* **Real-Time Math Engine:** Automatically calculates vertical monthly totals, horizontal half-year/yearly totals, and dependent row sums on the fly.
* **Pixel-Perfect Excel Export:** Generates highly formatted `.xlsx` reports using `exceljs`. The export mirrors the web UI exactly, preserving:
  * Complex cell merges (`rowSpan` / `colSpan`)
  * Floating sidebars and grouped category styling
  * Standardized financial number formatting (`#,##0`)
  * Dynamic gridlines and colored total rows
* **Admin Control Center:** A built-in security dashboard that allows managers to "Lock" the budget. When locked, the entire grid becomes read-only to prevent accidental data modification.
* **Tabbed Interface:** Clean, single-page application feel with a toggle between the Admin Dashboard and the Data Entry views.

## 🛠️ Tech Stack

* **Framework:** [Next.js](https://nextjs.org/) (React)
* **Styling:** [Tailwind CSS](https://tailwindcss.com/)
* **Excel Generation:** [ExcelJS](https://github.com/exceljs/exceljs)
* **File Downloading:** [FileSaver.js](https://github.com/eligrey/FileSaver.js)
* **Deployment:** [Vercel](https://vercel.com/)

## 🚀 Getting Started

### Prerequisites
Make sure you have Node.js (v18 or higher) installed on your machine.

### Installation

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/yourusername/your-repo-name.git](https://github.com/yourusername/your-repo-name.git)
   cd your-repo-name
