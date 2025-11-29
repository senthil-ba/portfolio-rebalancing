# Portfolio Rebalancing App

A user-friendly web application for monthly portfolio rebalancing with SIP calculation features.

## Features

### 1. Portfolio Rebalancing
- Upload previous month Excel file with portfolio data
- Upload current month Excel file with updated rankings
- Automatically calculates rebalancing strategy:
  - Identifies stocks from previous month's top 20 that are not in current month's top 50
  - Calculates sell quantities and total margin
  - Distributes margin equally among current month's top 5 stocks
  - Generates target Excel with buy/sell quantities

### 2. SIP Calculator
- Upload any Excel file with stock data
- Enter SIP amount
- Automatically calculates equal distribution across all stocks
- Displays buy quantities and investment amounts
- Download results as Excel file

## Excel File Formats

### Previous Month Excel
Required columns:
- Rank
- Index
- Symbol
- Stock Price
- Sector
- Momentum Score
- Buy Quantity
- Sell Quantity

### Current Month Excel
Required columns:
- Rank
- Index
- Symbol
- Stock Price
- Sector
- Momentum Score

### Generated Target Excel
Contains:
- Rank
- Index
- Symbol
- Stock Price
- Sector
- Momentum Score
- Quantity
- Buy Quantity
- Sell Quantity

## Installation

1. Install dependencies:
```bash
npm install
```

2. Start development server:
```bash
npm run dev
```

3. Build for production:
```bash
npm run build
```

## Usage

1. **Rebalancing Tab:**
   - Upload previous month Excel file
   - Upload current month Excel file
   - View rebalancing strategy results
   - Download target Excel file

2. **SIP Calculator Tab:**
   - Upload Excel file with stock data
   - Enter SIP amount
   - Click "Calculate SIP Distribution"
   - View results and download Excel file

## Rebalancing Logic

1. Checks if previous month's top 20 stocks are present in current month's top 50
2. Stocks not in current top 50 are marked for selling
3. Calculates total margin from sold stocks
4. Distributes margin equally among current month's top 5 stocks
5. Removes buy quantity for remaining 15 stocks from original top 20

## Technology Stack

- React 18
- Vite
- Tailwind CSS
- ExcelJS (for Excel generation)
- xlsx (for Excel parsing)

## Browser Support

Works on modern browsers that support:
- ES6+
- File API
- Drag and Drop API

