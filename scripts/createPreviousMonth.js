import ExcelJS from 'exceljs'
import XLSX from 'xlsx'
import * as fs from 'fs'
import * as path from 'path'
import { fileURLToPath } from 'url'
import os from 'os'

const __filename = fileURLToPath(import.meta.url)
const __dirname = path.dirname(__filename)

// Read current month file
const userHome = os.homedir()
const downloadsPath = path.join(userHome, 'Downloads', 'current_month.xlsx')

if (!fs.existsSync(downloadsPath)) {
  console.error(`File not found: ${downloadsPath}`)
  process.exit(1)
}

// Read current month Excel
const currentWorkbook = XLSX.readFile(downloadsPath)
const currentSheetName = currentWorkbook.SheetNames[0]
const currentWorksheet = currentWorkbook.Sheets[currentSheetName]
const currentData = XLSX.utils.sheet_to_json(currentWorksheet, { defval: null })

console.log(`Read ${currentData.length} rows from current_month.xlsx`)
console.log('Columns:', Object.keys(currentData[0] || {}))

// Get top 20 stocks (or use first 20 if less than 20)
const top20 = currentData.slice(0, 20)

// Create previous month data with Buy Quantity and Sell Quantity
const previousMonthData = top20.map((stock, index) => {
  // Generate some sample quantities
  // Buy Quantity: random between 5-20
  // Sell Quantity: 0 for most, some with small sell quantities
  const buyQty = Math.floor(Math.random() * 15) + 5
  const sellQty = index < 3 ? Math.floor(Math.random() * 3) : 0 // First 3 might have some sell quantity
  
  return {
    Rank: index + 1,
    Index: stock.Index || 'NIFTY',
    Symbol: stock.Symbol,
    'Stock Price': stock['Stock Price'],
    Sector: stock.Sector,
    'Momentum Score': stock['Momentum Score'],
    'Buy Quantity': buyQty,
    'Sell Quantity': sellQty,
  }
})

// Create new workbook
const workbook = new ExcelJS.Workbook()
const worksheet = workbook.addWorksheet('Previous Month')

// Define columns
worksheet.columns = [
  { header: 'Rank', key: 'Rank', width: 10 },
  { header: 'Index', key: 'Index', width: 15 },
  { header: 'Symbol', key: 'Symbol', width: 15 },
  { header: 'Stock Price', key: 'Stock Price', width: 15 },
  { header: 'Sector', key: 'Sector', width: 20 },
  { header: 'Momentum Score', key: 'Momentum Score', width: 18 },
  { header: 'Buy Quantity', key: 'Buy Quantity', width: 15 },
  { header: 'Sell Quantity', key: 'Sell Quantity', width: 15 },
]

// Style header row
worksheet.getRow(1).font = { bold: true }
worksheet.getRow(1).fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF4472C4' },
}
worksheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } }
worksheet.getRow(1).alignment = { horizontal: 'center', vertical: 'middle' }

// Add data
previousMonthData.forEach((row) => {
  worksheet.addRow(row)
})

// Style rows
worksheet.eachRow((row, rowNumber) => {
  if (rowNumber === 1) return
  
  // Center align numeric columns
  row.getCell('Rank').alignment = { horizontal: 'center' }
  row.getCell('Stock Price').numFmt = '#,##0.00'
  row.getCell('Buy Quantity').alignment = { horizontal: 'center' }
  row.getCell('Sell Quantity').alignment = { horizontal: 'center' }
})

// Save file
const outputPath = path.join(userHome, 'Downloads', 'previous_month.xlsx')
await workbook.xlsx.writeFile(outputPath)

console.log(`\nCreated previous_month.xlsx with ${previousMonthData.length} stocks`)
console.log(`File saved to: ${outputPath}`)
console.log('\nSample data:')
console.table(previousMonthData.slice(0, 5))

