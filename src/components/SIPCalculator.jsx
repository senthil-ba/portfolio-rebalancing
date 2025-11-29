import { useState } from 'react'
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'

function SIPCalculator() {
  const [sipAmount, setSipAmount] = useState('')
  const [excelData, setExcelData] = useState(null)
  const [calculatedData, setCalculatedData] = useState(null)
  const [fileName, setFileName] = useState(null)
  const [error, setError] = useState(null)

  const handleFile = (file) => {
    if (!file) return

    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result)
        const workbook = XLSX.read(data, { type: 'array' })
        const firstSheetName = workbook.SheetNames[0]
        const worksheet = workbook.Sheets[firstSheetName]
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: null })

        if (jsonData.length === 0) {
          setError('Excel file is empty')
          return
        }

        setError(null)
        setFileName(file.name)
        setExcelData(jsonData)
        setCalculatedData(null) // Reset calculations
      } catch (err) {
        setError(`Error reading file: ${err.message}`)
      }
    }
    reader.readAsArrayBuffer(file)
  }

  const handleDragOver = (e) => {
    e.preventDefault()
  }

  const handleDrop = (e) => {
    e.preventDefault()
    const file = e.dataTransfer.files[0]
    if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
      handleFile(file)
    } else {
      setError('Please upload an Excel file (.xlsx or .xls)')
    }
  }

  const handleFileInput = (e) => {
    const file = e.target.files[0]
    if (file) {
      handleFile(file)
    }
  }

  const calculateSIP = () => {
    if (!excelData || !sipAmount) {
      setError('Please upload an Excel file and enter SIP amount')
      return
    }

    const amount = parseFloat(sipAmount)
    if (isNaN(amount) || amount <= 0) {
      setError('Please enter a valid SIP amount')
      return
    }

    // Filter out rows without stock price
    const validStocks = excelData.filter(
      (row) => row['Stock Price'] && parseFloat(row['Stock Price']) > 0
    )

    if (validStocks.length === 0) {
      setError('No valid stocks found with stock prices')
      return
    }

    // Separate stocks with Sell Quantity (skip from SIP distribution)
    const stocksWithSellQty = validStocks.filter(
      (row) => row['Sell Quantity'] && parseFloat(row['Sell Quantity']) > 0
    )

    // Stocks eligible for SIP distribution (no Sell Quantity)
    const stocksForSIP = validStocks.filter(
      (row) => !row['Sell Quantity'] || parseFloat(row['Sell Quantity']) === 0
    )

    if (stocksForSIP.length === 0) {
      setError('No stocks available for SIP distribution (all have Sell Quantity)')
      return
    }

    // Calculate amount per stock (only for stocks without Sell Quantity)
    const amountPerStock = amount / stocksForSIP.length

    // Calculate buy quantity for stocks eligible for SIP
    const calculatedForSIP = stocksForSIP.map((stock) => {
      const stockPrice = parseFloat(stock['Stock Price']) || 1
      const newBuyQuantity = Math.floor(amountPerStock / stockPrice)
      const actualInvestment = newBuyQuantity * stockPrice
      
      // Get previous Buy Quantity if exists
      const previousBuyQty = parseFloat(stock['Buy Quantity']) || 0
      const totalQuantity = previousBuyQty + newBuyQuantity

      return {
        ...stock,
        'Previous Buy Quantity': previousBuyQty,
        'New Buy Quantity': newBuyQuantity,
        'Total Quantity': totalQuantity,
        'Buy Quantity': newBuyQuantity, // Keep for backward compatibility
        'Investment Amount': actualInvestment,
        'Allocated Amount': amountPerStock,
        'Sell Quantity': parseFloat(stock['Sell Quantity']) || 0,
      }
    })

    // Add stocks with Sell Quantity (for reference, no SIP distribution)
    const calculatedWithSell = stocksWithSellQty.map((stock) => {
      const previousBuyQty = parseFloat(stock['Buy Quantity']) || 0
      const sellQty = parseFloat(stock['Sell Quantity']) || 0
      
      return {
        ...stock,
        'Previous Buy Quantity': previousBuyQty,
        'New Buy Quantity': 0, // No new buy for stocks with Sell Quantity
        'Total Quantity': previousBuyQty, // Keep previous quantity
        'Buy Quantity': 0, // No buy
        'Investment Amount': 0,
        'Allocated Amount': 0,
        'Sell Quantity': sellQty,
      }
    })

    // Combine both arrays
    const calculated = [...calculatedForSIP, ...calculatedWithSell]

    setCalculatedData(calculated)
    setError(null)
  }

  const downloadExcel = async () => {
    if (!calculatedData) return

    const workbook = new ExcelJS.Workbook()
    const worksheet = workbook.addWorksheet('SIP Calculation')

    // Get all original columns plus calculated columns
    const firstRow = calculatedData[0]
    const originalColumns = Object.keys(firstRow).filter(
      (key) => 
        key !== 'Buy Quantity' && 
        key !== 'Investment Amount' && 
        key !== 'Allocated Amount' &&
        key !== 'Previous Buy Quantity' &&
        key !== 'New Buy Quantity' &&
        key !== 'Total Quantity'
    )

    // Define columns - include all relevant columns
    const columns = [
      ...originalColumns.map((key) => ({
        header: key,
        key: key,
        width: 15,
      })),
      { header: 'Previous Buy Quantity', key: 'Previous Buy Quantity', width: 18 },
      { header: 'New Buy Quantity', key: 'New Buy Quantity', width: 18 },
      { header: 'Total Quantity', key: 'Total Quantity', width: 15 },
      { header: 'Sell Quantity', key: 'Sell Quantity', width: 15 },
    ]

    worksheet.columns = columns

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
    calculatedData.forEach((row) => {
      const rowData = {}
      originalColumns.forEach((col) => {
        rowData[col] = row[col]
      })
      rowData['Previous Buy Quantity'] = row['Previous Buy Quantity'] || 0
      rowData['New Buy Quantity'] = row['New Buy Quantity'] || 0
      rowData['Total Quantity'] = row['Total Quantity'] || 0
      rowData['Sell Quantity'] = row['Sell Quantity'] || 0
      worksheet.addRow(rowData)
    })

    // Style rows
    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return

      const newBuyQty = row.getCell('New Buy Quantity').value || 0
      const sellQty = row.getCell('Sell Quantity').value || 0

      if (newBuyQty > 0) {
        row.getCell('New Buy Quantity').fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF90EE90' },
        }
      }

      if (sellQty > 0) {
        row.getCell('Sell Quantity').fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFB6C1' },
        }
      }

      // Center align numeric columns
      if (row.getCell('Stock Price')) {
        row.getCell('Stock Price').numFmt = '#,##0.00'
      }
      row.getCell('Previous Buy Quantity').alignment = { horizontal: 'center' }
      row.getCell('New Buy Quantity').alignment = { horizontal: 'center' }
      row.getCell('Total Quantity').alignment = { horizontal: 'center' }
      row.getCell('Sell Quantity').alignment = { horizontal: 'center' }
    })

    // Generate buffer and download
    const buffer = await workbook.xlsx.writeBuffer()
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `SIP_Calculation_${new Date().toISOString().split('T')[0]}.xlsx`
    link.click()
    window.URL.revokeObjectURL(url)
  }

  const totalInvestment = calculatedData
    ? calculatedData.reduce(
        (sum, stock) => sum + (stock['Investment Amount'] || 0),
        0
      )
    : 0

  const totalAllocated = calculatedData
    ? calculatedData.reduce(
        (sum, stock) => sum + (stock['Allocated Amount'] || 0),
        0
      )
    : 0

  const stocksForSIP = calculatedData
    ? calculatedData.filter((stock) => (stock['Sell Quantity'] || 0) === 0).length
    : 0

  const stocksWithSellQty = calculatedData
    ? calculatedData.filter((stock) => (stock['Sell Quantity'] || 0) > 0).length
    : 0

  return (
    <div className="bg-white rounded-lg shadow-lg p-6">
      <h2 className="text-2xl font-bold text-gray-800 mb-6">
        SIP Calculator
      </h2>

      {/* File Upload */}
      <div className="mb-6">
        <h3 className="text-lg font-semibold text-gray-700 mb-3">
          Upload Excel File
        </h3>
        <div
          onDragOver={handleDragOver}
          onDrop={handleDrop}
          className="border-2 border-dashed border-gray-300 rounded-lg p-8 text-center hover:border-indigo-400 transition-all"
        >
          <input
            type="file"
            accept=".xlsx,.xls"
            onChange={handleFileInput}
            className="hidden"
            id="sip-file-input"
          />
          <label htmlFor="sip-file-input" className="cursor-pointer block">
            <svg
              className="mx-auto h-12 w-12 text-gray-400 mb-4"
              stroke="currentColor"
              fill="none"
              viewBox="0 0 48 48"
            >
              <path
                d="M28 8H12a4 4 0 00-4 4v20m32-12v8m0 0v8a4 4 0 01-4 4H12a4 4 0 01-4-4v-4m32-4l-3.172-3.172a4 4 0 00-5.656 0L28 28M8 32l9.172-9.172a4 4 0 015.656 0L28 28m0 0l4 4m4-4h12m-4 4v12m0 0H12v-8"
                strokeWidth="2"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
            <p className="text-gray-600 mb-2">
              Drag and drop your Excel file here, or{' '}
              <span className="text-indigo-600 font-medium">browse</span>
            </p>
            <p className="text-xs text-gray-500">
              Supports .xlsx and .xls files
            </p>
          </label>
        </div>

        {fileName && (
          <div className="mt-4 p-3 bg-green-50 border border-green-200 rounded-md">
            <p className="text-sm text-green-800">
              ✓ Loaded: <span className="font-medium">{fileName}</span>
            </p>
          </div>
        )}
      </div>

      {/* SIP Amount Input */}
      <div className="mb-6">
        <label
          htmlFor="sip-amount"
          className="block text-sm font-medium text-gray-700 mb-2"
        >
          SIP Amount (₹)
        </label>
        <input
          type="number"
          id="sip-amount"
          value={sipAmount}
          onChange={(e) => setSipAmount(e.target.value)}
          placeholder="Enter SIP amount"
          className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500"
          min="0"
          step="0.01"
        />
      </div>

      {error && (
        <div className="mb-4 p-3 bg-red-50 border border-red-200 rounded-md">
          <p className="text-sm text-red-800">{error}</p>
        </div>
      )}

      {/* Calculate Button */}
      <button
        onClick={calculateSIP}
        disabled={!excelData || !sipAmount}
        className="w-full bg-indigo-600 hover:bg-indigo-700 disabled:bg-gray-400 disabled:cursor-not-allowed text-white font-medium py-3 px-6 rounded-lg transition-colors mb-6"
      >
        Calculate SIP Distribution
      </button>

      {/* Results */}
      {calculatedData && (
        <div>
          <div className="flex justify-between items-center mb-4">
            <h3 className="text-lg font-semibold text-gray-800">
              SIP Calculation Results
            </h3>
            <button
              onClick={downloadExcel}
              className="bg-indigo-600 hover:bg-indigo-700 text-white font-medium py-2 px-6 rounded-lg transition-colors flex items-center gap-2"
            >
              <svg
                className="w-5 h-5"
                fill="none"
                stroke="currentColor"
                viewBox="0 0 24 24"
              >
                <path
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  strokeWidth={2}
                  d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"
                />
              </svg>
              Download Excel
            </button>
          </div>

          {/* Summary */}
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-6">
            <div className="bg-blue-50 border border-blue-200 rounded-lg p-4">
              <p className="text-sm text-blue-600 font-medium">
                Total Stocks
              </p>
              <p className="text-2xl font-bold text-blue-800">
                {calculatedData.length}
              </p>
            </div>
            <div className="bg-green-50 border border-green-200 rounded-lg p-4">
              <p className="text-sm text-green-600 font-medium">
                Stocks for SIP
              </p>
              <p className="text-2xl font-bold text-green-800">
                {stocksForSIP}
              </p>
            </div>
            <div className="bg-red-50 border border-red-200 rounded-lg p-4">
              <p className="text-sm text-red-600 font-medium">
                Stocks with Sell Qty
              </p>
              <p className="text-2xl font-bold text-red-800">
                {stocksWithSellQty}
              </p>
            </div>
            <div className="bg-purple-50 border border-purple-200 rounded-lg p-4">
              <p className="text-sm text-purple-600 font-medium">
                Total Investment
              </p>
              <p className="text-2xl font-bold text-purple-800">
                ₹{totalInvestment.toLocaleString('en-IN', {
                  maximumFractionDigits: 2,
                })}
              </p>
            </div>
          </div>

          {/* Results Table */}
          <div className="overflow-x-auto max-h-96 overflow-y-auto border border-gray-200 rounded-lg">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-gray-50 sticky top-0">
                <tr>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Symbol
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Stock Price
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Previous Buy Qty
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    New Buy Qty
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Total Quantity
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Sell Quantity
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Investment Amount
                  </th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {calculatedData.map((stock, idx) => {
                  const hasSellQty = (stock['Sell Quantity'] || 0) > 0
                  return (
                    <tr 
                      key={idx} 
                      className={`hover:bg-gray-50 ${hasSellQty ? 'bg-red-50' : ''}`}
                    >
                      <td className="px-4 py-2 text-sm font-medium text-gray-900">
                        {stock.Symbol || '-'}
                      </td>
                      <td className="px-4 py-2 text-sm text-gray-700">
                        ₹{parseFloat(stock['Stock Price'] || 0).toLocaleString('en-IN', {
                          maximumFractionDigits: 2,
                        })}
                      </td>
                      <td className="px-4 py-2 text-sm text-gray-700">
                        {stock['Previous Buy Quantity'] || 0}
                      </td>
                      <td className={`px-4 py-2 text-sm font-semibold ${hasSellQty ? 'text-gray-400' : 'text-green-600'}`}>
                        {stock['New Buy Quantity'] || 0}
                        {hasSellQty && <span className="text-xs text-gray-500 ml-1">(skipped)</span>}
                      </td>
                      <td className="px-4 py-2 text-sm font-semibold text-blue-600">
                        {stock['Total Quantity'] || 0}
                      </td>
                      <td className="px-4 py-2 text-sm font-semibold text-red-600">
                        {stock['Sell Quantity'] || 0}
                      </td>
                      <td className="px-4 py-2 text-sm text-gray-700">
                        ₹{parseFloat(stock['Investment Amount'] || 0).toLocaleString('en-IN', {
                          maximumFractionDigits: 2,
                        })}
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  )
}

export default SIPCalculator

