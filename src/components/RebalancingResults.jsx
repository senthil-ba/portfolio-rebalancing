import { useMemo } from 'react'
import ExcelJS from 'exceljs'

function RebalancingResults({ results }) {
  const { results: data, summary } = results

  const downloadExcel = async () => {
    const workbook = new ExcelJS.Workbook()
    const worksheet = workbook.addWorksheet('Rebalancing Strategy')

    // Define columns
    worksheet.columns = [
      { header: 'Rank', key: 'Rank', width: 10 },
      { header: 'Index', key: 'Index', width: 15 },
      { header: 'Symbol', key: 'Symbol', width: 15 },
      { header: 'Stock Price', key: 'Stock Price', width: 15 },
      { header: 'Sector', key: 'Sector', width: 20 },
      { header: 'Momentum Score', key: 'Momentum Score', width: 18 },
      { header: 'Quantity', key: 'Quantity', width: 12 },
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
    data.forEach((row) => {
      worksheet.addRow(row)
    })

    // Style rows with buy/sell quantities
    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return

      const buyQty = row.getCell('Buy Quantity').value || 0
      const sellQty = row.getCell('Sell Quantity').value || 0

      if (buyQty > 0) {
        row.getCell('Buy Quantity').fill = {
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
      row.getCell('Rank').alignment = { horizontal: 'center' }
      row.getCell('Stock Price').numFmt = '#,##0.00'
      row.getCell('Quantity').alignment = { horizontal: 'center' }
      row.getCell('Buy Quantity').alignment = { horizontal: 'center' }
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
    link.download = `Rebalancing_Strategy_${new Date().toISOString().split('T')[0]}.xlsx`
    link.click()
    window.URL.revokeObjectURL(url)
  }

  const stocksToBuy = useMemo(
    () => data.filter((row) => (row['Buy Quantity'] || 0) > 0),
    [data]
  )

  const stocksToSell = useMemo(
    () => data.filter((row) => (row['Sell Quantity'] || 0) > 0),
    [data]
  )

  return (
    <div className="bg-white rounded-lg shadow-lg p-6">
      <div className="flex justify-between items-center mb-6">
        <h2 className="text-2xl font-bold text-gray-800">
          Rebalancing Strategy Results
        </h2>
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

      {/* Summary Cards */}
      <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-6">
        <div className="bg-blue-50 border border-blue-200 rounded-lg p-4">
          <p className="text-sm text-blue-600 font-medium">Stocks to Sell</p>
          <p className="text-2xl font-bold text-blue-800">
            {summary.stocksToSell}
          </p>
        </div>
        <div className="bg-green-50 border border-green-200 rounded-lg p-4">
          <p className="text-sm text-green-600 font-medium">Stocks to Buy</p>
          <p className="text-2xl font-bold text-green-800">
            {summary.stocksToBuy}
          </p>
        </div>
        <div className="bg-purple-50 border border-purple-200 rounded-lg p-4">
          <p className="text-sm text-purple-600 font-medium">Total Margin</p>
          <p className="text-2xl font-bold text-purple-800">
            ₹{summary.totalMargin.toLocaleString('en-IN', {
              maximumFractionDigits: 2,
            })}
          </p>
        </div>
        <div className="bg-orange-50 border border-orange-200 rounded-lg p-4">
          <p className="text-sm text-orange-600 font-medium">Margin per Stock</p>
          <p className="text-2xl font-bold text-orange-800">
            ₹{summary.marginPerStock.toLocaleString('en-IN', {
              maximumFractionDigits: 2,
            })}
          </p>
        </div>
      </div>

      {/* Stocks to Sell */}
      {stocksToSell.length > 0 && (
        <div className="mb-6">
          <h3 className="text-lg font-semibold text-gray-800 mb-3">
            Stocks to Sell ({stocksToSell.length})
          </h3>
          <div className="overflow-x-auto">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-red-50">
                <tr>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Symbol
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Stock Price
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Quantity
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Sell Quantity
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Value
                  </th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {stocksToSell.map((stock, idx) => (
                  <tr key={idx} className="hover:bg-gray-50">
                    <td className="px-4 py-3 whitespace-nowrap text-sm font-medium text-gray-900">
                      {stock.Symbol}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      ₹{parseFloat(stock['Stock Price'] || 0).toLocaleString('en-IN', {
                        maximumFractionDigits: 2,
                      })}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      {stock.Quantity || 0}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm font-semibold text-red-600">
                      {stock['Sell Quantity'] || 0}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      ₹{(
                        parseFloat(stock['Stock Price'] || 0) *
                        parseFloat(stock['Sell Quantity'] || 0)
                      ).toLocaleString('en-IN', { maximumFractionDigits: 2 })}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Stocks to Buy */}
      {stocksToBuy.length > 0 && (
        <div className="mb-6">
          <h3 className="text-lg font-semibold text-gray-800 mb-3">
            Stocks to Buy ({stocksToBuy.length})
          </h3>
          <div className="overflow-x-auto">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-green-50">
                <tr>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Rank
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Symbol
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Stock Price
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Buy Quantity
                  </th>
                  <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                    Investment
                  </th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {stocksToBuy.map((stock, idx) => (
                  <tr key={idx} className="hover:bg-gray-50">
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      {stock.Rank || '-'}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm font-medium text-gray-900">
                      {stock.Symbol}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      ₹{parseFloat(stock['Stock Price'] || 0).toLocaleString('en-IN', {
                        maximumFractionDigits: 2,
                      })}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm font-semibold text-green-600">
                      {stock['Buy Quantity'] || 0}
                    </td>
                    <td className="px-4 py-3 whitespace-nowrap text-sm text-gray-700">
                      ₹{(
                        parseFloat(stock['Stock Price'] || 0) *
                        parseFloat(stock['Buy Quantity'] || 0)
                      ).toLocaleString('en-IN', { maximumFractionDigits: 2 })}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Full Results Table */}
      <div>
        <h3 className="text-lg font-semibold text-gray-800 mb-3">
          Complete Rebalancing Strategy
        </h3>
        <div className="overflow-x-auto max-h-96 overflow-y-auto border border-gray-200 rounded-lg">
          <table className="min-w-full divide-y divide-gray-200">
            <thead className="bg-gray-50 sticky top-0">
              <tr>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Rank
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Symbol
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Stock Price
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Sector
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Momentum Score
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Quantity
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Buy Qty
                </th>
                <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase tracking-wider">
                  Sell Qty
                </th>
              </tr>
            </thead>
            <tbody className="bg-white divide-y divide-gray-200">
              {data.map((row, idx) => (
                <tr
                  key={idx}
                  className={`hover:bg-gray-50 ${
                    (row['Buy Quantity'] || 0) > 0
                      ? 'bg-green-50'
                      : (row['Sell Quantity'] || 0) > 0
                      ? 'bg-red-50'
                      : ''
                  }`}
                >
                  <td className="px-4 py-2 text-sm text-gray-700">
                    {row.Rank || '-'}
                  </td>
                  <td className="px-4 py-2 text-sm font-medium text-gray-900">
                    {row.Symbol}
                  </td>
                  <td className="px-4 py-2 text-sm text-gray-700">
                    ₹{parseFloat(row['Stock Price'] || 0).toLocaleString('en-IN', {
                      maximumFractionDigits: 2,
                    })}
                  </td>
                  <td className="px-4 py-2 text-sm text-gray-700">
                    {row.Sector || '-'}
                  </td>
                  <td className="px-4 py-2 text-sm text-gray-700">
                    {row['Momentum Score'] || '-'}
                  </td>
                  <td className="px-4 py-2 text-sm text-gray-700">
                    {row.Quantity || 0}
                  </td>
                  <td className="px-4 py-2 text-sm font-semibold text-green-600">
                    {row['Buy Quantity'] || 0}
                  </td>
                  <td className="px-4 py-2 text-sm font-semibold text-red-600">
                    {row['Sell Quantity'] || 0}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  )
}

export default RebalancingResults

