export function processRebalancing(previousMonthData, currentMonthData) {
  // Get top 20 from previous month
  const previousTop20 = previousMonthData
    .filter((row) => row.Rank && row.Rank <= 20)
    .sort((a, b) => a.Rank - b.Rank)

  // Get top 50 from current month
  const currentTop50 = currentMonthData
    .filter((row) => row.Rank && row.Rank <= 50)
    .sort((a, b) => a.Rank - b.Rank)

  // Create a set of symbols in current top 50 for quick lookup
  const currentTop50Symbols = new Set(
    currentTop50.map((row) => row.Symbol?.toString().trim().toUpperCase())
  )

  // Find stocks from previous top 20 that are NOT in current top 50
  const stocksToSell = []
  let totalMargin = 0

  previousTop20.forEach((stock) => {
    const symbol = stock.Symbol?.toString().trim().toUpperCase()
    if (!currentTop50Symbols.has(symbol)) {
      // Calculate quantity from previous month (Buy Quantity - Sell Quantity)
      const buyQty = parseFloat(stock['Buy Quantity']) || 0
      const sellQty = parseFloat(stock['Sell Quantity']) || 0
      const quantity = buyQty - sellQty

      if (quantity > 0) {
        const stockPrice = parseFloat(stock['Stock Price']) || 0
        const margin = stockPrice * quantity
        totalMargin += margin

        stocksToSell.push({
          ...stock,
          quantity: quantity,
          margin: margin,
        })
      }
    }
  })

  // Get current month's top N stocks where N = number of stocks to sell
  // If no stocks to sell, don't buy any
  const numberOfStocksToBuy = stocksToSell.length
  const currentTopN = numberOfStocksToBuy > 0 ? currentTop50.slice(0, numberOfStocksToBuy) : []

  // Create a set of symbols from previous top 20 for quick lookup
  const previousTop20Symbols = new Set(
    previousTop20.map((row) => row.Symbol?.toString().trim().toUpperCase())
  )

  // Distribute margin equally among top N stocks (where N = number of stocks sold)
  const marginPerStock = currentTopN.length > 0 ? totalMargin / currentTopN.length : 0

  // Build the result array - START WITH PREVIOUS MONTH'S TOP 20 AS BASE
  const results = []

  // Process each stock from previous month's top 20
  previousTop20.forEach((previousStock) => {
    const symbol = previousStock.Symbol?.toString().trim().toUpperCase()
    
    // Calculate current quantity from previous month
    const prevBuyQty = parseFloat(previousStock['Buy Quantity']) || 0
    const prevSellQty = parseFloat(previousStock['Sell Quantity']) || 0
    let quantity = prevBuyQty - prevSellQty
    let buyQuantity = 0
    let sellQuantity = 0

    // Check if this stock is in current month's top 50
    const currentStock = currentTop50.find(
      (s) => s.Symbol?.toString().trim().toUpperCase() === symbol
    )

    if (!currentStock) {
      // Stock is NOT in current top 50 - mark for selling
      sellQuantity = quantity
      quantity = 0 // After selling, quantity becomes 0
      
      // Use previous month's data for display
      results.push({
        Rank: null, // No rank in current month
        Index: previousStock.Index,
        Symbol: previousStock.Symbol,
        'Stock Price': previousStock['Stock Price'], // Use previous month price
        Sector: previousStock.Sector,
        'Momentum Score': previousStock['Momentum Score'],
        Quantity: quantity,
        'Buy Quantity': buyQuantity,
        'Sell Quantity': sellQuantity,
      })
    } else {
      // Stock IS in current top 50
      const isInTopN = currentTopN.some(
        (s) => s.Symbol?.toString().trim().toUpperCase() === symbol
      )

      if (isInTopN) {
        // Stock is in current top N (where N = number of stocks sold) - allocate margin for buying
        const stockPrice = parseFloat(currentStock['Stock Price']) || 1
        const additionalBuyQty = Math.floor(marginPerStock / stockPrice)
        buyQuantity = additionalBuyQty
        quantity += additionalBuyQty // Add to existing quantity
      } else {
        // Stock was in previous top 20, still in current top 50, but NOT in top N
        // Remove buy quantity (set to 0) - keep existing quantity
        buyQuantity = 0
      }

      // Use current month's data for display (updated prices, ranks, etc.)
      results.push({
        Rank: currentStock.Rank,
        Index: currentStock.Index,
        Symbol: currentStock.Symbol,
        'Stock Price': currentStock['Stock Price'], // Use current month price
        Sector: currentStock.Sector,
        'Momentum Score': currentStock['Momentum Score'],
        Quantity: quantity,
        'Buy Quantity': buyQuantity,
        'Sell Quantity': sellQuantity,
      })
    }
  })

  // Add current month's top N stocks that are NOT in previous top 20 (new stocks to buy)
  // N = number of stocks sold
  currentTopN.forEach((currentStock) => {
    const symbol = currentStock.Symbol?.toString().trim().toUpperCase()
    
    // Only add if not already in previous top 20
    if (!previousTop20Symbols.has(symbol)) {
      const stockPrice = parseFloat(currentStock['Stock Price']) || 1
      const buyQty = Math.floor(marginPerStock / stockPrice)
      
      results.push({
        Rank: currentStock.Rank,
        Index: currentStock.Index,
        Symbol: currentStock.Symbol,
        'Stock Price': currentStock['Stock Price'],
        Sector: currentStock.Sector,
        'Momentum Score': currentStock['Momentum Score'],
        Quantity: buyQty,
        'Buy Quantity': buyQty,
        'Sell Quantity': 0,
      })
    }
  })

  // Sort by Rank (nulls last, then by rank)
  results.sort((a, b) => {
    if (a.Rank === null && b.Rank === null) return 0
    if (a.Rank === null) return 1
    if (b.Rank === null) return -1
    return a.Rank - b.Rank
  })

  // Count actual stocks with buy quantity > 0 (dynamic count, not fixed 5)
  const actualStocksToBuy = results.filter((row) => (row['Buy Quantity'] || 0) > 0).length

  return {
    results,
    summary: {
      stocksToSell: stocksToSell.length,
      totalMargin: totalMargin,
      marginPerStock: marginPerStock,
      stocksToBuy: actualStocksToBuy, // Dynamic count based on actual buy quantities
    },
  }
}

