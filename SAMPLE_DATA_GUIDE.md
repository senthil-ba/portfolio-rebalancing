# Sample Data Guide

This guide helps you understand the expected format for Excel files.

## Previous Month Excel Format

| Rank | Index | Symbol | Stock Price | Sector | Momentum Score | Buy Quantity | Sell Quantity |
|------|-------|--------|-------------|--------|---------------|--------------|---------------|
| 1    | NIFTY | RELIANCE | 2500.50 | Energy | 85.5 | 10 | 0 |
| 2    | NIFTY | TCS | 3500.75 | IT | 82.3 | 8 | 0 |
| ... | ... | ... | ... | ... | ... | ... | ... |

**Notes:**
- Rank should be 1-20 (top 20 stocks)
- Buy Quantity and Sell Quantity should be numeric values
- Quantity = Buy Quantity - Sell Quantity (represents current holdings)

## Current Month Excel Format

| Rank | Index | Symbol | Stock Price | Sector | Momentum Score |
|------|-------|--------|-------------|--------|---------------|
| 1    | NIFTY | INFY | 1800.25 | IT | 88.2 |
| 2    | NIFTY | HDFC | 1650.00 | Finance | 87.5 |
| ... | ... | ... | ... | ... | ... |

**Notes:**
- Rank should be 1-50 (top 50 stocks)
- No Buy/Sell Quantity columns needed

## Generated Target Excel Format

| Rank | Index | Symbol | Stock Price | Sector | Momentum Score | Quantity | Buy Quantity | Sell Quantity |
|------|-------|--------|-------------|--------|---------------|----------|--------------|---------------|
| 1    | NIFTY | INFY | 1800.25 | IT | 88.2 | 15 | 15 | 0 |
| 2    | NIFTY | HDFC | 1650.00 | Finance | 87.5 | 18 | 18 | 0 |
| ... | ... | ... | ... | ... | ... | ... | ... | ... |

**Notes:**
- Quantity: Current holdings after rebalancing
- Buy Quantity: New stocks to buy (only for top 5 stocks)
- Sell Quantity: Stocks to sell (stocks from previous top 20 not in current top 50)

## Example Scenario

**Previous Month Top 20:**
- Stock A (Rank 1) - 10 quantity
- Stock B (Rank 2) - 8 quantity
- Stock C (Rank 3) - 5 quantity
- ... (17 more stocks)

**Current Month Top 50:**
- Stock X (Rank 1) - new
- Stock Y (Rank 2) - new
- Stock A (Rank 15) - still present
- Stock B - NOT in top 50 (will be sold)
- Stock C - NOT in top 50 (will be sold)

**Result:**
- Stock B: Sell Quantity = 8
- Stock C: Sell Quantity = 5
- Margin = (Stock B price × 8) + (Stock C price × 5)
- Stock X (Rank 1): Buy Quantity = margin/5 / Stock X price
- Stock Y (Rank 2): Buy Quantity = margin/5 / Stock Y price
- ... (top 5 stocks get equal margin distribution)
- Stock A (Rank 15): Buy Quantity = 0 (removed), Quantity = 10 (kept)

