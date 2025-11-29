import { useState } from 'react'
import FileUpload from './components/FileUpload'
import RebalancingResults from './components/RebalancingResults'
import SIPCalculator from './components/SIPCalculator'
import { processRebalancing } from './utils/rebalancingLogic'

function App() {
  const [previousMonthData, setPreviousMonthData] = useState(null)
  const [currentMonthData, setCurrentMonthData] = useState(null)
  const [rebalancingResults, setRebalancingResults] = useState(null)
  const [activeTab, setActiveTab] = useState('rebalancing')

  const handlePreviousMonthUpload = (data) => {
    setPreviousMonthData(data)
    if (currentMonthData) {
      const results = processRebalancing(data, currentMonthData)
      setRebalancingResults(results)
    }
  }

  const handleCurrentMonthUpload = (data) => {
    setCurrentMonthData(data)
    if (previousMonthData) {
      const results = processRebalancing(previousMonthData, data)
      setRebalancingResults(results)
    }
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
      <div className="container mx-auto px-4 py-8">
        <header className="text-center mb-8">
          <h1 className="text-4xl font-bold text-gray-800 mb-2">
            Portfolio Rebalancing App
          </h1>
          <p className="text-gray-600">
            Monthly portfolio rebalancing made simple
          </p>
        </header>

        {/* Tabs */}
        <div className="flex justify-center mb-8">
          <div className="bg-white rounded-lg shadow-md p-1 inline-flex">
            <button
              onClick={() => setActiveTab('rebalancing')}
              className={`px-6 py-2 rounded-md font-medium transition-all ${
                activeTab === 'rebalancing'
                  ? 'bg-indigo-600 text-white'
                  : 'text-gray-600 hover:text-gray-800'
              }`}
            >
              Rebalancing
            </button>
            <button
              onClick={() => setActiveTab('sip')}
              className={`px-6 py-2 rounded-md font-medium transition-all ${
                activeTab === 'sip'
                  ? 'bg-indigo-600 text-white'
                  : 'text-gray-600 hover:text-gray-800'
              }`}
            >
              SIP Calculator
            </button>
          </div>
        </div>

        {activeTab === 'rebalancing' ? (
          <div className="max-w-7xl mx-auto">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
              <FileUpload
                title="Previous Month Excel"
                description="Upload previous month portfolio data"
                onFileUpload={handlePreviousMonthUpload}
                expectedColumns={[
                  'Rank',
                  'Index',
                  'Symbol',
                  'Stock Price',
                  'Sector',
                  'Momentum Score',
                  'Buy Quantity',
                  'Sell Quantity',
                ]}
              />
              <FileUpload
                title="Current Month Excel"
                description="Upload current month portfolio data"
                onFileUpload={handleCurrentMonthUpload}
                expectedColumns={[
                  'Rank',
                  'Index',
                  'Symbol',
                  'Stock Price',
                  'Sector',
                  'Momentum Score',
                ]}
              />
            </div>

            {rebalancingResults && (
              <RebalancingResults results={rebalancingResults} />
            )}
          </div>
        ) : (
          <div className="max-w-4xl mx-auto">
            <SIPCalculator />
          </div>
        )}
      </div>
    </div>
  )
}

export default App

