import { useMemo, useState } from 'react'
import { Snackbar } from '../../components/ui/Snackbar'

const monthlyOptions = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
]

const reportColumns = [
  { key: 'Account_Number', label: 'Account Number' },
  { key: 'VPA_ID', label: 'VPA ID' },
  { key: 'Date_&_Time', label: 'Date & Time' },
  { key: 'Transaction_Amount', label: 'Transaction Amount' },
  { key: 'Transaction_Id', label: 'Transaction ID' },
  { key: 'RRN', label: 'RRN' },
]

const reportSeedData = [
  {
    Account_Number: '458702198764',
    VPA_ID: 'merchant01@idbi',
    timestamp: '2026-03-30T09:15:00',
    Transaction_Amount: 1250.0,
    Transaction_Id: 'TXN100001',
    RRN: '240300000001',
  },
  {
    Account_Number: '458702198764',
    VPA_ID: 'merchant01@idbi',
    timestamp: '2026-03-30T12:45:00',
    Transaction_Amount: 540.5,
    Transaction_Id: 'TXN100002',
    RRN: '240300000002',
  },
  {
    Account_Number: '562348901245',
    VPA_ID: 'merchant02@idbi',
    timestamp: '2026-03-28T16:10:00',
    Transaction_Amount: 899.99,
    Transaction_Id: 'TXN100003',
    RRN: '240300000003',
  },
  {
    Account_Number: '562348901245',
    VPA_ID: 'merchant02@idbi',
    timestamp: '2026-03-24T11:00:00',
    Transaction_Amount: 1999.0,
    Transaction_Id: 'TXN100004',
    RRN: '240300000004',
  },
  {
    Account_Number: '741256903184',
    VPA_ID: 'merchant03@idbi',
    timestamp: '2026-03-18T13:25:00',
    Transaction_Amount: 320.75,
    Transaction_Id: 'TXN100005',
    RRN: '240300000005',
  },
  {
    Account_Number: '741256903184',
    VPA_ID: 'merchant03@idbi',
    timestamp: '2026-03-09T08:30:00',
    Transaction_Amount: 1780.2,
    Transaction_Id: 'TXN100006',
    RRN: '240300000006',
  },
  {
    Account_Number: '896541230987',
    VPA_ID: 'merchant04@idbi',
    timestamp: '2026-02-21T17:40:00',
    Transaction_Amount: 4500.0,
    Transaction_Id: 'TXN100007',
    RRN: '240200000007',
  },
  {
    Account_Number: '896541230987',
    VPA_ID: 'merchant04@idbi',
    timestamp: '2026-02-11T10:05:00',
    Transaction_Amount: 265.0,
    Transaction_Id: 'TXN100008',
    RRN: '240200000008',
  },
  {
    Account_Number: '336789012456',
    VPA_ID: 'merchant05@idbi',
    timestamp: '2026-01-27T15:20:00',
    Transaction_Amount: 999.0,
    Transaction_Id: 'TXN100009',
    RRN: '240100000009',
  },
  {
    Account_Number: '336789012456',
    VPA_ID: 'merchant05@idbi',
    timestamp: '2026-01-06T09:55:00',
    Transaction_Amount: 150.0,
    Transaction_Id: 'TXN100010',
    RRN: '240100000010',
  },
]

function getTodayInputValue() {
  const today = new Date()
  const year = today.getFullYear()
  const month = String(today.getMonth() + 1).padStart(2, '0')
  const day = String(today.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

function formatInputDate(dateValue) {
  const year = dateValue.getFullYear()
  const month = String(dateValue.getMonth() + 1).padStart(2, '0')
  const day = String(dateValue.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

function formatDisplayDateTime(dateValue) {
  const date = new Date(dateValue)

  return new Intl.DateTimeFormat('en-IN', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    hour12: true,
  }).format(date)
}

function getMonthDateRange(monthName) {
  const monthIndex = monthlyOptions.indexOf(monthName)

  if (monthIndex < 0) {
    return null
  }

  const today = new Date()
  const currentYear = today.getFullYear()

  return {
    startDate: formatInputDate(new Date(currentYear, monthIndex, 1)),
    endDate: formatInputDate(new Date(currentYear, monthIndex + 1, 0)),
  }
}

function normalizeSeedRows(rows) {
  return rows.map((row) => ({
    ...row,
    Transaction_Amount: Number(row.Transaction_Amount ?? 0),
    'Date_&_Time': formatDisplayDateTime(row.timestamp),
  }))
}

function isRowWithinRange(row, startDate, endDate) {
  const rowDate = row.timestamp.slice(0, 10)
  return rowDate >= startDate && rowDate <= endDate
}

function getReportSummary(rows) {
  const totalAmount = rows.reduce((sum, row) => sum + Number(row.Transaction_Amount ?? 0), 0)

  return {
    row_count: rows.length,
    total_amount: totalAmount.toFixed(2),
  }
}

function escapeExcelCell(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function downloadReportRowsAsExcel(rows) {
  if (!rows.length) {
    return false
  }

  const tableHeaders = reportColumns
    .map((column) => `<th>${escapeExcelCell(column.label)}</th>`)
    .join('')

  const tableRows = rows
    .map(
      (row) =>
        `<tr>${reportColumns
          .map((column) => `<td>${escapeExcelCell(row?.[column.key] ?? '-')}</td>`)
          .join('')}</tr>`,
    )
    .join('')

  const htmlContent = `
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <head>
        <meta charset="UTF-8" />
      </head>
      <body>
        <table>
          <thead>
            <tr>${tableHeaders}</tr>
          </thead>
          <tbody>
            ${tableRows}
          </tbody>
        </table>
      </body>
    </html>
  `

  const blob = new Blob([htmlContent], {
    type: 'application/vnd.ms-excel;charset=utf-8;',
  })
  const downloadUrl = window.URL.createObjectURL(blob)
  const downloadLink = document.createElement('a')
  downloadLink.href = downloadUrl
  downloadLink.download = 'idbi-reports.xls'
  document.body.appendChild(downloadLink)
  downloadLink.click()
  document.body.removeChild(downloadLink)
  window.URL.revokeObjectURL(downloadUrl)
  return true
}

export function ReportsPage() {
  const allReportRows = useMemo(() => normalizeSeedRows(reportSeedData), [])
  const todayInputValue = useMemo(() => getTodayInputValue(), [])
  const currentMonthIndex = useMemo(() => new Date().getMonth(), [])
  const currentMonthName = monthlyOptions[currentMonthIndex]
  const initialRows = useMemo(
    () => allReportRows.filter((row) => isRowWithinRange(row, todayInputValue, todayInputValue)),
    [allReportRows, todayInputValue],
  )

  const [filterType, setFilterType] = useState('today')
  const [searchValue, setSearchValue] = useState('')
  const [monthlySelection, setMonthlySelection] = useState(currentMonthName)
  const [rowsPerPage, setRowsPerPage] = useState(10)
  const [currentPage, setCurrentPage] = useState(1)
  const [goToPageInput, setGoToPageInput] = useState('1')
  const [startDate, setStartDate] = useState(todayInputValue)
  const [endDate, setEndDate] = useState(todayInputValue)
  const [reportSummary, setReportSummary] = useState(() => getReportSummary(initialRows))
  const [reportRows, setReportRows] = useState(initialRows)
  const [snackbarState, setSnackbarState] = useState({
    open: false,
    message: '',
    autoClose: true,
    colorType: 'danger',
  })

  const applyDateRange = ({ nextStartDate, nextEndDate }) => {
    const nextRows = allReportRows.filter((row) =>
      isRowWithinRange(row, nextStartDate, nextEndDate),
    )

    setReportRows(nextRows)
    setReportSummary(getReportSummary(nextRows))
    setCurrentPage(1)
    setGoToPageInput('1')
  }

  const filteredRows = useMemo(() => {
    const term = searchValue.trim().toLowerCase()

    if (!term) {
      return reportRows
    }

    return reportRows.filter((row) =>
      reportColumns.some(({ key }) => String(row?.[key] ?? '').toLowerCase().includes(term)),
    )
  }, [reportRows, searchValue])

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / rowsPerPage))
  const activePage = Math.min(currentPage, totalPages)

  const paginatedRows = useMemo(() => {
    const startIndex = (activePage - 1) * rowsPerPage
    return filteredRows.slice(startIndex, startIndex + rowsPerPage)
  }, [activePage, filteredRows, rowsPerPage])

  const paginationItems = useMemo(() => {
    if (totalPages <= 5) {
      return Array.from({ length: totalPages }, (_, index) => index + 1)
    }

    if (activePage <= 3) {
      return [1, 2, 3, 'ellipsis', totalPages]
    }

    if (activePage >= totalPages - 2) {
      return [1, 'ellipsis', totalPages - 2, totalPages - 1, totalPages]
    }

    return [1, 'ellipsis-left', activePage, 'ellipsis-right', totalPages]
  }, [activePage, totalPages])

  const handlePageChange = (page) => {
    if (page < 1 || page > totalPages) {
      return
    }

    setCurrentPage(page)
    setGoToPageInput(String(page))
  }

  const handleGoToPageBlur = () => {
    const nextPage = Number(goToPageInput)

    if (Number.isNaN(nextPage)) {
      setGoToPageInput(String(activePage))
      return
    }

    handlePageChange(nextPage)
  }

  const handleTodaySelection = () => {
    setFilterType('today')
    setStartDate(todayInputValue)
    setEndDate(todayInputValue)
    setSearchValue('')
    applyDateRange({
      nextStartDate: todayInputValue,
      nextEndDate: todayInputValue,
    })
  }

  const handleCustomSubmit = () => {
    if (!startDate || !endDate) {
      setSnackbarState({
        open: true,
        message: 'Select both start date and end date',
        autoClose: true,
        colorType: 'warning',
      })
      return
    }

    if (startDate > endDate) {
      setSnackbarState({
        open: true,
        message: 'Start date cannot be after end date',
        autoClose: true,
        colorType: 'warning',
      })
      return
    }

    applyDateRange({
      nextStartDate: startDate,
      nextEndDate: endDate,
    })
  }

  const handleMonthlySubmit = () => {
    const monthDateRange = getMonthDateRange(monthlySelection)

    if (!monthDateRange) {
      setSnackbarState({
        open: true,
        message: 'Select a valid month',
        autoClose: true,
        colorType: 'warning',
      })
      return
    }

    setStartDate(monthDateRange.startDate)
    setEndDate(monthDateRange.endDate)
    setSearchValue('')
    applyDateRange({
      nextStartDate: monthDateRange.startDate,
      nextEndDate: monthDateRange.endDate,
    })
  }

  const handleDownloadAll = () => {
    const hasDownloaded = downloadReportRowsAsExcel(reportRows)

    if (!hasDownloaded) {
      setSnackbarState({
        open: true,
        message: 'No report data available to download',
        autoClose: true,
        colorType: 'warning',
      })
    }
  }

  return (
    <section className="portal-section reports-page">
      <Snackbar
        open={snackbarState.open}
        message={snackbarState.message}
        autoClose={snackbarState.autoClose}
        colorType={snackbarState.colorType}
        onClose={() =>
          setSnackbarState((current) => ({
            ...current,
            open: false,
          }))
        }
      />

      <h1 className="portal-section__title">Transaction Reports</h1>

      <div className="reports-filter-card">
        <p className="reports-filter-card__label">Select a Report Filter</p>
        <p className="reports-filter-card__note">
          Frontend preview mode is active. Report data is filtered locally without backend calls.
        </p>

        <div className="reports-filter-card__options">
          <label className="reports-radio">
            <input
              checked={filterType === 'today'}
              name="report-filter"
              type="radio"
              onChange={handleTodaySelection}
            />
            <span>Today</span>
          </label>

          <label className="reports-radio">
            <input
              checked={filterType === 'monthly'}
              name="report-filter"
              type="radio"
              onChange={() => setFilterType('monthly')}
            />
            <span>Monthly</span>
          </label>

          <label className="reports-radio">
            <input
              checked={filterType === 'custom'}
              name="report-filter"
              type="radio"
              onChange={() => setFilterType('custom')}
            />
            <span>Custom Range</span>
          </label>
        </div>

        {filterType !== 'today' ? (
          <div className="reports-filter-card__controls">
            {filterType === 'monthly' ? (
              <label className="reports-input-group reports-input-group--wide">
                <span>Monthly Range</span>
                <select
                  value={monthlySelection}
                  onChange={(event) => setMonthlySelection(event.target.value)}
                >
                  {monthlyOptions.map((option, index) => (
                    <option key={option} value={option} disabled={index > currentMonthIndex}>
                      {option}
                    </option>
                  ))}
                </select>
              </label>
            ) : (
              <>
                <label className="reports-input-group">
                  <span>Start Date</span>
                  <input
                    type="date"
                    value={startDate}
                    onChange={(event) => setStartDate(event.target.value)}
                  />
                </label>

                <label className="reports-input-group">
                  <span>End Date</span>
                  <input
                    type="date"
                    value={endDate}
                    onChange={(event) => setEndDate(event.target.value)}
                  />
                </label>
              </>
            )}

            <button
              className="reports-action-button"
              type="button"
              onClick={filterType === 'custom' ? handleCustomSubmit : handleMonthlySubmit}
            >
              Submit
            </button>
          </div>
        ) : null}
      </div>

      <div className="reports-table-card">
        <div className="reports-table-card__toolbar">
          <label className="reports-search">
            <input
              type="search"
              placeholder="Search here..."
              value={searchValue}
              onChange={(event) => {
                setSearchValue(event.target.value)
                setCurrentPage(1)
                setGoToPageInput('1')
              }}
            />
          </label>

          <div className="reports-summary">
            <span>Rows: {reportSummary.row_count}</span>
            <span>Total Amount: {reportSummary.total_amount}</span>
            <button
              className="reports-action-button reports-action-button--small"
              type="button"
              onClick={handleDownloadAll}
            >
              Download All
            </button>
          </div>
        </div>

        <div className="reports-table-wrapper">
          <table className="reports-table">
            <thead>
              <tr>
                <th>S. No.</th>
                {reportColumns.map((column) => (
                  <th key={column.key}>{column.label}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {paginatedRows.length ? (
                paginatedRows.map((row, index) => (
                  <tr key={`${row.Transaction_Id ?? 'row'}-${index}`}>
                    <td>{(activePage - 1) * rowsPerPage + index + 1}</td>
                    {reportColumns.map((column) => (
                      <td key={column.key}>{String(row?.[column.key] ?? '-')}</td>
                    ))}
                  </tr>
                ))
              ) : (
                <tr>
                  <td colSpan={reportColumns.length + 1} className="reports-table__empty">
                    No report data available.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>

        <div className="reports-table-card__footer">
          <div className="reports-table-card__meta">
            <span>Row per page</span>
            <select
              value={rowsPerPage}
              onChange={(event) => {
                setRowsPerPage(Number(event.target.value))
                setCurrentPage(1)
                setGoToPageInput('1')
              }}
            >
              <option value="5">5</option>
              <option value="10">10</option>
              <option value="15">15</option>
            </select>
            <span>Go to</span>
            <input
              type="text"
              value={goToPageInput}
              onChange={(event) => setGoToPageInput(event.target.value)}
              onBlur={handleGoToPageBlur}
              onKeyDown={(event) => {
                if (event.key === 'Enter') {
                  handleGoToPageBlur()
                }
              }}
            />
          </div>

          <div className="reports-pagination">
            <button
              type="button"
              aria-label="Previous page"
              onClick={() => handlePageChange(activePage - 1)}
              disabled={activePage === 1}
            >
              &lt;
            </button>

            {paginationItems.map((item, index) =>
              typeof item === 'number' ? (
                <button
                  key={`${item}-${index}`}
                  className={item === activePage ? 'is-active' : ''}
                  type="button"
                  onClick={() => handlePageChange(item)}
                >
                  {item}
                </button>
              ) : (
                <span key={`${item}-${index}`}>...</span>
              ),
            )}

            <button
              type="button"
              aria-label="Next page"
              onClick={() => handlePageChange(activePage + 1)}
              disabled={activePage === totalPages}
            >
              &gt;
            </button>
          </div>
        </div>
      </div>
    </section>
  )
}
