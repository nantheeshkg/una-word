/** Utility functions used across Excel service modules. */

/**
 * Build header cell values so Excel never stores labels as numbers (especially date serials).
 * Example: the number 2025 in a date-formatted cell is day 2025 → 7/17/1905.
 * Leading apostrophe matches typing ' in the UI and forces a text cell; pair with numberFormat "@".
 */
export const buildExcelTextHeaderMatrix = (rows: unknown[][]): string[][] => {
    return rows.map(row =>
        row.map(cell => {
            if (cell === null || cell === undefined) return ''
            const s = String(cell).trim()
            if (s === '') return ''
            const cleaned = s.replace(/^'+/, '')
            return `'${cleaned}`
        }),
    )
}

/** 2D numberFormat matrix filled with "@" (text) for a range of size rows×cols. */
export const textNumberFormatMatrix = (rowCount: number, colCount: number): string[][] =>
    Array.from({ length: rowCount }, () => Array(colCount).fill('@'))

/**
 * Generate a UUID v4 string.
 */
export const generateUUID = (): string => {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
        const r = (Math.random() * 16) | 0
        const v = c === 'x' ? r : (r & 0x3) | 0x8
        return v.toString(16)
    })
}

/**
 * Check if a number format string looks like a date format.
 */
export const isDateFormat = (fmt: string): boolean => {
    if (!fmt || fmt === 'General' || fmt === '@') return false
    // Date formats typically contain d, m, y patterns (case-insensitive)
    const lower = fmt.toLowerCase()
    return /[dmy]/.test(lower) && !/[#0]/.test(lower)
}

/**
 * Convert an Excel serial number to a "MMM YYYY" date string (e.g. "Jan 2024").
 * Always uses a full 4-digit year with a space separator so the result matches
 * the period member names returned by the Una API.
 * Excel serial: days since 1899-12-30 (with the 1900 leap year bug).
 */
export const excelSerialToDateString = (serial: number, fmt: string): string => {
    // Excel epoch: Jan 0, 1900 = serial 1  (but Excel incorrectly treats 1900 as a leap year)
    const excelEpoch = new Date(Date.UTC(1899, 11, 30)) // Dec 30, 1899
    const msPerDay = 86400000
    const date = new Date(excelEpoch.getTime() + serial * msPerDay)

    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
    const month = months[date.getUTCMonth()]
    const year4 = String(date.getUTCFullYear())
    const day = String(date.getUTCDate()).padStart(2, '0')

    // DD-Mon style (e.g. "01-Jan-2024") — preserve day component
    const lower = fmt.toLowerCase()
    if (lower.includes('d') && lower.includes('mmm')) {
        return `${day}-${month}-${year4}`
    }

    // All month-year variants (MMM-YY, MMM-YYYY, MMM YY, MMM YYYY, etc.)
    // → normalise to "Jan 2024" so it matches Una API period member names
    return `${month} ${year4}`
}

/**
 * Expand a range like "A1:C3" into individual cell addresses
 */
export const expandRange = (rangeRef: string): string[] => {
    const ALPHA = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    const colToIndex = (col: string): number => {
        let idx = 0
        for (let i = 0; i < col.length; i++) {
            idx = idx * 26 + ALPHA.indexOf(col[i]) + 1
        }
        return idx
    }
    const indexToCol = (idx: number): string => {
        let col = ''
        while (idx > 0) {
            idx--
            col = ALPHA[idx % 26] + col
            idx = Math.floor(idx / 26)
        }
        return col
    }

    const parts = rangeRef.split(':')
    if (parts.length === 1) return [parts[0]]

    const startCol = parts[0].replace(/[0-9]/g, '')
    const startRow = parseInt(parts[0].replace(/[A-Za-z]/g, ''), 10)
    const endCol = parts[1].replace(/[0-9]/g, '')
    const endRow = parseInt(parts[1].replace(/[A-Za-z]/g, ''), 10)

    const cells: string[] = []
    for (let c = colToIndex(startCol); c <= colToIndex(endCol); c++) {
        for (let r = startRow; r <= endRow; r++) {
            cells.push(indexToCol(c) + r)
        }
    }
    return cells
}
