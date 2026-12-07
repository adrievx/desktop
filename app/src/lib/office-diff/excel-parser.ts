import * as XLSX from 'xlsx'
import { diffArrays } from 'diff'
import {
  IOfficeExcelCellDiff,
  IOfficeExcelDiff,
  IOfficeExcelRowDiff,
  IOfficeExcelSheetDiff,
} from '../../models/diff'
import { pairHunkItems, textSimilarity } from './diff-utils'
import {
  IParsedExcelCell,
  IParsedExcelSheet,
  IParsedExcelWorkbook,
} from './types'

const MaxExcelRows = 2000
const MaxExcelColumns = 100

function formatCellValue(cell: XLSX.CellObject | undefined): IParsedExcelCell {
  if (cell === undefined) {
    return { value: '' }
  }

  const value = cell.w !== undefined ? cell.w : cell.v !== undefined && cell.v !== null ? String(cell.v) : ''
  const formula = cell.f ? `=${cell.f}` : undefined
  return formula !== undefined ? { value, formula } : { value }
}

/** Parse an Excel workbook (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlsb`, `.xls`) */
export function parseExcelWorkbook(buffer: Buffer): IParsedExcelWorkbook {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellFormula: true,
    cellNF: false,
    cellStyles: false,
    cellDates: true,
  })

  const sheets: Array<IParsedExcelSheet> = []

  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name]
    const ref = sheet?.['!ref']
    if (!sheet || !ref) {
      sheets.push({ name, columnCount: 0, rows: [] })
      continue
    }

    const range = XLSX.utils.decode_range(ref)
    const truncatedRows = range.e.r >= MaxExcelRows
    const truncatedColumns = range.e.c >= MaxExcelColumns
    const maxRow = Math.min(range.e.r, MaxExcelRows - 1)
    const maxCol = Math.min(range.e.c, MaxExcelColumns - 1)

    const rawRows: Array<Array<IParsedExcelCell>> = []
    let usedColCount = 0

    for (let r = 0; r <= maxRow; r++) {
      const rowCells: Array<IParsedExcelCell> = []
      let lastNonEmptyCol = -1
      for (let c = 0; c <= maxCol; c++) {
        const address = XLSX.utils.encode_cell({ r, c })
        const parsed = formatCellValue(sheet[address])
        rowCells.push(parsed)

        if (parsed.value !== '' || parsed.formula !== undefined) {
          lastNonEmptyCol = c
        }
      }

      if (lastNonEmptyCol >= 0) {
        usedColCount = Math.max(usedColCount, lastNonEmptyCol + 1)
      }
      
      rawRows.push(rowCells)
    }

    while (rawRows.length > 0 && rawRows[rawRows.length - 1].every(c => c.value === '' && c.formula === undefined)) {
      rawRows.pop()
    }

    const rows = rawRows.map(row => row.slice(0, usedColCount))

    sheets.push({
      name,
      columnCount: usedColCount,
      rows,
      ...(truncatedRows ? { truncatedRows: true } : undefined),
      ...(truncatedColumns ? { truncatedColumns: true } : undefined),
    })
  }

  return { sheets }
}

function serializeExcelRow(row: ReadonlyArray<IParsedExcelCell>): string {
  return JSON.stringify(row.map(c => [c.value, c.formula ?? '']))
}

function rowToText(row: ReadonlyArray<IParsedExcelCell>): string {
  return row.map(c => (c.formula ? `${c.value} ${c.formula}` : c.value)).join(' ')
}

function toSingleStatusRow(row: ReadonlyArray<IParsedExcelCell>, status: 'unchanged' | 'added' | 'removed', rowNumber: number, columnCount: number): IOfficeExcelRowDiff {
  const cells: Array<IOfficeExcelCellDiff> = []
  for (let c = 0; c < columnCount; c++) {
    const cell = row[c] ?? { value: '' }
    if (status === 'removed') {
      cells.push({
        colIndex: c,
        status,
        oldValue: cell.value,
        ...(cell.formula !== undefined ? { oldFormula: cell.formula } : undefined),
      })
    } 
    else if (status === 'added') {
      cells.push({
        colIndex: c,
        status,
        newValue: cell.value,
        ...(cell.formula !== undefined
          ? { newFormula: cell.formula }
          : undefined),
      })
    } 
    else {
      cells.push({
        colIndex: c,
        status,
        oldValue: cell.value,
        newValue: cell.value,
        ...(cell.formula !== undefined ? { oldFormula: cell.formula, newFormula: cell.formula } : undefined),
      })
    }
  }

  return {
    status,
    ...(status !== 'added' ? { oldRowNumber: rowNumber } : undefined),
    ...(status !== 'removed' ? { newRowNumber: rowNumber } : undefined),
    cells,
  }
}

function diffSingleSheet(name: string, oldSheet: IParsedExcelSheet | undefined, newSheet: IParsedExcelSheet | undefined): IOfficeExcelSheetDiff {
  const columnCount = Math.max(
    oldSheet?.columnCount ?? 0,
    newSheet?.columnCount ?? 0
  )

  if (oldSheet === undefined && newSheet !== undefined) {
    const rows = newSheet.rows.map((row, idx) => toSingleStatusRow(row, 'added', idx + 1, columnCount))
    const changedCellCount = newSheet.rows.reduce((sum, row) => sum + row.filter(c => c.value !== '' || c.formula !== undefined).length, 0)
    return {
      name,
      status: 'added',
      columnCount,
      rows,
      changedCellCount,
      truncatedRows: newSheet.truncatedRows,
      truncatedColumns: newSheet.truncatedColumns,
    }
  }

  if (oldSheet !== undefined && newSheet === undefined) {
    const rows = oldSheet.rows.map((row, idx) =>toSingleStatusRow(row, 'removed', idx + 1, columnCount))
    const changedCellCount = oldSheet.rows.reduce((sum, row) => sum + row.filter(c => c.value !== '' || c.formula !== undefined).length, 0)
    return {
      name,
      status: 'removed',
      columnCount,
      rows,
      changedCellCount,
      truncatedRows: oldSheet.truncatedRows,
      truncatedColumns: oldSheet.truncatedColumns,
    }
  }

  const oldRows = oldSheet?.rows ?? []
  const newRows = newSheet?.rows ?? []
  const oldKeys = oldRows.map(serializeExcelRow)
  const newKeys = newRows.map(serializeExcelRow)
  const changes = diffArrays(oldKeys, newKeys)

  const rowDiffs: Array<IOfficeExcelRowDiff> = []
  let oldIdx = 0
  let newIdx = 0
  let changedCellCount = 0

  for (let i = 0; i < changes.length; i++) {
    const part = changes[i]
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        rowDiffs.push({
          status: 'unchanged',
          oldRowNumber: oldIdx + 1,
          newRowNumber: newIdx + 1,
          cells: Array.from({ length: columnCount }, (_, c) => {
            const cell = newRows[newIdx][c] ?? { value: '' }
            return {
              colIndex: c,
              status: 'unchanged' as const,
              oldValue: cell.value,
              newValue: cell.value,
              ...(cell.formula !== undefined ? { oldFormula: cell.formula, newFormula: cell.formula } : undefined),
            }
          }),
        })
       
        oldIdx += 1
        newIdx += 1
      }

      continue
    }

    const removedRows: Array<{
      readonly rowNumber: number
      readonly row: ReadonlyArray<IParsedExcelCell>
    }> = []

    const addedRows: Array<{
      readonly rowNumber: number
      readonly row: ReadonlyArray<IParsedExcelCell>
    }> = []

    if (part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        removedRows.push({ rowNumber: oldIdx + 1, row: oldRows[oldIdx] })
        oldIdx += 1
      }

      const next = changes[i + 1]
      if (next?.added) {
        i += 1
        for (let k = 0; k < next.value.length; k++) {
          addedRows.push({ rowNumber: newIdx + 1, row: newRows[newIdx] })
          newIdx += 1
        }
      }
    } 
    else if (part.added) {
      for (let k = 0; k < part.value.length; k++) {
        addedRows.push({ rowNumber: newIdx + 1, row: newRows[newIdx] })
        newIdx += 1
      }
    }

    const paired = pairHunkItems(
      removedRows,
      addedRows,
      (r1, r2) => {
        if (removedRows.length === addedRows.length) {
          return Math.max(textSimilarity(rowToText(r1.row), rowToText(r2.row)), 0.3)
        }

        return textSimilarity(rowToText(r1.row), rowToText(r2.row))
      },
      0.2
    )

    for (const entry of paired) {
      if (entry.kind === 'removed') {
        rowDiffs.push(toSingleStatusRow(entry.oldItem.row, 'removed', entry.oldItem.rowNumber, columnCount))
        changedCellCount += entry.oldItem.row.filter(c => c.value !== '' || c.formula !== undefined).length
      } 
      else if (entry.kind === 'added') {
        rowDiffs.push(toSingleStatusRow(entry.newItem.row, 'added', entry.newItem.rowNumber, columnCount))
        changedCellCount += entry.newItem.row.filter(c => c.value !== '' || c.formula !== undefined).length
      } 
      else {
        const cells: Array<IOfficeExcelCellDiff> = []
        for (let c = 0; c < columnCount; c++) {
          const oldCell = entry.oldItem.row[c] ?? { value: '' }
          const newCell = entry.newItem.row[c] ?? { value: '' }
          const changed = oldCell.value !== newCell.value || oldCell.formula !== newCell.formula

          if (!changed) {
            cells.push({
              colIndex: c,
              status: 'unchanged',
              oldValue: oldCell.value,
              newValue: newCell.value,
              ...(newCell.formula !== undefined ? { oldFormula: oldCell.formula, newFormula: newCell.formula } : undefined),
            })
          } 
          else {
            changedCellCount += 1
            const cellStatus = oldCell.value === '' && oldCell.formula === undefined ? 'added' : newCell.value === '' && newCell.formula === undefined ? 'removed' : 'modified'
            cells.push({
              colIndex: c,
              status: cellStatus,
              oldValue: oldCell.value,
              newValue: newCell.value,
              ...(oldCell.formula !== undefined ? { oldFormula: oldCell.formula } : undefined),
              ...(newCell.formula !== undefined ? { newFormula: newCell.formula } : undefined),
            })
          }
        }

        rowDiffs.push({
          status: 'modified',
          oldRowNumber: entry.oldItem.rowNumber,
          newRowNumber: entry.newItem.rowNumber,
          cells,
        })
      }
    }
  }

  const hasChanges = rowDiffs.some(r => r.status !== 'unchanged')

  return {
    name,
    status: hasChanges ? 'modified' : 'unchanged',
    columnCount,
    rows: rowDiffs,
    changedCellCount,
    truncatedRows: oldSheet?.truncatedRows || newSheet?.truncatedRows,
    truncatedColumns: oldSheet?.truncatedColumns || newSheet?.truncatedColumns,
  }
}

/** Diff two parsed Excel workbooks into a {@link IOfficeExcelDiff} */
export function diffExcelWorkbooks(previous: IParsedExcelWorkbook | null, current: IParsedExcelWorkbook | null): IOfficeExcelDiff {
  const prevSheets = new Map((previous?.sheets ?? []).map(s => [s.name, s]))
  const currSheets = new Map((current?.sheets ?? []).map(s => [s.name, s]))

  const orderedNames: Array<string> = []
  const seen = new Set<string>()
  for (const sheet of current?.sheets ?? []) {
    orderedNames.push(sheet.name)
    seen.add(sheet.name)
  }

  for (const sheet of previous?.sheets ?? []) {
    if (!seen.has(sheet.name)) {
      orderedNames.push(sheet.name)
      seen.add(sheet.name)
    }
  }

  const sheets: Array<IOfficeExcelSheetDiff> = []
  let addedSheetCount = 0
  let removedSheetCount = 0
  let modifiedSheetCount = 0
  let changedCellCount = 0

  for (const name of orderedNames) {
    const sheetDiff = diffSingleSheet(name, prevSheets.get(name), currSheets.get(name))
    sheets.push(sheetDiff)
    changedCellCount += sheetDiff.changedCellCount

    if (sheetDiff.status === 'added') {
      addedSheetCount += 1
    } 
    else if (sheetDiff.status === 'removed') {
      removedSheetCount += 1
    } 
    else if (sheetDiff.status === 'modified') {
      modifiedSheetCount += 1
    }
  }

  return {
    documentKind: 'excel',
    sheets,
    addedSheetCount,
    removedSheetCount,
    modifiedSheetCount,
    changedCellCount,
  }
}
