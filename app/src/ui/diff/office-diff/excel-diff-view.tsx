import * as React from 'react'
import classNames from 'classnames'
import {
  IOfficeExcelCellDiff,
  IOfficeExcelDiff,
  IOfficeExcelRowDiff,
  IOfficeExcelSheetDiff,
} from '../../../models/diff'
import { Button } from '../../lib/button'

interface ISheetTabProps {
  readonly sheet: IOfficeExcelSheetDiff
  readonly isActive: boolean
  readonly onSelect: (sheetName: string) => void
}

class SheetTab extends React.Component<ISheetTabProps> {
  private onClick = () => {
    this.props.onSelect(this.props.sheet.name)
  }

  public render() {
    const { sheet, isActive } = this.props
    const badge =
      sheet.status === 
        'added' ? '+'
        : sheet.status === 'removed' ? '−'
        : sheet.status === 'modified' ? `${sheet.changedCellCount}`
        : null

    return (
      <button
        type="button"
        role="tab"
        aria-selected={isActive}
        className={classNames('office-sheet-tab', `status-${sheet.status}`, {
          active: isActive,
        })}
        onClick={this.onClick}
      >
        <span className="office-sheet-tab-name">{sheet.name}</span>
        {badge !== null && (
          <span
            className={classNames(
              'office-sheet-badge',
              `status-${sheet.status}`
            )}
          >
            {badge}
          </span>
        )}
      </button>
    )
  }
}

interface ICollapsedRowsButtonProps {
  readonly runId: string
  readonly count: number
  readonly colSpan: number
  readonly onExpand: (runId: string) => void
}

class CollapsedRowsButton extends React.Component<ICollapsedRowsButtonProps> {
  private onClick = () => {
    this.props.onExpand(this.props.runId)
  }

  public render() {
    const label =
      this.props.count === 1
        ? 'Show 1 unchanged row'
        : `Show ${this.props.count} unchanged rows`
    return (
      <tr className="office-excel-collapsed-row">
        <td colSpan={this.props.colSpan}>
          <Button onClick={this.onClick} type="button">
            {label}
          </Button>
        </td>
      </tr>
    )
  }
}

function columnIndexToName(index: number): string {
  let n = index + 1
  let result = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    result = String.fromCharCode(65 + rem) + result
    n = Math.floor((n - 1) / 26)
  }
  return result
}

function renderExcelCell(cell: IOfficeExcelCellDiff) {
  if (cell.status === 'unchanged') {
    return (
      <td key={cell.colIndex} className="office-excel-cell status-unchanged">
        <span className="office-cell-value">{cell.newValue ?? ''}</span>
      </td>
    )
  }

  if (cell.status === 'added') {
    return (
      <td key={cell.colIndex} className="office-excel-cell status-added">
        <span className="office-cell-new">{cell.newValue ?? ''}</span>
        {cell.newFormula !== undefined && (
          <span className="office-cell-formula">{cell.newFormula}</span>
        )}
      </td>
    )
  }

  if (cell.status === 'removed') {
    return (
      <td key={cell.colIndex} className="office-excel-cell status-removed">
        <span className="office-cell-old">{cell.oldValue ?? ''}</span>
        {cell.oldFormula !== undefined && (
          <span className="office-cell-formula">{cell.oldFormula}</span>
        )}
      </td>
    )
  }

  const formulaChanged = cell.oldFormula !== cell.newFormula
  return (
    <td key={cell.colIndex} className="office-excel-cell status-modified">
      <div className="office-cell-diff-stack">
        {(cell.oldValue ?? '') !== '' && (
          <span className="office-cell-old">− {cell.oldValue}</span>
        )}
        {(cell.newValue ?? '') !== '' && (
          <span className="office-cell-new">+ {cell.newValue}</span>
        )}
        {formulaChanged && (
          <span className="office-cell-formula">
            {cell.oldFormula ?? '(none)'} → {cell.newFormula ?? '(none)'}
          </span>
        )}
      </div>
    </td>
  )
}

function renderExcelRow(row: IOfficeExcelRowDiff, idx: number) {
  const rowLabel =
    row.oldRowNumber !== undefined &&
    row.newRowNumber !== undefined &&
    row.oldRowNumber !== row.newRowNumber
      ? `${row.oldRowNumber}→${row.newRowNumber}`
      : `${row.newRowNumber ?? row.oldRowNumber ?? idx + 1}`

  return (
    <tr
      key={`${rowLabel}-${idx}`}
      className={classNames('office-excel-row', `status-${row.status}`)}
    >
      <th scope="row" className="office-excel-row-header">
        {rowLabel}
      </th>
      {row.cells.map(renderExcelCell)}
    </tr>
  )
}

interface IExcelDiffViewProps {
  readonly diff: IOfficeExcelDiff
  readonly changesOnly: boolean
}

interface IExcelDiffViewState {
  readonly activeSheetName: string
  readonly expandedRuns: ReadonlySet<string>
}

const ExcelContextRows = 2
const MinCollapsedExcelRows = 4

function getDefaultSheetName(diff: IOfficeExcelDiff): string {
  const firstChanged = diff.sheets.find(s => s.status !== 'unchanged')
  return firstChanged?.name ?? diff.sheets[0]?.name ?? ''
}

/** Renders a worksheet-tabbed grid diff for an Excel workbook. */
export class ExcelDiffView extends React.Component<
  IExcelDiffViewProps,
  IExcelDiffViewState
> {
  public constructor(props: IExcelDiffViewProps) {
    super(props)
    this.state = {
      activeSheetName: getDefaultSheetName(props.diff),
      expandedRuns: new Set(),
    }
  }

  public componentDidUpdate(prevProps: IExcelDiffViewProps) {
    if (prevProps.diff !== this.props.diff) {
      this.setState({
        activeSheetName: getDefaultSheetName(this.props.diff),
        expandedRuns: new Set(),
      })
    }
  }

  private onSelectSheet = (sheetName: string) => {
    this.setState({
      activeSheetName: sheetName,
      expandedRuns: new Set(),
    })
  }

  private onExpandRun = (runId: string) => {
    this.setState(prev => {
      const next = new Set(prev.expandedRuns)
      next.add(runId)
      return { expandedRuns: next }
    })
  }

  public render() {
    const { diff, changesOnly } = this.props

    if (diff.sheets.length === 0) {
      return (
        <div className="office-diff-empty">
          This workbook has no worksheets.
        </div>
      )
    }

    const activeSheet =
      diff.sheets.find(s => s.name === this.state.activeSheetName) ??
      diff.sheets[0]

    return (
      <div className="office-excel-diff">
        <div className="office-sheet-tabs" role="tablist">
          {diff.sheets.map(sheet => (
            <SheetTab
              key={sheet.name}
              sheet={sheet}
              isActive={sheet.name === activeSheet.name}
              onSelect={this.onSelectSheet}
            />
          ))}
        </div>

        {this.renderSheetBody(activeSheet, changesOnly)}
      </div>
    )
  }

  private renderSheetBody(sheet: IOfficeExcelSheetDiff, changesOnly: boolean) {
    if (sheet.rows.length === 0 || sheet.columnCount === 0) {
      return (
        <div className="office-diff-empty">
          Worksheet &ldquo;{sheet.name}&rdquo; is empty.
        </div>
      )
    }

    const hasChanges = sheet.rows.some(r => r.status !== 'unchanged')
    if (changesOnly && !hasChanges) {
      return (
        <div className="office-diff-empty">
          No cell changes in worksheet &ldquo;{sheet.name}&rdquo;.
        </div>
      )
    }

    const keepUnchanged = new Array<boolean>(sheet.rows.length).fill(false)
    if (!changesOnly) {
      if (!hasChanges) {
        keepUnchanged.fill(true)
      } else {
        for (let i = 0; i < sheet.rows.length; i++) {
          if (sheet.rows[i].status !== 'unchanged') {
            const start = Math.max(0, i - ExcelContextRows)
            const end = Math.min(sheet.rows.length - 1, i + ExcelContextRows)
            for (let k = start; k <= end; k++) {
              keepUnchanged[k] = true
            }
          }
        }
      }
    }

    const colSpan = sheet.columnCount + 1
    const bodyRows: Array<React.ReactNode> = []
    let i = 0
    while (i < sheet.rows.length) {
      if (sheet.rows[i].status !== 'unchanged' || keepUnchanged[i]) {
        bodyRows.push(renderExcelRow(sheet.rows[i], i))
        i += 1
        continue
      }

      const runStart = i
      while (
        i < sheet.rows.length &&
        sheet.rows[i].status === 'unchanged' &&
        !keepUnchanged[i]
      ) {
        i += 1
      }
      const runLength = i - runStart
      const runId = `${sheet.name}:${runStart}-${i}`

      if (
        !changesOnly &&
        (runLength < MinCollapsedExcelRows ||
          this.state.expandedRuns.has(runId))
      ) {
        for (let k = runStart; k < i; k++) {
          bodyRows.push(renderExcelRow(sheet.rows[k], k))
        }
      } else if (!changesOnly) {
        bodyRows.push(
          <CollapsedRowsButton
            key={`run-${runId}`}
            runId={runId}
            count={runLength}
            colSpan={colSpan}
            onExpand={this.onExpandRun}
          />
        )
      }
    }

    return (
      <div className="office-excel-sheet-container">
        {(sheet.truncatedRows || sheet.truncatedColumns) && (
          <div className="office-diff-notice">
            Large worksheet preview truncated to the first 2,000 rows and 100
            columns.
          </div>
        )}
        <div className="office-excel-grid-scroll">
          <table className="office-excel-grid">
            <thead>
              <tr>
                <th className="office-excel-corner" aria-label="Row" />
                {Array.from({ length: sheet.columnCount }, (_, colIdx) => (
                  <th
                    key={colIdx}
                    scope="col"
                    className="office-excel-col-header"
                  >
                    {columnIndexToName(colIdx)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>{bodyRows}</tbody>
          </table>
        </div>
      </div>
    )
  }
}
