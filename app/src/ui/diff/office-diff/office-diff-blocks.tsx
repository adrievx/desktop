import * as React from 'react'
import classNames from 'classnames'
import {
  IOfficeTextSegment,
  IOfficeWordTableCellDiff,
  IOfficeWordTableRowDiff,
  OfficeWordDiffBlock,
} from '../../../models/diff'
import { Button } from '../../lib/button'

interface IInlineSegmentsProps {
  readonly segments: ReadonlyArray<IOfficeTextSegment>
}

/** Render inline word-level diff segments (`equal`, `added`, `removed`) */
export function InlineSegments(props: IInlineSegmentsProps) {
  return (
    <>
      {props.segments.map((seg, idx) => {
        if (seg.kind === 'equal') {
          return <React.Fragment key={idx}>{seg.text}</React.Fragment>
        }
        return (
          <span
            key={idx}
            className={
              seg.kind === 'added' ? 'office-inline-add' : 'office-inline-del'
            }
          >
            {seg.text}
          </span>
        )
      })}
    </>
  )
}

interface ICollapsedRunButtonProps {
  readonly runId: string
  readonly count: number
  readonly noun: string
  readonly onExpand: (runId: string) => void
}

class CollapsedRunButton extends React.Component<ICollapsedRunButtonProps> {
  private onClick = () => {
    this.props.onExpand(this.props.runId)
  }

  public render() {
    const label =
      this.props.count === 1
        ? `Show 1 unchanged ${this.props.noun}`
        : `Show ${this.props.count} unchanged ${this.props.noun}s`
    return (
      <div className="office-diff-collapsed-run">
        <Button onClick={this.onClick} type="button">
          {label}
        </Button>
      </div>
    )
  }
}

interface IOfficeDiffBlocksProps {
  readonly blocks: ReadonlyArray<OfficeWordDiffBlock>
  readonly changesOnly: boolean
  readonly emptyMessage?: string
}

interface IOfficeDiffBlocksState {
  readonly expandedRuns: ReadonlySet<string>
}

const ContextBlocksAroundChanges = 2
const MinCollapsedBlockRun = 4

function renderCellContent(cell: IOfficeWordTableCellDiff) {
  if (cell.segments !== undefined) {
    return <InlineSegments segments={cell.segments} />
  }
  if (cell.status === 'removed') {
    return cell.oldValue ?? ''
  }
  return cell.newValue ?? cell.oldValue ?? ''
}

function renderTableRow(row: IOfficeWordTableRowDiff, rowIdx: number) {
  return (
    <tr
      key={rowIdx}
      className={classNames('office-table-row', `status-${row.status}`)}
    >
      {row.cells.map((cell, cellIdx) => (
        <td
          key={cellIdx}
          className={classNames('office-table-cell', `status-${cell.status}`)}
        >
          {renderCellContent(cell)}
        </td>
      ))}
    </tr>
  )
}

function renderBlock(block: OfficeWordDiffBlock, idx: number) {
  if (block.kind === 'table') {
    return (
      <div
        key={idx}
        className={classNames(
          'office-diff-block',
          'is-table',
          `status-${block.status}`
        )}
      >
        <div className="office-diff-marker">
          {block.status === 'added'
            ? '+'
            : block.status === 'removed'
            ? '-'
            : block.status === 'modified'
            ? '~'
            : ' '}
        </div>
        <div className="office-diff-table-wrapper">
          <table className="office-word-table">
            <tbody>{block.rows.map(renderTableRow)}</tbody>
          </table>
        </div>
      </div>
    )
  }

  const marker =
    block.status === 'added'
      ? '+'
      : block.status === 'removed'
      ? '-'
      : block.status === 'modified'
      ? '~'
      : ' '

  const content =
    block.segments !== undefined ? (
      <InlineSegments segments={block.segments} />
    ) : (
      block.text ?? ''
    )

  return (
    <div
      key={idx}
      className={classNames(
        'office-diff-block',
        'is-paragraph',
        `status-${block.status}`,
        block.headingLevel !== undefined
          ? `is-heading-${block.headingLevel}`
          : undefined,
        block.isListItem ? 'is-list-item' : undefined
      )}
    >
      <div className="office-diff-marker" aria-hidden="true">
        {marker}
      </div>
      <div className="office-diff-block-content">
        {block.isListItem && (
          <span className="office-list-bullet" aria-hidden="true">
            •
          </span>
        )}
        <span className="office-paragraph-text">{content}</span>
      </div>
    </div>
  )
}

/**
 * Renders a sequence of Word/PowerPoint paragraph and table diff blocks with
 * optional context collapsing for long unchanged runs.
 */
export class OfficeDiffBlocks extends React.Component<
  IOfficeDiffBlocksProps,
  IOfficeDiffBlocksState
> {
  public constructor(props: IOfficeDiffBlocksProps) {
    super(props)
    this.state = {
      expandedRuns: new Set(),
    }
  }

  public componentDidUpdate(prevProps: IOfficeDiffBlocksProps) {
    if (prevProps.blocks !== this.props.blocks) {
      this.setState({ expandedRuns: new Set() })
    }
  }

  private onExpandRun = (runId: string) => {
    this.setState(prev => {
      const next = new Set(prev.expandedRuns)
      next.add(runId)
      return { expandedRuns: next }
    })
  }

  public render() {
    const { blocks, changesOnly, emptyMessage } = this.props

    if (blocks.length === 0) {
      return emptyMessage ? (
        <div className="office-diff-empty">{emptyMessage}</div>
      ) : null
    }

    const hasAnyChanges = blocks.some(b => b.status !== 'unchanged')
    if (changesOnly && !hasAnyChanges) {
      return (
        <div className="office-diff-empty">No changes in this section.</div>
      )
    }

    // Compute which unchanged blocks are near a changed block so context is kept.
    const keepUnchanged = new Array<boolean>(blocks.length).fill(false)
    if (!changesOnly) {
      if (!hasAnyChanges) {
        keepUnchanged.fill(true)
      } else {
        for (let i = 0; i < blocks.length; i++) {
          if (blocks[i].status !== 'unchanged') {
            const start = Math.max(0, i - ContextBlocksAroundChanges)
            const end = Math.min(
              blocks.length - 1,
              i + ContextBlocksAroundChanges
            )
            for (let k = start; k <= end; k++) {
              keepUnchanged[k] = true
            }
          }
        }
      }
    }

    const elements: Array<React.ReactNode> = []
    let i = 0
    while (i < blocks.length) {
      if (blocks[i].status !== 'unchanged' || keepUnchanged[i]) {
        elements.push(renderBlock(blocks[i], i))
        i += 1
        continue
      }

      const runStart = i
      while (
        i < blocks.length &&
        blocks[i].status === 'unchanged' &&
        !keepUnchanged[i]
      ) {
        i += 1
      }
      const runLength = i - runStart
      const runId = `${runStart}-${i}`

      if (
        !changesOnly &&
        (runLength < MinCollapsedBlockRun || this.state.expandedRuns.has(runId))
      ) {
        for (let k = runStart; k < i; k++) {
          elements.push(renderBlock(blocks[k], k))
        }
      } else if (!changesOnly) {
        elements.push(
          <CollapsedRunButton
            key={`run-${runId}`}
            runId={runId}
            count={runLength}
            noun="block"
            onExpand={this.onExpandRun}
          />
        )
      }
    }

    return <div className="office-diff-blocks">{elements}</div>
  }
}
