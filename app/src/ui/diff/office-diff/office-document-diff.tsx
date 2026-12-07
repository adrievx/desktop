import * as React from 'react'
import * as Path from 'path'
import { assertNever } from '../../../lib/fatal-error'
import {
  IOfficeDocumentDiff,
  OfficeDocumentDiffResult,
  OfficeDocumentKind,
} from '../../../models/diff'
import { Repository } from '../../../models/repository'
import { AppFileStatusKind, FileChange } from '../../../models/status'
import { formatBytes } from '../../lib/bytes'
import { Checkbox, CheckboxValue } from '../../lib/checkbox'
import { getDefaultFileAction } from '../../lib/default-file-action'
import { LinkButton } from '../../lib/link-button'
import { RevealInFileManagerLabel } from '../../lib/context-menu'
import { ExcelDiffView } from './excel-diff-view'
import { PowerPointDiffView } from './powerpoint-diff-view'
import { WordDiffView } from './word-diff-view'

interface IOfficeDocumentDiffProps {
  readonly repository: Repository
  readonly file: FileChange
  readonly diff: IOfficeDocumentDiff
  readonly onOpenBinaryFile: (fullPath: string) => void
}

interface IOfficeDocumentDiffState {
  readonly changesOnly: boolean
}

function getKindLabel(kind: OfficeDocumentKind): string {
  switch (kind) {
    case 'word':
      return 'Word Document'
    case 'excel':
      return 'Excel Workbook'
    case 'powerpoint':
      return 'PowerPoint Presentation'
    default:
      return assertNever(kind, `Unknown Office document kind: ${kind}`)
  }
}

function formatDiffSummary(diff: OfficeDocumentDiffResult): string {
  switch (diff.documentKind) {
    case 'word': {
      const parts: Array<string> = []
      if (diff.addedCount > 0) {
        parts.push(`+${diff.addedCount} added`)
      }
      if (diff.removedCount > 0) {
        parts.push(`-${diff.removedCount} removed`)
      }
      if (diff.modifiedCount > 0) {
        parts.push(`${diff.modifiedCount} modified`)
      }
      return parts.length > 0 ? parts.join(' · ') : 'No text changes'
    }
    case 'excel': {
      const parts: Array<string> = []
      if (diff.addedSheetCount > 0) {
        parts.push(
          `+${diff.addedSheetCount} sheet${
            diff.addedSheetCount === 1 ? '' : 's'
          }`
        )
      }
      if (diff.removedSheetCount > 0) {
        parts.push(
          `-${diff.removedSheetCount} sheet${
            diff.removedSheetCount === 1 ? '' : 's'
          }`
        )
      }
      if (diff.changedCellCount > 0) {
        parts.push(
          `${diff.changedCellCount} cell${
            diff.changedCellCount === 1 ? '' : 's'
          } changed`
        )
      }
      return parts.length > 0 ? parts.join(' · ') : 'No cell changes'
    }
    case 'powerpoint': {
      const parts: Array<string> = []
      if (diff.addedSlideCount > 0) {
        parts.push(
          `+${diff.addedSlideCount} slide${
            diff.addedSlideCount === 1 ? '' : 's'
          }`
        )
      }
      if (diff.removedSlideCount > 0) {
        parts.push(
          `-${diff.removedSlideCount} slide${
            diff.removedSlideCount === 1 ? '' : 's'
          }`
        )
      }
      if (diff.modifiedSlideCount > 0) {
        parts.push(`${diff.modifiedSlideCount} modified`)
      }
      return parts.length > 0 ? parts.join(' · ') : 'No slide changes'
    }
    default:
      return assertNever(diff, `Unknown Office document diff: ${diff}`)
  }
}

function hasUnchangedContent(diff: OfficeDocumentDiffResult): boolean {
  switch (diff.documentKind) {
    case 'word':
      return diff.sections.some(s =>
        s.blocks.some(b => b.status === 'unchanged')
      )
    case 'excel':
      return diff.sheets.some(s => s.rows.some(r => r.status === 'unchanged'))
    case 'powerpoint':
      return diff.slides.some(s => s.status === 'unchanged')
    default:
      return assertNever(diff, `Unknown Office document diff: ${diff}`)
  }
}

/** Renders structured diffs for Microsoft Word, Excel, and PowerPoint files. */
export class OfficeDocumentDiff extends React.Component<
  IOfficeDocumentDiffProps,
  IOfficeDocumentDiffState
> {
  public constructor(props: IOfficeDocumentDiffProps) {
    super(props)
    this.state = {
      changesOnly: false,
    }
  }

  private onOpenExternal = () => {
    const fullPath = Path.join(this.props.repository.path, this.props.file.path)
    this.props.onOpenBinaryFile(fullPath)
  }

  private onChangesOnlyChanged = (event: React.FormEvent<HTMLInputElement>) => {
    this.setState({ changesOnly: event.currentTarget.checked })
  }

  public render() {
    const { diff } = this.props

    return (
      <div className="panel office-document" id="diff">
        {this.renderToolbar()}
        <div className="office-diff-body">
          {diff.isConflicted
            ? this.renderFallback(
                'This Office document has merge conflicts and cannot be diffed inline.'
              )
            : diff.error !== undefined
            ? this.renderFallback(diff.error)
            : diff.diff !== undefined
            ? this.renderStructuredDiff(diff.diff)
            : this.renderFallback('Unable to render Office document diff.')}
        </div>
      </div>
    )
  }

  private renderToolbar() {
    const { diff, file } = this.props
    const fullPath = Path.join(this.props.repository.path, file.path)
    const openLabel =
      getDefaultFileAction(fullPath) === 'reveal'
        ? RevealInFileManagerLabel
        : 'Open in external program'
    const canOpen = file.status.kind !== AppFileStatusKind.Deleted

    const sizeLabel =
      diff.previousSize !== undefined && diff.currentSize !== undefined
        ? `${formatBytes(diff.previousSize, 1)} → ${formatBytes(
            diff.currentSize,
            1
          )}`
        : diff.currentSize !== undefined
        ? formatBytes(diff.currentSize, 1)
        : diff.previousSize !== undefined
        ? `${formatBytes(diff.previousSize, 1)} (deleted)`
        : null

    const showChangesOnlyToggle =
      diff.diff !== undefined && hasUnchangedContent(diff.diff)

    return (
      <div className="office-diff-toolbar">
        <div className="office-diff-toolbar-left">
          <span className={`office-kind-badge is-${diff.documentKind}`}>
            {getKindLabel(diff.documentKind)}
          </span>
          {diff.diff !== undefined && (
            <span className="office-diff-summary">
              {formatDiffSummary(diff.diff)}
            </span>
          )}
          {sizeLabel !== null && (
            <span className="office-diff-size">{sizeLabel}</span>
          )}
        </div>
        <div className="office-diff-toolbar-right">
          {showChangesOnlyToggle && (
            <Checkbox
              label="Changes only"
              value={
                this.state.changesOnly ? CheckboxValue.On : CheckboxValue.Off
              }
              onChange={this.onChangesOnlyChanged}
            />
          )}
          {canOpen && (
            <LinkButton onClick={this.onOpenExternal}>{openLabel}</LinkButton>
          )}
        </div>
      </div>
    )
  }

  private renderFallback(message: string) {
    const canOpen = this.props.file.status.kind !== AppFileStatusKind.Deleted
    const fullPath = Path.join(this.props.repository.path, this.props.file.path)
    const label =
      getDefaultFileAction(fullPath) === 'reveal'
        ? RevealInFileManagerLabel
        : 'Open file in external program.'

    return (
      <div className="office-diff-fallback">
        <p>{message}</p>
        {canOpen && (
          <LinkButton onClick={this.onOpenExternal}>{label}</LinkButton>
        )}
      </div>
    )
  }

  private renderStructuredDiff(diff: OfficeDocumentDiffResult) {
    switch (diff.documentKind) {
      case 'word':
        return <WordDiffView diff={diff} changesOnly={this.state.changesOnly} />
      case 'excel':
        return (
          <ExcelDiffView diff={diff} changesOnly={this.state.changesOnly} />
        )
      case 'powerpoint':
        return (
          <PowerPointDiffView
            diff={diff}
            changesOnly={this.state.changesOnly}
          />
        )
      default:
        return assertNever(diff, `Unknown Office document diff: ${diff}`)
    }
  }
}
