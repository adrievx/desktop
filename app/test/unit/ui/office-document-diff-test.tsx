import assert from 'node:assert'
import { describe, it } from 'node:test'
import * as React from 'react'

import { DiffType, IOfficeDocumentDiff } from '../../../src/models/diff'
import { Repository } from '../../../src/models/repository'
import {
  AppFileStatusKind,
  WorkingDirectoryFileChange,
} from '../../../src/models/status'
import { DiffSelection, DiffSelectionType } from '../../../src/models/diff'
import { OfficeDocumentDiff } from '../../../src/ui/diff/office-diff'
import { fireEvent, render, screen } from '../../helpers/ui/render'

const repo = new Repository('C:\\repo', 1, null, false)

function makeFile(filePath: string) {
  return new WorkingDirectoryFileChange(
    filePath,
    { kind: AppFileStatusKind.Modified },
    DiffSelection.fromInitialSelection(DiffSelectionType.All)
  )
}

describe('OfficeDocumentDiff', () => {
  it('renders a Word document diff with inline segments and Changes only toggle', () => {
    const diff: IOfficeDocumentDiff = {
      kind: DiffType.OfficeDocument,
      documentKind: 'word',
      previousSize: 1024,
      currentSize: 2048,
      diff: {
        documentKind: 'word',
        addedCount: 1,
        removedCount: 0,
        modifiedCount: 1,
        sections: [
          {
            title: 'Document Body',
            blocks: [
              {
                kind: 'paragraph',
                status: 'unchanged',
                text: 'Unchanged intro paragraph',
              },
              {
                kind: 'paragraph',
                status: 'modified',
                segments: [
                  { kind: 'equal', text: 'Hello ' },
                  { kind: 'removed', text: 'world' },
                  { kind: 'added', text: 'team' },
                ],
              },
              {
                kind: 'paragraph',
                status: 'added',
                text: 'Brand new closing line',
              },
            ],
          },
        ],
      },
    }

    render(
      <OfficeDocumentDiff
        repository={repo}
        file={makeFile('spec.docx')}
        diff={diff}
        onOpenBinaryFile={() => {}}
      />
    )

    assert.ok(screen.getByText('Word Document'))
    assert.ok(screen.getByText('Unchanged intro paragraph'))
    assert.ok(screen.getByText('Brand new closing line'))

    const toggle = screen.getByLabelText('Changes only')
    fireEvent.click(toggle)

    assert.equal(screen.queryByText('Unchanged intro paragraph'), null)
    assert.ok(screen.getByText('Brand new closing line'))
  })

  it('renders an Excel workbook diff with worksheet tabs and cell changes', () => {
    const diff: IOfficeDocumentDiff = {
      kind: DiffType.OfficeDocument,
      documentKind: 'excel',
      diff: {
        documentKind: 'excel',
        addedSheetCount: 0,
        removedSheetCount: 0,
        modifiedSheetCount: 2,
        changedCellCount: 2,
        sheets: [
          {
            name: 'First',
            status: 'modified',
            columnCount: 2,
            changedCellCount: 1,
            rows: [
              {
                status: 'modified',
                oldRowNumber: 1,
                newRowNumber: 1,
                cells: [
                  {
                    colIndex: 0,
                    status: 'unchanged',
                    oldValue: 'Revenue',
                    newValue: 'Revenue',
                  },
                  {
                    colIndex: 1,
                    status: 'modified',
                    oldValue: '100',
                    newValue: '200',
                    oldFormula: '=A1*10',
                    newFormula: '=A1*20',
                  },
                ],
              },
            ],
          },
          {
            name: 'Second',
            status: 'modified',
            columnCount: 1,
            changedCellCount: 1,
            rows: [
              {
                status: 'added',
                newRowNumber: 1,
                cells: [
                  {
                    colIndex: 0,
                    status: 'added',
                    newValue: 'Sheet two value',
                  },
                ],
              },
            ],
          },
        ],
      },
    }

    render(
      <OfficeDocumentDiff
        repository={repo}
        file={makeFile('budget.xlsx')}
        diff={diff}
        onOpenBinaryFile={() => {}}
      />
    )

    assert.ok(screen.getByText('Excel Workbook'))
    assert.ok(screen.getByText('− 100'))
    assert.ok(screen.getByText('+ 200'))

    const secondTab = screen.getByRole('tab', { name: /Second/ })
    fireEvent.click(secondTab)
    assert.ok(screen.getByText('Sheet two value'))
  })

  it('renders a PowerPoint presentation diff with slides and speaker notes', () => {
    const diff: IOfficeDocumentDiff = {
      kind: DiffType.OfficeDocument,
      documentKind: 'powerpoint',
      diff: {
        documentKind: 'powerpoint',
        addedSlideCount: 1,
        removedSlideCount: 0,
        modifiedSlideCount: 0,
        slides: [
          {
            status: 'added',
            newSlideNumber: 1,
            title: 'Launch Plan',
            blocks: [
              {
                kind: 'paragraph',
                status: 'added',
                isListItem: true,
                text: 'Milestone 1',
              },
            ],
            notes: [
              {
                kind: 'paragraph',
                status: 'added',
                text: 'Remember to demo live.',
              },
            ],
          },
        ],
      },
    }

    render(
      <OfficeDocumentDiff
        repository={repo}
        file={makeFile('deck.pptx')}
        diff={diff}
        onOpenBinaryFile={() => {}}
      />
    )

    assert.ok(screen.getByText('PowerPoint Presentation'))
    assert.ok(screen.getByText('Launch Plan'))
    assert.ok(screen.getByText('Milestone 1'))
    assert.ok(screen.getByText('Speaker Notes'))
    assert.ok(screen.getByText('Remember to demo live.'))
  })

  it('renders fallback error message when parsing fails', () => {
    const diff: IOfficeDocumentDiff = {
      kind: DiffType.OfficeDocument,
      documentKind: 'word',
      error: 'This document is password-protected.',
    }

    render(
      <OfficeDocumentDiff
        repository={repo}
        file={makeFile('secret.docx')}
        diff={diff}
        onOpenBinaryFile={() => {}}
      />
    )

    assert.ok(screen.getByText('This document is password-protected.'))
  })
})
