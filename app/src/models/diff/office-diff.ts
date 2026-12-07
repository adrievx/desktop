/** Supported Microsoft Office document families */
export type OfficeDocumentKind = 'word' | 'excel' | 'powerpoint'

/** Diff status for an individual Office document item (block, row, cell, slide, sheet) */
export type OfficeDiffEntryStatus = | 'unchanged' | 'added' | 'removed' | 'modified'

/** Inline word/token diff segment kind */
export type OfficeTextSegmentKind = 'equal' | 'added' | 'removed'

/** An inline text diff segment for modified text */
export interface IOfficeTextSegment {
  readonly kind: OfficeTextSegmentKind
  readonly text: string
}

/** A cell diff inside a Word or PowerPoint table */
export interface IOfficeWordTableCellDiff {
  readonly status: OfficeDiffEntryStatus
  readonly oldValue?: string
  readonly newValue?: string
  readonly segments?: ReadonlyArray<IOfficeTextSegment>
}

/** A row diff inside a Word or PowerPoint table */
export interface IOfficeWordTableRowDiff {
  readonly status: OfficeDiffEntryStatus
  readonly cells: ReadonlyArray<IOfficeWordTableCellDiff>
}

/** A paragraph or table block inside a Word document or PowerPoint slide diff */
export type OfficeWordDiffBlock = | {
  readonly kind: 'paragraph'
  readonly status: OfficeDiffEntryStatus
  readonly headingLevel?: number
  readonly isListItem?: boolean
  readonly text?: string
  readonly segments?: ReadonlyArray<IOfficeTextSegment>
} | {
  readonly kind: 'table'
  readonly status: OfficeDiffEntryStatus
  readonly rows: ReadonlyArray<IOfficeWordTableRowDiff>
}

/** A named section of a Word document (Body, Headers, Footers, Footnotes, Comments) */
export interface IOfficeWordSectionDiff {
  readonly title: string
  readonly blocks: ReadonlyArray<OfficeWordDiffBlock>
}

/** Structured diff result for a Word document (.docx, .docm, .dotx, .dotm, .doc) */
export interface IOfficeWordDiff {
  readonly documentKind: 'word'
  readonly sections: ReadonlyArray<IOfficeWordSectionDiff>
  readonly addedCount: number
  readonly removedCount: number
  readonly modifiedCount: number
}

/** A cell diff inside an Excel worksheet row */
export interface IOfficeExcelCellDiff {
  readonly colIndex: number
  readonly status: OfficeDiffEntryStatus
  readonly oldValue?: string
  readonly newValue?: string
  readonly oldFormula?: string
  readonly newFormula?: string
}

/** A row diff inside an Excel worksheet */
export interface IOfficeExcelRowDiff {
  readonly status: OfficeDiffEntryStatus
  readonly oldRowNumber?: number
  readonly newRowNumber?: number
  readonly cells: ReadonlyArray<IOfficeExcelCellDiff>
}

/** A worksheet diff inside an Excel workbook */
export interface IOfficeExcelSheetDiff {
  readonly name: string
  readonly status: OfficeDiffEntryStatus
  readonly columnCount: number
  readonly rows: ReadonlyArray<IOfficeExcelRowDiff>
  readonly changedCellCount: number
  readonly truncatedRows?: boolean
  readonly truncatedColumns?: boolean
}

/** Structured diff result for an Excel workbook (.xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls) */
export interface IOfficeExcelDiff {
  readonly documentKind: 'excel'
  readonly sheets: ReadonlyArray<IOfficeExcelSheetDiff>
  readonly addedSheetCount: number
  readonly removedSheetCount: number
  readonly modifiedSheetCount: number
  readonly changedCellCount: number
}

/** A slide diff inside a PowerPoint presentation */
export interface IOfficePowerPointSlideDiff {
  readonly status: OfficeDiffEntryStatus
  readonly oldSlideNumber?: number
  readonly newSlideNumber?: number
  readonly title: string
  readonly blocks: ReadonlyArray<OfficeWordDiffBlock>
  readonly notes: ReadonlyArray<OfficeWordDiffBlock>
}

/** Structured diff result for a PowerPoint presentation (.pptx, .pptm, .potx, .potm, .ppsx, .ppsm, .ppt) */
export interface IOfficePowerPointDiff {
  readonly documentKind: 'powerpoint'
  readonly slides: ReadonlyArray<IOfficePowerPointSlideDiff>
  readonly addedSlideCount: number
  readonly removedSlideCount: number
  readonly modifiedSlideCount: number
}

/** Union of all structured Microsoft Office document diff payloads */
export type OfficeDocumentDiffResult = | IOfficeWordDiff | IOfficeExcelDiff | IOfficePowerPointDiff
