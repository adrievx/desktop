import { OfficeDocumentKind } from '../../models/diff'

export const MaxOfficeDocumentBytes = 50 * 1024 * 1024

const wordExtensions = new Set(['.docx', '.docm', '.dotx', '.dotm', '.doc'])
const excelExtensions = new Set([
  '.xlsx',
  '.xlsm',
  '.xltx',
  '.xltm',
  '.xlsb',
  '.xls',
])
const powerPointExtensions = new Set([
  '.pptx',
  '.pptm',
  '.potx',
  '.potm',
  '.ppsx',
  '.ppsm',
  '.ppt',
])

const extensionToKind = new Map<string, OfficeDocumentKind>([
  ...Array.from(wordExtensions, ext => [ext, 'word'] as const),
  ...Array.from(excelExtensions, ext => [ext, 'excel'] as const),
  ...Array.from(powerPointExtensions, ext => [ext, 'powerpoint'] as const),
])

/** Return the Office document family for a file extension (e.g. `.docx`), or `null` if unsupported */
export function getOfficeDocumentKind(extension: string): OfficeDocumentKind | null {
  return extensionToKind.get(extension.toLowerCase()) ?? null
}

/** Whether the given file extension is a supported Office document */
export function isOfficeDocumentExtension(extension: string): boolean {
  return extensionToKind.has(extension.toLowerCase())
}

/** Normalized Word document block before diffing */
export type ParsedWordBlock = | {
  readonly kind: 'paragraph'
  readonly text: string
  readonly headingLevel?: number
  readonly isListItem?: boolean
} | {
  readonly kind: 'table'
  readonly rows: ReadonlyArray<ReadonlyArray<string>>
}

/** Named section of a parsed Word document */
export interface IParsedWordSection {
  readonly title: string
  readonly blocks: ReadonlyArray<ParsedWordBlock>
}

/** Parsed representation of a Word document */
export interface IParsedWordDocument {
  readonly sections: ReadonlyArray<IParsedWordSection>
}

/** Parsed cell value and optional formula in an Excel worksheet */
export interface IParsedExcelCell {
  readonly value: string
  readonly formula?: string
}

/** Parsed worksheet in an Excel workbook */
export interface IParsedExcelSheet {
  readonly name: string
  readonly columnCount: number
  readonly rows: ReadonlyArray<ReadonlyArray<IParsedExcelCell>>
  readonly truncatedRows?: boolean
  readonly truncatedColumns?: boolean
}

/** Parsed representation of an Excel workbook */
export interface IParsedExcelWorkbook {
  readonly sheets: ReadonlyArray<IParsedExcelSheet>
}

/** Parsed slide in a PowerPoint presentation */
export interface IParsedPowerPointSlide {
  readonly slideNumber: number
  readonly title: string
  readonly blocks: ReadonlyArray<ParsedWordBlock>
  readonly notes: ReadonlyArray<ParsedWordBlock>
}

/** Parsed representation of a PowerPoint presentation */
export interface IParsedPowerPointPresentation {
  readonly slides: ReadonlyArray<IParsedPowerPointSlide>
}
