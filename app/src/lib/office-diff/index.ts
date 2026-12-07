import { OfficeDocumentDiffResult } from '../../models/diff'
import { assertNever } from '../fatal-error'
import { diffExcelWorkbooks, parseExcelWorkbook } from './excel-parser'
import {
  diffPowerPointPresentations,
  parsePowerPointPresentation,
} from './powerpoint-parser'
import {
  getOfficeDocumentKind,
  isOfficeDocumentExtension,
  MaxOfficeDocumentBytes,
} from './types'
import { diffWordDocuments, parseWordDocument } from './word-parser'

export {
  getOfficeDocumentKind,
  isOfficeDocumentExtension,
  MaxOfficeDocumentBytes,
}

/**
 * Parse and diff two binary buffers representing a Microsoft Office document (Word, Excel, or PowerPoint), either `previousBuffer` or `currentBuffer` may be `null` for added or deleted files
 */
export async function diffOfficeDocuments(extension: string, previousBuffer: Buffer | null, currentBuffer: Buffer | null): Promise<OfficeDocumentDiffResult> {
  const kind = getOfficeDocumentKind(extension)
  if (kind === null) {
    throw new Error(`Unsupported document extension: ${extension}`)
  }

  if ((previousBuffer !== null && previousBuffer.length > MaxOfficeDocumentBytes) || (currentBuffer !== null && currentBuffer.length > MaxOfficeDocumentBytes)) {
    throw new Error('This Office document is too large to diff inline (exceeds 50 MB)!')
  }

  switch (kind) {
    case 'word': {
      const [prevDoc, currDoc] = await Promise.all([
        previousBuffer !== null && previousBuffer.length > 0 ? parseWordDocument(previousBuffer, extension) : Promise.resolve(null),
        currentBuffer !== null && currentBuffer.length > 0 ? parseWordDocument(currentBuffer, extension) : Promise.resolve(null),
      ])
      return diffWordDocuments(prevDoc, currDoc)
    }
    case 'excel': {
      const prevWb = previousBuffer !== null && previousBuffer.length > 0 ? parseExcelWorkbook(previousBuffer) : null
      const currWb = currentBuffer !== null && currentBuffer.length > 0 ? parseExcelWorkbook(currentBuffer) : null
      return diffExcelWorkbooks(prevWb, currWb)
    }
    case 'powerpoint': {
      const [prevPres, currPres] = await Promise.all([
        previousBuffer !== null && previousBuffer.length > 0 ? parsePowerPointPresentation(previousBuffer, extension) : Promise.resolve(null),
        currentBuffer !== null && currentBuffer.length > 0 ? parsePowerPointPresentation(currentBuffer, extension) : Promise.resolve(null),
      ])
      
      return diffPowerPointPresentations(prevPres, currPres)
    }
    default:
      return assertNever(kind, `Unknown Office document kind: ${kind}`)
  }
}
