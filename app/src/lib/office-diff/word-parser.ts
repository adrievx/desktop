import { Element, Node } from '@xmldom/xmldom'
import { Unzipped } from 'fflate'
import WordExtractor from 'word-extractor'
import { diffWordBlocks } from './diff-utils'
import {
  getChildElements,
  getDescendantElements,
  getLocalName,
  isZipBuffer,
  parseOoxmlXml,
  unzipOoxmlXmlEntries,
} from './ooxml'
import {
  IParsedWordDocument,
  IParsedWordSection,
  ParsedWordBlock,
} from './types'
import { IOfficeWordDiff, IOfficeWordSectionDiff } from '../../models/diff'

function parseHeadingLevelFromStyleName(name: string): number | undefined {
  const lower = name.trim().toLowerCase()
  const match = /^heading\s*([1-6])$/.exec(lower)
  if (match) {
    return parseInt(match[1], 10)
  }

  if (lower === 'title') {
    return 1
  }
  
  if (lower === 'subtitle') {
    return 2
  }
  
  return undefined
}

function parseStyleHeadingMap(entries: Unzipped): ReadonlyMap<string, number> {
  const map = new Map<string, number>()
  const stylesDoc = parseOoxmlXml(entries, 'word/styles.xml')
  if (stylesDoc === null || stylesDoc.documentElement === null) {
    return map
  }

  const styles = getDescendantElements(stylesDoc.documentElement, 'style')
  for (const style of styles) {
    const styleId = style.getAttribute('w:styleId') ?? style.getAttribute('styleId')
    if (!styleId) {
      continue
    }

    const fromId = parseHeadingLevelFromStyleName(styleId)
    if (fromId !== undefined) {
      map.set(styleId, fromId)
      continue
    }

    const nameEl = getChildElements(style, 'name')[0]
    const nameVal = nameEl?.getAttribute('w:val') ?? nameEl?.getAttribute('val') ?? ''
    const fromName = parseHeadingLevelFromStyleName(nameVal)
    if (fromName !== undefined) {
      map.set(styleId, fromName)
    }
  }

  return map
}

function extractParagraphText(node: Node): string {
  let out = ''
  const visit = (current: Node) => {
    for (let child = current.firstChild; child !== null; child = child.nextSibling) {
      if (child.nodeType !== 1) {
        continue
      }

      const name = getLocalName(child)

      if (name === 'del' || name === 'delText' || name === 'instrText' || name === 'pPr' || name === 'rPr' || name === 'Fallback') {
        continue
      }

      if (name === 't') {
        out += child.textContent ?? ''
      } 
      else if (name === 'tab') {
        out += '\t'
      } 
      else if (name === 'br' || name === 'cr') {
        out += '\n'
      } 
      else if (name === 'noBreakHyphen') {
        out += '-'
      } 
      else {
        visit(child)
      }
    }
  }

  visit(node)
  return out
}

function extractParagraphBlock(pElement: Element, headingMap: ReadonlyMap<string, number>): ParsedWordBlock | null {
  const pPr = getChildElements(pElement, 'pPr')[0]
  let headingLevel: number | undefined
  let isListItem = false

  if (pPr !== undefined) {
    const pStyle = getChildElements(pPr, 'pStyle')[0]
    const styleId = pStyle?.getAttribute('w:val') ?? pStyle?.getAttribute('val') ?? ''

    if (styleId.length > 0) {
      headingLevel = headingMap.get(styleId) ?? parseHeadingLevelFromStyleName(styleId)
    }

    if (getChildElements(pPr, 'numPr').length > 0) {
      isListItem = true
    }
  }

  const text = extractParagraphText(pElement).trim()
  if (text.length === 0) {
    return null
  }

  return {
    kind: 'paragraph',
    text,
    ...(headingLevel !== undefined ? { headingLevel } : undefined),
    ...(isListItem ? { isListItem } : undefined),
  }
}

function extractTableBlock(tblElement: Element, headingMap: ReadonlyMap<string, number>): ParsedWordBlock | null {
  const rows: Array<ReadonlyArray<string>> = []

  for (const tr of getChildElements(tblElement, 'tr')) {
    const rowCells: Array<string> = []
    for (const tc of getChildElements(tr, 'tc')) {
      const cellParagraphs = extractBlocksFromContainer(tc, headingMap)
      const cellText = cellParagraphs.map(b => b.kind === 'paragraph' ? b.text : b.rows.map(r => r.join(' | ')).join('\n')).join('\n').trim()
      rowCells.push(cellText)
    }

    if (rowCells.length > 0) {
      rows.push(rowCells)
    }
  }

  if (rows.length === 0) {
    return null
  }

  return {
    kind: 'table',
    rows,
  }
}

function extractBlocksFromContainer(container: Node, headingMap: ReadonlyMap<string, number>): Array<ParsedWordBlock> {
  const blocks: Array<ParsedWordBlock> = []

  for (let child = container.firstChild; child !== null; child = child.nextSibling) {
    if (child.nodeType !== 1) {
      continue
    }

    const el = child as Element
    const name = getLocalName(el)
    if (name === 'p') {
      const block = extractParagraphBlock(el, headingMap)
      if (block !== null) {
        blocks.push(block)
      }
    } 
    else if (name === 'tbl') {
      const block = extractTableBlock(el, headingMap)
      if (block !== null) {
        blocks.push(block)
      }
    } 
    else if (name === 'sdt') {
      const sdtContent = getChildElements(el, 'sdtContent')[0]
      if (sdtContent !== undefined) {
        blocks.push(...extractBlocksFromContainer(sdtContent, headingMap))
      }
    } 
    else if (name === 'customXml' || name === 'ins') {
      blocks.push(...extractBlocksFromContainer(el, headingMap))
    }
  }

  return blocks
}

function extractNoteBlocks(entries: Unzipped, entryPath: string, itemTag: string, headingMap: ReadonlyMap<string, number>): ReadonlyArray<ParsedWordBlock> {
  const doc = parseOoxmlXml(entries, entryPath)
  if (doc === null || doc.documentElement === null) {
    return []
  }

  const blocks: Array<ParsedWordBlock> = []
  for (const item of getDescendantElements(doc.documentElement, itemTag)) {
    const type = item.getAttribute('w:type') ?? item.getAttribute('type')
    if (type === 'separator' || type === 'continuationSeparator') {
      continue
    }

    const itemBlocks = extractBlocksFromContainer(item, headingMap)
    if (itemTag === 'comment' && itemBlocks.length > 0) {
      const author = item.getAttribute('w:author') ?? item.getAttribute('author') ?? ''
      const prefix = author ? `[${author}] ` : ''
      const first = itemBlocks[0]
      if (first.kind === 'paragraph') {
        itemBlocks[0] = { ...first, text: `${prefix}${first.text}` }
      }
    }

    blocks.push(...itemBlocks)
  }

  return blocks
}

async function parseDocxBuffer(buffer: Buffer): Promise<IParsedWordDocument> {
  const entries = await unzipOoxmlXmlEntries(buffer)
  const headingMap = parseStyleHeadingMap(entries)

  const docXml = parseOoxmlXml(entries, 'word/document.xml')
  if (docXml === null || docXml.documentElement === null) {
    throw new Error('Missing word/document.xml in Word document.')
  }

  const bodyEl = getChildElements(docXml.documentElement, 'body')[0]
  const bodyBlocks = bodyEl !== undefined ? extractBlocksFromContainer(bodyEl, headingMap) : []

  const sections: Array<IParsedWordSection> = [
    { 
      title: 'Document Body', 
      blocks: bodyBlocks 
    },
  ]

  const collectPartBlocks = (pattern: RegExp) => {
    const matchingPaths = Object.keys(entries).filter(p => pattern.test(p)) .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
    const collected: Array<ParsedWordBlock> = []
    for (const entryPath of matchingPaths) {
      const xml = parseOoxmlXml(entries, entryPath)
      if (xml?.documentElement) {
        collected.push(...extractBlocksFromContainer(xml.documentElement, headingMap))
      }
    }

    return collected
  }

  const headers = collectPartBlocks(/^word\/header\d*\.xml$/i)
  if (headers.length > 0) {
    sections.push({ title: 'Headers', blocks: headers })
  }

  const footers = collectPartBlocks(/^word\/footer\d*\.xml$/i)
  if (footers.length > 0) {
    sections.push({ title: 'Footers', blocks: footers })
  }

  const footnotes = extractNoteBlocks(entries, 'word/footnotes.xml', 'footnote', headingMap)
  if (footnotes.length > 0) {
    sections.push({ 
      title: 'Footnotes', 
      blocks: footnotes 
    })
  }

  const endnotes = extractNoteBlocks(entries, 'word/endnotes.xml', 'endnote', headingMap)
  if (endnotes.length > 0) {
    sections.push({ title: 'Endnotes', blocks: endnotes })
  }

  const comments = extractNoteBlocks(entries, 'word/comments.xml', 'comment', headingMap)
  if (comments.length > 0) {
    sections.push({ title: 'Comments', blocks: comments })
  }

  return { sections }
}

function linesToParagraphBlocks(text: string): ReadonlyArray<ParsedWordBlock> {
  return text.split(/\r?\n/) .map(line => line.trim()) .filter(line => line.length > 0).map(line => ({ kind: 'paragraph' as const, text: line }))
}

async function parseLegacyDocBuffer(buffer: Buffer): Promise<IParsedWordDocument> {
  if (isZipBuffer(buffer)) {
    return parseDocxBuffer(buffer)
  }

  const extractor = new WordExtractor()
  const doc = await extractor.extract(buffer)

  const sections: Array<IParsedWordSection> = [
    {
      title: 'Document Body',
      blocks: linesToParagraphBlocks(doc.getBody({ 
        filterUnicode: false 
      })),
    },
  ]

  const headers = linesToParagraphBlocks(doc.getHeaders({ filterUnicode: false, includeFooters: false }))
  if (headers.length > 0) {
    sections.push({ title: 'Headers', blocks: headers })
  }

  const footers = linesToParagraphBlocks(doc.getFooters({ filterUnicode: false }))
  if (footers.length > 0) {
    sections.push({ title: 'Footers', blocks: footers })
  }

  const footnotes = linesToParagraphBlocks(doc.getFootnotes({ filterUnicode: false }))
  if (footnotes.length > 0) {
    sections.push({ title: 'Footnotes', blocks: footnotes })
  }

  const endnotes = linesToParagraphBlocks(doc.getEndnotes({ filterUnicode: false }))
  if (endnotes.length > 0) {
    sections.push({ title: 'Endnotes', blocks: endnotes })
  }

  const annotations = linesToParagraphBlocks(doc.getAnnotations({ filterUnicode: false }))
  if (annotations.length > 0) {
    sections.push({ title: 'Comments', blocks: annotations })
  }

  return { sections }
}

/** Parse a Word document (`.docx`, `.docm`, `.dotx`, `.dotm`, `.doc`) */
export async function parseWordDocument(buffer: Buffer, extension: string): Promise<IParsedWordDocument> {
  if (extension.toLowerCase() === '.doc') {
    return parseLegacyDocBuffer(buffer)
  }

  return parseDocxBuffer(buffer)
}

/** Diff two parsed Word documents into an {@link IOfficeWordDiff} */
export function diffWordDocuments(previous: IParsedWordDocument | null, current: IParsedWordDocument | null): IOfficeWordDiff {
  const prevSections = new Map((previous?.sections ?? []).map(s => [s.title, s.blocks]))
  const currSections = new Map((current?.sections ?? []).map(s => [s.title, s.blocks]))
  const orderedTitles = Array.from(new Set([...currSections.keys(), ...prevSections.keys()]))
  
  orderedTitles.sort((a, b) => {
    if (a === 'Document Body') {
      return -1
    }

    if (b === 'Document Body') {
      return 1
    }
    
    return 0
  })

  const sectionDiffs: Array<IOfficeWordSectionDiff> = []
  let addedCount = 0
  let removedCount = 0
  let modifiedCount = 0

  for (const title of orderedTitles) {
    const oldBlocks = prevSections.get(title) ?? []
    const newBlocks = currSections.get(title) ?? []
    const blocks = diffWordBlocks(oldBlocks, newBlocks)

    if (blocks.length === 0 && title !== 'Document Body') {
      continue
    }

    for (const block of blocks) {
      if (block.status === 'added') {
        addedCount += 1
      } 
      else if (block.status === 'removed') {
        removedCount += 1
      } 
      else if (block.status === 'modified') {
        modifiedCount += 1
      }
    }

    sectionDiffs.push({ 
      title, 
      blocks 
    })
  }

  return {
    documentKind: 'word',
    sections: sectionDiffs,
    addedCount,
    removedCount,
    modifiedCount,
  }
}
