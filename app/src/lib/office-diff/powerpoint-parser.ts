import { Element, Node } from '@xmldom/xmldom'
import { Unzipped } from 'fflate'
import { diffArrays } from 'diff'
import { parsePpt } from '@file-viewer/ppt/parser'
import type { PptShape, TextFrame } from '@file-viewer/ppt'
import {
  IOfficePowerPointDiff,
  IOfficePowerPointSlideDiff,
} from '../../models/diff'
import { diffWordBlocks, pairHunkItems, textSimilarity } from './diff-utils'
import {
  getChildElements,
  getDescendantElements,
  getLocalName,
  isZipBuffer,
  parseOoxmlXml,
  parseRelationships,
  unzipOoxmlXmlEntries,
} from './ooxml'
import {
  IParsedPowerPointPresentation,
  IParsedPowerPointSlide,
  ParsedWordBlock,
} from './types'

function extractDrawingParagraphText(pElement: Element): string {
  let out = ''
  const visit = (node: Node) => {
    for (let child = node.firstChild; child !== null; child = child.nextSibling) {
      if (child.nodeType !== 1) {
        continue
      }

      const name = getLocalName(child)
      if (name === 'pPr' || name === 'rPr' || name === 'Fallback') {
        continue
      }
      
      if (name === 't') {
        out += child.textContent ?? ''
      } 
      else if (name === 'br') {
        out += '\n'
      } 
      else {
        visit(child)
      }
    }
  }

  visit(pElement)
  return out.trim()
}

function extractDrawingParagraphs(txBody: Element, isTitleShape: boolean, isSubtitleShape: boolean): Array<ParsedWordBlock> {
  const blocks: Array<ParsedWordBlock> = []
  let isFirstParagraph = true

  for (const p of getChildElements(txBody, 'p')) {
    const text = extractDrawingParagraphText(p)
    if (text.length === 0) {
      continue
    }

    const pPr = getChildElements(p, 'pPr')[0]
    const lvlAttr = pPr?.getAttribute('lvl')
    const hasExplicitNoBullet = pPr !== undefined && getChildElements(pPr, 'buNone').length > 0
    const isListItem = !isTitleShape && !isSubtitleShape && !hasExplicitNoBullet && lvlAttr !== null && lvlAttr !== ''
    const headingLevel = isTitleShape && isFirstParagraph ? 1 : isSubtitleShape && isFirstParagraph ? 2 : undefined

    blocks.push({
      kind: 'paragraph',
      text,
      ...(headingLevel !== undefined ? { headingLevel } : undefined),
      ...(isListItem ? { isListItem: true } : undefined),
    })

    isFirstParagraph = false
  }

  return blocks
}

function extractDrawingTable(tblElement: Element): ParsedWordBlock | null {
  const rows: Array<ReadonlyArray<string>> = []
  for (const tr of getChildElements(tblElement, 'tr')) {
    const rowCells: Array<string> = []
    for (const tc of getChildElements(tr, 'tc')) {
      const txBody = getChildElements(tc, 'txBody')[0]
      const cellText =
        txBody !== undefined
          ? extractDrawingParagraphs(txBody, false, false)
              .map(b => (b.kind === 'paragraph' ? b.text : ''))
              .join('\n')
              .trim()
          : ''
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
    rows 
  }
}

function extractSlideTreeBlocks(spTree: Element, isNotesSlide: boolean): { title: string; blocks: Array<ParsedWordBlock> } {
  let title = ''
  const blocks: Array<ParsedWordBlock> = []

  const visitContainer = (container: Element) => {
    for (const child of getChildElements(container)) {
      const name = getLocalName(child)
      if (name === 'Fallback') {
        continue
      }

      if (name === 'grpSp') {
        visitContainer(child)
        continue
      }

      if (name === 'sp') {
        const nvSpPr = getChildElements(child, 'nvSpPr')[0]
        const nvPr = nvSpPr ? getChildElements(nvSpPr, 'nvPr')[0] : undefined
        const ph = nvPr ? getChildElements(nvPr, 'ph')[0] : undefined
        const phType = ph?.getAttribute('type') ?? ''
        
        if (isNotesSlide && (phType === 'sldNum' || phType === 'sldImg')) {
          continue
        }

        if (!isNotesSlide && phType === 'sldNum') {
          continue
        }

        const isTitle = phType === 'title' || phType === 'ctrTitle'
        const isSubtitle = phType === 'subTitle'
        const txBody = getChildElements(child, 'txBody')[0]
        if (txBody !== undefined) {
          const shapeBlocks = extractDrawingParagraphs(txBody, isTitle && !isNotesSlide, isSubtitle && !isNotesSlide)
          if (isTitle && title === '' && shapeBlocks.length > 0) {
            const first = shapeBlocks[0]
            if (first.kind === 'paragraph') {
              title = first.text
            }
          }

          blocks.push(...shapeBlocks)
        }
      } 
      else if (name === 'graphicFrame') {
        for (const tbl of getDescendantElements(child, 'tbl')) {
          const tableBlock = extractDrawingTable(tbl)
          if (tableBlock !== null) {
            blocks.push(tableBlock)
          }
        }
      }
    }
  }

  visitContainer(spTree)
  return { 
    title, 
    blocks 
  }
}

function getOrderedSlidePaths(entries: Unzipped): ReadonlyArray<string> {
  const presDoc = parseOoxmlXml(entries, 'ppt/presentation.xml')
  const rels = parseRelationships(entries, 'ppt/_rels/presentation.xml.rels', 'ppt')

  if (presDoc !== null && presDoc.documentElement !== null) {
    const sldIds = getDescendantElements(presDoc.documentElement, 'sldId')
    const ordered: Array<string> = []
    for (const sldId of sldIds) {
      const rId = sldId.getAttribute('r:id') ?? sldId.getAttribute('id') ?? ''
      const target = rels.get(rId)
      if (target && entries[target] !== undefined) {
        ordered.push(target)
      }
    }

    if (ordered.length > 0) {
      return ordered
    }
  }

  return Object.keys(entries).filter(p => /^ppt\/slides\/slide\d+\.xml$/i.test(p)).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
}

function getNotesSlidePath(entries: Unzipped, slidePath: string): string | null {
  const lastSlash = slidePath.lastIndexOf('/')
  const dir = lastSlash >= 0 ? slidePath.slice(0, lastSlash) : ''
  
  const fileName = lastSlash >= 0 ? slidePath.slice(lastSlash + 1) : slidePath
  const relsPath = dir ? `${dir}/_rels/${fileName}.rels` : `_rels/${fileName}.rels`

  const rels = parseRelationships(entries, relsPath, dir)
  for (const target of rels.values()) {
    if (/notesSlide\d+\.xml$/i.test(target) && entries[target] !== undefined) {
      return target
    }
  }

  return null
}

async function parsePptxBuffer(buffer: Buffer): Promise<IParsedPowerPointPresentation> {
  const entries = await unzipOoxmlXmlEntries(buffer)
  const slidePaths = getOrderedSlidePaths(entries)

  if (slidePaths.length === 0 && parseOoxmlXml(entries, 'ppt/presentation.xml') === null) {
    throw new Error('Missing presentation.xml!')
  }

  const slides: Array<IParsedPowerPointSlide> = []

  slidePaths.forEach((slidePath, idx) => {
    const slideDoc = parseOoxmlXml(entries, slidePath)
    if (slideDoc === null || slideDoc.documentElement === null) {
      return
    }

    const cSld = getChildElements(slideDoc.documentElement, 'cSld')[0]
    const spTree = cSld ? getChildElements(cSld, 'spTree')[0] : undefined
    const extracted = spTree !== undefined ? extractSlideTreeBlocks(spTree, false) : { title: '', blocks: [] }

    let notes: ReadonlyArray<ParsedWordBlock> = []
    const notesPath = getNotesSlidePath(entries, slidePath)
    if (notesPath !== null) {
      const notesDoc = parseOoxmlXml(entries, notesPath)
      const notesCSld = notesDoc?.documentElement ? getChildElements(notesDoc.documentElement, 'cSld')[0] : undefined
      
      const notesSpTree = notesCSld ? getChildElements(notesCSld, 'spTree')[0] : undefined
      if (notesSpTree !== undefined) {
        notes = extractSlideTreeBlocks(notesSpTree, true).blocks
      }
    }

    slides.push({
      slideNumber: idx + 1,
      title: extracted.title || `Slide ${idx + 1}`,
      blocks: extracted.blocks,
      notes,
    })
  })

  return { slides }
}

function extractLegacyTextFrameBlocks(frame: TextFrame, isTitle: boolean): Array<ParsedWordBlock> {
  const blocks: Array<ParsedWordBlock> = []
  frame.paragraphs.forEach((para, idx) => {
    const text = para.runs.map(r => r.text).join('').trim()
    if (text.length === 0) {
      return
    }

    blocks.push({
      kind: 'paragraph',
      text,
      ...(isTitle && idx === 0 ? { headingLevel: 1 } : undefined),
      ...(para.style.bulletEnabled ? { isListItem: true } : undefined),
    })
  })
  return blocks
}

function collectLegacyShapesText(shapes: ReadonlyArray<PptShape>, blocks: Array<ParsedWordBlock>, currentTitle: { value: string }): void {
  for (const shape of shapes) {
    if (shape.hidden) {
      continue
    }

    const placeholderType = shape.placeholder?.type
    const isTitle = placeholderType === 0 || placeholderType === 3

    if (shape.text !== undefined) {
      const shapeBlocks = extractLegacyTextFrameBlocks(shape.text, isTitle)
      if (isTitle && currentTitle.value === '' && shapeBlocks.length > 0) {
        const first = shapeBlocks[0]
        if (first.kind === 'paragraph') {
          currentTitle.value = first.text
        }
      }

      blocks.push(...shapeBlocks)
    }

    if (shape.children !== undefined && shape.children.length > 0) {
      collectLegacyShapesText(shape.children, blocks, currentTitle)
    }
  }
}

async function parseLegacyPptBuffer(buffer: Buffer): Promise<IParsedPowerPointPresentation> {
  if (isZipBuffer(buffer)) {
    return parsePptxBuffer(buffer)
  }

  const parsed = parsePpt(new Uint8Array(buffer))
  const slides: Array<IParsedPowerPointSlide> = parsed.slides.map(
    (slide, idx) => {
      const blocks: Array<ParsedWordBlock> = []
      const titleHolder = { value: '' }
      collectLegacyShapesText(slide.shapes, blocks, titleHolder)

      const notes: Array<ParsedWordBlock> = []
      for (const noteFrame of slide.notes ?? []) {
        notes.push(...extractLegacyTextFrameBlocks(noteFrame, false))
      }

      return {
        slideNumber: slide.displayNumber ?? idx + 1,
        title: titleHolder.value || slide.name || `Slide ${idx + 1}`,
        blocks,
        notes,
      }
    }
  )

  return { slides }
}

/** Parse a PowerPoint presentation (`.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, `.ppsm`, `.ppt`) */
export async function parsePowerPointPresentation(buffer: Buffer, extension: string): Promise<IParsedPowerPointPresentation> {
  if (extension.toLowerCase() === '.ppt') {
    return parseLegacyPptBuffer(buffer)
  }

  return parsePptxBuffer(buffer)
}

function slideSignature(slide: IParsedPowerPointSlide): string {
  return JSON.stringify({
    title: slide.title,
    blocks: slide.blocks,
    notes: slide.notes,
  })
}

function slideFlatText(slide: IParsedPowerPointSlide): string {
  const bodyText = slide.blocks.map(b => b.kind === 'paragraph' ? b.text : b.rows.map(r => r.join(' ')).join(' ')).join(' ')
  const notesText = slide.notes.map(b => b.kind === 'paragraph' ? b.text : b.rows.map(r => r.join(' ')).join(' ')).join(' ')
  return `${slide.title} ${bodyText} ${notesText}`.trim()
}

function slideSimilarity(a: IParsedPowerPointSlide, b: IParsedPowerPointSlide): number {
  const titleSim = a.title && b.title && a.title === b.title ? 0.45 : textSimilarity(a.title, b.title) * 0.4
  const bodySim = textSimilarity(slideFlatText(a), slideFlatText(b))
  return Math.max(titleSim, bodySim)
}

/** Diff two parsed PowerPoint presentations into a {@link IOfficePowerPointDiff} */
export function diffPowerPointPresentations(previous: IParsedPowerPointPresentation | null, current: IParsedPowerPointPresentation | null): IOfficePowerPointDiff {
  const oldSlides = previous?.slides ?? []
  const newSlides = current?.slides ?? []
  const oldKeys = oldSlides.map(slideSignature)
  const newKeys = newSlides.map(slideSignature)
  const changes = diffArrays(oldKeys, newKeys)

  const slideDiffs: Array<IOfficePowerPointSlideDiff> = []
  let oldIdx = 0
  let newIdx = 0
  let addedSlideCount = 0
  let removedSlideCount = 0
  let modifiedSlideCount = 0

  for (let i = 0; i < changes.length; i++) {
    const part = changes[i]
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        const oldSlide = oldSlides[oldIdx++]
        const newSlide = newSlides[newIdx++]

        slideDiffs.push({
          status: 'unchanged',
          oldSlideNumber: oldSlide.slideNumber,
          newSlideNumber: newSlide.slideNumber,
          title: newSlide.title,
          blocks: diffWordBlocks(oldSlide.blocks, newSlide.blocks),
          notes: diffWordBlocks(oldSlide.notes, newSlide.notes),
        })
      }

      continue
    }

    const removedSlides: Array<IParsedPowerPointSlide> = []
    const addedSlides: Array<IParsedPowerPointSlide> = []

    if (part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        removedSlides.push(oldSlides[oldIdx++])
      }

      const next = changes[i + 1]
      if (next?.added) {
        i += 1
        for (let k = 0; k < next.value.length; k++) {
          addedSlides.push(newSlides[newIdx++])
        }
      }
    } 
    else if (part.added) {
      for (let k = 0; k < part.value.length; k++) {
        addedSlides.push(newSlides[newIdx++])
      }
    }

    const paired = pairHunkItems(
      removedSlides,
      addedSlides,
      (s1, s2) => {
        if (removedSlides.length === 1 && addedSlides.length === 1) {
          return Math.max(slideSimilarity(s1, s2), 0.25)
        }
        return slideSimilarity(s1, s2)
      },
      0.2
    )

    for (const entry of paired) {
      if (entry.kind === 'removed') {
        removedSlideCount += 1
        slideDiffs.push({
          status: 'removed',
          oldSlideNumber: entry.oldItem.slideNumber,
          title: entry.oldItem.title,
          blocks: diffWordBlocks(entry.oldItem.blocks, []),
          notes: diffWordBlocks(entry.oldItem.notes, []),
        })
      } 
      else if (entry.kind === 'added') {
        addedSlideCount += 1
        slideDiffs.push({
          status: 'added',
          newSlideNumber: entry.newItem.slideNumber,
          title: entry.newItem.title,
          blocks: diffWordBlocks([], entry.newItem.blocks),
          notes: diffWordBlocks([], entry.newItem.notes),
        })
      } 
      else {
        modifiedSlideCount += 1
        slideDiffs.push({
          status: 'modified',
          oldSlideNumber: entry.oldItem.slideNumber,
          newSlideNumber: entry.newItem.slideNumber,
          title: entry.newItem.title,
          blocks: diffWordBlocks(entry.oldItem.blocks, entry.newItem.blocks),
          notes: diffWordBlocks(entry.oldItem.notes, entry.newItem.notes),
        })
      }
    }
  }

  return {
    documentKind: 'powerpoint',
    slides: slideDiffs,
    addedSlideCount,
    removedSlideCount,
    modifiedSlideCount,
  }
}
