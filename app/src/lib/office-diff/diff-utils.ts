import { diffArrays, diffWordsWithSpace } from 'diff'
import {
  IOfficeTextSegment,
  IOfficeWordTableCellDiff,
  IOfficeWordTableRowDiff,
  OfficeWordDiffBlock,
} from '../../models/diff'
import { ParsedWordBlock } from './types'

/** Compute inline word-level diff segments between two strings. */
export function diffWordsInline(oldText: string, newText: string): ReadonlyArray<IOfficeTextSegment> {
  if (oldText === newText) {
    return oldText.length > 0 ? [{ kind: 'equal', text: oldText }] : []
  }

  const changes = diffWordsWithSpace(oldText, newText)
  return changes.map(change => ({
    kind: change.added ? 'added' : change.removed ? 'removed' : 'equal',
    text: change.value,
  }))
}

/** Compute token-level Jaccard/Dice similarity in `[0, 1]` between two strings */
export function textSimilarity(a: string, b: string): number {
  const normA = a.trim().toLowerCase()
  const normB = b.trim().toLowerCase()
  if (normA === normB) {
    return 1
  }
  if (normA.length === 0 || normB.length === 0) {
    return 0
  }

  const tokensA = normA.split(/\s+/)
  const tokensB = normB.split(/\s+/)
  const countsB = new Map<string, number>()
  for (const t of tokensB) {
    countsB.set(t, (countsB.get(t) ?? 0) + 1)
  }

  let matches = 0
  for (const t of tokensA) {
    const remaining = countsB.get(t) ?? 0
    if (remaining > 0) {
      matches += 1
      countsB.set(t, remaining - 1)
    }
  }

  return (2 * matches) / (tokensA.length + tokensB.length)
}

export type PairedChange<T> =
  | { readonly kind: 'removed'; readonly oldItem: T }
  | { readonly kind: 'added'; readonly newItem: T }
  | { readonly kind: 'modified'; readonly oldItem: T; readonly newItem: T }

/**
 * Pair removed and added items within a single contiguous change hunk when they are sufficiently similar, preserving relative order
 */
export function pairHunkItems<T>(removed: ReadonlyArray<T>, added: ReadonlyArray<T>, scoreFn: (oldItem: T, newItem: T) => number, minScore: number): ReadonlyArray<PairedChange<T>> {
  if (removed.length === 0) {
    return added.map(newItem => ({ kind: 'added', newItem }))
  }

  if (added.length === 0) {
    return removed.map(oldItem => ({ kind: 'removed', oldItem }))
  }

  if (removed.length === 1 && added.length === 1) {
    const score = scoreFn(removed[0], added[0])
    if (score >= minScore) {
      return [{ kind: 'modified', oldItem: removed[0], newItem: added[0] }]
    }
  }

  const matchedAddedForRemoved = new Map<number, number>()
  const usedRemoved = new Set<number>()
  const usedAdded = new Set<number>()

  const candidates: Array<{ ri: number; ai: number; score: number }> = []
  for (let ri = 0; ri < removed.length; ri++) {
    for (let ai = 0; ai < added.length; ai++) {
      const score = scoreFn(removed[ri], added[ai])
      if (score >= minScore) {
        candidates.push({ ri, ai, score })
      }
    }
  }

  candidates.sort((a, b) => b.score - a.score || a.ri - b.ri || a.ai - b.ai)

  for (const c of candidates) {
    if (usedRemoved.has(c.ri) || usedAdded.has(c.ai)) {
      continue
    }

    let crossesExisting = false
    for (const [prevRi, prevAi] of matchedAddedForRemoved) {
      if ((c.ri < prevRi && c.ai > prevAi) || (c.ri > prevRi && c.ai < prevAi)) {
        crossesExisting = true
        break
      }
    }

    if (crossesExisting) {
      continue
    }
    
    usedRemoved.add(c.ri)
    usedAdded.add(c.ai)
    matchedAddedForRemoved.set(c.ri, c.ai)
  }

  const result: Array<PairedChange<T>> = []
  let nextAddedIdx = 0

  for (let ri = 0; ri < removed.length; ri++) {
    const pairedAi = matchedAddedForRemoved.get(ri)
    if (pairedAi === undefined) {
      result.push({ kind: 'removed', oldItem: removed[ri] })
      continue
    }

    while (nextAddedIdx < pairedAi) {
      if (!usedAdded.has(nextAddedIdx)) {
        result.push({ kind: 'added', newItem: added[nextAddedIdx] })
      }
      nextAddedIdx += 1
    }

    result.push({
      kind: 'modified',
      oldItem: removed[ri],
      newItem: added[pairedAi],
    })

    nextAddedIdx = pairedAi + 1
  }

  while (nextAddedIdx < added.length) {
    if (!usedAdded.has(nextAddedIdx)) {
      result.push({ kind: 'added', newItem: added[nextAddedIdx] })
    }

    nextAddedIdx += 1
  }

  return result
}

function blockKey(block: ParsedWordBlock): string {
  if (block.kind === 'paragraph') {
    return `p:${block.headingLevel ?? 0}:${block.isListItem ? 1 : 0}:${block.text}`
  }
  return `t:${JSON.stringify(block.rows)}`
}

function blockText(block: ParsedWordBlock): string {
  if (block.kind === 'paragraph') {
    return block.text
  }
  return block.rows.map(r => r.join(' ')).join(' ')
}

function tableSimilarity(a: ReadonlyArray<ReadonlyArray<string>>, b: ReadonlyArray<ReadonlyArray<string>>): number {
  const flatA = a.map(r => r.join(' ')).join(' ')
  const flatB = b.map(r => r.join(' ')).join(' ')
  const textScore = textSimilarity(flatA, flatB)
  return Math.max(textScore, 0.25)
}

function blockSimilarity(a: ParsedWordBlock, b: ParsedWordBlock): number {
  if (a.kind !== b.kind) {
    return 0
  }

  if (a.kind === 'table' && b.kind === 'table') {
    return tableSimilarity(a.rows, b.rows)
  }
  
  return textSimilarity(blockText(a), blockText(b))
}

function diffTableBlocks(oldRows: ReadonlyArray<ReadonlyArray<string>>, newRows: ReadonlyArray<ReadonlyArray<string>>): ReadonlyArray<IOfficeWordTableRowDiff> {
  const oldKeys = oldRows.map(r => JSON.stringify(r))
  const newKeys = newRows.map(r => JSON.stringify(r))
  const changes = diffArrays(oldKeys, newKeys)

  const rowDiffs: Array<IOfficeWordTableRowDiff> = []
  let oldIdx = 0
  let newIdx = 0

  for (let i = 0; i < changes.length; i++) {
    const part = changes[i]
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        const row = newRows[newIdx++]
        oldIdx++
        rowDiffs.push({
          status: 'unchanged',
          cells: row.map(value => ({ status: 'unchanged', newValue: value })),
        })
      }
      continue
    }

    const removedRows: Array<ReadonlyArray<string>> = []
    const addedRows: Array<ReadonlyArray<string>> = []

    if (part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        removedRows.push(oldRows[oldIdx++])
      }

      const next = changes[i + 1]
      if (next?.added) {
        i++
        for (let k = 0; k < next.value.length; k++) {
          addedRows.push(newRows[newIdx++])
        }
      }
    } 
    else if (part.added) {
      for (let k = 0; k < part.value.length; k++) {
        addedRows.push(newRows[newIdx++])
      }
    }

    const paired = pairHunkItems(
      removedRows,
      addedRows,
      (r1, r2) => {
        if (r1.length === r2.length && removedRows.length === addedRows.length) {
          return Math.max(textSimilarity(r1.join(' '), r2.join(' ')), 0.3)
        }
        return textSimilarity(r1.join(' '), r2.join(' '))
      },
      0.2
    )

    for (const entry of paired) {
      if (entry.kind === 'removed') {
        rowDiffs.push({
          status: 'removed',
          cells: entry.oldItem.map(v => ({ status: 'removed', oldValue: v })),
        })
      } 
      else if (entry.kind === 'added') {
        rowDiffs.push({
          status: 'added',
          cells: entry.newItem.map(v => ({ status: 'added', newValue: v })),
        })
      } 
      else {
        const maxCols = Math.max(entry.oldItem.length, entry.newItem.length)
        const cells: Array<IOfficeWordTableCellDiff> = []

        for (let col = 0; col < maxCols; col++) {
          const oldVal = entry.oldItem[col]
          const newVal = entry.newItem[col]

          if (oldVal === newVal) {
            cells.push({
              status: 'unchanged',
              oldValue: oldVal,
              newValue: newVal,
            })
          } 
          else if (oldVal === undefined) {
            cells.push({ status: 'added', newValue: newVal })
          } 
          else if (newVal === undefined) {
            cells.push({ status: 'removed', oldValue: oldVal })
          } 
          else {
            cells.push({
              status: 'modified',
              oldValue: oldVal,
              newValue: newVal,
              segments: diffWordsInline(oldVal, newVal),
            })
          }
        }

        rowDiffs.push({ status: 'modified', cells })
      }
    }
  }

  return rowDiffs
}

function toUnchangedOrSingleStatusBlock(block: ParsedWordBlock, status: 'unchanged' | 'added' | 'removed'): OfficeWordDiffBlock {
  if (block.kind === 'paragraph') {
    return {
      kind: 'paragraph',
      status,
      headingLevel: block.headingLevel,
      isListItem: block.isListItem,
      text: block.text,
    }
  }

  return {
    kind: 'table',
    status,
    rows: block.rows.map(row => ({
      status,
      cells: row.map(value =>
        status === 'removed' ? { status, oldValue: value } : { status, newValue: value }
      ),
    })),
  }
}

/** Diff two lists of Word-style blocks (paragraphs and tables) */
export function diffWordBlocks(oldBlocks: ReadonlyArray<ParsedWordBlock>, newBlocks: ReadonlyArray<ParsedWordBlock>): ReadonlyArray<OfficeWordDiffBlock> {
  const oldKeys = oldBlocks.map(blockKey)
  const newKeys = newBlocks.map(blockKey)
  const changes = diffArrays(oldKeys, newKeys)

  const result: Array<OfficeWordDiffBlock> = []
  let oldIdx = 0
  let newIdx = 0

  for (let i = 0; i < changes.length; i++) {
    const part = changes[i]
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        result.push(toUnchangedOrSingleStatusBlock(newBlocks[newIdx++], 'unchanged'))
        oldIdx++
      }
      continue
    }

    const removedBlocks: Array<ParsedWordBlock> = []
    const addedBlocks: Array<ParsedWordBlock> = []

    if (part.removed) {
      for (let k = 0; k < part.value.length; k++) {
        removedBlocks.push(oldBlocks[oldIdx++])
      }

      const next = changes[i + 1]
      if (next?.added) {
        i++
        for (let k = 0; k < next.value.length; k++) {
          addedBlocks.push(newBlocks[newIdx++])
        }
      }
    } 
    else if (part.added) {
      for (let k = 0; k < part.value.length; k++) {
        addedBlocks.push(newBlocks[newIdx++])
      }
    }

    const paired = pairHunkItems(removedBlocks, addedBlocks, blockSimilarity, 0.2)
    for (const entry of paired) {
      if (entry.kind === 'removed') {
        result.push(toUnchangedOrSingleStatusBlock(entry.oldItem, 'removed'))
      } 
      else if (entry.kind === 'added') {
        result.push(toUnchangedOrSingleStatusBlock(entry.newItem, 'added'))
      } 
      else if (entry.oldItem.kind === 'paragraph' && entry.newItem.kind === 'paragraph') {
        result.push({
          kind: 'paragraph',
          status: 'modified',
          headingLevel:
            entry.newItem.headingLevel ?? entry.oldItem.headingLevel,
          isListItem: entry.newItem.isListItem ?? entry.oldItem.isListItem,
          segments: diffWordsInline(entry.oldItem.text, entry.newItem.text),
        })
      } 
      else if (entry.oldItem.kind === 'table' && entry.newItem.kind === 'table') {
        result.push({
          kind: 'table',
          status: 'modified',
          rows: diffTableBlocks(entry.oldItem.rows, entry.newItem.rows),
        })
      }
    }
  }

  return result
}
