import assert from 'node:assert'
import { writeFile } from 'node:fs/promises'
import * as path from 'node:path'
import { describe, it } from 'node:test'
import { strToU8, zipSync } from 'fflate'
import * as XLSX from 'xlsx'
import { exec } from 'dugite'

import {
  diffOfficeDocuments,
  getOfficeDocumentKind,
  isOfficeDocumentExtension,
} from '../../src/lib/office-diff'
import {
  getBranchMergeBaseChangedFiles,
  getBranchMergeBaseDiff,
  getCommitDiff,
  getWorkingDirectoryDiff,
} from '../../src/lib/git'
import { DiffType } from '../../src/models/diff'
import { setupEmptyRepository } from '../helpers/repositories'
import { getStatusOrThrow } from '../helpers/status'

function buildDocxBuffer(options: {
  readonly paragraphs?: ReadonlyArray<{
    readonly text: string
    readonly style?: string
    readonly list?: boolean
  }>
  readonly tableRows?: ReadonlyArray<ReadonlyArray<string>>
  readonly headerText?: string
  readonly commentText?: string
}): Buffer {
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
</w:styles>`

  const pXml = (options.paragraphs ?? [])
    .map(p => {
      const pPrParts: Array<string> = []
      if (p.style) {
        pPrParts.push(`<w:pStyle w:val="${p.style}"/>`)
      }
      if (p.list) {
        pPrParts.push(
          '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        )
      }
      const pPr =
        pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : ''
      return `<w:p>${pPr}<w:r><w:t>${p.text}</w:t></w:r></w:p>`
    })
    .join('')

  const tblXml =
    options.tableRows !== undefined
      ? `<w:tbl>${options.tableRows
          .map(
            row =>
              `<w:tr>${row
                .map(
                  cell =>
                    `<w:tc><w:p><w:r><w:t>${cell}</w:t></w:r></w:p></w:tc>`
                )
                .join('')}</w:tr>`
          )
          .join('')}</w:tbl>`
      : ''

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${pXml}${tblXml}</w:body>
</w:document>`

  const files: Record<string, Uint8Array> = {
    'word/styles.xml': strToU8(stylesXml),
    'word/document.xml': strToU8(documentXml),
  }

  if (options.headerText !== undefined) {
    files['word/header1.xml'] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>${options.headerText}</w:t></w:r></w:p>
</w:hdr>`
    )
  }

  if (options.commentText !== undefined) {
    files['word/comments.xml'] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Alice">
    <w:p><w:r><w:t>${options.commentText}</w:t></w:r></w:p>
  </w:comment>
</w:comments>`
    )
  }

  return Buffer.from(zipSync(files))
}

function buildXlsxBuffer(
  sheets: ReadonlyArray<{
    readonly name: string
    readonly rows: ReadonlyArray<ReadonlyArray<string | number>>
    readonly formulas?: ReadonlyArray<{
      readonly address: string
      readonly formula: string
      readonly value: number
    }>
  }>
): Buffer {
  const wb = XLSX.utils.book_new()
  for (const s of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(s.rows.map(r => [...r]))
    for (const f of s.formulas ?? []) {
      ws[f.address] = { t: 'n', v: f.value, f: f.formula }
    }
    XLSX.utils.book_append_sheet(wb, ws, s.name)
  }
  return Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }))
}

function buildPptxBuffer(
  slides: ReadonlyArray<{
    readonly title: string
    readonly bullets: ReadonlyArray<string>
    readonly tableRows?: ReadonlyArray<ReadonlyArray<string>>
    readonly notes?: string
  }>
): Buffer {
  const files: Record<string, Uint8Array> = {}

  const sldIds = slides
    .map((_, idx) => `<p:sldId id="${256 + idx}" r:id="rId${idx + 1}"/>`)
    .join('')
  files['ppt/presentation.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>${sldIds}</p:sldIdLst>
</p:presentation>`
  )

  const presRels = slides
    .map(
      (_, idx) =>
        `<Relationship Id="rId${
          idx + 1
        }" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${
          idx + 1
        }.xml"/>`
    )
    .join('')
  files['ppt/_rels/presentation.xml.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  )

  slides.forEach((slide, idx) => {
    const slideNum = idx + 1
    const bulletsXml = slide.bullets
      .map(b => `<a:p><a:pPr lvl="0"/><a:r><a:t>${b}</a:t></a:r></a:p>`)
      .join('')
    const tableXml =
      slide.tableRows !== undefined
        ? `<p:graphicFrame><a:graphic><a:graphicData><a:tbl>${slide.tableRows
            .map(
              row =>
                `<a:tr>${row
                  .map(
                    cell =>
                      `<a:tc><a:txBody><a:p><a:r><a:t>${cell}</a:t></a:r></a:p></a:txBody></a:tc>`
                  )
                  .join('')}</a:tr>`
            )
            .join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
        : ''

    files[`ppt/slides/slide${slideNum}.xml`] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:p><a:r><a:t>${slide.title}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content"/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:txBody>${bulletsXml}</p:txBody>
      </p:sp>
      ${tableXml}
    </p:spTree>
  </p:cSld>
</p:sld>`
    )

    if (slide.notes !== undefined) {
      files[`ppt/slides/_rels/slide${slideNum}.xml.rels`] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${slideNum}.xml"/>
</Relationships>`
      )
      files[`ppt/notesSlides/notesSlide${slideNum}.xml`] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:p><a:r><a:t>${slide.notes}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Slide Number"/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:p><a:r><a:t>${slideNum}</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`
      )
    }
  })

  return Buffer.from(zipSync(files))
}

describe('office-diff', () => {
  it('recognizes Word, Excel, and PowerPoint extensions', () => {
    assert.equal(getOfficeDocumentKind('.docx'), 'word')
    assert.equal(getOfficeDocumentKind('.DOC'), 'word')
    assert.equal(getOfficeDocumentKind('.xlsx'), 'excel')
    assert.equal(getOfficeDocumentKind('.xls'), 'excel')
    assert.equal(getOfficeDocumentKind('.xlsb'), 'excel')
    assert.equal(getOfficeDocumentKind('.pptx'), 'powerpoint')
    assert.equal(getOfficeDocumentKind('.ppt'), 'powerpoint')
    assert.equal(getOfficeDocumentKind('.png'), null)
    assert.equal(isOfficeDocumentExtension('.xlsm'), true)
    assert.equal(isOfficeDocumentExtension('.txt'), false)
  })

  it('diffs Word paragraphs, headings, lists, tables, headers, and comments', async () => {
    const oldBuf = buildDocxBuffer({
      paragraphs: [
        { text: 'Quarterly Report', style: 'Heading1' },
        { text: 'Revenue grew by 10% in Q1.', list: false },
        { text: 'Item one', list: true },
      ],
      tableRows: [
        ['Region', 'Sales'],
        ['North', '100'],
      ],
      headerText: 'Company Report v1',
      commentText: 'Check Q1 numbers',
    })

    const newBuf = buildDocxBuffer({
      paragraphs: [
        { text: 'Quarterly Report', style: 'Heading1' },
        { text: 'Revenue grew by 18% in Q2.', list: false },
        { text: 'Item one', list: true },
        { text: 'Item two', list: true },
      ],
      tableRows: [
        ['Region', 'Sales'],
        ['North', '125'],
      ],
      headerText: 'Company Report v2',
      commentText: 'Check Q1 numbers',
    })

    const result = await diffOfficeDocuments('.docx', oldBuf, newBuf)
    assert.equal(result.documentKind, 'word')
    if (result.documentKind !== 'word') {
      return
    }

    assert.equal(result.addedCount, 1)
    assert.equal(result.removedCount, 0)
    assert.equal(result.modifiedCount, 3)

    const body = result.sections.find(s => s.title === 'Document Body')
    assert.ok(body !== undefined)
    assert.equal(body.blocks.length, 5)
    assert.equal(body.blocks[0].status, 'unchanged')
    assert.equal(body.blocks[1].status, 'modified')
    if (body.blocks[1].kind === 'paragraph') {
      assert.ok(body.blocks[1].segments !== undefined)
      assert.ok(
        body.blocks[1].segments.some(
          s => s.kind === 'removed' && s.text.includes('10')
        )
      )
      assert.ok(
        body.blocks[1].segments.some(
          s => s.kind === 'added' && s.text.includes('18')
        )
      )
    }
    assert.equal(body.blocks[3].status, 'added')
    assert.equal(body.blocks[4].kind, 'table')
    assert.equal(body.blocks[4].status, 'modified')
    if (body.blocks[4].kind === 'table') {
      assert.equal(body.blocks[4].rows[1].status, 'modified')
      assert.equal(body.blocks[4].rows[1].cells[1].status, 'modified')
    }

    const headers = result.sections.find(s => s.title === 'Headers')
    assert.ok(headers !== undefined)
    assert.equal(headers.blocks[0].status, 'modified')

    const comments = result.sections.find(s => s.title === 'Comments')
    assert.ok(comments !== undefined)
    assert.equal(comments.blocks[0].status, 'unchanged')
  })

  it('diffs Excel workbooks across sheets, cells, and formulas', async () => {
    const oldBuf = buildXlsxBuffer([
      {
        name: 'Summary',
        rows: [
          ['Metric', 'Value'],
          ['Units', 10],
          ['Total', 100],
        ],
        formulas: [{ address: 'B3', formula: 'B2*10', value: 100 }],
      },
      {
        name: 'Deprecated',
        rows: [['Old data']],
      },
    ])

    const newBuf = buildXlsxBuffer([
      {
        name: 'Summary',
        rows: [
          ['Metric', 'Value'],
          ['Units', 15],
          ['Total', 300],
          ['Notes', 'Updated'],
        ],
        formulas: [{ address: 'B3', formula: 'B2*20', value: 300 }],
      },
      {
        name: 'Forecast',
        rows: [['Q3', 500]],
      },
    ])

    const result = await diffOfficeDocuments('.xlsx', oldBuf, newBuf)
    assert.equal(result.documentKind, 'excel')
    if (result.documentKind !== 'excel') {
      return
    }

    assert.equal(result.addedSheetCount, 1)
    assert.equal(result.removedSheetCount, 1)
    assert.equal(result.modifiedSheetCount, 1)

    const summary = result.sheets.find(s => s.name === 'Summary')
    assert.ok(summary !== undefined)
    assert.equal(summary.status, 'modified')
    assert.equal(summary.rows[0].status, 'unchanged')
    assert.equal(summary.rows[1].status, 'modified')
    assert.equal(summary.rows[1].cells[1].oldValue, '10')
    assert.equal(summary.rows[1].cells[1].newValue, '15')
    assert.equal(summary.rows[2].cells[1].oldFormula, '=B2*10')
    assert.equal(summary.rows[2].cells[1].newFormula, '=B2*20')
    assert.equal(summary.rows[3].status, 'added')
  })

  it('diffs PowerPoint slides, slide insertions, tables, and speaker notes', async () => {
    const oldBuf = buildPptxBuffer([
      {
        title: 'Intro',
        bullets: ['Welcome team'],
        notes: 'Say hello to everyone.',
      },
      {
        title: 'Roadmap',
        bullets: ['Ship v1', 'Ship v2'],
        tableRows: [
          ['Quarter', 'Goal'],
          ['Q1', 'Alpha'],
        ],
      },
    ])

    const newBuf = buildPptxBuffer([
      {
        title: 'Intro',
        bullets: ['Welcome everyone'],
        notes: 'Say hello to everyone and introduce guests.',
      },
      {
        title: 'Agenda',
        bullets: ['Overview'],
      },
      {
        title: 'Roadmap',
        bullets: ['Ship v1', 'Ship v2'],
        tableRows: [
          ['Quarter', 'Goal'],
          ['Q1', 'Alpha'],
        ],
      },
    ])

    const result = await diffOfficeDocuments('.pptx', oldBuf, newBuf)
    assert.equal(result.documentKind, 'powerpoint')
    if (result.documentKind !== 'powerpoint') {
      return
    }

    assert.equal(result.modifiedSlideCount, 1)
    assert.equal(result.addedSlideCount, 1)
    assert.equal(result.removedSlideCount, 0)

    assert.equal(result.slides[0].status, 'modified')
    assert.equal(result.slides[0].notes.length, 1)
    assert.equal(result.slides[0].notes[0].status, 'modified')

    assert.equal(result.slides[1].status, 'added')
    assert.equal(result.slides[1].title, 'Agenda')

    assert.equal(result.slides[2].status, 'unchanged')
    assert.equal(result.slides[2].oldSlideNumber, 2)
    assert.equal(result.slides[2].newSlideNumber, 3)
  })

  it('reports a clear error for encrypted OLE2 OOXML files', async () => {
    const fakeEncrypted = Buffer.from([
      0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0x00, 0x00,
    ])
    await assert.rejects(
      diffOfficeDocuments('.docx', fakeEncrypted, fakeEncrypted),
      /encrypted or password-protected/i
    )
  })

  it('integrates with getWorkingDirectoryDiff, getCommitDiff, and getBranchMergeBaseDiff for xlsx and pptx', async t => {
    const repo = await setupEmptyRepository(t)

    const wb1 = buildXlsxBuffer([{ name: 'Data', rows: [['A', 1]] }])
    const wb2 = buildXlsxBuffer([{ name: 'Data', rows: [['A', 2]] }])
    const ppt1 = buildPptxBuffer([{ title: 'Deck', bullets: ['First'] }])
    const ppt2 = buildPptxBuffer([{ title: 'Deck', bullets: ['Second'] }])

    await writeFile(path.join(repo.path, 'budget.xlsx'), wb1)
    await writeFile(path.join(repo.path, 'slides.pptx'), ppt1)
    await exec(['add', 'budget.xlsx', 'slides.pptx'], repo.path)
    await exec(['commit', '-m', 'Initial office files'], repo.path)

    // Modify in working directory and check getWorkingDirectoryDiff
    await writeFile(path.join(repo.path, 'budget.xlsx'), wb2)
    await writeFile(path.join(repo.path, 'slides.pptx'), ppt2)

    const status = await getStatusOrThrow(repo)
    assert.equal(status.workingDirectory.files.length, 2)

    const xlsxFile = status.workingDirectory.files.find(
      f => f.path === 'budget.xlsx'
    )!
    const pptxFile = status.workingDirectory.files.find(
      f => f.path === 'slides.pptx'
    )!

    const xlsxWdDiff = await getWorkingDirectoryDiff(repo, xlsxFile)
    assert.equal(xlsxWdDiff.kind, DiffType.OfficeDocument)
    if (xlsxWdDiff.kind === DiffType.OfficeDocument) {
      assert.equal(xlsxWdDiff.documentKind, 'excel')
      assert.equal(xlsxWdDiff.diff?.documentKind, 'excel')
      if (xlsxWdDiff.diff?.documentKind === 'excel') {
        assert.equal(xlsxWdDiff.diff.changedCellCount, 1)
      }
    }

    const pptxWdDiff = await getWorkingDirectoryDiff(repo, pptxFile)
    assert.equal(pptxWdDiff.kind, DiffType.OfficeDocument)
    if (pptxWdDiff.kind === DiffType.OfficeDocument) {
      assert.equal(pptxWdDiff.documentKind, 'powerpoint')
      assert.equal(pptxWdDiff.diff?.documentKind, 'powerpoint')
      if (pptxWdDiff.diff?.documentKind === 'powerpoint') {
        assert.equal(pptxWdDiff.diff.modifiedSlideCount, 1)
      }
    }

    // Commit changes on a branch and verify getCommitDiff and getBranchMergeBaseDiff
    await exec(['checkout', '-b', 'feature'], repo.path)
    await exec(['add', 'budget.xlsx', 'slides.pptx'], repo.path)
    await exec(['commit', '-m', 'Update office files'], repo.path)

    const headSha = (await exec(['rev-parse', 'HEAD'], repo.path)).stdout.trim()
    const baseSha = (
      await exec(['rev-parse', 'HEAD~1'], repo.path)
    ).stdout.trim()

    const changeset = await getBranchMergeBaseChangedFiles(
      repo,
      baseSha,
      headSha,
      headSha
    )
    assert.ok(changeset !== null)
    const committedXlsx = changeset.files.find(f => f.path === 'budget.xlsx')!

    const commitDiff = await getCommitDiff(repo, committedXlsx, headSha)
    assert.equal(commitDiff.kind, DiffType.OfficeDocument)

    const mergeBaseDiff = await getBranchMergeBaseDiff(
      repo,
      committedXlsx,
      baseSha,
      headSha,
      false,
      headSha
    )
    assert.equal(mergeBaseDiff.kind, DiffType.OfficeDocument)
    if (
      mergeBaseDiff.kind === DiffType.OfficeDocument &&
      mergeBaseDiff.diff?.documentKind === 'excel'
    ) {
      assert.equal(mergeBaseDiff.diff.changedCellCount, 1)
    }
  })
})
