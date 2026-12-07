import { unzip, Unzipped } from 'fflate'
import { DOMParser, Document, Element, Node } from '@xmldom/xmldom'

const MaxXmlEntries = 5000
const MaxUncompressedXmlBytes = 100 * 1024 * 1024

/** OLE2 compound file magic bytes (D0 CF 11 E0 A1 B1 1A E1) */
const ole2Magic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]

/** ZIP local file header magic bytes (PK\x03\x04) or empty archive (PK\x05\x06) */
const zipMagic = [0x50, 0x4b]

/** Check whether a buffer begins with OLE2 file signature */
export function isOle2Buffer(buffer: Buffer): boolean {
  if (buffer.length < ole2Magic.length) {
    return false
  }
  return ole2Magic.every((byte, idx) => buffer[idx] === byte)
}

/** Check whether a buffer begins with ZIP signature (`PK`) */
export function isZipBuffer(buffer: Buffer): boolean {
  if (buffer.length < zipMagic.length) {
    return false
  }

  return zipMagic.every((byte, idx) => buffer[idx] === byte)
}

/**
 * Unzip only XML and `.rels` entries from an OOXML archive while enforcing
 * decompression limits to guard against malformed or oversized archives.
 */
export function unzipOoxmlXmlEntries(buffer: Buffer): Promise<Unzipped> {
  if (isOle2Buffer(buffer)) {
    return Promise.reject(new Error('This document appears to be encrypted or password-protected, thus cannot be diffed inline'))
  }

  if (!isZipBuffer(buffer)) {
    return Promise.reject(new Error('The file is not a valid OpenXML archive'))
  }

  let totalBytes = 0
  let entryCount = 0

  return new Promise((resolve, reject) => {
    try {
      unzip(
        new Uint8Array(buffer), {
          filter: file => {
            const lower = file.name.toLowerCase()
            if (!lower.endsWith('.xml') && !lower.endsWith('.rels')) {
              return false
            }

            entryCount += 1
            totalBytes += file.originalSize
            if (entryCount > MaxXmlEntries || totalBytes > MaxUncompressedXmlBytes) {
              return false
            }

            return true
          },
        },
        (err, data) => {
          if (entryCount > MaxXmlEntries || totalBytes > MaxUncompressedXmlBytes) {
            reject(new Error('The document contains too much XML data to diff inline!'))
            return
          }

          if (err !== null) {
            reject(err)
            return
          }
          
          resolve(data)
        }
      )
    } 
    catch (err) {
      reject(err)
    }
  })
}

const xmlDecoder = new TextDecoder('utf-8')

/** Parse an XML entry from unzipped OOXML archive into a DOM Document */
export function parseOoxmlXml(entries: Unzipped, entryPath: string): Document | null {
  const normalized = entryPath.replace(/^\/+/, '')
  const data = entries[normalized]
  if (data === undefined) {
    return null
  }

  const xmlText = xmlDecoder.decode(data)
  const parser = new DOMParser({
    onError: () => {
      // Ignore recoverable XML warnings from 3rdparty generators
    },
  })

  return parser.parseFromString(xmlText, 'application/xml')
}

/** Return the local XML tag name of a DOM node */
export function getLocalName(node: Node): string {
  const el = node as Element
  return el.localName ?? node.nodeName.split(':').at(-1) ?? ''
}

/** Collect direct child elements matching a name */
export function getChildElements(parent: Node, localName?: string): ReadonlyArray<Element> {
  const result = new Array<Element>()
  for (let child = parent.firstChild; child !== null; child = child.nextSibling) {
    if (child.nodeType === 1) {
      if (localName === undefined || getLocalName(child) === localName) {
        result.push(child as Element)
      }
    }
  }

  return result
}

/** Collect all descendant elements matching a local name in document order */
export function getDescendantElements(root: Node, localName: string): ReadonlyArray<Element> {
  const result = new Array<Element>()
  const visit = (node: Node) => {
    for (let child = node.firstChild; child !== null; child = child.nextSibling) {
      if (child.nodeType === 1) {
        if (getLocalName(child) === localName) {
          result.push(child as Element)
        }

        visit(child)
      }
    }
  }

  visit(root)
  return result
}

/** Parse a `.rels` XML entry into a map of `rId -> resolved target path` */
export function parseRelationships(entries: Unzipped, relsPath: string, baseDir: string): ReadonlyMap<string, string> {
  const doc = parseOoxmlXml(entries, relsPath)
  const map = new Map<string, string>()
  if (doc === null || doc.documentElement === null) {
    return map
  }

  const rels = getDescendantElements(doc.documentElement, 'Relationship')
  for (const rel of rels) {
    const id = rel.getAttribute('Id')
    const target = rel.getAttribute('Target')
    const targetMode = rel.getAttribute('TargetMode')
    if (id && target && targetMode !== 'External') {
      map.set(id, resolveZipTargetPath(baseDir, target))
    }
  }

  return map
}

/** Resolve relative OOXML relationship target against its base directory */
export function resolveZipTargetPath(baseDir: string, target: string): string {
  if (target.startsWith('/')) {
    return target.slice(1)
  }

  const parts = baseDir === '' ? [] : baseDir.split('/').filter(Boolean)
  for (const segment of target.split('/')) {
    if (segment === '' || segment === '.') {
      continue
    }

    if (segment === '..') {
      parts.pop()
    } 
    else {
      parts.push(segment)
    }
  }
  
  return parts.join('/')
}
