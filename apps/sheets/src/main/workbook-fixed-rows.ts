import { readFile } from 'node:fs/promises'

import JSZip from 'jszip'

/**
 * Rows whose `<row>` tag has `customHeight="1"` but no `ht` attribute.
 *
 * WPS writes this shape for rows the user fixed at the sheet default height.
 * The native sidecar currently drops those rows from its row-property stream,
 * which leaves their Univer row data in auto-height mode: editing a wrapped
 * cell in such a row re-measures it and can balloon it to the maximum height.
 * The main process reads only the row tags once at open so the renderer can
 * lock those rows at the sheet default height instead.
 *
 * Keys are worksheet names; values are zero-based row indices.
 */
export type WorkbookFixedDefaultRows = Record<string, number[]>

const ROW_TAG = /<row\b([^>]*?)(?:\/>|>)/g
const SHEET_TAG = /<sheet\b([^>]*?)\/?>/g
const RELATIONSHIP_TAG = /<Relationship\b([^>]*?)\/?>/g
const ATTRIBUTE = /([\w:.-]+)\s*=\s*"([^"]*)"/g

function parseAttributes(source: string): Record<string, string> {
  const attributes: Record<string, string> = {}
  for (const match of source.matchAll(ATTRIBUTE)) {
    const name = match[1]
    const value = match[2]
    if (name !== undefined && value !== undefined) attributes[name] = value
  }
  return attributes
}

function decodeXmlEntities(value: string): string {
  return value
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

function resolveWorkbookPart(target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const normalized = `xl/${target}`.replace(/\/\.\//g, '/')
  const parts: string[] = []
  for (const part of normalized.split('/')) {
    if (part === '' || part === '.') continue
    if (part === '..') parts.pop()
    else parts.push(part)
  }
  return parts.join('/')
}

export async function readWorkbookFixedDefaultRows(
  path: string,
): Promise<WorkbookFixedDefaultRows | undefined> {
  try {
    const zip = await JSZip.loadAsync(await readFile(path))
    const workbook = await zip.file('xl/workbook.xml')?.async('string')
    const relationships = await zip.file('xl/_rels/workbook.xml.rels')?.async('string')
    if (!workbook || !relationships) return undefined

    const targets = new Map<string, string>()
    for (const match of relationships.matchAll(RELATIONSHIP_TAG)) {
      const attributes = parseAttributes(match[1] ?? '')
      if (attributes.Id && attributes.Target) targets.set(attributes.Id, attributes.Target)
    }

    const fixed: WorkbookFixedDefaultRows = {}
    for (const match of workbook.matchAll(SHEET_TAG)) {
      const attributes = parseAttributes(match[1] ?? '')
      const sheetName = attributes.name
      const relationshipId = attributes['r:id']
      if (!sheetName || !relationshipId) continue
      const target = targets.get(relationshipId)
      if (!target) continue
      const worksheet = await zip.file(resolveWorkbookPart(target))?.async('string')
      if (!worksheet) continue
      const rows: number[] = []
      for (const rowMatch of worksheet.matchAll(ROW_TAG)) {
        const row = parseAttributes(rowMatch[1] ?? '')
        if (!row.r) continue
        const customHeight = row.customHeight === '1' || row.customHeight === 'true'
        if (!customHeight || row.ht !== undefined) continue
        const index = Number(row.r) - 1
        if (Number.isInteger(index) && index >= 0) rows.push(index)
      }
      if (rows.length > 0) {
        fixed[decodeXmlEntities(sheetName)] = [...new Set(rows)].sort((a, b) => a - b)
      }
    }
    return Object.keys(fixed).length > 0 ? fixed : undefined
  } catch {
    return undefined
  }
}