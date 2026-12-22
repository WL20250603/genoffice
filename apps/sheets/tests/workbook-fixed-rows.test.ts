import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'

import { readWorkbookFixedDefaultRows } from '../src/main/workbook-fixed-rows'

const dirs: string[] = []

afterEach(async () => {
  await Promise.all(dirs.splice(0).map((dir) => rm(dir, { recursive: true, force: true })))
})

async function writeWorkbook(files: Record<string, string>): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-fixed-rows-'))
  dirs.push(dir)
  const zip = new JSZip()
  for (const [path, content] of Object.entries(files)) zip.file(path, content)
  const archive = await zip.generateAsync({ type: 'nodebuffer' })
  const path = join(dir, 'book.xlsx')
  await writeFile(path, archive)
  return path
}

describe('readWorkbookFixedDefaultRows', () => {
  it('collects rows with customHeight and no ht, keyed by sheet name', async () => {
    const path = await writeWorkbook({
      'xl/workbook.xml': `
        <workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <sheets>
            <sheet name="项目提示词 &amp; 规则" sheetId="1" r:id="rId1"/>
            <sheet name="Other" sheetId="2" r:id="rId2"/>
          </sheets>
        </workbook>`,
      'xl/_rels/workbook.xml.rels': `
        <Relationships>
          <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/>
        </Relationships>`,
      'xl/worksheets/sheet1.xml': `
        <worksheet><sheetData>
          <row r="1" customHeight="1"><c r="A1"><v>1</v></c></row>
          <row r="2" ht="20" customHeight="1"><c r="A2"><v>2</v></c></row>
          <row r="3" ht="30" customHeight="0"/>
          <row r="4" customHeight="true"/>
          <row r="8" hidden="1" customHeight="1"/>
        </sheetData></worksheet>`,
      'xl/worksheets/sheet2.xml': '<worksheet><sheetData><row r="2" ht="30"/></sheetData></worksheet>',
    })

    expect(await readWorkbookFixedDefaultRows(path)).toEqual({
      '项目提示词 & 规则': [0, 3, 7],
    })
  })

  it('returns undefined when no row has the customHeight-only shape', async () => {
    const path = await writeWorkbook({
      'xl/workbook.xml':
        '<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
      'xl/_rels/workbook.xml.rels':
        '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1" ht="20" customHeight="1"/></sheetData></worksheet>',
    })

    expect(await readWorkbookFixedDefaultRows(path)).toBeUndefined()
  })
})