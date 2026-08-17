// Kept apart from PSTFolder.spec.ts on purpose: that one opens enron.pst, this one needs a file
// with a multi-block folder, and PSTFile.nodeMap is static. Two files open at once in the same
// module registry would share it; jest isolates modules per test file, so a separate spec is the
// cheap way to keep them independent.
import { PSTFile } from '../PSTFile.class'
import { PSTFolder } from '../PSTFolder.class'
const resolve = require('path').resolve

let pstFile: PSTFile

beforeAll(() => {
  pstFile = new PSTFile(
    resolve('./src/__tests__/testdata/pstextractortest@outlook.com.ost')
  )
})

afterAll(() => {
  pstFile.close()
})

const findFolder = (name: string): PSTFolder => {
  const walk = (folder: PSTFolder): PSTFolder | null => {
    let children: PSTFolder[] = []
    try {
      children = folder.getSubFolders()
    } catch {
      // a folder with no subfolder table (search folders) throws rather than returning none
      return null
    }
    for (const child of children) {
      if (child.displayName === name) {
        return child
      }
      const found = walk(child)
      if (found) {
        return found
      }
    }
    return null
  }
  const found = walk(pstFile.getRootFolder())
  if (!found) {
    throw new Error(`folder not found: ${name}`)
  }
  return found
}

describe('PSTFolder contents table tests', () => {
  // This folder spans more than one 8176 byte block, which is exactly what used to break: rows
  // past the first block boundary were read at the wrong offset, the cursor hit a garbage row id
  // and stopped, and the folder silently looked far smaller than it is.
  it('reads every row of a folder that spans several blocks', () => {
    const folder = findFolder('United States holidays')

    expect(folder.contentsRowCount).toEqual(159)

    const rows = folder.getContentsRows(0, folder.contentsRowCount)
    expect(rows).toHaveLength(159)

    // 0x67f2 is PidTagLtpRowId, the descriptor id of the item the row stands for
    const ids = rows.map((row) => row.get(0x67f2)?.entryValueReference ?? 0)
    expect(ids.filter((id) => id > 0)).toHaveLength(159)
    expect(new Set(ids).size).toEqual(159)
  })

  it('walks the same folder to the end through the cursor', () => {
    const folder = findFolder('United States holidays')
    const subjects = [...folder.childrenIterator()].map(
      (message) => message.subject
    )

    expect(subjects).toHaveLength(159)
    expect(subjects).toContain('Thanksgiving Day')
  })

  it('reads a slice without disturbing the rest', () => {
    const folder = findFolder('Inbox')
    const all = folder.getContentsRows(0, folder.contentsRowCount)
    const slice = folder.getContentsRows(2, 3)

    expect(slice).toHaveLength(3)
    slice.forEach((row, offset) => {
      expect(row.get(0x67f2)?.entryValueReference).toEqual(
        all[2 + offset].get(0x67f2)?.entryValueReference
      )
    })
  })

  it('carries the subject column, so indexing needs no message opened', () => {
    const folder = findFolder('Inbox')
    const subjects = folder
      .getContentsRows(0, folder.contentsRowCount)
      .map((row) => row.get(0x0037)?.getStringValue() ?? '')

    expect(subjects.length).toBeGreaterThan(0)
    expect(subjects.every((subject) => subject.length > 0)).toBeTruthy()
  })

  it('reports folders that have no usable contents table', () => {
    const reminders = findFolder('Reminders')

    expect(reminders.hasContentsTable).toBeFalsy()
    expect(reminders.contentsRowCount).toEqual(0)
    expect(reminders.getContentsRows(0, 10)).toHaveLength(0)
  })
})
