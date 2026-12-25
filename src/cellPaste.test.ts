import {describe, expect, it} from 'vitest'
import {cellPasteHtml} from './cellPaste'

describe('cell clipboard with an image preview', () => {
  it('keeps tabular boundaries and literal markup in the native HTML input', () => {
    expect(cellPasteHtml(['image/png'], '', '\t<abc>\r\nA&B\t\r\n')).toBe(
      '<table><tr><td></td><td>&lt;abc&gt;</td></tr><tr><td>A&amp;B</td><td></td></tr></table>')
  })
  it('leaves image-only, captions, empty rows and actual attachments alone', () => {
    for (const text of ['', 'Screenshot.png', 'first\nsecond', '\t\r\n']) {
      expect(cellPasteHtml(['image/png'], '<img alt="preview">', text)).toBeUndefined()
    }
    for (const types of [[], [''], ['application/pdf'], ['image/png','application/pdf']]) {
      expect(cellPasteHtml(types, '<table><tr><td>A</td></tr></table>', 'A\tB')).toBeUndefined()
    }
  })
})
