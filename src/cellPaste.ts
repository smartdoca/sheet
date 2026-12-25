// Office can put editable cells and a raster preview on the same clipboard.
// Only discard image representations when the clipboard actually carries cells.
export function cellPasteHtml(types: readonly string[], html = '', text = ''): string | undefined {
  if (!types.length || !types.every(type => /^image\//i.test(type))) return
  if (/<table[\s>]/i.test(html)) {
    // Inspect inert markup, never mount clipboard elements in the editor.
    const template = document.createElement('template')
    template.innerHTML = html
    for (const cell of template.content.querySelectorAll('table td, table th')) {
      if (cell.textContent?.trim()) return html
    }
  }
  if (!text.includes('\t') || !text.trim()) return
  // Keep literal markup and leading/trailing empty cells when only TSV survives.
  const rows = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n')
  return '<table>' + rows.map(row => '<tr>' + row.split('\t').map(value =>
    '<td>' + value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;') + '</td>'
  ).join('') + '</tr>').join('') + '</table>'
}
