// Parser for the CSV `Table` column (203 items): pipe-separated cells, one row per line,
// multiple tables separated by a blank line. First line of each block is the header row.

export interface PipeTable {
  headers: string[]
  rows: string[][]
}

export function parsePipeTable(tableStr: string | null | undefined): PipeTable[] {
  if (!tableStr || !tableStr.trim()) return []

  const blocks = tableStr.trim().split(/\n\s*\n/)
  const result: PipeTable[] = []
  for (const block of blocks) {
    const lines = block
      .trim()
      .split(/\r\n|\r|\n/)
      .map((ln) => ln.trim())
      .filter((ln) => ln)
    if (lines.length === 0) continue
    const parsed = lines.map((ln) => ln.split('|').map((cell) => cell.trim()))
    const [headers, ...rows] = parsed
    if (headers.length) result.push({ headers, rows })
  }
  return result
}
