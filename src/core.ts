import { readFile, writeFile, utils } from '@e965/xlsx'
import { to_csv, from_csv } from '@beenotung/tslib/csv'
import { createSign } from 'crypto'
import { readFileSync, writeFileSync } from 'fs'
import { basename, dirname, extname, join } from 'path'

export type SheetData<T extends CellValue> = {
  name: string
  rows: T[][]
}

export type CellValue = string | number | boolean | Date | null

type ExtraReadFileOptions = {
  /** for csv/txt, default auto detect ',' or '\t' */
  separator?: string
  /** trim string value, default true */
  trim_string?: boolean
  /** trim empty leading/trailing rows, default true */
  trim_rows?: boolean
  /** trim empty leading/trailing cols, default true */
  trim_cols?: boolean
  /** only include specified fields, exclude all other fields */
  fields?: string[]
  /** exclude specified fields, include all other fields */
  exclude_fields?: string[]
}

export function read_file(
  args: {
    file:
      | `${string}.md`
      | `${string}.markdown`
      | `${string}.csv`
      | `${string}.tsv`
      | `${string}.txt`
  } & ExtraReadFileOptions,
): SheetData<string>[]
export function read_file(
  args: {
    file: `${string}.xlsx` | `${string}.json` | string
  } & ExtraReadFileOptions,
): SheetData<CellValue>[]
export function read_file(
  args: {
    file: string
  } & ExtraReadFileOptions,
): SheetData<CellValue>[] {
  let file = args.file
  let ext = extname(file)
  let sheets: SheetData<CellValue>[]
  switch (ext) {
    case '.xlsx': {
      sheets = read_xlsx_file(args)
      break
    }
    case '.txt': {
      sheets = read_txt_file(args)
      break
    }
    case '.csv': {
      sheets = [read_csv_file(args)]
      break
    }
    case '.tsv': {
      sheets = [read_csv_file({ ...args, separator: args.separator || '\t' })]
      break
    }
    case '.markdown':
    case '.md': {
      sheets = read_md_file(args)
      break
    }
    case '.json': {
      sheets = [read_json_file(args)]
      break
    }
    default:
      throw new Error(`Unsupported file extension: ${ext}`)
  }
  return sheets.map(sheet => ({
    ...sheet,
    rows: filter_fields({
      rows: sheet.rows,
      fields: args.fields,
      exclude_fields: args.exclude_fields,
    }),
  }))
}

function infer_sheet_name(file: string) {
  let filename = basename(file)
  let ext = extname(filename)
  return filename.slice(0, -ext.length).trim()
}

export type ShowNameMode = 'auto' | 'always' | 'never'

export function write_file(args: {
  file: string
  sheets: SheetData<CellValue>[]
  /**
   * only used when file is /dev/stdout
   * @default 'auto'
   */
  show_name?: ShowNameMode
  /**
   * for txt files
   */
  separator?: string
  /**
   * for json files
   * @default 'object'
   */
  json_format?: 'object' | 'array'
}) {
  let { file, sheets, json_format } = args
  let ext = extname(file)
  let write: (file: string, rows: CellValue[][]) => void
  switch (ext) {
    case '.xlsx': {
      write_xlsx_file({ file, sheets })
      return
    }
    case '.txt': {
      write = (file, rows) => write_txt_file({ file, rows })
      break
    }
    case '.csv': {
      write = (file, rows) => write_csv_file({ file, rows, separator: ',' })
      break
    }
    case '.tsv': {
      write = (file, rows) => write_csv_file({ file, rows, separator: '\t' })
      break
    }
    case '.markdown':
    case '.md': {
      write = (file, rows) => write_md_file({ file, rows })
      break
    }
    case '.json': {
      write = (file, rows) =>
        write_json_file({ file, rows, format: json_format })
      break
    }
    default: {
      throw new Error(`Unsupported file extension: ${ext}`)
    }
  }
  if (file.startsWith('/dev/stdout')) {
    file = '/dev/stdout'
  }
  let files = infer_dest_files({ file, sheets })
  let show_name = resolve_show_name({
    file,
    show_name: args.show_name || 'auto',
    files,
  })
  for (let i = 0; i < files.length; i++) {
    if (show_name) {
      console.log()
      console.log(`Table: ${sheets[i].name}`)
      console.log()
    }
    write(files[i], sheets[i].rows)
  }
}

function resolve_show_name(args: {
  file: string
  show_name: ShowNameMode
  files: string[]
}): boolean {
  if (args.file !== '/dev/stdout') {
    return false
  }
  if (args.show_name === 'auto') {
    return args.files.length > 1
  }
  if (args.show_name === 'always') {
    return true
  }
  if (args.show_name === 'never') {
    return false
  }
  throw new Error(`Invalid show name mode: ${args.show_name}`)
}

function infer_dest_files(args: {
  file: string
  sheets: SheetData<CellValue>[]
}): string[] {
  let { file, sheets } = args
  if (sheets.length === 1) {
    return [file]
  }
  if (file === '/dev/stdout') {
    return new Array(sheets.length).fill('/dev/stdout')
  }
  let dir = dirname(file)
  let name = infer_sheet_name(file)
  let ext = extname(file)
  return sheets.map(sheet =>
    join(dir, `${sanitize_name(name)}-${sanitize_name(sheet.name)}${ext}`),
  )
}

function sanitize_name(name: string): string {
  return name
    .replaceAll('/', '_')
    .replaceAll(':', '_')
    .replaceAll('\\', '_')
    .trim()
}

export function convert_file(
  args: {
    source_file: string
    dest_file: string
    /** for output json files, default 'object' */
    json_format?: 'object' | 'array'
    /** default same as separator */
    input_separator?: string
    /** default same as separator */
    output_separator?: string
  } & ExtraReadFileOptions,
) {
  let {
    source_file,
    dest_file,
    json_format,
    input_separator,
    output_separator,
    separator,
    ...rest
  } = args
  input_separator ||= separator
  output_separator ||= separator
  let sheets = read_file({
    ...rest,
    file: source_file,
    separator: input_separator,
  })
  write_file({
    ...rest,
    file: dest_file,
    sheets,
    json_format,
    separator: output_separator,
  })
}

const google_sheet_mime =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const google_drive_readonly_scope =
  'https://www.googleapis.com/auth/drive.readonly'

type GoogleServiceAccount = {
  client_email: string
  private_key: string
  token_uri?: string
}

type GoogleAccessToken = {
  access_token: string
  expires_at: number
}

const google_token_cache = new Map<string, GoogleAccessToken>()

function parse_google_sheet_id(url_or_id: string): string {
  let value = url_or_id.trim()
  let match = value.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]+)/)
  if (match) {
    return match[1]
  }
  match = value.match(/[?&]id=([a-zA-Z0-9_-]+)/)
  if (match) {
    return match[1]
  }
  if (/^[a-zA-Z0-9_-]+$/.test(value)) {
    return value
  }
  throw new Error(`Invalid Google Sheets URL or ID: ${url_or_id}`)
}

function load_google_service_account(
  file: string | undefined,
): GoogleServiceAccount {
  let path = file || process.env.GOOGLE_APPLICATION_CREDENTIALS
  if (!path) {
    throw new Error(
      'Missing Google service account credentials: provide service_account_file or set GOOGLE_APPLICATION_CREDENTIALS',
    )
  }
  let text: string
  try {
    text = readFileSync(path, 'utf-8')
  } catch (error) {
    throw new Error(
      `Failed to read Google service account file ${JSON.stringify(path)}: ${String(error)}`,
    )
  }
  let data: any
  try {
    data = JSON.parse(text)
  } catch (error) {
    throw new Error(
      `Invalid JSON in Google service account file ${JSON.stringify(path)}: ${String(error)}`,
    )
  }
  if (
    !data ||
    typeof data.client_email !== 'string' ||
    typeof data.private_key !== 'string'
  ) {
    throw new Error(
      `Invalid Google service account file ${JSON.stringify(path)}: missing client_email or private_key`,
    )
  }
  return {
    client_email: data.client_email,
    private_key: data.private_key,
    token_uri: typeof data.token_uri === 'string' ? data.token_uri : undefined,
  }
}

function to_base64url(input: string | Buffer): string {
  return Buffer.from(input)
    .toString('base64')
    .replaceAll('+', '-')
    .replaceAll('/', '_')
    .replace(/=+$/, '')
}

function format_google_api_error(status: number, text: string): string {
  try {
    let data = JSON.parse(text)
    let error = data?.error
    let message =
      typeof error === 'string'
        ? error
        : error?.message || data?.error_description || data?.message
    if (typeof message === 'string' && message) {
      return `HTTP ${status}: ${message}`
    }
  } catch {}
  let snippet = text.trim().slice(0, 300)
  return snippet ? `HTTP ${status}: ${snippet}` : `HTTP ${status}`
}

async function get_google_access_token(
  credentials: GoogleServiceAccount,
): Promise<string> {
  let token_uri = credentials.token_uri || 'https://oauth2.googleapis.com/token'
  let cache_key = credentials.client_email + '\n' + token_uri
  let now = Math.floor(Date.now() / 1000)
  let cached = google_token_cache.get(cache_key)
  if (cached && cached.expires_at - 60 > now) {
    return cached.access_token
  }
  let header = to_base64url(JSON.stringify({ alg: 'RS256', typ: 'JWT' }))
  let payload = to_base64url(
    JSON.stringify({
      iss: credentials.client_email,
      scope: google_drive_readonly_scope,
      aud: token_uri,
      iat: now,
      exp: now + 3600,
    }),
  )
  let unsigned = header + '.' + payload
  let signature = createSign('RSA-SHA256')
    .update(unsigned)
    .sign(credentials.private_key)
  let assertion = unsigned + '.' + to_base64url(signature)
  let res = await fetch(token_uri, {
    method: 'POST',
    headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      assertion,
    }),
  })
  let text = await res.text()
  let data: any
  try {
    data = JSON.parse(text)
  } catch {
    data = undefined
  }
  if (!res.ok || !data || typeof data.access_token !== 'string') {
    throw new Error(
      `Failed to get Google access token (${format_google_api_error(res.status, text)})`,
    )
  }
  let expires_in = Number(data.expires_in)
  if (!Number.isFinite(expires_in) || expires_in <= 0) {
    expires_in = 3600
  }
  google_token_cache.set(cache_key, {
    access_token: data.access_token,
    expires_at: now + expires_in,
  })
  return data.access_token
}

/**
 * Download a Google Sheet as a local .xlsx file.
 * Uses a service account when credentials are provided (or set via
 * GOOGLE_APPLICATION_CREDENTIALS), otherwise downloads public sheets directly.
 */
export async function download_google_sheet(args: {
  /** Google Sheets URL or spreadsheet ID. */
  url: string
  /** Local destination path. Must end with .xlsx. */
  file: string
  /** Service account JSON key file. Defaults to GOOGLE_APPLICATION_CREDENTIALS. */
  service_account_file?: string
}): Promise<void> {
  if (!args.file.toLowerCase().endsWith('.xlsx')) {
    throw new Error(`Output file must end with .xlsx: ${args.file}`)
  }
  let sheet_id = parse_google_sheet_id(args.url)
  let credentials_path =
    args.service_account_file || process.env.GOOGLE_APPLICATION_CREDENTIALS
  let res: Response
  let failure_hint: string
  if (credentials_path) {
    let credentials = load_google_service_account(credentials_path)
    let access_token = await get_google_access_token(credentials)
    let file_url =
      'https://www.googleapis.com/drive/v3/files/' +
      encodeURIComponent(sheet_id)
    let export_url =
      file_url + '/export?mimeType=' + encodeURIComponent(google_sheet_mime)
    res = await fetch(export_url, {
      headers: {
        authorization: `Bearer ${access_token}`,
      },
    })
    failure_hint =
      res.status === 404 || res.status === 403
        ? ` Ensure the sheet is shared with ${credentials.client_email} and Google Drive API is enabled for the service account project.`
        : ''
    if (res.status === 403) {
      let text = await res.text()
      if (text.includes('Export only supports Docs Editors files')) {
        // uploaded Office file (e.g. .xlsx) instead of native Google Sheet
        res = await fetch(file_url + '?alt=media', {
          headers: {
            authorization: `Bearer ${access_token}`,
          },
        })
        failure_hint =
          res.status === 404 || res.status === 403
            ? ` Ensure the file is shared with ${credentials.client_email} and Google Drive API is enabled for the service account project.`
            : ''
      } else {
        throw new Error(
          `Failed to export Google Sheet: ${format_google_api_error(403, text)}.${failure_hint}`,
        )
      }
    }
  } else {
    let export_url =
      'https://docs.google.com/spreadsheets/d/' +
      encodeURIComponent(sheet_id) +
      '/export?format=xlsx'
    res = await fetch(export_url, { redirect: 'follow' })
    failure_hint =
      res.status === 401 || res.status === 403 || res.status === 404
        ? ' The sheet may not be public; make it viewable by anyone with the link or provide service account credentials.'
        : ''
  }
  if (!res.ok) {
    let text = await res.text()
    throw new Error(
      `Failed to export Google Sheet: ${format_google_api_error(res.status, text)}.${failure_hint}`,
    )
  }
  let content_type = res.headers.get('content-type') || 'unknown'
  let content = Buffer.from(await res.arrayBuffer())
  if (content.length < 2 || content[0] !== 0x50 || content[1] !== 0x4b) {
    let hint = credentials_path
      ? ''
      : ' The sheet may not be public; make it viewable by anyone with the link or provide service account credentials.'
    throw new Error(
      `Google Drive export did not return an xlsx file (content-type: ${content_type}).${hint}`,
    )
  }
  writeFileSync(args.file, content)
}

export type SheetInfo = {
  name: string
  range?: string
}

/** List sheet/table names without converting cell data. */
export function list_sheet_names(file: string): string[] {
  let ext = extname(file)
  switch (ext) {
    case '.xlsx': {
      // SheetJS: parse sheet names only, skip cell data
      let workbook = readFile(file, { bookSheets: true })
      return workbook.SheetNames
    }
    case '.csv':
    case '.tsv':
    case '.json': {
      // single sheet named after the file basename
      return [infer_sheet_name(file)]
    }
    default: {
      // md/txt (and any future multi-table formats via read_file)
      return read_file({ file }).map(sheet => sheet.name)
    }
  }
}

export function read_xlsx_file(
  args: {
    file: string
    sheets?: string[] | SheetInfo[]
  } & ExtraReadFileOptions,
): SheetData<CellValue>[] {
  let file = args.file
  let workbook = readFile(file)
  let sheets: SheetInfo[] = (args.sheets || workbook.SheetNames).map(item => {
    return typeof item === 'string' ? { name: item } : item
  })
  return sheets.map(info => {
    let sheet = workbook.Sheets[info.name]
    let range = utils.decode_range(info.range || sheet['!ref'] || 'A1:A1')
    let rows: CellValue[][] = []
    for (let r = range.s.r; r <= range.e.r; r++) {
      let cols: CellValue[] = []
      for (let c = range.s.c; c <= range.e.c; c++) {
        let cell = sheet[utils.encode_cell({ r, c })]
        if (cell) {
          cols.push(cell.v)
        } else {
          cols.push(null)
        }
      }
      rows.push(cols)
    }
    rows = trim_rows(rows, args)
    return { name: info.name, rows }
  })
}

function trim_rows<T extends CellValue>(
  rows: T[][],
  args: ExtraReadFileOptions,
): T[][] {
  if (args.trim_string ?? true) {
    rows = trim_string(rows)
  }
  if ((args.trim_rows ?? true) || (args.trim_cols ?? true)) {
    rows = trim_cell(rows, args)
  }
  return rows
}

function trim_string<T extends CellValue>(rows: T[][]): T[][] {
  return rows.map(cols =>
    cols.map(value =>
      typeof value === 'string' ? (value.trim() as T) : value,
    ),
  )
}

function trim_cell<T extends CellValue>(
  rows: T[][],
  args: { trim_rows?: boolean; trim_cols?: boolean },
): T[][] {
  if (rows.length === 0) {
    return rows
  }
  let trim_rows = args.trim_rows ?? true
  let trim_cols = args.trim_cols ?? true
  let start_row = 0
  let end_row = rows.length - 1
  let start_col = 0
  let end_col = rows[0].length - 1

  for (; end_row >= start_row && end_col >= start_col; ) {
    // trim tailing row
    let has_value = false
    for (let c = start_col; trim_rows && c <= end_col; c++) {
      let value = rows[end_row][c]
      if (value !== null && value !== '') {
        has_value = true
        break
      }
    }
    if (trim_rows && !has_value) {
      end_row--
      continue
    }

    // trim tailing col
    has_value = false
    for (let r = start_row; trim_cols && r <= end_row; r++) {
      let value = rows[r][end_col]
      if (value !== null && value !== '') {
        has_value = true
        break
      }
    }
    if (trim_cols && !has_value) {
      end_col--
      continue
    }

    // trim leading row
    has_value = false
    for (let c = start_col; trim_rows && c <= end_col; c++) {
      let value = rows[start_row][c]
      if (value !== null && value !== '') {
        has_value = true
        break
      }
    }
    if (trim_rows && !has_value) {
      start_row++
      continue
    }

    // trim leading col
    has_value = false
    for (let r = start_row; trim_cols && r <= end_row; r++) {
      let value = rows[r][start_col]
      if (value !== null && value !== '') {
        has_value = true
        break
      }
    }
    if (trim_cols && !has_value) {
      start_col++
      continue
    }

    break
  }

  if (end_row < start_row || end_col < start_col) {
    return []
  }

  return rows
    .slice(start_row, end_row + 1)
    .map(row => row.slice(start_col, end_col + 1))
}

export function read_csv_file(
  args: {
    file: string
  } & ExtraReadFileOptions,
): SheetData<string> & { separator: string } {
  let file = args.file
  let text = readFileSync(file, 'utf-8')

  let separator = args.separator
  if (!separator && file.endsWith('.tsv')) {
    separator = '\t'
  }
  let rows: string[][]
  if (separator) {
    rows = from_csv(text, separator)
  } else {
    let result = infer_csv_separator(text)
    rows = result.rows
    separator = result.separator
  }
  rows = trim_rows(rows, args)
  let name = infer_sheet_name(file)
  return { name, rows, separator }
}

export function infer_csv_separator(text: string): {
  separator: ',' | '\t'
  rows: string[][]
} {
  let comma = from_csv(text, ',')
  let tab = from_csv(text, '\t')

  let comma_count = 0
  for (let row of comma) {
    comma_count += row.length
  }

  let tab_count = 0
  for (let row of tab) {
    tab_count += row.length
  }

  return tab_count > comma_count
    ? { separator: '\t', rows: tab }
    : { separator: ',', rows: comma }
}

export function read_md_file(
  args: {
    file: string
  } & ExtraReadFileOptions,
): SheetData<string>[] {
  let file = args.file
  let name = infer_sheet_name(file)
  let text = readFileSync(file, 'utf-8')
  let lines = text.split('\n')
  let sheets: SheetData<string>[] = []
  let offset = 0
  while (offset < lines.length) {
    let start_index = find_index({
      lines,
      offset,
      predicate: line => line.startsWith('|'),
    })
    if (start_index === -1) {
      break
    }
    let end_index = find_index({
      lines,
      offset: start_index + 1,
      predicate: line => !line.startsWith('|'),
    })
    if (end_index === -1) {
      end_index = lines.length
    }
    let rows: string[][] = []
    for (let i = start_index; i < end_index; i++) {
      rows.push(parse_md_line(lines[i]))
    }
    rows.splice(1, 1)
    rows = trim_rows(rows, args)
    sheets.push({ name: name + `-${sheets.length + 1}`, rows })
    offset = end_index
  }
  if (sheets.length === 1) {
    sheets[0].name = name
  }
  return sheets
}

export function read_txt_file(args: { file: string }): SheetData<string>[] {
  let file = args.file
  let name = infer_sheet_name(file)
  let text = readFileSync(file, 'utf-8')
  let lines = text.split('\n')
  let sheets: SheetData<string>[] = []
  let offset = 0
  while (offset < lines.length) {
    let start_index = find_index({
      lines,
      offset,
      predicate: line => line.startsWith('+-'),
    })
    if (start_index === -1) {
      break
    }
    let end_index = find_index({
      lines,
      offset: start_index + 3,
      predicate: line => line.startsWith('+-'),
    })
    if (end_index === -1) {
      end_index = lines.length
    }
    let rows: string[][] = []
    // parse headers row
    rows.push(parse_txt_line(lines[start_index + 1]))
    // parse value rows
    for (let i = start_index + 3; i < end_index; i++) {
      rows.push(parse_txt_line(lines[i]))
    }
    sheets.push({ name: name + `-${sheets.length + 1}`, rows })
    offset = end_index + 1
  }
  if (sheets.length === 1) {
    sheets[0].name = name
  }
  return sheets
}

function find_index(args: {
  lines: string[]
  offset: number
  predicate: (line: string) => boolean
}): number {
  let { lines, offset, predicate } = args
  for (let i = offset; i < lines.length; i++) {
    if (predicate(lines[i])) {
      return i
    }
  }
  return -1
}

function parse_md_line(line: string) {
  let cells: string[] = []
  let buffer = ''
  for (let i = 1; i < line.length; i++) {
    switch (line[i]) {
      case '|': {
        cells.push(
          buffer
            .replaceAll('<br>', '\n')
            .replaceAll('<br/>', '\n')
            .replaceAll('<br />', '\n')
            .trim(),
        )
        buffer = ''
        break
      }
      case '\\': {
        i++
        buffer += line[i] || ''
        break
      }
      default: {
        buffer += line[i]
      }
    }
  }
  return cells
}

function parse_txt_line(line: string) {
  let cells: string[] = []
  let buffer = ''
  for (let i = 1; i < line.length; i++) {
    switch (line[i]) {
      case '|': {
        cells.push(
          buffer
            .replaceAll('\\t', '\t')
            .replaceAll('\\r', '\r')
            .replaceAll('\\n', '\n')
            .replaceAll('\\\\', '\\')
            .trim(),
        )
        buffer = ''
        break
      }
      case '\\': {
        i++
        buffer += line[i] || ''
        break
      }
      default: {
        buffer += line[i]
      }
    }
  }
  return cells
}

export function write_csv_file(args: {
  file: string
  rows: CellValue[][]
  separator?: string
}) {
  let file = args.file
  let separator = args.separator
  if (!separator && file.endsWith('.tsv')) {
    separator = '\t'
  }
  if (!separator && file.endsWith('.txt')) {
    separator = ' | '
  }
  if (!separator) {
    separator = ','
  }
  let newline = file.endsWith('.txt') ? '\\n' : '\n'
  let text = to_csv(
    args.rows.map(row => row.map(col => value_to_string(col, newline))),
    separator,
  )
  writeFileSync(file, text, 'utf-8')
}

function value_to_string(value: CellValue, line_break: string) {
  if (value === null) {
    return ''
  }
  if (typeof value === 'string') {
    return line_break === '\n' ? value : value.replaceAll('\n', line_break)
  }
  if (value instanceof Date) {
    return value.toISOString()
  }
  return String(value)
}

export function write_xlsx_file(args: {
  file: string
  sheets: SheetData<CellValue>[]
}) {
  let file = args.file
  let workbook = utils.book_new()
  for (let { name, rows } of args.sheets) {
    let sheet = utils.aoa_to_sheet(rows)
    utils.book_append_sheet(workbook, sheet, name)
  }
  writeFile(workbook, file)
}

function count_lengths(rows: string[][]): number[] {
  if (rows.length === 0) {
    return []
  }

  let lengths = rows[0].map(col => col.length)
  for (let r = 1; r < rows.length; r++) {
    let cols = rows[r]
    for (let c = 0; c < cols.length; c++) {
      let length = count_char_width(cols[c])
      if (length > lengths[c]) {
        lengths[c] = length
      }
    }
  }
  return lengths
}

export function write_md_file(args: { file: string; rows: CellValue[][] }) {
  if (args.rows.length === 0) {
    return
  }

  let rows = args.rows.map(cols =>
    cols.map(col => value_to_string(col, '<br>')),
  )

  let lengths = count_lengths(rows)

  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] < 3) {
      lengths[i] = 3
    }
  }

  let text = ''
  for (let r = 0; r < rows.length; r++) {
    let row = rows[r]
    text += '|'
    for (let c = 0; c < row.length; c++) {
      let cell_length = lengths[c]
      let value = row[c]
      let value_length = count_char_width(value)
      if (value_length < cell_length) {
        value += ' '.repeat(cell_length - value_length)
      }
      text += ` ${value} |`
    }
    text += '\n'
    if (r === 0) {
      text += '|'
      for (let c = 0; c < row.length; c++) {
        let length = lengths[c]
        text += ` ${'-'.repeat(length)} |`
      }
      text += '\n'
    }
  }
  writeFileSync(args.file, text, 'utf-8')
}

type ColType = 'null' | 'int' | 'real' | 'text'

function infer_col_types(rows: CellValue[][]): ColType[] {
  if (rows.length === 0) {
    return []
  }

  let types: ColType[] = []
  for (let r = 1; r < rows.length; r++) {
    let row = rows[r]
    for (let c = 0; c < row.length; c++) {
      let value = row[c]
      let type = to_col_type(value)
      if (types[c] === type) {
        continue
      }
      if (!types[c] || types[c] === 'null') {
        types[c] = type
        continue
      }
      if (types[c] === 'int' && type === 'real') {
        types[c] = 'real'
        continue
      }
      if (type === 'text') {
        types[c] = 'text'
        continue
      }
    }
  }
  return types
}

function to_col_type(value: CellValue): ColType {
  if (value === null || value === '') {
    return 'null'
  }
  if (typeof value === 'string') {
    let num = +value
    let str = String(num)
    if (str === value || str + '.0' === value) {
      value = num
    }
  }
  if (typeof value === 'number') {
    if (Number.isInteger(value)) {
      return 'int'
    }
    if (Number.isFinite(value)) {
      return 'real'
    }
    return 'int'
  }
  return 'text'
}

export function write_txt_file(args: { file: string; rows: CellValue[][] }) {
  let value_rows = args.rows
  if (value_rows.length === 0) {
    return
  }

  let str_rows = value_rows.map(cols =>
    cols.map(col =>
      value_to_string(col, '\n')
        .replaceAll('\\', '\\\\')
        .replaceAll('\t', '\\t')
        .replaceAll('\r', '\\r')
        .replaceAll('\n', '\\n'),
    ),
  )

  let lengths = count_lengths(str_rows)
  let types = infer_col_types(value_rows)

  let text = ''

  let border =
    '+' + lengths.map(length => '-'.repeat(length + 2)).join('+') + '+'

  text += border + '\n'

  for (let r = 0; r < str_rows.length; r++) {
    let row = str_rows[r]
    text += '|'
    for (let c = 0; c < row.length; c++) {
      let type = types[c]
      let align =
        r === 0
          ? 'center'
          : type === 'int' || type === 'real'
            ? 'left'
            : 'right'
      let cell_length = lengths[c]
      let str = row[c]
      let str_length = count_char_width(str)
      let padding = cell_length - str_length
      if (padding > 0) {
        if (align === 'center') {
          let left_padding = Math.floor(padding / 2)
          let right_padding = padding - left_padding
          str = ' '.repeat(left_padding) + str + ' '.repeat(right_padding)
        } else if (align === 'right') {
          str = str + ' '.repeat(padding)
        } else if (align === 'left') {
          str = ' '.repeat(padding) + str
        }
      }
      text += ` ${str} |`
    }
    text += '\n'
    if (r === 0) {
      text += border + '\n'
    }
  }

  text += border + '\n'

  writeFileSync(args.file, text, 'utf-8')
}

function count_char_width(text: string) {
  let width = 0
  for (let char of text) {
    if (/[一-鿕|㐀-䷿|〱-㏿|가-힣|、-〠|！-｠|￠-￦|띀-렝]/.test(char)) {
      width += 2
    } else {
      width += 1
    }
  }
  return width
}

export function read_json_file(
  args: {
    file: string
    format?: 'array' | 'object'
  } & ExtraReadFileOptions,
): SheetData<CellValue> {
  let { file, format } = args
  let name = infer_sheet_name(file)
  let text = readFileSync(file, 'utf-8')
  let json = JSON.parse(text)
  switch (format) {
    case 'array': {
      if (!Array.isArray(json)) {
        throw new Error('Invalid JSON file, expected array')
      }
      for (let item of json) {
        if (!Array.isArray(item)) {
          throw new Error('Invalid JSON file, expected array of arrays')
        }
      }
      let rows = trim_rows(json, args)
      return { name, rows }
    }
    case 'object': {
      if (is_object(json)) {
        json = [json]
      }
      if (!Array.isArray(json)) {
        throw new Error('Invalid JSON file, expected array of objects')
      }
      for (let item of json) {
        if (!is_object(item)) {
          throw new Error('Invalid JSON file, expected array of objects')
        }
      }
      let rows = objects_to_rows<CellValue>(json)
      rows = trim_rows(rows, args)
      return { name, rows }
    }
    default: {
      // infer format from data

      if (is_object(json)) {
        json = [json]
      }

      if (!Array.isArray(json)) {
        throw new Error('Invalid JSON file, expected array')
      }

      for (let item of json) {
        if (Array.isArray(item)) {
          return read_json_file({ ...args, file, format: 'array' })
        }
        if (is_object(item)) {
          return read_json_file({ ...args, file, format: 'object' })
        }
        throw new Error(
          'Invalid JSON file, expected array of objects or arrays',
        )
      }

      return { name, rows: [] }
    }
  }
}

export function write_json_file(args: {
  file: string
  rows: CellValue[][]
  /** @default 'object' */
  format?: 'array' | 'object'
}) {
  let { file, rows } = args
  let format = args.format || 'object'
  let values = format === 'object' ? rows_to_objects(rows) : rows
  let text = '['
  for (let i = 0; i < values.length; i++) {
    if (i !== 0) {
      text += ','
    }
    text += '\n  ' + JSON.stringify(values[i])
  }
  text += '\n]\n'
  writeFileSync(file, text, 'utf-8')
}

function is_object(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

export function filter_fields<T extends CellValue>(args: {
  rows: T[][]
  fields?: string[]
  exclude_fields?: string[]
}): T[][] {
  let { rows, fields, exclude_fields: excluded } = args
  if (rows.length === 0) {
    return rows
  }
  if (!fields?.length && !excluded?.length) {
    return rows
  }
  if (fields?.length && excluded?.length) {
    throw new Error('Cannot filter by both including and excluding fields')
  }
  let headers = rows[0].map(header => String(header))
  let indices: number[] = []
  if (fields?.length) {
    for (let name of fields) {
      let index = headers.indexOf(name)
      if (index === -1) {
        console.warn(
          `Skip field: ${JSON.stringify(name)}, not found in headers`,
        )
        continue
      }
      indices.push(index)
    }
  } else {
    for (let i = 0; i < headers.length; i++) {
      if (!excluded?.includes(headers[i])) {
        indices.push(i)
      }
    }
  }
  return rows.map(row => indices.map(index => row[index]))
}

export function rows_to_objects<T>(rows: T[][]): Record<string, T>[] {
  if (rows.length === 0) {
    return []
  }
  let objects: Record<string, T>[] = []
  let headers = rows[0]
  for (let i = 1; i < rows.length; i++) {
    let row = rows[i]
    let object: Record<string, T> = {}
    for (let j = 0; j < headers.length; j++) {
      object[headers[j] as string] = row[j]
    }
    objects.push(object)
  }
  return objects
}

export function objects_to_rows<T>(
  objects: Record<string, T>[],
): (T | string | null)[][] {
  if (objects.length === 0) {
    return []
  }
  let header_set = new Set<string>()
  for (let object of objects) {
    for (let header of Object.keys(object)) {
      header_set.add(header)
    }
  }
  let headers = Array.from(header_set)
  let rows: (T | string | null)[][] = [headers]
  for (let object of objects) {
    let row: (T | string | null)[] = []
    for (let header of headers) {
      if (header in object) {
        row.push(object[header as keyof typeof object])
      } else {
        row.push(null)
      }
    }
    rows.push(row)
  }
  return rows
}
