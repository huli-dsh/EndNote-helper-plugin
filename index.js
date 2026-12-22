import { execFile } from 'node:child_process'
import { existsSync, readdirSync } from 'node:fs'
import { homedir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

import { createUiHandler } from './src/ui_api.js'

const execFileAsync = promisify(execFile)
const TOOL_NAME = 'endnote_helper'
const PLUGIN_DIR = path.dirname(fileURLToPath(import.meta.url))
const SCRIPT_PATH = path.join(PLUGIN_DIR, 'src', 'endnote_helper.py')

export const inject = ['tools']

/**
 * Find the bundled Python used by DSH. The helper needs python-docx and lxml,
 * both of which are shipped with that runtime.
 * @returns {string | undefined}
 */
function findPython() {
  const candidates = []
  if (process.env.DSH_ENDNOTE_HELPER_PYTHON) candidates.push(process.env.DSH_ENDNOTE_HELPER_PYTHON)

  const dshHome = process.env.DSH_HOME || path.join(homedir(), '.dsh')
  const runtimes = path.join(dshHome, 'dsh-runtimes')
  if (existsSync(runtimes)) {
    try {
      for (const name of readdirSync(runtimes)) {
        candidates.push(path.join(runtimes, name, 'dependencies', 'python', 'python.exe'))
      }
    } catch {
      // Keep the other discovery paths available.
    }
  }

  // The DSH Host may run from the bundled node runtime or its Electron
  // executable. Walk up a few levels to find the sibling python payload.
  let cursor = path.dirname(process.execPath)
  for (let depth = 0; depth < 6; depth += 1) {
    candidates.push(path.join(cursor, 'dependencies', 'python', 'python.exe'))
    const parent = path.dirname(cursor)
    if (parent === cursor) break
    cursor = parent
  }

  return candidates.find(candidate => candidate && existsSync(candidate))
}

/**
 * @param {string} text
 * @returns {string}
 */
function compact(text) {
  return text.replace(/\s+/g, ' ').trim()
}

/**
 * @param {string} action
 * @param {unknown} error
 * @returns {string}
 */
function errorText(action, error) {
  if (error && typeof error === 'object') {
    const stdout = /** @type {{stdout?: unknown}} */ (error).stdout
    if (typeof stdout === 'string' && stdout.trim()) {
      try {
        const parsed = JSON.parse(stdout.trim())
        if (parsed && typeof parsed.error === 'string') return parsed.error
      } catch {
        // Fall through to the ordinary error text below.
      }
    }
    if (error instanceof Error && error.message) {
      return error.message.replace(new RegExp(`^Command failed:.*?${action}`, 's'), '')
    }
  }
  return `EndNote helper ${action} failed`
}

const SUMMARY_SCHEMA = {
  type: 'object',
  additionalProperties: true,
  properties: {
    citation_groups: { type: 'integer' },
    cited_unique_references: { type: 'integer' },
    references: { type: 'integer' },
    library_active_records: { type: 'integer' },
    matched_references: { type: 'integer' },
    plain_citation_groups: { type: 'integer' },
    existing_endnote_citation_fields: { type: 'integer' },
    existing_labeled_fields: { type: 'integer' },
    existing_empty_fields: { type: 'integer' },
    fields_with_record_data: { type: 'integer' },
    fields_without_record_data: { type: 'integer' },
    fields_current: { type: 'integer' },
    fields_stale: { type: 'integer' },
    fields_incomplete: { type: 'integer' },
    library_first_author_mismatches: { type: 'integer' },
  },
  required: [
    'citation_groups',
    'cited_unique_references',
    'references',
    'library_active_records',
    'matched_references',
    'plain_citation_groups',
    'existing_endnote_citation_fields',
    'existing_labeled_fields',
    'existing_empty_fields',
    'fields_with_record_data',
    'fields_without_record_data',
    'fields_current',
    'fields_stale',
    'fields_incomplete',
    'library_first_author_mismatches',
  ],
}

const OUTPUT_SCHEMA = {
  type: 'object',
  additionalProperties: true,
  properties: {
    ok: { type: 'boolean' },
    action: { type: 'string' },
    document: { type: 'string' },
    library: {
      type: 'object',
      additionalProperties: true,
      properties: {
        argument: { type: 'string' },
        sdb_path: { type: 'string' },
        sdb_sha256: { type: 'string' },
        active_records: { type: 'integer' },
      },
      required: ['argument', 'sdb_path', 'sdb_sha256', 'active_records'],
    },
    summary: SUMMARY_SCHEMA,
    issues: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: true,
        properties: {
          severity: { type: 'string' },
          code: { type: 'string' },
          message: { type: 'string' },
        },
        required: ['severity', 'code', 'message'],
      },
    },
    outputs: {
      type: 'object',
      additionalProperties: true,
      properties: {
        directory: { type: 'string' },
        analysis_json: { type: 'string' },
        report_md: { type: 'string' },
        preview_docx: { type: 'string' },
        native_docx: { type: 'string' },
        native_library_zip: { type: 'string' },
      },
      required: ['directory', 'analysis_json', 'report_md'],
    },
    field_counts: { type: 'object', additionalProperties: true },
    preview: { type: 'object', additionalProperties: true },
    native: { type: 'object', additionalProperties: true },
  },
  required: ['ok', 'action', 'document', 'library', 'summary', 'issues', 'outputs'],
}

/**
 * @param {unknown} _args
 * @param {any} value
 * @returns {{type: 'text', text: string}[]}
 */
function renderToolResult(_args, value) {
  const summary = value.summary
  const lines = [
    `EndNote helper (${value.action}): ${summary.citation_groups} citation groups, ${summary.references} numbered references, ${summary.matched_references} matched to ${summary.library_active_records} active EndNote records.`,
    `Plain-text citation groups: ${summary.plain_citation_groups}. Existing EndNote citation fields: ${summary.existing_endnote_citation_fields} (${summary.fields_stale} stale, ${summary.fields_incomplete} incomplete, ${summary.existing_empty_fields} empty).`,
  ]
  if (summary.library_first_author_mismatches > 0) {
    lines.push(`Library metadata reminders: ${summary.library_first_author_mismatches} first-author names may need review.`)
  }
  if (value.issues.length > 0) {
    lines.push(`Issues: ${value.issues.map(issue => issue.code).join(', ')}. See report.md for details.`)
  }
  lines.push(`Report: ${value.outputs.report_md}`)
  lines.push(`Details: ${value.outputs.analysis_json}`)
  if (value.outputs.preview_docx) {
    lines.push(`Preview DOCX (EndNote temporary citations, not native fields): ${value.outputs.preview_docx}`)
    if (value.action === 'native') {
      lines.push('The preview above is an intermediate artifact; use the native DOCX below.')
    } else {
      lines.push('Do not treat the preview as the final manuscript. Use action="native" on Windows with Word and EndNote to create genuine fields.')
    }
  }
  if (value.action === 'native' && value.native) {
    const native = value.native
    lines.push(`Native DOCX: ${value.outputs.native_docx}`)
    lines.push(`Native fields: ${native.cite_fields} EN.CITE fields (${native.record_occurrences} record citations, ${native.unique_records} unique records); ${native.bibliography_fields} EN.REFLIST with ${native.bibliography_entries} entries; style: ${native.document_style || 'unknown'}.`)
    lines.push(`Native library copy (ZIP): ${value.outputs.native_library_zip}`)
    lines.push(`Input unchanged: document=${native.input_document_unchanged}, library=${native.input_library_unchanged}.`)
    if (Array.isArray(native.warnings) && native.warnings.length > 0) {
      lines.push(`Native warnings: ${native.warnings.join(' ')}`)
    }
  }
  if (value.action === 'analyze') lines.push('No Word file was modified by analyze.')
  return [{ type: 'text', text: lines.join('\n') }]
}

/**
 * @param {any} ctx
 */
function buildTool(ctx) {
  return {
    name: TOOL_NAME,
    description: 'Deterministically map numeric bracketed citations in a Word manuscript ( .docx, not PDF) to records in a local EndNote library. analyze writes report.md and analysis.json only; prepare also writes an offline preview DOCX with temporary citations; native (Windows only) additionally opens Microsoft Word with EndNote CWYW to write a separate DOCX with genuine EN.CITE and EN.REFLIST fields. Before native, close Word and EndNote and select a valid EndNote output style; native uses an isolated library copy, requires the complete .enl plus .Data, temporarily moves the Zotero Word startup template if present and restores it, and saves a native-library ZIP. The source document and original library are not modified. Supports [1], [3, 4], [29-31] and a numbered [n] reference list; no LLM is called; only a compact summary returns to chat.',
    parameters: {
      type: 'object',
      additionalProperties: false,
      properties: {
        action: {
          type: 'string',
          enum: ['analyze', 'prepare', 'native'],
          description: 'analyze: inspect and report only. prepare: also write a preview with temporary citations. native: also run Word/EndNote CWYW and produce a native-field DOCX and a library ZIP (Windows only; close Word/EndNote first).',
        },
        document_path: {
          type: 'string',
          description: 'Absolute path to the input .docx manuscript. The file is only read.',
        },
        library_path: {
          type: 'string',
          description: 'Absolute path to the EndNote .enl, its .Data directory, or its .Data/sdb/sdb.eni snapshot to read. The library is only read.',
        },
        output_dir: {
          type: 'string',
          description: 'Absolute directory for report.md, analysis.json, and (for prepare) the preview DOCX.',
        },
      },
      required: ['action', 'document_path', 'library_path', 'output_dir'],
    },
    output: {
      schema: OUTPUT_SCHEMA,
      render: renderToolResult,
    },
    async execute(args, exec) {
      if (!args || typeof args !== 'object') throw new Error('endnote_helper requires an object argument')
      const { action, document_path: documentPath, library_path: libraryPath, output_dir: outputDir } = args
      if (action !== 'analyze' && action !== 'prepare' && action !== 'native') throw new Error('endnote_helper action must be "analyze", "prepare", or "native"')
      for (const [name, value] of Object.entries({ document_path: documentPath, library_path: libraryPath, output_dir: outputDir })) {
        if (typeof value !== 'string' || value.trim() === '') throw new Error(`endnote_helper ${name} must be a non-empty absolute path`)
        if (!path.isAbsolute(value)) throw new Error(`endnote_helper ${name} must be an absolute path`)
      }
      const python = findPython()
      if (!python) throw new Error('endnote_helper cannot find the bundled DSH Python runtime with python-docx/lxml. Set DSH_ENDNOTE_HELPER_PYTHON to a compatible python.exe path.')
      if (!existsSync(SCRIPT_PATH)) throw new Error(`endnote_helper Python script is missing: ${SCRIPT_PATH}`)

      exec.signal?.throwIfAborted?.()
      let result
      try {
        result = await execFileAsync(python, [
          SCRIPT_PATH,
          action,
          '--document', path.resolve(documentPath),
          '--library', path.resolve(libraryPath),
          '--output-dir', path.resolve(outputDir),
        ], {
          encoding: 'utf8',
          windowsHide: true,
          timeout: action === 'native' ? 420000 : 120000,
          maxBuffer: 4 * 1024 * 1024,
          signal: exec.signal,
          env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
        })
      } catch (error) {
        throw new Error(errorText(action, error))
      }

      let payload
      try {
        payload = JSON.parse(String(result.stdout || '').trim())
      } catch {
        throw new Error(`endnote_helper returned unreadable output${result.stderr ? `: ${compact(String(result.stderr)).slice(0, 500)}` : ''}`)
      }
      if (!payload || payload.ok !== true) {
        throw new Error(payload && typeof payload.error === 'string' ? payload.error : 'endnote_helper failed')
      }
      return payload
    },
  }
}

export function apply(ctx) {
  ctx.effect(() => ctx.tools.register(buildTool(ctx)), 'endnote-helper: agent tool')
  ctx.inject(['webServer', 'web'], scoped => {
    const handler = createUiHandler({ web: scoped.web, python: findPython(), pluginDir: PLUGIN_DIR })
    scoped.effect(
      () => scoped.webServer.register({ kind: 'exact', path: '/endnote-helper/api', handler }),
      'endnote-helper: UI API',
    )
  })
}
