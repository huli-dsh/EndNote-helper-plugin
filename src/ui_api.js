import { execFile } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { copyFileSync, cpSync, existsSync, mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { promisify } from 'node:util'

const execFileAsync = promisify(execFile)
const STYLE_CHOICES = ['Numbered', 'Vancouver']
const ENDNOTE_HOME = path.join(os.homedir(), 'Documents', 'EndNote')
const DEFAULT_STORAGE = {
  endnoteLibraryPath: process.env.DSH_ENDNOTE_LIBRARY || path.join(ENDNOTE_HOME, 'My EndNote Library.enl'),
  aggregateLibraryPath: process.env.DSH_ENDNOTE_AGGREGATE_LIBRARY || path.join(ENDNOTE_HOME, 'EndNoteHelper汇总库.enl'),
  archiveRoot: process.env.DSH_ENDNOTE_PAPERS_ROOT || path.join(ENDNOTE_HOME, 'EndNoteHelper任务'),
}

function beijingDateKey(value = new Date()) {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(value)
  const get = (type) => (parts.find(part => part.type === type) || {}).value || ''
  return get('year') + get('month') + get('day')
}

function json(res, status, value) {
  const body = JSON.stringify(value)
  res.statusCode = status
  res.setHeader('Content-Type', 'application/json; charset=utf-8')
  res.setHeader('Cache-Control', 'no-store')
  res.end(body)
}

async function readJson(req, limit = 96 * 1024 * 1024) {
  let size = 0
  const chunks = []
  for await (const chunk of req) {
    size += chunk.length
    if (size > limit) {
      const error = new Error('上传内容过大（限制 96 MB）')
      error.status = 413
      throw error
    }
    chunks.push(chunk)
  }
  try {
    return JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}')
  } catch {
    const error = new Error('请求不是有效的 JSON')
    error.status = 400
    throw error
  }
}

function safeStem(name) {
  const base = path.basename(String(name || 'file')).replace(/\.ens$/i, '')
  return base.replace(/[^A-Za-z0-9\u4e00-\u9fff._-]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 64) || 'style'
}

function styleFolders() {
  const home = process.env.USERPROFILE || os.homedir()
  return [
    process.env.DSH_ENDNOTE_STYLES,
    path.join(home, 'Documents', 'EndNote', 'Styles'),
    path.join(process.env.APPDATA || home, 'EndNote', 'Styles'),
  ].filter(Boolean)
}

function availableStyles() {
  const found = new Map()
  for (const folder of styleFolders()) {
    if (!existsSync(folder)) continue
    for (const name of readdirSync(folder)) {
      if (!name.toLowerCase().endsWith('.ens')) continue
      const key = name.slice(0, -4).toLowerCase()
      if (!found.has(key)) found.set(key, { name: name.slice(0, -4), path: path.join(folder, name) })
    }
  }
  return [...found.values()].sort((a, b) => a.name.localeCompare(b.name))
}

function installEns(sourcePath) {
  if (!sourcePath || !existsSync(sourcePath)) throw new Error('上传的 .ens 文件不存在')
  const bytes = readFileSync(sourcePath)
  if (bytes.length < 100 || bytes.length > 5 * 1024 * 1024) throw new Error('.ens 文件大小异常')
  if (!bytes.subarray(0, 4096).toString('latin1').includes('RSFTSTYL')) throw new Error('不是有效的 EndNote .ens 样式文件')
  const folder = path.join(process.env.USERPROFILE || os.homedir(), 'Documents', 'EndNote', 'Styles')
  mkdirSync(folder, { recursive: true })
  const stem = safeStem(sourcePath)
  let targetStem = stem
  for (let suffix = 2; suffix < 100; suffix += 1) {
    const target = path.join(folder, targetStem + '.ens')
    if (!existsSync(target)) {
      writeFileSync(target, bytes)
      return targetStem
    }
    const old = readFileSync(target)
    if (old.equals(bytes)) return targetStem
    targetStem = `${stem}-${suffix}`
  }
  throw new Error('无法为 .ens 找到可安装的文件名')
}

function stripHtml(value) {
  return String(value || '')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/\s+/g, ' ')
    .trim()
}

function titleOf(html) {
  const match = String(html || '').match(/<title[^>]*>([\s\S]*?)<\/title>/i)
  return match ? stripHtml(match[1]).slice(0, 180) : ''
}

function ensLinksFrom(html, baseUrl) {
  const text = String(html || '')
  const found = []
  for (const match of text.matchAll(/href\s*=\s*["']([^"']+)["']/gi)) {
    const href = match[1]
    if (!/\.ens(?:\?|#|$)/i.test(href)) continue
    try { found.push(new URL(href, baseUrl || undefined).href) } catch {}
  }
  for (const match of text.matchAll(/https?:\/\/[^\s"'<>]+\.ens(?:\?[^\s"'<>]*)?/gi)) {
    found.push(match[0])
  }
  return [...new Set(found)].slice(0, 8)
}

function fetchResultText(value) {
  if (typeof value === 'string') return value
  if (!value || typeof value !== 'object') return ''
  if (typeof value.content === 'string') return value.content
  if (typeof value.text === 'string') return value.text
  if (value.body && typeof value.body.content === 'string') return value.body.content
  return ''
}

async function rawFetch(url, timeoutMs = 12000) {
  const signal = typeof AbortSignal.timeout === 'function' ? AbortSignal.timeout(timeoutMs) : undefined
  const response = await fetch(url, { signal, redirect: 'follow' })
  if (!response.ok) throw new Error(`HTTP ${response.status}`)
  return await response.arrayBuffer()
}

function findJob(jobs, id) {
  return typeof id === 'string' ? jobs.get(id) : undefined
}

export function createUiHandler({ web, python, pluginDir }) {
  const uiRoot = path.join(pluginDir, 'out', 'ui')
  const uploads = path.join(uiRoot, 'uploads')
  const settingsPath = path.join(uiRoot, 'storage-settings.json')
  mkdirSync(uploads, { recursive: true })
  const normalizedStorage = (input = {}) => ({
    endnoteLibraryPath: path.resolve(String(input.endnoteLibraryPath || '').trim() || DEFAULT_STORAGE.endnoteLibraryPath),
    aggregateLibraryPath: path.resolve(String(input.aggregateLibraryPath || '').trim() || DEFAULT_STORAGE.aggregateLibraryPath),
    archiveRoot: path.resolve(String(input.archiveRoot || '').trim() || DEFAULT_STORAGE.archiveRoot),
  })
  const readStorage = () => {
    try { return normalizedStorage(JSON.parse(readFileSync(settingsPath, 'utf8'))) } catch { return normalizedStorage() }
  }
  let settings = readStorage()
  try { mkdirSync(settings.archiveRoot, { recursive: true }) } catch {}
  const jobs = new Map()
  const workflow = path.join(pluginDir, 'src', 'endnote_workflow.py')
  const env = { ...process.env, PYTHONIOENCODING: 'utf-8' }

  function librarySdbFor(enlPath) {
    return path.join(String(enlPath).replace(/\.enl$/i, '') + '.Data', 'sdb', 'sdb.eni')
  }

  function validateStoragePaths(libraryPath, aggregatePath) {
    if (!libraryPath.toLowerCase().endsWith('.enl') || !existsSync(libraryPath)) {
      throw new Error('EndNote 数据位置必须是已存在的 .enl 文件')
    }
    if (!existsSync(librarySdbFor(libraryPath))) throw new Error('EndNote 数据位置缺少同名 .Data/sdb/sdb.eni')
    if (!path.isAbsolute(libraryPath) || !path.isAbsolute(aggregatePath)) throw new Error('存储位置必须使用绝对路径')
  }

  function saveSettings(payload) {
    const incoming = payload.settings && typeof payload.settings === 'object' ? payload.settings : {}
    const candidate = normalizedStorage({ ...settings, ...incoming })
    validateStoragePaths(candidate.endnoteLibraryPath, candidate.aggregateLibraryPath)
    let createdAggregate = false
    if (!existsSync(candidate.aggregateLibraryPath)) {
      if (existsSync(candidate.aggregateLibraryPath.replace(/\.enl$/i, '') + '.Data')) {
        throw new Error('新汇总库位置不完整：存在 .Data 文件夹但缺少 .enl 文件')
      }
      const seedLibrary = existsSync(settings.aggregateLibraryPath)
        ? settings.aggregateLibraryPath
        : candidate.endnoteLibraryPath
      if (!existsSync(seedLibrary)) {
        throw new Error('汇总库 .enl 不存在；请先填写存在的 EndNote 数据位置，插件会以它为种子创建汇总库')
      }
      if (path.resolve(seedLibrary).toLowerCase() === path.resolve(candidate.aggregateLibraryPath).toLowerCase()) {
        throw new Error('汇总库位置与源库位置相同但文件不存在')
      }
      mkdirSync(path.dirname(candidate.aggregateLibraryPath), { recursive: true })
      copyFileSync(seedLibrary, candidate.aggregateLibraryPath)
      cpSync(
        seedLibrary.replace(/\.enl$/i, '') + '.Data',
        candidate.aggregateLibraryPath.replace(/\.enl$/i, '') + '.Data',
        { recursive: true },
      )
      createdAggregate = true
    }
    if (!existsSync(librarySdbFor(candidate.aggregateLibraryPath))) {
      throw new Error('汇总库位置缺少同名 .Data/sdb/sdb.eni')
    }
    mkdirSync(candidate.archiveRoot, { recursive: true })
    settings = candidate
    writeFileSync(settingsPath, JSON.stringify(settings, null, 2) + '\n', 'utf8')
    return { ok: true, settings, createdAggregate }
  }

  async function pythonJson(args, timeout = 120000, maxBuffer = 16 * 1024 * 1024) {
    const result = await execFileAsync(python, ['-X', 'utf8', workflow, ...args], { timeout, maxBuffer, env })
    let value
    try { value = JSON.parse(String(result.stdout || '').trim()) } catch {
      throw new Error(`endnote_workflow returned unreadable output${result.stderr ? ': ' + String(result.stderr).slice(0, 500) : ''}`)
    }
    if (!value || value.ok !== true) throw new Error((value && value.error) || 'endnote_workflow failed')
    return value
  }

  async function extractRequirementText(source) {
    const value = String(source || '').trim()
    if (/^https?:\/\//i.test(value)) {
      let raw = ''
      let title = ''
      try {
        const buffer = await rawFetch(value, 15000)
        raw = new TextDecoder('utf-8', { fatal: false }).decode(buffer)
        title = titleOf(raw)
      } catch (error) {
        if (!web || typeof web.fetch !== 'function') throw error
      }
      if (!raw) {
        const fetched = await web.fetch({ url: value })
        raw = fetchResultText(fetched)
        title = titleOf(raw)
      }
      if (!raw) throw new Error('没有读取到期刊要求内容')
      return { text: stripHtml(raw), raw, title, href: value, isUrl: true }
    }
    if (!existsSync(value)) throw new Error('期刊要求文件不存在：' + value)
    const lower = value.toLowerCase()
    if (lower.endsWith('.html') || lower.endsWith('.htm')) {
      const raw = readFileSync(value, 'utf8')
      return { text: stripHtml(raw), raw, title: titleOf(raw), isUrl: false }
    }
    const result = await pythonJson(['extract-text', value], 90000)
    return { text: String(result.text || ''), raw: String(result.text || ''), title: '', isUrl: false }
  }

  async function tryDownloadEns(candidateUrl) {
    try {
      const bytes = Buffer.from(await rawFetch(candidateUrl, 15000))
      if (bytes.length < 100 || bytes.length > 5 * 1024 * 1024) return null
      if (!bytes.subarray(0, 4096).toString('latin1').includes('RSFTSTYL')) return null
      const folder = path.join(uploads, 'ens-' + randomUUID())
      mkdirSync(folder, { recursive: true })
      let name = 'official.ens'
      try {
        const fromUrl = decodeURIComponent(new URL(candidateUrl).pathname.split('/').pop() || '')
        if (/\.ens$/i.test(fromUrl)) name = fromUrl.replace(/[\\/:*?"<>|]/g, '_').slice(0, 120)
      } catch {}
      const target = path.join(folder, name)
      writeFileSync(target, bytes)
      return { path: target, name, url: candidateUrl, source: 'official-requirement-or-search' }
    } catch {
      return null
    }
  }

  async function resolveStyle(payload) {
    const requirement = String(payload.requirement || '').trim()
    const otherRequirements = String(payload.otherRequirements || '').trim()
    if (!requirement) throw new Error('请填写期刊要求的网址或文件')
    const source = await extractRequirementText(requirement)
    let journalName = source.title || ''
    if (!journalName) {
      const firstLine = source.text.split(/\r?\n/).map(x => x.trim()).find(Boolean) || ''
      journalName = firstLine.slice(0, 120)
    }
    let ensLinks = ensLinksFrom(source.raw, source.href)
    let searchQuery = `${journalName} EndNote output style .ens`
    if (otherRequirements) searchQuery += ' ' + otherRequirements.slice(0, 160)

    if (ensLinks.length === 0 && web && typeof web.search === 'function') {
      try {
        const searched = await web.search({ query: searchQuery, maxResults: 5 })
        const sources = Array.isArray(searched.sources) ? searched.sources : []
        for (const result of sources.slice(0, 5)) {
          if (/\.ens(?:\?|#|$)/i.test(result.url || '')) ensLinks.push(result.url)
          else {
            try {
              const page = await rawFetch(result.url, 9000)
              ensLinks.push(...ensLinksFrom(new TextDecoder().decode(page), result.url))
            } catch { /* ignore one unreachable search result */ }
          }
          if (ensLinks.length) break
        }
      } catch { /* search unavailable; fall back to explicit user choice */ }
    }
    ensLinks = [...new Set(ensLinks)].slice(0, 5)

    let officialEns = null
    let candidateUrl = ''
    for (const candidate of ensLinks) {
      const downloaded = await tryDownloadEns(candidate)
      if (downloaded) { officialEns = downloaded; candidateUrl = candidate; break }
      if (!candidateUrl) candidateUrl = candidate
    }

    const installed = availableStyles()
    const styleNames = installed.map(item => item.name)
    let styleName = ''
    if (!officialEns) {
      const lower = (source.text + ' ' + otherRequirements).toLowerCase()
      for (const choice of STYLE_CHOICES) {
        if (new RegExp(`\\b${choice.toLowerCase()}\\b`).test(lower) && styleNames.some(n => n.toLowerCase() === choice.toLowerCase())) {
          styleName = choice
          break
        }
      }
    }
    return {
      ok: true,
      journalName,
      officialEns,
      candidateUrl,
      styleName,
      styleChoices: STYLE_CHOICES.filter(name => styleNames.some(n => n.toLowerCase() === name.toLowerCase())),
      installedStyles: installed.map(item => item.name),
      requiresChoice: !officialEns && !styleName,
      message: officialEns
        ? '已获取官方 .ens 并校验通过。'
        : candidateUrl
          ? '已检索到候选 .ens，但自动下载或文件校验未成功；请上传 .ens 或强制选择 Numbered / Vancouver。'
          : styleName
            ? `未获取到官方 .ens；要求文本提到 ${styleName}，请点击下方样式确认，或上传 .ens。`
            : '未获取到官方 .ens；请上传 .ens 或强制选择 Numbered / Vancouver。',
    }
  }

  function startJob(payload) {
    const documentPath = String(payload.documentPath || '').trim()
    const libraryPath = String(payload.libraryPath || '').trim() || settings.endnoteLibraryPath
    const rawStyle = String(payload.style || '').trim()
    if (!documentPath || !existsSync(documentPath)) throw new Error('论文 .docx 不存在')
    if (!libraryPath || !existsSync(libraryPath)) throw new Error('EndNote 库 .enl 不存在')
    if (!rawStyle) throw new Error('必须先选择输出样式或上传 .ens')
    let styleName = rawStyle
    if (payload.styleIsEns) {
      styleName = installEns(rawStyle)
    } else {
      const choice = STYLE_CHOICES.find(name => name.toLowerCase() === styleName.toLowerCase())
      if (!choice) throw new Error('未获取到官方 .ens 时，只能选择 Numbered 或 Vancouver，或上传 .ens。')
      if (!availableStyles().some(item => item.name.toLowerCase() === choice.toLowerCase())) {
        throw new Error(`EndNote 中未安装输出样式：${choice}`)
      }
      styleName = choice
    }
    const id = randomUUID()
    // One task folder per processed paper, inside the fixed aggregate root.
    // The previous run timestamp/uuid folders remain only as upload staging.
    const archiveRoot = settings.archiveRoot
    mkdirSync(archiveRoot, { recursive: true })
    const paperStem = safeStem(path.basename(documentPath, path.extname(documentPath)))
    const baseName = `${beijingDateKey()}-${paperStem}`
    let folder = path.join(archiveRoot, baseName)
    for (let suffix = 2; existsSync(folder); suffix += 1) folder = path.join(archiveRoot, `${baseName}-${suffix}`)
    mkdirSync(folder, { recursive: true })
    const originalDir = path.join(folder, '原始文件')
    mkdirSync(originalDir, { recursive: true })

    const copyInput = (source, desiredName = '') => {
      if (!source || !existsSync(source) || !statSync(source).isFile()) return null
      const originalName = desiredName || path.basename(source)
      let destination = path.join(originalDir, originalName)
      for (let suffix = 2; existsSync(destination); suffix += 1) {
        const ext = path.extname(originalName)
        destination = path.join(originalDir, `${originalName.slice(0, -ext.length)}-${suffix}${ext}`)
      }
      copyFileSync(source, destination)
      return destination
    }

    const archivedDocument = copyInput(documentPath)
    if (!archivedDocument) throw new Error('无法把论文原稿复制到汇总任务文件夹')
    const requirementSource = String(payload.requirement || '').trim()
    const otherRequirements = String(payload.otherRequirements || '').trim()
    if (requirementSource) {
      if (/^https?:\/\//i.test(requirementSource)) {
        writeFileSync(path.join(originalDir, '要求网址.txt'), requirementSource + '\n', 'utf8')
      } else {
        copyInput(requirementSource, '要求-' + path.basename(requirementSource))
      }
    }
    if (otherRequirements) writeFileSync(path.join(originalDir, '其他要求.txt'), otherRequirements + '\n', 'utf8')
    let styleSource = payload.styleIsEns ? rawStyle : ''
    if (!styleSource) styleSource = (availableStyles().find(item => item.name.toLowerCase() === styleName.toLowerCase()) || {}).path || ''
    const archivedStyle = copyInput(styleSource)
    writeFileSync(
      path.join(folder, 'manifest.json'),
      JSON.stringify({
        createdAt: new Date().toISOString(),
        timeZone: 'Asia/Shanghai',
        paper: path.basename(documentPath),
        originalPaperPath: documentPath,
        archivedPaper: archivedDocument,
        requirement: requirementSource,
        otherRequirements,
        styleName,
        archivedStyle,
        libraryPath,
        libraryName: path.basename(libraryPath),
        folder,
      }, null, 2) + '\n',
      'utf8',
    )
    jobs.set(id, { status: 'running', message: '正在解析引文并调用 Word/EndNote…', folder })
    const args = [
      'native',
      '--document', archivedDocument,
      '--library', libraryPath,
      '--output', folder,
      '--style', styleName,
      '--paper-label', String(payload.paperLabel || path.basename(documentPath)),
      '--aggregate-library', settings.aggregateLibraryPath,
    ]
    pythonJson(args, 600000, 32 * 1024 * 1024)
      .then(result => {
        jobs.set(id, {
          status: 'done',
          folder,
          result: {
            ...result,
            native_docx: result.native && result.native.native_docx,
            native_library_zip: result.native && result.native.native_library_zip,
            report_md: result.outputs && result.outputs.report_md,
          },
        })
      })
      .catch(error => {
        const text = String(error && error.stdout || '').trim()
        let message = error && error.message ? error.message : String(error)
        try {
          const parsed = JSON.parse(text)
          if (parsed && typeof parsed.error === 'string') message = parsed.error
        } catch {}
        jobs.set(id, { status: 'error', error: message.slice(0, 4000), folder })
      })
    return { ok: true, jobId: id, taskFolder: folder }
  }

  return async function handler(req, res) {
    try {
      if (req.method !== 'POST') return json(res, 405, { ok: false, error: 'POST only' })
      const payload = await readJson(req)
      const op = String(payload.op || '')
      if (op === 'upload') {
        const original = path.basename(String(payload.name || 'upload.bin')).replace(/[\\/:*?"<>|]/g, '_')
        const bytes = Buffer.from(String(payload.dataBase64 || ''), 'base64')
        if (!bytes.length || bytes.length > 80 * 1024 * 1024) throw new Error('上传文件为空或过大')
        const folder = path.join(uploads, randomUUID())
        mkdirSync(folder, { recursive: true })
        const target = path.join(folder, original)
        writeFileSync(target, bytes)
        return json(res, 200, { ok: true, path: target, name: original, bytes: bytes.length })
      }
      if (op === 'get_settings') {
        return json(res, 200, { ok: true, settings, defaults: DEFAULT_STORAGE })
      }
      if (op === 'save_settings') {
        return json(res, 200, saveSettings(payload))
      }
      if (op === 'resolve_style') {
        return json(res, 200, await resolveStyle(payload))
      }
      if (op === 'run') {
        return json(res, 200, startJob(payload))
      }
      if (op === 'status') {
        const job = findJob(jobs, payload.jobId)
        if (!job) return json(res, 404, { ok: false, error: '找不到任务（插件可能已重载）' })
        return json(res, 200, { ok: true, job })
      }
      return json(res, 400, { ok: false, error: 'unknown operation: ' + op })
    } catch (error) {
      return json(res, error.status || 500, { ok: false, error: error && error.message ? error.message : String(error) })
    }
  }
}
