import { Context, Schema, Session, h } from 'koishi'
import fs from 'node:fs/promises'
import http from 'node:http'
import path from 'node:path'
import { pathToFileURL } from 'node:url'
import { createChinaEaipHandler } from './china-eaip'

let pdfjsLibPromise: Promise<any> | null = null
let pdfjsWorkerConfigured = false

async function getPdfjsLib() {
  if (!pdfjsLibPromise) {
    pdfjsLibPromise = import('pdfjs-dist/legacy/build/pdf.js')
  }
  const mod = await pdfjsLibPromise
  const pdfjsLib = (mod as any).default ?? mod
  if (!pdfjsWorkerConfigured) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = require.resolve(
      'pdfjs-dist/legacy/build/pdf.worker.js'
    )
    pdfjsWorkerConfigured = true
  }
  return pdfjsLib
}

export const name = 'chartfox'
export const inject = ['puppeteer', 'canvas']

export interface Config {
  baseUrl: string
  clientId: string
  clientSecret: string
  redirectUri: string
  scope: string
  outputDir: string
  tokenCachePath: string
  autoListen: boolean
  accessToken?: string
  tokenType?: string
}

export const Config: Schema<Config> = Schema.object({
  baseUrl: Schema.string().default('https://api.chartfox.org'),
  clientId: Schema.string().required(),
  clientSecret: Schema.string().required(),
  redirectUri: Schema.string().default('http://localhost:8189/callback'),
  scope: Schema.string().default(
    'airports:view charts:index charts:view charts:view_source_url charts:files'
  ),
  outputDir: Schema.string().default('charts'),
  tokenCachePath: Schema.string().default('chartfox-token.json'),
  autoListen: Schema.boolean().default(false),
  accessToken: Schema.string().role('secret'),
  tokenType: Schema.string().default('Bearer'),
})

export function apply(ctx: Context, config: Config) {
  const logger = ctx.logger('chartfox')
  const chinaEaip = createChinaEaipHandler(ctx)
  const TEMP_DIR = path.resolve(process.cwd(), 'temp', 'chartfox')
  const CLEANUP_MS = 30 * 60 * 1000

  fs.mkdir(TEMP_DIR, { recursive: true }).catch(() => null)

  function normalizeToken(rawToken?: string, rawType?: string) {
    let token = rawToken?.trim()
    let type = rawType?.trim() || 'Bearer'
    if (token?.toLowerCase().startsWith('bearer ')) {
      token = token.slice(7).trim()
      type = 'Bearer'
    }
    if (token?.toLowerCase().startsWith('token ')) {
      token = token.slice(6).trim()
      type = 'Token'
    }
    return { token, type }
  }

  let { token: accessToken, type: tokenType } = normalizeToken(
    config.accessToken,
    config.tokenType
  )

  const baseUrl = config.baseUrl.replace(/\/$/, '')

  async function loadTokenCache() {
    if (accessToken) return
    try {
      logger.debug(`读取 token 缓存: ${config.tokenCachePath}`)
      const raw = await fs.readFile(config.tokenCachePath, 'utf8')
      const parsed = JSON.parse(raw)
      if (parsed?.accessToken) {
        const normalized = normalizeToken(parsed.accessToken, parsed.tokenType)
        accessToken = normalized.token
        tokenType = normalized.type
        logger.info(`已加�?token 缓存: type=${tokenType}, len=${accessToken.length}`)
      }
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'ENOENT') {
        logger.warn(`读取 token 缓存失败: ${(err as Error).message}`)
        throw err
      }
    }
  }

  async function saveTokenCache() {
    if (!accessToken) return
    const payload = { accessToken: accessToken.trim(), tokenType }
    logger.debug(`写入 token 缓存: ${config.tokenCachePath}`)
    await fs.writeFile(config.tokenCachePath, JSON.stringify(payload, null, 2), 'utf8')
  }

  function buildAuthorizeUrl() {
    const params = new URLSearchParams({
      response_type: 'code',
      client_id: config.clientId,
      redirect_uri: config.redirectUri,
      scope: config.scope,
    })
    const url = `${baseUrl}/oauth/authorize?${params.toString()}`
    logger.info(`生成授权链接: ${url}`)
    return url
  }

  async function exchangeToken(code: string) {
    const url = `${baseUrl}/oauth/token`
    const data = new URLSearchParams({
      grant_type: 'authorization_code',
      client_id: config.clientId,
      client_secret: config.clientSecret,
      redirect_uri: config.redirectUri,
      scope: config.scope,
      code,
    })

    logger.info('请求换取 token')
    const payload = await ctx.http.post(url, data, {
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    })
    if (!payload?.access_token) {
      logger.error(`token 响应异常: ${JSON.stringify(payload)}`)
      throw new Error(`No access_token in response: ${JSON.stringify(payload)}`)
    }
    const normalized = normalizeToken(payload.access_token, payload.token_type)
    accessToken = normalized.token
    tokenType = normalized.type
    logger.info(`token 更新完成: type=${tokenType}, len=${accessToken.length}`)
    await saveTokenCache()
    return { accessToken, tokenType, scope: payload.scope }
  }

  function requireToken() {
    if (!accessToken) {
      throw new Error('未设�?access_token，请先执�?chartfox.auth �?chartfox.code')
    }
  }

  function ensureJson(payload: string, url: string) {
    try {
      return JSON.parse(payload)
    } catch {
      const text = payload.toLowerCase()
      if (text.includes('<html') || text.includes('chartfox') || text.includes('cookies')) {
        throw new Error(`API 返回 HTML，可能是 token 无效�?baseUrl 配置错误�?{url}`)
      }
      throw new Error(`API 返回�?JSON�?{url}`)
    }
  }

  async function apiGet<T>(pathName: string, params?: Record<string, any>) {
    requireToken()
    const url = `${baseUrl}${pathName}`
    logger.debug(`API GET ${url} params=${params ? JSON.stringify(params) : '-'}`)
    const response = await ctx.http<string>(url, {
      method: 'GET',
      params,
      headers: {
        Authorization: `${tokenType} ${accessToken}`,
        Accept: 'application/json',
      },
      responseType: 'text',
      redirect: 'manual',
      validateStatus: () => true,
    })
    const status = response.status
    const payload = response.data
    if (status >= 300 && status < 400) {
      const location = response.headers.get('location')
      logger.warn(`API 重定�? ${status} -> ${location || '未知地址'}`)
      throw new Error(`API 重定向到 ${location || '未知地址'}，可�?token 无效`)
    }
    if (status >= 400) {
      logger.warn(`API 错误: ${status} ${payload}`)
      throw new Error(`API 请求失败: ${status} ${payload}`)
    }
    return ensureJson(payload, url) as T
  }

  async function getPdfPageCount(pdfBuffer: Buffer) {
    const pdfjs = await getPdfjsLib()
    const loadingTask = pdfjs.getDocument({
      data: new Uint8Array(pdfBuffer),
      useSystemFonts: true,
      verbosity: 0,
    })
    const pdfDoc = await loadingTask.promise
    const total = pdfDoc.numPages
    if (typeof pdfDoc.destroy === 'function') {
      pdfDoc.destroy()
    }
    return total
  }

  function safeFileName(value: string) {
    return value.replace(/[\\/:*?"<>|]/g, '_').slice(0, 120) || 'chart'
  }

  async function cleanupTempFiles() {
    try {
      const entries = await fs.readdir(TEMP_DIR)
      const now = Date.now()
      await Promise.all(entries.map(async (name) => {
        if (!name.startsWith('chartfox-')) return
        if (!name.endsWith('.pdf') && !name.endsWith('.png')) return
        const fullPath = path.join(TEMP_DIR, name)
        const stat = await fs.stat(fullPath)
        if (now - stat.mtimeMs < CLEANUP_MS) return
        await fs.unlink(fullPath)
      }))
    } catch (err) {
      logger.debug(`cleanup temp files failed: ${(err as Error).message}`)
    }
  }

  setInterval(() => {
    void cleanupTempFiles()
  }, CLEANUP_MS)

  async function getBufferFromPuppeteerOutput(output: any): Promise<Buffer> {
    if (Buffer.isBuffer(output)) return output
    if (output?.buffer) return Buffer.from(output.buffer)
    if (output?.data) return Buffer.from(output.data)
    if (output?.url && typeof output.url === 'string') {
      const data = await ctx.http.get<ArrayBuffer>(output.url, { responseType: 'arraybuffer' })
      return Buffer.from(data)
    }
    if (typeof output === 'string') {
      const match =
        output.match(/<img[^>]+src=["']([^"']+)["']/i) ||
        output.match(/<image[^>]+url=["']([^"']+)["']/i)
      const value = match ? match[1] : output
      if (value.startsWith('data:')) {
        const base64 = value.split(',')[1] || ''
        return Buffer.from(base64, 'base64')
      }
      if (value.startsWith('http')) {
        const data = await ctx.http.get<ArrayBuffer>(value, { responseType: 'arraybuffer' })
        return Buffer.from(data)
      }
      if (value.startsWith('file:')) {
        const filePath = value.replace(/^file:\/\//, '')
        return await fs.readFile(filePath)
      }
      return await fs.readFile(value)
    }
    throw new Error('unsupported puppeteer output')
  }

  const pdfjsPageInit = new WeakMap<any, Promise<void>>()

  async function ensurePdfjsInPage(page: any) {
    let init = pdfjsPageInit.get(page)
    if (!init) {
      init = (async () => {
        const pdfjsPath = require.resolve('pdfjs-dist/legacy/build/pdf.js')
        await page.addScriptTag({ path: pdfjsPath })
        const workerSrc = pathToFileURL(
          require.resolve('pdfjs-dist/legacy/build/pdf.worker.js')
        ).href
        await page.evaluate((src) => {
          const lib = (window as any).pdfjsLib
          if (lib?.GlobalWorkerOptions) {
            lib.GlobalWorkerOptions.workerSrc = src
          }
        }, workerSrc)
      })()
      pdfjsPageInit.set(page, init)
    }
    await init
  }

  async function renderPdfPageToImage(pdfBuffer: Buffer, pageNumber: number) {
    const canvasService = (ctx as any).canvas
    if (!canvasService?.createCanvas) {
      throw new Error('canvas service is not installed')
    }
    const canvas = await canvasService.createCanvas(1, 1)
    const canvasAny = canvas as any
    const page = canvasAny.page
    const id = canvasAny.id
    if (!page || !id) {
      if (typeof canvasAny.dispose === 'function') {
        await canvasAny.dispose()
      }
      throw new Error('canvas service does not expose puppeteer page')
    }
    try {
      await ensurePdfjsInPage(page)
      const base64 = pdfBuffer.toString('base64')
      const dataUrl = await page.evaluate(
        async (canvasId, pdfBase64, targetPage) => {
          const lib = (window as any).pdfjsLib
          const binary = atob(pdfBase64)
          const len = binary.length
          const bytes = new Uint8Array(len)
          for (let i = 0; i < len; i += 1) bytes[i] = binary.charCodeAt(i)
          const doc = await lib.getDocument({ data: bytes }).promise
          const pdfPage = await doc.getPage(targetPage)
          const viewport = pdfPage.getViewport({ scale: 2 })
          const canvasEl = document.getElementById(canvasId) as HTMLCanvasElement
          canvasEl.width = viewport.width
          canvasEl.height = viewport.height
          const ctx2d = canvasEl.getContext('2d')
          await pdfPage.render({ canvasContext: ctx2d, viewport }).promise
          return canvasEl.toDataURL('image/png')
        },
        id,
        base64,
        pageNumber,
      )
      const payload = dataUrl.slice(dataUrl.indexOf(',') + 1)
      return Buffer.from(payload, 'base64')
    } finally {
      if (typeof canvasAny.dispose === 'function') {
        await canvasAny.dispose()
      }
    }
  }

  async function fetchAllCharts(airport: string) {
    const first = await apiGet<any>(`/v2/airports/${airport}/charts`, { page: 1 })
    const data = Array.isArray(first?.data) ? [...first.data] : []
    const lastPage = Number(first?.meta?.last_page || 1)
    for (let page = 2; page <= lastPage; page += 1) {
      const pageData = await apiGet<any>(`/v2/airports/${airport}/charts`, { page })
      if (Array.isArray(pageData?.data)) {
        data.push(...pageData.data)
      }
    }
    return { data, meta: { total: data.length, pages: lastPage } }
  }

  function escapeHtml(value: string) {
    return value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;')
  }

  function extractRunways(meta: any[]) {
    if (!Array.isArray(meta)) return '-'
    const runways = meta.find((item) => item?.type_key === 'Runways' || item?.type === 0)
    if (!runways?.value || !Array.isArray(runways.value)) return '-'
    return runways.value.join('/')
  }

  function classifyTypeKey(item: any) {
    const raw = String(item?.type_key || 'Unknown')
    if (raw !== 'Unknown') return raw
    const name = String(item?.name || '').toUpperCase()
    const code = String(item?.code || '').toUpperCase()
    const haystack = `${name} ${code}`
    const candidates = ['FDA', 'AOC', 'ADC', 'GMC', 'PATC', 'DATABASE', 'WAYPOINT']
    return candidates.find((key) => haystack.includes(key)) || 'Unknown'
  }

  const renderTableImage = async (title: string, rows: any[], startIndex = 1) => {
    const canvasService = (ctx as any).canvas
    if (!canvasService?.render) {
      return 'canvas service is not installed'
    }

    const padding = 24
    const width = 1200
    const colA = 44
    const colB = 140
    const colC = 90
    const colD = 160
    const colE = width - padding * 2 - colA - colB - colC - colD
    const titleFont = 20
    const metaFont = 12
    const headerHeight = 24
    const rowHeight = 22
    const titleY = padding + titleFont
    const metaY = titleY + 6 + metaFont
    const tableTop = metaY + 10
    const height = tableTop + headerHeight + rows.length * rowHeight + padding

    return await canvasService.render(width, height, (ctx2d: any) => {
      ctx2d.fillStyle = '#ffffff'
      ctx2d.fillRect(0, 0, width, height)

      ctx2d.fillStyle = '#1a1a1a'
      ctx2d.font = `${titleFont}px "Microsoft YaHei", "PingFang SC", sans-serif`
      ctx2d.textBaseline = 'alphabetic'
      ctx2d.fillText(title, padding, titleY)

      ctx2d.fillStyle = '#666666'
      ctx2d.font = `${metaFont}px "Microsoft YaHei", "PingFang SC", sans-serif`
      ctx2d.fillText(`Total: ${rows.length}`, padding, metaY)

      const cols = [
        { key: 'index', label: '���', width: colA },
        { key: 'typeKey', label: 'TYPE_KEY', width: colB },
        { key: 'code', label: 'Code', width: colC },
        { key: 'runway', label: 'RWY', width: colD },
        { key: 'name', label: 'Name', width: colE },
      ]

      const drawCell = (
        text: string,
        x: number,
        y: number,
        w: number,
        h: number,
        isHeader = false,
        align: 'left' | 'center' | 'right' = 'left',
      ) => {
        if (isHeader) {
          ctx2d.fillStyle = '#f2f4f7'
          ctx2d.fillRect(x, y, w, h)
        }
        ctx2d.strokeStyle = '#d6dbe1'
        ctx2d.strokeRect(x, y, w, h)
        ctx2d.fillStyle = '#1a1a1a'
        ctx2d.textBaseline = 'middle'
        ctx2d.textAlign = align
        const textX = align === 'center' ? x + w / 2 : x + 6
        const textY = y + h / 2
        ctx2d.save()
        ctx2d.beginPath()
        ctx2d.rect(x + 2, y + 2, w - 4, h - 4)
        ctx2d.clip()
        ctx2d.fillText(text, textX, textY)
        ctx2d.restore()
      }

      ctx2d.font = `600 12px "Microsoft YaHei", "PingFang SC", sans-serif`
      let x = padding
      let y = tableTop
      for (const col of cols) {
        drawCell(col.label, x, y, col.width, headerHeight, true, col.key === 'index' ? 'center' : 'left')
        x += col.width
      }

      ctx2d.font = `12px "Microsoft YaHei", "PingFang SC", sans-serif`
      y += headerHeight
      for (let i = 0; i < rows.length; i += 1) {
        const item = rows[i]
        const typeKey = classifyTypeKey(item)
        const code = item?.code ? String(item.code) : '-'
        const runways = extractRunways(item?.meta || [])
        const name = item?.name ? String(item.name) : '-'
        const values = [
          String(i + startIndex),
          String(typeKey),
          String(code),
          String(runways),
          String(name),
        ]
        x = padding
        for (let c = 0; c < cols.length; c += 1) {
          drawCell(values[c], x, y, cols[c].width, rowHeight, false, c === 0 ? 'center' : 'left')
          x += cols[c].width
        }
        y += rowHeight
      }
    })
  }
  function buildChartGroups(rows: any[]) {
    const groups = {
      SID: rows.filter((row) => classifyTypeKey(row) === 'SID'),
      STAR: rows.filter((row) => classifyTypeKey(row) === 'STAR'),
      IAC: rows.filter((row) => classifyTypeKey(row) === 'IAC'),
      Other: rows.filter((row) => {
        const type = classifyTypeKey(row)
        return type !== 'SID' && type !== 'STAR' && type !== 'IAC'
      }),
    }
    const order = ['SID', 'STAR', 'IAC', 'Other'] as const
    const orderedRows = order.flatMap((key) => groups[key])
    return { groups, order, orderedRows }
  }

  async function renderChartsTableFromRows(airport: string, rows: any[]) {
    const { groups, order } = buildChartGroups(rows)
    const images: any[] = []
    let startIndex = 1
    for (const key of order) {
      const groupRows = groups[key]
      if (!groupRows.length) continue
      const image = await renderTableImage(`${airport} ${key}`, groupRows, startIndex)
      if (typeof image === 'string') return image
      images.push(image)
      startIndex += groupRows.length
    }
    return images.length ? images : await renderTableImage(`${airport} Charts`, rows, 1)
  }

  async function renderChartsTable(airport: string) {
    const chartData = await fetchAllCharts(airport)
    const rows = Array.isArray(chartData.data) ? chartData.data : []
    return await renderChartsTableFromRows(airport, rows)
  }

  function pickFileUrl(detail: any) {
    const files = detail?.files || []
    const pdf = files.find((f: any) => f?.type === 0)
    if (pdf?.url) return { url: pdf.url, ext: '.pdf' }
    if (files[0]?.url) return { url: files[0].url, ext: undefined }
    if (detail?.url) return { url: detail.url, ext: undefined }
    return null
  }

  function extFromUrl(url: string) {
    const ext = path.extname(new URL(url).pathname)
    return ext || undefined
  }

  async function downloadChart(chartId: string) {
    logger.info(`开始下载航�? ${chartId}`)
    const detail = await apiGet<any>(`/v2/charts/${chartId}`)
    if (detail?.requires_preauth) {
      throw new Error('该航图需要预授权，无法自动下载')
    }
    const picked = pickFileUrl(detail)
    if (!picked) throw new Error('未找到可下载的文�?URL')

    const url = picked.url
    const ext = picked.ext || extFromUrl(url) || '.bin'
    await fs.mkdir(config.outputDir, { recursive: true })
    const filename = `${chartId}${ext}`
    const filePath = path.join(config.outputDir, filename)

    const data = await ctx.http.get<ArrayBuffer>(url, {
      responseType: 'arraybuffer',
      headers: accessToken ? { Authorization: `${tokenType} ${accessToken}` } : {},
    })
    await fs.writeFile(filePath, Buffer.from(data))
    logger.info(`航图已下�? ${filePath}`)
    return filePath
  }

  async function sendChartPdfAsImages(session: Session, detail: any) {
    if (detail?.requires_preauth) {
      await session.send('\u8be5\u822a\u56fe\u9700\u8981\u9884\u6388\u6743\uff0c\u65e0\u6cd5\u81ea\u52a8\u4e0b\u8f7d')
      return
    }
    const picked = pickFileUrl(detail)
    const downloadUrl = detail?.url || detail?.source_url || picked?.url
    if (!downloadUrl) {
      await session.send('\u672a\u627e\u5230\u53ef\u4e0b\u8f7d\u7684\u6587\u4ef6 URL')
      return
    }
    await fs.mkdir(TEMP_DIR, { recursive: true })
    const fileBase = safeFileName(`${detail?.airport_icao || 'chart'}-${detail?.id || Date.now()}`)
    const pdfPath = path.join(TEMP_DIR, `chartfox-${fileBase}.pdf`)
    const pdfData = await ctx.http.get<ArrayBuffer>(downloadUrl, {
      responseType: 'arraybuffer',
      headers: accessToken ? { Authorization: `${tokenType} ${accessToken}` } : {},
    })
    const pdfBuffer = Buffer.from(pdfData)
    await fs.writeFile(pdfPath, pdfBuffer)

    const totalPages = await getPdfPageCount(pdfBuffer)
    const images: any[] = []
    for (let page = 1; page <= totalPages; page += 1) {
      const imageBuffer = await renderPdfPageToImage(pdfBuffer, page)
      images.push(h.image(imageBuffer, 'image/png'))
    }
    const name = String(detail?.name || detail?.id || 'Chart')
    const caption = `\u8fd9\u662f${name}\u7684\u822a\u56fe\uff1a`
    await session.send([caption, ...images])
  }

  let listenServer: http.Server | null = null

  async function handleAuthCallback(req: http.IncomingMessage, res: http.ServerResponse) {
    try {
      const reqUrl = new URL(req.url || '/', config.redirectUri)
      const code = reqUrl.searchParams.get('code')
      if (!code) {
        res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' })
        res.end('Missing code parameter')
        return
      }
      await exchangeToken(code)
      res.writeHead(200, { 'Content-Type': 'text/plain; charset=utf-8' })
      res.end('授权完成，可以关闭此窗口')
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' })
      res.end(`授权失败�?{(err as Error).message}`)
    }
  }

  function ensureListener() {
    if (listenServer) return
    const redirect = new URL(config.redirectUri)
    if (redirect.hostname !== 'localhost') {
      throw new Error('仅支�?localhost 回调地址')
    }
    listenServer = http.createServer((req, res) => {
      if (!req.url) {
        res.writeHead(404)
        res.end()
        return
      }
      const reqUrl = new URL(req.url, config.redirectUri)
      if (reqUrl.pathname !== redirect.pathname) {
        res.writeHead(404)
        res.end()
        return
      }
      void handleAuthCallback(req, res)
    })
    listenServer.listen(Number(redirect.port), redirect.hostname)
    logger.info(`已启动回调监�? ${config.redirectUri}`)
  }

  function stopListener() {
    if (!listenServer) return
    listenServer.close()
    listenServer = null
    logger.info('已停止回调监听')
  }

  function listenForCode(timeoutMs = 180_000) {
    const redirect = new URL(config.redirectUri)
    if (redirect.hostname !== 'localhost') {
      throw new Error('仅支�?localhost 回调地址')
    }

    return new Promise<string>((resolve, reject) => {
      const server = http.createServer(async (req, res) => {
        try {
          const reqUrl = new URL(req.url || '/', config.redirectUri)
          if (reqUrl.pathname !== redirect.pathname) {
            res.writeHead(404)
            res.end()
            return
          }
          const code = reqUrl.searchParams.get('code')
          if (!code) {
            res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' })
            res.end('Missing code parameter')
            return
          }
          res.writeHead(200, { 'Content-Type': 'text/plain; charset=utf-8' })
          res.end('Authorization received. You can close this window.')
          server.close()
          resolve(code)
        } catch (err) {
          server.close()
          reject(err)
        }
      })

      server.listen(Number(redirect.port), redirect.hostname)
      setTimeout(() => {
        server.close()
        reject(new Error('等待授权超时'))
      }, timeoutMs)
    })
  }

  ctx.on('ready', async () => {
    await loadTokenCache()
    if (config.autoListen) {
      ensureListener()
    }
  })

  function usageText() {
    return [
      'ChartFox 功能与用法：',
      '1) chartfox.auth 生成授权链接',
      '2) chartfox.listen 监听回调并自动换�?token',
      '3) chartfox.token 查看当前 token 状态',
      '4) chartfox.charts [ICAO] 查询机场全部航图',
      '5) chartfox.charts.table [ICAO] 生成航图表格图片',
      '6) eaip.charts.table [ICAO] EAIP 表格并选择航图',
    ].join('\n')
  }

  ctx.command('chartfox', 'ChartFox 功能说明')
    .action(() => usageText())

  ctx.command('chartfox.1', '生成授权链接')
    .action(() => buildAuthorizeUrl())

  ctx.command('chartfox.listen', '监听回调并自动换�?token')
    .action(async () => {
      const code = await listenForCode()
      const token = await exchangeToken(code)
      return `授权完成，token 已更新，scope=${token.scope || ''}`
    })

  ctx.command('chartfox.listen.start', '后台持续监听回调')
    .action(() => {
      ensureListener()
      return '已开始后台监听回调'
    })

  ctx.command('chartfox.listen.stop', '停止后台监听回调')
    .action(() => {
      stopListener()
      return '已停止后台监听回调'
    })

  ctx.command('chartfox.token', '查看当前 token 状态')
    .action(() => {
      if (!accessToken) return '当前没有可用 token'
      const prefix = accessToken.slice(0, 6)
      const suffix = accessToken.slice(-4)
      return `当前 token 可用，类�?${tokenType}，长�?${accessToken.length}，前缀=${prefix}�?{suffix}`
    })

  ctx.command('chartfox.charts [airport:text]', 'List airport charts (auto paging)')
    .option('page', '-p <page:number>', { fallback: 1 })
    .action(async ({ session, options }, airport = 'ZGGG') => {
      const rawInput = (airport || '').trim()
      if (!rawInput) return 'Usage: chartfox.charts [ICAO]'
      const airportCode = rawInput.split(/\s+/)[0]?.toUpperCase()
      const data = await fetchAllCharts(airportCode || rawInput)
      return JSON.stringify(data, null, 2)
    })

  ctx.command('chartfox.charts.table [airport:text]', 'Render airport chart table (image)')
    .action(async ({ session }, airport = 'ZGGG') => {
      const rawInput = (airport || '').trim()
      if (!rawInput) return 'Usage: chartfox.charts.table [ICAO]'
      const airportCode = rawInput.split(/\s+/)[0]?.toUpperCase()
      if (!session) return 'Session is required'
      const chartData = await fetchAllCharts(airportCode || rawInput)
      const rows = Array.isArray(chartData.data) ? chartData.data : []
      const images = await renderChartsTableFromRows(airportCode || rawInput, rows)
      if (typeof images === 'string') return images
      await session.send(images)

      const { orderedRows } = buildChartGroups(rows)
      if (!orderedRows.length) return '\u672a\u627e\u5230\u53ef\u7528\u7684\u822a\u56fe'

      await session.send(
        '\u8bf7\u5728120\u79d2\u5185\u8f93\u5165\u5e8f\u53f7\u6216 code \u9009\u62e9\u822a\u56fe\uff0c\u8f93\u51650\u53d6\u6d88'
      )
      const reply = await session.prompt(120000)
      if (!reply) return '\u8d85\u65f6\u672a\u9009\u62e9'
      const input = reply.trim()
      if (!input || input === '0') return '\u5df2\u53d6\u6d88'

      let selected: any | undefined
      if (/^\d+$/.test(input)) {
        const index = Number.parseInt(input, 10) - 1
        logger.info(`[chartfox.charts.table] select by index: input=${input}, index=${index}, total=${orderedRows.length}`)
        if (index < 0 || index >= orderedRows.length) {
          return `编号无效，有效范�?1-${orderedRows.length}`
        }
        selected = orderedRows[index]
      } else {
        const code = input.toUpperCase()
        logger.info(`[chartfox.charts.table] select by code: input=${input}, total=${orderedRows.length}`)
        selected = orderedRows.find(
          (row) => String(row?.code || '').toUpperCase() === code
        )
      }
      if (!selected) {
        logger.warn(`[chartfox.charts.table] selection not found: input=${input}, total=${orderedRows.length}`)
        return '\u672a\u627e\u5230\u5339\u914d\u7684\u822a\u56fe'
      }
      if (!selected?.id) {
        const code = String(selected?.code || '')
        const name = String(selected?.name || '')
        logger.warn(`[chartfox.charts.table] selected missing id: code=${code}, name=${name}`)
        return '\u672a\u627e\u5230\u5339\u914d\u7684\u822a\u56fe'
      }

      const detail = await apiGet<any>(`/v2/charts/${selected.id}`)
      await sendChartPdfAsImages(session, detail)
      return
    })

  ctx.command('eaip.charts.table [airport:text]', 'Render EAIP chart table and select chart')
    .action(async ({ session }, airport = 'ZGGG') => {
      if (!session) return 'Session is required'
      const rawInput = (airport || '').trim()
      if (!rawInput) return 'Usage: eaip.charts.table [ICAO]'
      return await chinaEaip.handleChinaEaipTableSelect(session, rawInput)
    })

  ctx.command('chartfox.test [id:text]', 'Test fetch chart by id')
    .action(async ({ session }, id = '1a7212a4-51b3-4513-b9ce-7146e6865e84') => {
      if (!session) return 'Session is required'
      const chartId = String(id || '').trim()
      if (!chartId) return 'Usage: chartfox.test [chart_id]'
      const data = await apiGet<any>(`/v2/charts/${chartId}`)
      const downloadUrl = data?.url || data?.source_url || data?.files?.[0]?.url
      if (!downloadUrl) {
        return JSON.stringify(data, null, 2)
      }
      await fs.mkdir(TEMP_DIR, { recursive: true })
      const fileBase = safeFileName(`${data?.airport_icao || 'chart'}-${chartId}`)
      const pdfPath = path.join(TEMP_DIR, `chartfox-test-${fileBase}.pdf`)
      const pdfData = await ctx.http.get(downloadUrl, { responseType: 'arraybuffer' })
      const pdfBuffer = Buffer.from(pdfData)
      await fs.writeFile(pdfPath, pdfBuffer)
      const imageBuffer = await renderPdfPageToImage(pdfBuffer, 1)
      const name = String(data?.name || chartId)
      const caption = `\u8fd9\u662f${name}\u7684\u822a\u56fe\uff1a`
      return [caption, h.image(imageBuffer, 'image/png')]
    })

  ctx.command('chartfox.whoami', '验证当前 token 是否可用')
    .action(async () => {
      if (!config.scope.includes('oauth:user:name')) {
        return '当前组织未开�?oauth:user:name 权限，无法调�?/v2/user'
      }
      const data = await apiGet('/v2/user')
      return JSON.stringify(data, null, 2)
    })
}



