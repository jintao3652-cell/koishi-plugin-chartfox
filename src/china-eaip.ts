// index.ts - 简化版，仅保留 EAIP 功能
import { Context, Session, h } from 'koishi'
import axios, { all } from 'axios'
let pdfjsLibPromise: Promise<any> | null = null
let pdfjsWorkerConfigured = false
import { mkdirSync, writeFileSync, unlinkSync, existsSync } from 'fs'
import { join, resolve } from 'path'
import { pathToFileURL } from 'url'
import XLSX from 'xlsx'
import { ALL } from 'dns'

const getPdfjsLib = async (): Promise<any> => {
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

const pdfjsPageInit = new WeakMap<any, Promise<void>>()

const ensurePdfjsInPage = async (page: any) => {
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

const renderPdfPageToImage = async (ctx: Context, pdfBuffer: Buffer, pageNumber: number): Promise<Buffer> => {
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



// -----------------------------
// 类型定义
// -----------------------------
interface ChartData {
  pdfPath: string
  name_cn: string
}

interface TableRow {
  index: number
  typeKey: string
  code: string | null
  runway: string | null
  name: string
}

// -----------------------------
// 工具函数
// -----------------------------
function sanitizeFilename(filename: string): string {
  return filename.replace(/[^a-zA-Z0-9-_\.]/g, '_')
}

function logInfo(message: string): void {
  console.log(`[${new Date().toISOString()}] ${message}`)
}

function logError(message: string, error?: any): void {
  console.error(`[${new Date().toISOString()}] ${message}`, error || '')
}

function summarizeRows(rows: TableRow[]): string {
  const counts = new Map<string, number>()
  for (const row of rows) {
    const key = row.typeKey || 'Unknown'
    counts.set(key, (counts.get(key) || 0) + 1)
  }
  return Array.from(counts.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([key, count]) => `${key}:${count}`)
    .join(', ')
}

// 解析选择参数（支�?1/2/3, 1-2-3, 1 2 3 格式�?
function parseSelections(input: string): number[] {
  if (!input) return []
  
  // 替换分隔符为逗号
  const normalized = input.replace(/[/-]/g, ',').replace(/\s+/g, ',')
  const parts = normalized.split(',').filter(Boolean)
  
  const selections: number[] = []
  for (const part of parts) {
    const num = parseInt(part.trim())
    if (!isNaN(num) && num > 0) {
      selections.push(num)
    }
  }
  
  return Array.from(new Set(selections)).sort((a, b) => a - b)
}

// 检查是否包含"全要"关键字
function isSelectAll(input: string): boolean {
  const keywords = ['全要', '全部', '所有', 'all', 'ALL', '*']
  return keywords.includes(input.trim())
}

// -----------------------------
// Options helper
// -----------------------------
const generateOptionsText = (charts: ChartData[]): string => {
  return charts.map((chart, index) => `${index + 1}. ${chart.name_cn}`).join('\n')
}

const parseTypeKey = (raw: string): string => {
  const token = raw.trim().split(/\s+/)[0]?.toUpperCase() || ''
  const known = ['SID', 'STAR', 'IAC', 'IAS', 'AOC', 'ADC', 'FDA', 'GMC', 'PATC', 'DATABASE', 'WAYPOINT', 'APDC', 'ATCSMAC', 'IDS']
  const hit = known.find((key) => token.includes(key))
  return hit || 'Unknown'
}

const parseRunway = (raw: string): string | null => {
  const match = raw.toUpperCase().match(/RWY\s*([0-9A-Z/]+)/)
  return match?.[1] || null
}

const extractCode = (name: string, icao: string): string => {
  const left = name.split(':')[0].trim().toUpperCase()
  return left.startsWith(`${icao}-`) ? left.slice(icao.length + 1) : ''
}

const findChartByCode = (charts: ChartData[], icao: string, input: string): ChartData | undefined => {
  const code = input.trim().toUpperCase()
  if (!code) return undefined
  return charts.find((chart) => extractCode(chart.name_cn, icao).toUpperCase() === code)
}

const pickChartByInput = (
  charts: ChartData[],
  icao: string,
  input: string,
): { chart?: ChartData; index?: number; invalidIndex?: boolean } => {
  const trimmed = input.trim()
  if (!trimmed) return {}
  if (/^\d+$/.test(trimmed)) {
    const index = Number.parseInt(trimmed, 10) - 1
    if (index < 0 || index >= charts.length) return { invalidIndex: true }
    return { chart: charts[index], index }
  }
  const chart = findChartByCode(charts, icao, trimmed)
  return { chart }
}

const extractRunway = (name: string): string => {
  const right = name.split(':').slice(1).join(':').toUpperCase()
  const match = right.match(/RWY\s*([0-9A-Z/]+)/)
  return match?.[1] || ''
}

const tokenizeAlphaNum = (value: string): string[] => {
  const cleaned = value.toUpperCase().replace(/[^0-9A-Z]+/g, ' ').trim()
  if (!cleaned) return []
  return cleaned.match(/[0-9]+|[A-Z]+/g) || []
}

const compareAlphaNum = (a: string, b: string): number => {
  const ax = tokenizeAlphaNum(a)
  const bx = tokenizeAlphaNum(b)
  const max = Math.max(ax.length, bx.length)
  for (let i = 0; i < max; i += 1) {
    const av = ax[i] || ''
    const bv = bx[i] || ''
    if (!av && bv) return 1
    if (av && !bv) return -1
    const aNum = /^\d+$/.test(av)
    const bNum = /^\d+$/.test(bv)
    if (aNum && bNum) {
      const diff = Number(av) - Number(bv)
      if (diff !== 0) return diff
    } else if (aNum !== bNum) {
      return aNum ? -1 : 1
    } else {
      const diff = av.localeCompare(bv)
      if (diff !== 0) return diff
    }
  }
  return 0
}

const compareCharts = (a: ChartData, b: ChartData, icao: string): number => {
  const typeOrder = ['SID', 'STAR', 'IAC', 'IAS', 'AOC', 'ADC', 'FDA', 'GMC', 'PATC', 'DATABASE', 'WAYPOINT']
  const aType = parseTypeKey(a.name_cn.split(':').slice(1).join(':'))
  const bType = parseTypeKey(b.name_cn.split(':').slice(1).join(':'))
  const aRank = typeOrder.includes(aType) ? typeOrder.indexOf(aType) : 999
  const bRank = typeOrder.includes(bType) ? typeOrder.indexOf(bType) : 999
  if (aRank !== bRank) return aRank - bRank

  const runwayTypes = new Set(['SID', 'STAR', 'IAC', 'IAS'])
  if (runwayTypes.has(aType) || runwayTypes.has(bType)) {
    const runwayDiff = compareAlphaNum(extractRunway(a.name_cn), extractRunway(b.name_cn))
    if (runwayDiff !== 0) return runwayDiff
  }

  const codeDiff = compareAlphaNum(extractCode(a.name_cn, icao), extractCode(b.name_cn, icao))
  if (codeDiff !== 0) return codeDiff
  return a.name_cn.localeCompare(b.name_cn)
}

const orderChartsForTable = (charts: ChartData[], icao: string): ChartData[] => {
  const ordered = [...charts].sort((a, b) => {
    const aHasColon = a.name_cn.includes(':') ? 1 : 0
    const bHasColon = b.name_cn.includes(':') ? 1 : 0
    return aHasColon - bHasColon
  })
  const first = ordered[0]
  const rest = ordered.slice(1).sort((a, b) => compareCharts(a, b, icao))
  return first ? [first, ...rest] : rest
}

const buildTableRows = (charts: ChartData[], icao: string): TableRow[] => {
  const merged = orderChartsForTable(charts, icao)
  return merged.map((chart, idx) => {
    if (idx === 0) {
      return {
        index: idx + 1,
        typeKey: '\u6253\u5305\u7248\u822a\u56fe',
        code: null,
        runway: null,
        name: chart.name_cn,
      }
    }
    const parts = chart.name_cn.split(':')
    const left = parts[0]?.trim() || ''
    const right = parts.slice(1).join(':').trim()
    const code = left.startsWith(`${icao}-`) ? left.slice(icao.length + 1) : null
    const typeKey = parseTypeKey(right)
    const runway = parseRunway(right)
    return {
      index: idx + 1,
      typeKey,
      code: code || null,
      runway,
      name: chart.name_cn,
    }
  })
}

const buildTableGroups = (rows: TableRow[]) => {
  const specialTypes = new Set(['SID', 'STAR', 'IAS', 'IAC'])
  const groups: Array<{ title: string; rows: TableRow[] }> = []
  const typeOrder = ['SID', 'STAR', 'IAS', 'IAC']

  if (!rows || rows.length === 0) return groups

  for (const type of typeOrder) {
    const groupRows = rows.filter((row) => row.typeKey === type)
    if (groupRows.length > 0) {
      groups.push({ title: `${type} Charts`, rows: groupRows })
    }
  }

  const otherRows = rows.filter((row) => !specialTypes.has(row.typeKey))
  if (otherRows.length > 0) {
    groups.push({ title: 'Other Charts', rows: otherRows })
  }

  return groups
}

const renderTableImage = async (ctx: Context, title: string, rows: TableRow[], tempDir: string) => {
  void tempDir
  if (!rows || rows.length === 0) {
    return 'No charts to render'
  }
  const canvasService = (ctx as any).canvas
  if (!canvasService?.render) {
    return 'canvas service is not installed'
  }

  const padding = 24
  const width = 1200
  const colA = 44
  const colB = 140
  const colC = 90
  const colD = 120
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
      { key: 'index', label: 'Index', width: colA },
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
    for (const row of rows) {
      x = padding
      const values = [
        String(row.index),
        String(row.typeKey),
        String(row.code ?? '-'),
        String(row.runway ?? '-'),
        String(row.name ?? '-'),
      ]
      for (let i = 0; i < cols.length; i += 1) {
        drawCell(values[i], x, y, cols[i].width, rowHeight, false, i === 0 ? 'center' : 'left')
        x += cols[i].width
      }
      y += rowHeight
    }
  })
}

// -----------------------------
// PDF 相关辅助函数
// -----------------------------
const getPdfDocument = async (pdfBuffer: Buffer) => {
  logInfo('[getPdfDocument] 正在加载 PDF 文档...')
  const pdfjs = await getPdfjsLib()
  const loadingTask = pdfjs.getDocument({ 
    data: new Uint8Array(pdfBuffer), 
    useSystemFonts: true, 
    verbosity: 0 
  })
  const pdfDoc = await loadingTask.promise
  logInfo(`[getPdfDocument] PDF 文档加载成功，共 ${pdfDoc.numPages} 页`)
  return pdfDoc
}

// -----------------------------
// 读取本地 airports.xlsx
// -----------------------------
const loadLocalAirports = () => {
  try {
    const path = resolve(__dirname, 'airports.xlsx')
    if (!existsSync(path)) {
      logInfo('[AIRPORT_DATA] airports.xlsx 未找到，跳过本地机场列表加载')
      return [] as Array<{ icao: string; name: string; iata: string }>
    }
    
    logInfo('[AIRPORT_DATA] 正在读取 Excel 机场数据...')
    const workbook = XLSX.readFile(path)
    const sheet = workbook.Sheets[workbook.SheetNames[0]]
    const jsonData = XLSX.utils.sheet_to_json<{ CODE_ID: string; TXT_NAME: string; CODE_IATA: string }>(
      sheet, 
      { header: ['CODE_ID', 'TXT_NAME', 'CODE_IATA'], range: 1 }
    )
    
    const data = jsonData
      .filter(a => a.CODE_ID && a.CODE_IATA)
      .map(a => ({ 
        icao: a.CODE_ID.toUpperCase(), 
        name: a.TXT_NAME, 
        iata: a.CODE_IATA.toUpperCase() 
      }))
    
    logInfo(`[AIRPORT_DATA] 成功加载 ${data.length} 个机场数据`)
    return data
  } catch (error) {
    logError('[AIRPORT_DATA] 读取机场数据失败:', error)
    return []
  }
}

// -----------------------------
// 单个航图处理函数
// -----------------------------
const processSingleChart = async (
  ctx: Context,
  session: Session, 
  chart: ChartData, 
  page: number = 1,
  tempDir: string
): Promise<void> => {
  try {
    void page
    const pdfUrl = `http://naip.cnrpg.top:10086/${chart.pdfPath}`
    logInfo(`[processSingleChart] 开始下�?PDF: ${pdfUrl}`)
    
    const { data: pdfBuffer } = await axios.get(pdfUrl, { 
      responseType: 'arraybuffer', 
      timeout: 20000 
    })
    
    logInfo(`[processSingleChart] PDF 下载成功，大�? ${pdfBuffer.byteLength} 字节`)
    const fileName = `${sanitizeFilename(chart.name_cn)}.pdf`
    const filePath = join(tempDir, fileName)
    writeFileSync(filePath, pdfBuffer)
    
    const pdf = await getPdfDocument(pdfBuffer)
    const totalPages = pdf.numPages

    const images: any[] = []
    for (let pageIndex = 1; pageIndex <= totalPages; pageIndex += 1) {
      const imageBuffer = await renderPdfPageToImage(ctx, pdfBuffer, pageIndex)
      images.push(h.image(imageBuffer, 'image/png'))
    }
    const caption = `\u8fd9\u662f${chart.name_cn}\u7684\u822a\u56fe\uff1a`
    await session.send([caption, ...images])
    pdf.destroy()
    
    // 30分钟后清理文�?
    setTimeout(() => {
      try {
        unlinkSync(filePath)
        logInfo(`[processSingleChart] 已清理临时文�? ${filePath}`)
      } catch (cleanupError) {
        logError('[processSingleChart] 临时文件清理失败:', cleanupError)
      }
    }, 1_800_000)
    
  } catch (error: any) {
    logError(`[processSingleChart] 处理航图失败 ${chart.name_cn}:`, error)
    await session.send(`处理航图 "${chart.name_cn}" 失败: ${error.message}`)
  }
}

// -----------------------------
// 主应用函�?
// -----------------------------
export interface ChinaEaipOptions {
  page?: number
}

export function createChinaEaipHandler(ctx: Context) {
  logInfo('[china-eaip] 初始�?china-eaip 模块...')
  
  // 本地机场数据
  const CHINA_ICAO_PREFIX = 'Z'
  const AIRPORT_DATA = loadLocalAirports().filter(
    (airport) => airport.icao.startsWith(CHINA_ICAO_PREFIX)
  )
  
  // 临时目录
  const TEMP_DIR = resolve(process.cwd(), 'temp')
  mkdirSync(TEMP_DIR, { recursive: true })
  logInfo('[china-eaip] 临时目录路径: ' + TEMP_DIR)
  
  const handleChinaEaipQuery = async (session: Session, input: string, options: ChinaEaipOptions = {}) => {
      if (!session || !input) return '请输入查询内容'
      const page = options.page ?? 1
      
      logInfo(`[command china-eaip] 接收到输�? ${input}`)
      
      // 解析输入：机场代码和选择参数
      const args = input.trim().split(/\s+/)
      const airportCodeOrName = args[0].toUpperCase()
      const selectionsInput = args.slice(1).join(' ')
      
      // 解析选择参数
      const selections = parseSelections(selectionsInput)
      const isAllSelected = isSelectAll(selectionsInput)
      
      // 查找机场
      let icao: string = ''
      
      // 1. 检查是否为 ICAO 代码 (4位字�?
      if (/^[A-Z]{4}$/.test(airportCodeOrName)) {
        if (!airportCodeOrName.startsWith(CHINA_ICAO_PREFIX)) {
          await session.send('Non-Z ICAO are handled by chartfox.')
          return
        }
        icao = airportCodeOrName
        const airport = AIRPORT_DATA.find(a => a.icao === icao)
        if (!airport) {
          await session.send(`未找�?ICAO 代码 ${icao} 对应的机场`)
          return
        }
        await session.send(`找到机场: ${airport.name} (${icao})`)
      }
      // 2. 检查是否为 IATA 代码 (3位字�?
      else if (/^[A-Z]{3}$/.test(airportCodeOrName)) {
        const airports = AIRPORT_DATA.filter(a => a.iata === airportCodeOrName)
        if (airports.length === 0) {
          await session.send(`未找�?IATA 代码 ${airportCodeOrName} 对应的机场`)
          return
        }
        
        if (airports.length === 1) {
          icao = airports[0].icao
          await session.send(`找到机场: ${airports[0].name} (${icao})`)
        } else {
          const message = ['找到多个匹配的机�?']
          airports.forEach((airport, index) => {
            message.push(`${index + 1}. ${airport.name} (${airport.icao}/${airport.iata})`)
          })
          message.push('请回复编号选择:')
          
          await session.send(message.join('\n'))
          const choice = await session.prompt(60000)
          if (!choice) return '选择超时'
          
          const index = parseInt(choice) - 1
          if (isNaN(index) || index < 0 || index >= airports.length) {
            return '选择无效'
          }
          
          icao = airports[index].icao
          await session.send(`已选择: ${airports[index].name} (${icao})`)
        }
      }
      // 3. 中文或模糊名称搜�?
      else {
        const keyword = airportCodeOrName.toLowerCase()
        const airports = AIRPORT_DATA.filter(a => 
          a.name.toLowerCase().includes(keyword) || 
          a.icao.toLowerCase().includes(keyword) ||
          a.iata.toLowerCase().includes(keyword)
        )
        
        if (airports.length === 0) {
          await session.send(`未找到包�?"${airportCodeOrName}" 的机场`)
          return
        }
        
        if (airports.length === 1) {
          icao = airports[0].icao
          await session.send(`找到机场: ${airports[0].name} (${icao})`)
        } else {
          const message = ['找到多个匹配的机�?']
          airports.forEach((airport, index) => {
            message.push(`${index + 1}. ${airport.name} (${airport.icao}/${airport.iata})`)
          })
          message.push('请回复编号选择:')
          
          await session.send(message.join('\n'))
          const choice = await session.prompt(60000)
          if (!choice) return '选择超时'
          
          const index = parseInt(choice) - 1
          if (isNaN(index) || index < 0 || index >= airports.length) {
            return '选择无效'
          }
          
          icao = airports[index].icao
          await session.send(`已选择: ${airports[index].name} (${icao})`)
        }
      }
      
      // 获取航图数据
      try {
        logInfo(`[EAIP] 查询机场 ${icao} 的航图数�?..`)
        const { data } = await axios.get<ChartData[]>('http://naip.cnrpg.top:10086/Data/JsonPath/AD.JSON', { 
          timeout: 15000 
        })
        
        // 筛选该机场的航�?
        const charts = data.filter(item => 
          item.pdfPath.toUpperCase().includes(`/TERMINAL/${icao}`) && 
          item.name_cn.toUpperCase().startsWith(icao)
        )
        
        if (charts.length === 0) {
          return `未找�?${icao} 的航图信息`
        }
        
        logInfo(`[EAIP] 找到 ${charts.length} 个航图`)
        
        // 如果有名称模糊匹配参�?
        if (args.length > 1 && !selections.length && !isAllSelected) {
          const codeMatched = findChartByCode(charts, icao, selectionsInput)
          if (codeMatched) {
            await session.send('�ҵ� 1 ��ƥ��ĺ��? ' + codeMatched.name_cn)
            await processSingleChart(ctx, session, codeMatched, page, TEMP_DIR)
            return
          }
          const nameKeyword = args.slice(1).join(' ').toLowerCase()
          const filteredCharts = charts.filter(chart => 
            chart.name_cn.toLowerCase().includes(nameKeyword)
          )
          
          if (filteredCharts.length === 0) {
            await session.send(`未找到名称包�?"${nameKeyword}" 的航图`)
            
            // 显示所有航图让用户选择
            const optionsText = generateOptionsText(charts)
            const choiceMessage = [
              `找到 ${charts.length} 个航�?`,
              optionsText,
              '请回复编号选择（支持格式：1/2/3, 1-2-3, 1 2 3，或输入"全要"获取所有航图）:'
            ]
            await session.send(choiceMessage.join('\n'))
            
            const choice = await session.prompt(60000)
            if (!choice) return '选择超时'
            
            if (isSelectAll(choice)) {
              // 处理所有航�?
              await session.send(`开始处�?${charts.length} 个航�?..`)
              for (let i = 0; i < charts.length; i++) {
                await processSingleChart(ctx, session, charts[i], page, TEMP_DIR)
              }
              return
            }
            
            const picked = pickChartByInput(charts, icao, choice)
            if (picked.invalidIndex) return 'Invalid selection, valid range 1-' + charts.length
            if (picked.chart) {
              await processSingleChart(ctx, session, picked.chart, page, TEMP_DIR)
              return
            }

            const userSelections = parseSelections(choice)
            if (userSelections.length === 0) return '选择无效'
            
            // 处理用户选择的航�?
            for (const selection of userSelections) {
              if (selection >= 1 && selection <= charts.length) {
                await processSingleChart(ctx, session, charts[selection - 1], page, TEMP_DIR)
              }
            }
            return
          }
          
          // 只有一个匹配结果，直接输出
          if (filteredCharts.length === 1) {
            await session.send(`找到 1 个匹配的航图: ${filteredCharts[0].name_cn}`)
            await processSingleChart(ctx, session, filteredCharts[0], page, TEMP_DIR)
            return
          }
          
          // 多个匹配结果，显示让用户选择
          const optionsText = generateOptionsText(filteredCharts)
          const choiceMessage = [
            `找到 ${filteredCharts.length} 个名称包�?"${nameKeyword}" 的航�?`,
              optionsText,
            '请回复编号选择（支持格式：1/2/3, 1-2-3, 1 2 3，或输入"全要"获取所有匹配航图）:'
          ]
          await session.send(choiceMessage.join('\n'))
          
          const choice = await session.prompt(60000)
          if (!choice) return '选择超时'
          
          if (isSelectAll(choice)) {
            await session.send(`开始处�?${filteredCharts.length} 个航�?..`)
            for (const chart of filteredCharts) {
              await processSingleChart(ctx, session, chart, page, TEMP_DIR)
            }
            return
          }
          
            const picked = pickChartByInput(filteredCharts, icao, choice)
            if (picked.invalidIndex) return 'Invalid selection, valid range 1-' + filteredCharts.length
            if (picked.chart) {
              await processSingleChart(ctx, session, picked.chart, page, TEMP_DIR)
              return
            }

          const userSelections = parseSelections(choice)
          if (userSelections.length === 0) return '选择无效'
          
          for (const selection of userSelections) {
            if (selection >= 1 && selection <= filteredCharts.length) {
              await processSingleChart(ctx, session, filteredCharts[selection - 1], page, TEMP_DIR)
            }
          }
          return
        }
        
        // 如果有选择参数
        if (selections.length > 0) {
          for (const selection of selections) {
            if (selection >= 1 && selection <= charts.length) {
              await processSingleChart(ctx, session, charts[selection - 1], page, TEMP_DIR)
            } else {
              await session.send(`编号 ${selection} 无效，有效范�?1-${charts.length}`)
            }
          }
          return
        }
        
        // 如果选择"全要"
        if (isAllSelected) {
          await session.send(`开始处理所�?${charts.length} 个航�?..`)
          for (const chart of charts) {
            await processSingleChart(ctx, session, chart, page, TEMP_DIR)
          }
          return
        }
        
        // 默认情况：显示所有航图让用户选择
        const optionsText = generateOptionsText(charts)
        const choiceMessage = [
          `找到 ${charts.length} 个航�?`,
              optionsText,
          
          '请回复编号选择（支持格式：1/2/3, 1-2-3, 1 2 3，或输入"全要"获取所有航图）:'
        ]
        await session.send(choiceMessage.join('\n'))
        
        const choice = await session.prompt(60000)
        if (!choice) return '选择超时'
        
        if (isSelectAll(choice)) {
          await session.send(`开始处理所�?${charts.length} 个航�?..`)
          for (const chart of charts) {
            await processSingleChart(ctx, session, chart, page, TEMP_DIR)
          }
          return
        }
        
            const picked = pickChartByInput(charts, icao, choice)
            if (picked.invalidIndex) return 'Invalid selection, valid range 1-' + charts.length
            if (picked.chart) {
              await processSingleChart(ctx, session, picked.chart, page, TEMP_DIR)
              return
            }

        const userSelections = parseSelections(choice)
        if (userSelections.length === 0) return '选择无效'
        
        for (const selection of userSelections) {
          if (selection >= 1 && selection <= charts.length) {
            await processSingleChart(ctx, session, charts[selection - 1], page, TEMP_DIR)
          }
        }
        
      } catch (error: any) {
        logError('[command china-eaip] 查询失败:', error)
        return `查询失败: ${error.message}`
      }
  }

  const handleChinaEaipTable = async (session: Session, input: string) => {
    const startAt = Date.now()
    logInfo(`[china-eaip.table] input=${input || ''}`)
    if (!session || !input) return 'Please enter ICAO'
    const icao = input.trim().split(/\s+/)[0].toUpperCase()
    logInfo(`[china-eaip.table] icao=${icao}`)
    if (!/^[A-Z]{4}$/.test(icao) || !icao.startsWith(CHINA_ICAO_PREFIX)) {
      return 'Only Z-prefixed ICAO is supported'
    }
    try {
      const fetchAt = Date.now()
      const { data } = await axios.get<ChartData[]>(
        'http://naip.cnrpg.top:10086/Data/JsonPath/AD.JSON',
        { timeout: 15000 }
      )
      logInfo(`[china-eaip.table] fetch ok: items=${Array.isArray(data) ? data.length : 0}, ms=${Date.now() - fetchAt}`)
      const charts = data.filter(item =>
        item.pdfPath.toUpperCase().includes(`/TERMINAL/${icao}`) &&
        item.name_cn.toUpperCase().startsWith(icao)
      )
      if (charts.length == 0) return `??? ${icao} ???`
      const rows = buildTableRows(charts, icao)
      logInfo(`[china-eaip.table] rows=${rows.length} summary=${summarizeRows(rows)}`)
      const groups = buildTableGroups(rows)
      logInfo(`[china-eaip.table] groups=${groups.length} details=${groups.map((g) => `${g.title}:${g.rows.length}`).join(', ')}`)
      const images: any[] = []
      if (groups.length === 0) {
        const image = await renderTableImage(ctx, 'Charts', rows, TEMP_DIR)
        logInfo(`[china-eaip.table] render single group ok, ms=${Date.now() - startAt}`)
        return image
      }
      for (const group of groups) {
        if (!group?.rows?.length) continue
        const renderAt = Date.now()
        const image = await renderTableImage(ctx, group.title, group.rows, TEMP_DIR)
        logInfo(`[china-eaip.table] render ${group.title} rows=${group.rows.length} ms=${Date.now() - renderAt}`)
        if (typeof image === 'string') return image
        images.push(image)
      }
      if (images.length) {
        logInfo(`[china-eaip.table] done images=${images.length} total_ms=${Date.now() - startAt}`)
        return images
      }
      const fallback = await renderTableImage(ctx, 'Charts', rows, TEMP_DIR)
      logInfo(`[china-eaip.table] fallback render total_ms=${Date.now() - startAt}`)
      return fallback
    } catch (error: any) {
      logError('[command china-eaip.table] ????:', error)
      return `????: ${error.message}`
    }
  }

  const handleChinaEaipTableSelect = async (session: Session, input: string) => {
    const startAt = Date.now()
    logInfo(`[china-eaip.table.select] input=${input || ''}`)
    if (!session || !input) return 'Please enter ICAO'
    const icao = input.trim().split(/\s+/)[0].toUpperCase()
    logInfo(`[china-eaip.table.select] icao=${icao}`)
    if (!/^[A-Z]{4}$/.test(icao) || !icao.startsWith(CHINA_ICAO_PREFIX)) {
      return 'Only Z-prefixed ICAO is supported'
    }
    try {
      const fetchAt = Date.now()
      const { data } = await axios.get<ChartData[]>(
        'http://naip.cnrpg.top:10086/Data/JsonPath/AD.JSON',
        { timeout: 15000 }
      )
      logInfo(`[china-eaip.table.select] fetch ok: items=${Array.isArray(data) ? data.length : 0}, ms=${Date.now() - fetchAt}`)
      const charts = data.filter(item =>
        item.pdfPath.toUpperCase().includes(`/TERMINAL/${icao}`) &&
        item.name_cn.toUpperCase().startsWith(icao)
      )
      if (charts.length == 0) return `??? ${icao} ???`
      const rows = buildTableRows(charts, icao)
      logInfo(`[china-eaip.table.select] rows=${rows.length} summary=${summarizeRows(rows)}`)
      const groups = buildTableGroups(rows)
      logInfo(`[china-eaip.table.select] groups=${groups.length} details=${groups.map((g) => `${g.title}:${g.rows.length}`).join(', ')}`)
      const images: any[] = []
      if (groups.length === 0) {
        const image = await renderTableImage(ctx, 'Charts', rows, TEMP_DIR)
        logInfo(`[china-eaip.table.select] render single group ok, ms=${Date.now() - startAt}`)
        if (typeof image === 'string') return image
        images.push(image)
      } else {
        for (const group of groups) {
          if (!group?.rows?.length) continue
          const renderAt = Date.now()
          const image = await renderTableImage(ctx, group.title, group.rows, TEMP_DIR)
          logInfo(`[china-eaip.table.select] render ${group.title} rows=${group.rows.length} ms=${Date.now() - renderAt}`)
          if (typeof image === 'string') return image
          images.push(image)
        }
      }
      if (images.length) {
        logInfo(`[china-eaip.table.select] done images=${images.length} total_ms=${Date.now() - startAt}`)
        await session.send(images)
      }

      await session.send('Please input index or code within 120s, input 0 to cancel')
      const reply = await session.prompt(120000)
      if (!reply) return 'Timeout'
      const choice = reply.trim()
      if (!choice || choice === '0') return 'Cancelled'

      if (isSelectAll(choice)) {
        await session.send(`Processing ${charts.length} charts...`)
        for (const chart of charts) {
          await processSingleChart(ctx, session, chart, 1, TEMP_DIR)
        }
        return
      }

      const picked = pickChartByInput(charts, icao, choice)
      if (picked.invalidIndex) return 'Invalid selection, valid range 1-' + charts.length
      if (picked.chart) {
        await processSingleChart(ctx, session, picked.chart, 1, TEMP_DIR)
        return
      }

      const selections = parseSelections(choice)
      if (selections.length === 0) return 'No matching chart'
      for (const selection of selections) {
        if (selection >= 1 && selection <= charts.length) {
          await processSingleChart(ctx, session, charts[selection - 1], 1, TEMP_DIR)
        }
      }
    } catch (error: any) {
      logError('[command china-eaip.table.select] failed:', error)
      return `Failed: ${error.message}`
    }
  }

  return { handleChinaEaipQuery, handleChinaEaipTable, handleChinaEaipTableSelect }
}







