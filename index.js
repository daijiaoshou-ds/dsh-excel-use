/**
 * Excel Use —— DSH 插件（Host 半）。
 *
 * 这一层只做三件事：
 *   1. 启动时向 Python 要一份工具规格（名字 / 描述 / 参数）
 *   2. 平常只注册一个 xl_load 加载器（描述里带一行工具目录）；模型调用它之后，
 *      才把 11 个 xl_* 工具注册进**调用者自己的 agent scope**，并返回完整 instructions
 *   3. 每次 xl_* 调用把参数经 stdin 交给 Python，把结果块转成 DSH 的内容块
 *
 * 为什么按需：11 个工具的规格 12.9k 字 + instructions 1.75k 字，如果每轮都
 * 发给模型，非 Excel 会话纯属浪费（按 token 粗估约 7k/轮）。DSH 的
 * dsh-mcp-client 已有同样的 toolLoading: on-demand 模式（loader + 按 agent 注册），
 * 这里沿用它，而不是把说明塞进 systemPrompt。
 *
 * 规格、文案、格式化、错误话术全在 `py/exceluse/toolset.py`。MCP 版读的是同一个
 * 文件的同一份 SPECS，所以两个前端不可能各说各话——这里**不再有第二份工具描述**。
 *
 * 这条路是刻意选重的：多起一个 Python 进程（约 0.2s）换"两边永远一致"。
 * 上一版把描述和排版写在 JS 里，结果 MCP 版加了两个工具，插件这边半年没跟上。
 */
import { execFile, execFileSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

export const name = 'dsh-excel-use'

/** tools: 注册工具；attachments: 把 PNG 变成模型能看的图片块 */
export const inject = ['tools', 'attachments']

const HERE = dirname(fileURLToPath(import.meta.url))
const PY_ROOT = join(HERE, 'py')

/** 单次工具调用上限。50 万行扫全表实测 21s，留足余量。 */
const CALL_TIMEOUT_MS = 600_000
const LOADER_NAME = 'xl_load'

/** 只读工具可以并行；写、重算、转换会改文件，串行。 */
const READ_ONLY = new Set([
  'xl_sheets', 'xl_align', 'xl_look',
  'xl_read', 'xl_sql', 'xl_formulas', 'xl_check',
])

/** 找 Python：配置 > 环境变量 > DSH 自带运行时 > PATH */
function pickPython(config) {
  const candidates = [
    config?.python,
    process.env.DSH_EXCELUSE_PYTHON,
    process.env.DSH_PYTHON,
    process.env.USERPROFILE &&
      join(process.env.USERPROFILE, '.dsh', 'dsh-runtimes', 'dsh-primary-runtime',
        'dependencies', 'python', 'python.exe'),
    'python',
  ].filter(Boolean)
  for (const candidate of candidates) {
    if (candidate === 'python' || existsSync(candidate)) return candidate
  }
  return 'python'
}

/**
 * 子进程环境。路径解析只剩 Python 一处：
 * 插件把基准目录翻成 EXCELUSE_ROOT，JS 这边不再自己拼绝对路径——
 * 两处都解析过一次的结果是"JS 认为的路径"和"Python 认为的路径"不一致。
 *
 * 没配 fileRoot 时也要显式给 process.cwd()：子进程的 cwd 是 PY_ROOT（插件自己的
 * py/ 目录），不兜这一下，相对路径会悄悄解析到插件目录里去——与上一版
 * 「按 DSH 进程 cwd 解析」的语义不同，而且不会报错，只会说"文件不存在"。
 */
function childEnv(config) {
  const env = { ...process.env, PYTHONPATH: PY_ROOT, PYTHONIOENCODING: 'utf-8' }
  env.EXCELUSE_ROOT = config?.fileRoot || process.cwd()
  return env
}

function describeFailure(error) {
  const stderr = String(error?.stderr || '').trim()
  if (stderr) return stderr.split('\n').slice(-4).join('\n')
  return String(error?.message || error)
}

/** 启动时取一次规格。失败就让插件加载失败——悄悄少十一个工具比报错更难查。 */
function readSpecs(python, config) {
  let raw
  try {
    raw = execFileSync(python, ['-m', 'exceluse.dsh', '--tools'], {
      cwd: PY_ROOT,
      env: childEnv(config),
      encoding: 'utf8',
      timeout: 60_000,
      maxBuffer: 16 * 1024 * 1024,
      windowsHide: true,
    })
  } catch (error) {
    throw new Error(
      `Excel Use 起不来：用 "${python}" 跑 -m exceluse.dsh --tools 失败。`
      + `确认它装了 openpyxl 与 pillow，或用 config.python 指定。原始错误：${describeFailure(error)}`)
  }
  let spec
  try {
    spec = JSON.parse(raw)
  } catch {
    throw new Error(`Excel Use：工具规格不是 JSON（${String(raw).slice(0, 200)}）`)
  }
  if (!Array.isArray(spec.tools) || spec.tools.length === 0) {
    throw new Error('Excel Use：这个解释器报回来零个工具，插件不注册空壳。')
  }
  return spec
}

/** 跑一个工具。参数走 stdin：ops 里的 values 矩阵轻易超过命令行的 32K 上限。 */
function runTool(python, config, toolName, args, signal) {
  return new Promise((resolvePromise, reject) => {
    const child = execFile(
      python, ['-m', 'exceluse.dsh', 'call', toolName],
      {
        cwd: PY_ROOT,
        env: childEnv(config),
        timeout: CALL_TIMEOUT_MS,
        maxBuffer: 64 * 1024 * 1024,
        windowsHide: true,
        signal,
      },
      (error, stdout, stderr) => {
        if (error) {
          return reject(new Error(String(stderr || '').trim() || describeFailure(error)))
        }
        let parsed
        try {
          parsed = JSON.parse(String(stdout))
        } catch {
          return reject(new Error(`输出不是 JSON：${String(stdout).slice(0, 300)}`))
        }
        resolvePromise(parsed)
      })
    // 子进程可能在我们写完之前就退出（例如参数不合法），EPIPE 不该升级成未处理异常
    child.stdin?.on('error', () => {})
    child.stdin?.end(JSON.stringify(args || {}), 'utf8')
  })
}

/**
 * 把 Python 给的内容块翻成 DSH 的内容块。
 * 图走 attachments.saveImage：harness 会按模型路由降采样。自己塞 base64 就
 * 绕过那一步，一张 1300×1350 的图是几十万 token。
 */
async function toContentBlocks(ctx, content) {
  const blocks = []
  for (const part of content || []) {
    if (part?.type === 'text') {
      blocks.push({ type: 'text', text: String(part.text ?? '') })
      continue
    }
    if (part?.type === 'image' && part.path) {
      const bytes = await readFile(part.path)
      const ref = await ctx.attachments.saveImage({
        data: new Uint8Array(bytes),
        mediaType: 'image/png',
        name: basename(part.path),
      })
      blocks.push({ type: 'image', attachment: ref })
      continue
    }
    // 未来若工具层加了别的块类型，宁可显式丢一行提示，也不静默吞掉
    blocks.push({ type: 'text', text: `[未识别的内容块：${part?.type ?? '?'}]` })
  }
  if (blocks.length === 0) blocks.push({ type: 'text', text: '（没有返回内容）' })
  return blocks
}

const OUTPUT_SCHEMA = {
  type: 'object',
  properties: { blocks: { type: 'array' } },
  required: ['blocks'],
}

function makeTool(ctx, python, config, spec) {
  return {
    name: spec.name,
    description: spec.description,
    parameters: spec.inputSchema,
    isConcurrencySafe: () => READ_ONLY.has(spec.name),
    output: {
      schema: OUTPUT_SCHEMA,
      render: (_args, value) => (Array.isArray(value?.blocks)
        ? value.blocks
        : [{ type: 'text', text: '' }]),
    },
    execute: async (args, exec) => {
      const out = await runTool(python, config, spec.name, args, exec?.signal)
      return { blocks: await toContentBlocks(ctx, out.content) }
    },
  }
}

/** 加载器的一句式目录：把 11 个工具名 + 短说明拼进加载器 description（每轮唯一的常驻成本）。 */
function loaderCatalog(spec) {
  return spec.tools.map((t) => {
    const brief = spec.catalog && spec.catalog[t.name]
    return brief ? `${t.name} ${brief}` : t.name
  }).join('；')
}

/**
 * 按需加载器（参考 dsh-mcp-client/tool-loading.ts 的 on-demand 模式）。
 *
 * 约定：
 * - 平常只有这一个工具进模型上下文，systemPrompt 里不再挂我们的 instructions；
 * - 模型决定处理 Excel 后调用它（无参数），它把 spec.tools 逐个注册到
 *   exec.agent.ctx.tools（agent-local scope，别的会话不受影响），并返回完整用法；
 * - 同一个 agent 重复调用不会重复注册；
 * - agent 销毁时其 scope 的注册随之回收；插件卸载时也会主动清掉。
 */
function makeLoaderTool(ctx, python, config, spec, loaded) {
  const description =
    'Excel Use｜Excel 工作簿的 AI 工具包：读懂真实 .xlsx 表格并精确取数、汇总、修改、重算和校验。'
    + '面对多工作表、合并单元格、多层表头、隐藏行列、公式、样式与批注，'
    + '布局画成带坐标的图由你判断，值按坐标精确读取，不替你猜；'
    + '写入保留活公式与合计区间，重算交给真 Excel，最后回读断言校验。'
    + '\n用法：用户要查看、分析、编辑、核对或重算 Excel 文件时，这就是专用工具，'
    + '先调用本工具（无参数）一次，不要一上来就自己写 openpyxl 猜结构。'
    + `调用后加载全部 ${spec.tools.length} 个 xl_* 工具并返回完整用法；`
    + '加载前它们不在工具列表里，不要直接调用。'
    + `加载后可用：${loaderCatalog(spec)}。`
  return {
    name: LOADER_NAME,
    description,
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    isConcurrencySafe: () => false,
    output: {
      schema: OUTPUT_SCHEMA,
      render: (_args, value) => (Array.isArray(value?.blocks)
        ? value.blocks
        : [{ type: 'text', text: '' }]),
    },
    execute: async (_args, exec) => {
      const agent = exec?.agent
      if (!agent?.ctx?.tools) {
        throw new Error('xl_load 需要在带工具服务的 Agent 会话里调用')
      }
      let state = loaded.get(agent)
      if (!state) {
        state = { names: new Set(), disposers: [] }
        loaded.set(agent, state)
      }
      const added = []
      const failed = []
      for (const t of spec.tools) {
        if (state.names.has(t.name)) continue
        try {
          // 注册进调用者自己的 agent scope（与 dsh-mcp-client on-demand 同一条路）。
          // 用 agent.ctx.tools.register 而不是插件根 ctx.tools：根 scope 是全局，
          // 一个会话启用 Excel 会让所有会话都背上 11 个工具。
          const dispose = agent.ctx.tools.register(makeTool(ctx, python, config, t))
          state.disposers.push(dispose)
          state.names.add(t.name)
          added.push(t.name)
        } catch (error) {
          failed.push(`${t.name}: ${String(error?.message || error)}`)
        }
      }
      const lines = []
      if (added.length > 0) {
        lines.push(`已加载 Excel Use 工具：${added.join(', ')}。接下来可以按下面的说明调用它们。`)
      } else if (failed.length === 0) {
        lines.push('Excel Use 工具已在本会话加载过，可直接按说明调用。')
      }
      if (failed.length > 0) lines.push(`⚠ 未能加载：${failed.join('；')}`)
      lines.push('（工具只在当前进程的本会话有效；若后续调用 xl_* 报未知工具，重新调用 xl_load 即可。'
        + '在 PTC / run_code 中调用本工具时，下一段程序才能调用新加载的 xl_*。）')
      lines.push('', spec.instructions || '')
      return { blocks: [{ type: 'text', text: lines.join('\n').trim() }] }
    },
  }
}

export function apply(ctx, config) {
  const cfg = config || {}
  const python = pickPython(cfg)
  const spec = readSpecs(python, cfg)

  // 按 agent 记录已加载的 xl_* 工具。普通 Map（不是 WeakMap）是为了在插件卸载时
  // 能主动 dispose 自己注册进各 agent scope 的工具。
  const loaded = new Map()
  ctx.on('agent/disposed', ({ agent }) => {
    loaded.delete(agent)
  })

  ctx.effect(() => {
    const disposeLoader = ctx.tools.register(makeLoaderTool(ctx, python, cfg, spec, loaded))
    return () => {
      disposeLoader()
      for (const state of loaded.values()) {
        for (const dispose of state.disposers) {
          try { dispose() } catch { /* agent scope 可能已先回收 */ }
        }
      }
      loaded.clear()
    }
  }, 'excel-use: loader')
}
