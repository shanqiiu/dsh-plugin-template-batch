/**
 * DSH plugin: batch-generate filled documents from templates.
 *
 * The Python files under ./py implement template mapping, deterministic rendering,
 * LLM data construction, hard validation and independent review. This plugin exposes
 * them as a model-facing tool through the DSH tools registry.
 */
import { spawn } from 'node:child_process'
import { mkdir, readFile, stat } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { defineTool } from '@deepseek-ai/dsh-tools'
import z from '@deepseek-ai/schemastery'

export const name = 'template-batch'
export const inject = ['tools']

export const Config = z.object({
  pythonPath: z.string().default(process.platform === 'win32' ? 'python' : 'python3'),
  defaultSourceRoot: z.string().default(''),
  defaultOutputRoot: z.string().default(''),
  timeoutMs: z.natural().min(1000).max(86_400_000).default(3_600_000),
})

const TOOL_NAME = 'template_batch_generate'
const MAX_OUTPUT_CHARS = 20_000
const PY_DIR = fileURLToPath(new URL('./py/', import.meta.url))

function tail(text, limit = MAX_OUTPUT_CHARS) {
  if (!text) return ''
  return text.length <= limit ? text : `…(${text.length - limit} chars omitted)…\n${text.slice(-limit)}`
}

function resolvePath(value, base = process.cwd()) {
  return path.isAbsolute(value) ? value : path.resolve(base, value)
}

function runPython(pythonPath, args, { cwd, signal, timeoutMs }) {
  return new Promise((resolve, reject) => {
    let child
    try {
      const combined = AbortSignal.any([signal, AbortSignal.timeout(timeoutMs)])
      child = spawn(pythonPath, args, {
        cwd,
        windowsHide: true,
        signal: combined,
        env: {
          ...process.env,
          PYTHONIOENCODING: 'utf-8',
          PYTHONUTF8: '1',
          ATF_PROMPT_LOG: process.env.ATF_PROMPT_LOG ?? '0',
        },
      })
    } catch (error) {
      reject(error)
      return
    }
    let stdout = ''
    let stderr = ''
    child.stdout.setEncoding('utf8')
    child.stderr.setEncoding('utf8')
    child.stdout.on('data', (chunk) => { stdout = tail(stdout + chunk) })
    child.stderr.on('data', (chunk) => { stderr = tail(stderr + chunk) })
    child.on('error', (error) => {
      if (signal.aborted) {
        reject(signal.reason instanceof Error ? signal.reason : new DOMException('Aborted', 'AbortError'))
        return
      }
      reject(error)
    })
    child.on('close', (code) => {
      resolve({ code: typeof code === 'number' ? code : 1, stdout, stderr })
    })
  })
}

async function readJson(filePath) {
  try {
    const raw = await readFile(filePath, 'utf8')
    return JSON.parse(raw)
  } catch {
    return null
  }
}

async function resolveRoots(args, config) {
  const sourceRaw = args.sourceRoot || config.defaultSourceRoot || process.env.ATF_TEMPLATE_SOURCE_ROOT || ''
  if (!sourceRaw) {
    throw new Error('sourceRoot is required: pass the template source directory or set defaultSourceRoot / ATF_TEMPLATE_SOURCE_ROOT')
  }
  const sourceRoot = resolvePath(sourceRaw)
  const outputRaw = args.outputRoot || config.defaultOutputRoot || process.env.ATF_TEMPLATE_OUTPUT_ROOT
    || path.resolve(process.cwd(), 'template-batch-output')
  const outputRoot = resolvePath(outputRaw)
  const info = await stat(sourceRoot).catch(() => null)
  if (!info || !info.isDirectory()) {
    throw new Error(`sourceRoot is not a directory: ${sourceRoot}`)
  }
  await mkdir(outputRoot, { recursive: true })
  return { sourceRoot, outputRoot }
}

function buildArgs(mode, ast, sourceRoot, outputRoot) {
  const script = mode === 'configured' ? 'generate.py' : 'auto_office.py'
  const argv = [path.join(PY_DIR, script), '--source-root', sourceRoot, '--output-root', outputRoot]
  if (mode === 'configured') {
    if (ast.refreshLlm) argv.push('--refresh-llm')
    if (ast.autoDomain) argv.push('--auto-domain')
    if (ast.only) argv.push('--only', ast.only)
  } else {
    if (ast.refreshLlm) argv.push('--refresh-llm')
    if (ast.planOnly) argv.push('--plan-only')
    if (ast.folder) argv.push('--folder', ast.folder)
    if (ast.jobs) argv.push('--jobs', String(ast.jobs))
    if (ast.limit) argv.push('--limit', String(ast.limit))
  }
  return { script, argv }
}

/**
 * Register the template batch generation tool.
 * @param ctx - Cordis registration context with the tools service.
 * @param config - validated deployment config.
 */
export async function apply(ctx, config = {}) {
  const settings = {
    pythonPath: config.pythonPath || (process.platform === 'win32' ? 'python' : 'python3'),
    defaultSourceRoot: config.defaultSourceRoot || '',
    defaultOutputRoot: config.defaultOutputRoot || '',
    timeoutMs: Number(config.timeoutMs) || 3_600_000,
  }

  ctx.tools.register(defineTool({
    name: TOOL_NAME,
    description: 'Batch-generate filled docx/xlsx files from templates with LLM-constructed, hard-validated records. Any domain is supported: the LLM analyzes each template for its domain, field semantics, scenario and machine-checkable constraints before generating data. mode=configured runs configured templates (and auto-analyzes templates without rules, or all with autoDomain); mode=auto recursively infers simple xlsx templates from any folders and auto-adapts their domain.',
    parameters: {
      mode: {
        type: 'string',
        required: true,
        enum: ['configured', 'auto'],
        description: 'configured: run generate.py for configured templates; auto: run auto_office.py for recursively inferred simple xlsx templates from any domain.',
      },
      sourceRoot: {
        type: 'string',
        description: 'Template source directory. Defaults to plugin config defaultSourceRoot or ATF_TEMPLATE_SOURCE_ROOT.',
      },
      outputRoot: {
        type: 'string',
        description: 'Output directory. Defaults to plugin config defaultOutputRoot, ATF_TEMPLATE_OUTPUT_ROOT, or ./template-batch-output.',
      },
      refreshLlm: {
        type: 'boolean',
        description: 'Ignore cached domain profiles/records and call the configured LLM again (both modes).',
      },
      autoDomain: {
        type: 'boolean',
        description: 'configured mode: force LLM domain analysis even when the template already has built-in rules.',
      },
      only: {
        type: 'string',
        description: 'configured mode: comma-separated slug or category/slug values to process.',
      },
      folder: {
        type: 'string',
        description: 'auto mode: only process templates whose source path contains this substring.',
      },
      jobs: {
        type: 'integer',
        description: 'auto mode: number of worker threads (default 1).',
      },
      limit: {
        type: 'integer',
        description: 'auto mode: maximum number of templates to generate (0 or omitted = all).',
      },
      planOnly: {
        type: 'boolean',
        description: 'auto mode: infer mappings only and write _plans.json without calling the LLM or rendering.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          ok: { type: 'boolean', required: true },
          mode: { type: 'string', required: true, enum: ['configured', 'auto'] },
          exitCode: { type: 'integer', required: true },
          sourceRoot: { type: 'string', required: true },
          outputRoot: { type: 'string', required: true },
          indexPath: { type: 'string', required: true },
          summary: { type: 'json', required: true },
          stdout: { type: 'string', required: true },
          stderr: { type: 'string', required: true },
          error: { type: 'string' },
        },
      },
      render: (_args, value) => [{
        type: 'text',
        text: [
          `${value.ok ? 'Succeeded' : 'Failed'}: template batch ${value.mode} (exit ${value.exitCode}).`,
          `Output: ${value.outputRoot}`,
          `Index: ${value.indexPath}`,
          value.summary ? `Summary: ${JSON.stringify(value.summary)}` : '',
          value.error ? `Error: ${value.error}` : '',
          value.stdout ? `--- stdout ---\n${value.stdout}` : '',
          value.stderr ? `--- stderr ---\n${value.stderr}` : '',
        ].filter(Boolean).join('\n'),
      }],
    },
    presentCall: (args) => ({
      card: 'generic',
      title: `Template batch: ${args.mode}`,
      rawInput: args,
    }),
    async execute(args, exec) {
      const { sourceRoot, outputRoot } = await resolveRoots(args, settings)
      const mode = args.mode
      const { script, argv } = buildArgs(mode, args, sourceRoot, outputRoot)
      const indexPath = mode === 'configured'
        ? path.join(outputRoot, 'index.json')
        : path.join(outputRoot, '自动生成', args.planOnly ? '_plans.json' : 'index.json')

      let result
      try {
        result = await runPython(settings.pythonPath, argv, {
          cwd: outputRoot,
          signal: exec.signal,
          timeoutMs: settings.timeoutMs,
        })
      } catch (error) {
        if (exec.signal.aborted) {
          throw exec.signal.reason instanceof Error
            ? exec.signal.reason
            : new DOMException('Aborted', 'AbortError')
        }
        return {
          ok: false,
          mode,
          exitCode: 1,
          sourceRoot,
          outputRoot,
          indexPath,
          summary: null,
          stdout: '',
          stderr: '',
          error: `${script}: ${error?.message || String(error)}`,
        }
      }

      const index = await readJson(indexPath)
      const summary = index?.summary ?? null
      return {
        ok: result.code === 0,
        mode,
        exitCode: result.code,
        sourceRoot,
        outputRoot,
        indexPath,
        summary: summary ?? {},
        stdout: result.stdout,
        stderr: result.stderr,
        ...(result.code === 0 ? {} : { error: `${script} exited with code ${result.code}` }),
      }
    },
  }))
}
