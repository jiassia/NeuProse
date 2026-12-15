import { createHash } from 'node:crypto'
import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'

type Step = { title: string; instruction: string; inputs: string[]; output: string }
type Location = { path: string; actual: string }
type FileState = { version: string; bytes: Buffer }
const field = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const stepSchema = { type: 'object', required: ['title', 'instruction', 'inputs', 'output'], additionalProperties: false,
  properties: { title: field(120), instruction: field(2000), inputs: { type: 'array', maxItems: 8, items: field(240) }, output: field(240) } }
const stepsSchema = { type: 'array', minItems: 1, maxItems: 20, items: stepSchema }
const hash = (data: Buffer | string) => createHash('sha256').update(data).digest('hex')
const marker = /\n\n<!-- neuprose-workflow-v1 ([a-f0-9]{64}) ([a-f0-9]{64}) -->\n$/
const invalid = (message: string): never => { throw new RuntimeError('INVALID_ARGUMENT', message) }
const visibleRelative = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 240 &&
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  value.split('/').every(part => part && !part.startsWith('.') && !part.startsWith('~$') && !/[<>:"|?*\\\x00-\x1f]/.test(part) && !/[. ]$/.test(part))
const key = (path: string) => path.normalize('NFC').toLowerCase()

function parseSteps(value: unknown): Step[] {
  if (!Array.isArray(value) || !value.length || value.length > 20) return invalid('Choose one to twenty writing steps.')
  const steps: Step[] = value.map((s: Step) => {
    if (!s || typeof s.title !== 'string' || !s.title.trim() || s.title.length > 120 ||
        typeof s.instruction !== 'string' || !s.instruction.trim() || s.instruction.length > 2000 ||
        !visibleRelative(s.output) || !/\.md$/i.test(s.output) || !Array.isArray(s.inputs) || s.inputs.length > 8 ||
        s.inputs.some(p => !visibleRelative(p)) || new Set(s.inputs.map(key)).size !== s.inputs.length)
      return invalid('Use a title, instruction, relative inputs and one new Markdown output per step.')
    return { title: s.title, instruction: s.instruction, inputs: [...s.inputs], output: s.output }
  })
  const outputs = steps.map(s => key(s.output))
  if (new Set(outputs).size !== outputs.length || steps.some((s, i) => s.inputs.some(p => outputs.indexOf(key(p)) >= i)))
    return invalid('Each output must be unique. A step may depend only on earlier outputs.')
  return steps
}

export function writingWorkflowTools(deps: {
  locate(scope: ConversationScope, path: unknown, right: 'read' | 'create'): Location
  readDisk(scope: ConversationScope, location: Location): Promise<Buffer>
  liveSource(path: string): Promise<unknown>
  saveFile(path: string, contents: string | Buffer, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition[] {
  function planPath(input: unknown) {
    if (!visibleRelative(input) || !input.endsWith('.workflow.json')) return invalid('Use a relative .workflow.json filename.')
    return input
  }
  async function inspect(path: string, ctx: RuntimeToolContext) {
    const cache = new Map<string, FileState | null>()
    let totalBytes = 0
    async function read(name: string) {
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Workflow inspection cancelled.')
      const cached = cache.get(name)
      if (cached !== undefined) return cached
      const location = deps.locate(ctx.scope, name, 'read')
      if (await deps.liveSource(location.actual)) throw new RuntimeError('CONFLICT', 'Save and close this workflow file before continuing: ' + name)
      let state: FileState | null = null
      try {
        const bytes = await deps.readDisk(ctx.scope, location)
        totalBytes += bytes.length
        if (totalBytes > 64 * 1024 * 1024) throw new RuntimeError('PAYLOAD_LIMIT', 'Workflow inputs exceed 64 MB.')
        state = { version: 'disk:' + hash(bytes), bytes }
      } catch (e) { if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw e }
      cache.set(name, state)
      return state
    }
    const plan = await read(path)
    if (!plan || plan.bytes.length > 100000) return invalid('The workflow is missing or exceeds 100 KB.')
    const template = JSON.parse(plan.bytes.toString('utf8'))
    if (template?.format !== 'neuprose-writing-workflow/1') return invalid('Unrecognized writing workflow.')
    const steps = parseSteps(template.steps)
    const results = [], completed = new Map<string, boolean>()
    for (const [index, step] of steps.entries()) {
      const inputs = []
      for (const name of step.inputs) inputs.push({ path: name, version: (await read(name))?.version ?? null })
      const stamp = hash(JSON.stringify([plan.version, index, inputs]))
      const prior = await read(step.output)
      const text = prior?.bytes.toString('utf8'), receipt = text && marker.exec(text)
      const blocked = inputs.some(i => i.version === null || completed.get(key(i.path)) === false)
      const status = !prior ? blocked ? 'waiting-for-input' : 'ready'
        : !receipt || receipt[2] !== hash(text!.slice(0, receipt.index)) ? 'existing-user-file'
        : receipt[1] !== stamp || blocked ? 'inputs-changed' : 'completed'
      completed.set(key(step.output), status === 'completed')
      results.push({ step: index + 1, ...step, inputs, status, stamp, outputVersion: prior?.version ?? null })
    }
    return { plan: path, version: plan.version, steps: results }
  }
  return [{
    name: 'folder_create_workflow', effect: 'write',
    description: 'Save an editable writing plan inside the project. List chapters or periodic report steps in order with relative inputs and new .md output names. Copy the template to another folder to rebind its inputs there. No step runs automatically.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['plan', 'steps'], properties: { plan: field(240), steps: stepsSchema } },
    async execute(input, ctx) {
      const path = planPath(input.plan), steps = parseSteps(input.steps)
      return deps.saveFile(path, JSON.stringify({ format: 'neuprose-writing-workflow/1', steps }, null, 2) + '\n', ctx)
    },
  }, {
    name: 'folder_workflow_status', effect: 'read',
    description: 'Resume a saved writing plan. Recheck current input and output bytes, show completed chapters, missing inputs and manually edited results. Continue only ready steps, and keep existing results. Use folder_read with source versions for drafting.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['plan'], properties: { plan: field(240) } },
    execute: (input, ctx) => inspect(planPath(input.plan), ctx),
  }, {
    name: 'folder_save_workflow_step', effect: 'write',
    description: 'Save one ready chapter or report step after inspecting the plan and reading its current sources. Pass its exact stamp and step number. Repeating a completed step returns its existing version. A changed input, existing human draft or cancelled task stops publication.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['plan', 'step', 'stamp', 'text'], properties: {
      plan: field(240), step: { type: 'integer', minimum: 1, maximum: 20 }, stamp: field(64), text: field(2000000) } },
    async execute(input, ctx) {
      const plan = await inspect(planPath(input.plan), ctx)
      const step = typeof input.step === 'number' && Number.isInteger(input.step) ? plan.steps[input.step - 1] : undefined
      if (!step || typeof input.text !== 'string' || !input.text.trim() || input.text.length > 2000000)
        return invalid('Specify the step number and chapter text.')
      if (input.stamp !== step.stamp || !['ready', 'completed'].includes(step.status))
        throw new RuntimeError('CONFLICT', 'The step or its files changed. Inspect the workflow again: ' + step.status)
      if (step.status === 'completed') return { status: 'already-completed', path: step.output, version: step.outputVersion }
      if (ctx.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Workflow step cancelled.')
      const result = input.text + '\n\n<!-- neuprose-workflow-v1 ' + step.stamp + ' ' + hash(input.text) + ' -->\n'
      return deps.saveFile(step.output, result, ctx)
    },
  }]
}
