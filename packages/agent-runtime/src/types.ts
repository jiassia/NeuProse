export type DocumentKind = 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex' | 'workspace'
export interface ConversationScope {
  accountScope: string; documentId: string; workspaceId: string; conversationId: string;
  // The original conversation identity survives a change of edit target.
  conversationDocumentId?: string; conversationWorkspaceId?: string;
  projectWorkspaceId?: string;
  projectLocationVersion?: string;
  // Captured at admission. A null path identifies an untitled target.
  editTargetPath?: string | null;
}
export interface ResolvedScope extends ConversationScope { documentKind: DocumentKind; sessionId?: string; segmentId: string; admissionAllowed?:boolean }
export type EntryChannel = 'sidebar' | 'menu' | 'shortcut' | 'cli' | 'mcp' | 'workflow'
export interface RuntimeResearchPresentation {
  sourcePaths: string[]
  sourceDirectories?: string[]
  mainManuscript?: string
  templatePath?: string
  templateSha256?: string
  /** Optional metadata retained for previously saved requests. */
  scenario?: 'lab-meeting' | 'thesis-defense' | 'conference' | 'proposal' | 'grant'
  language: 'auto' | 'zh' | 'en'
}
export interface RuntimeRunOptions { presentationMode?: 'auto' | 'image-guided' | 'native'; skillIds?: string[];   budgetGroupId?: string;   focusToken?:string; taskModel?: 'writing' | 'planning'; researchPresentation?: RuntimeResearchPresentation }
export type RunStatus = 'queued' | 'running' | 'waiting_tool' | 'waiting_user' | 'verifying' | 'completed' | 'partial' | 'cancelling' | 'cancelled' | 'interrupted' | 'failed' | 'unknown'
export interface RuntimeRun {
  runId: string; scope: ConversationScope; requestId: string; requestDigest: string;
  engine: 'dsh'; generation: number; entryChannel: EntryChannel; admittedAt: string;
  outboxId: string; dispatch: 'pending' | 'acknowledged' | 'unknown' | 'terminal';
  status: RunStatus; sessionId?: string; upstreamMessageId?: string; error?: string;
  options?: RuntimeRunOptions;
}
export interface RuntimeEvent {
  eventId: string; cursor: string; scope: ConversationScope; runId: string;
  kind: 'status' | 'message' | 'delta' | 'tool-arguments' | 'tool' | 'task' | 'interaction' | 'usage' | 'error';
  payload: unknown; createdAt: string;
}
export interface RuntimeHostQuestion {   kind?:'question'|'approval'; prompt:string; options?:string[]; questions?:AgentInteractionQuestion[];   expiresInMs?:number }
export type RuntimeHostQuestionResult = {answer:string} | {cancelled:true;reason:'cancelled'|'expired'|'invalidated'}
export interface RuntimeToolContext extends ResolvedScope {
  scope: ConversationScope; runId: string; signal: AbortSignal; sessionId: string; rootSessionId: string;

  actor: 'root-coordinator' | 'subagent';
  toolCallId: string; options?: RuntimeRunOptions;
  askUser?:(question:RuntimeHostQuestion)=>Promise<RuntimeHostQuestionResult>;

  isActiveChild(sessionId:string):boolean;
  resolveActiveChild(target:string):Promise<string | undefined>;

  listActiveChildren?(): Promise<string[]>;
}

export interface RuntimeSandboxRunner {
  kind: 'script'
  entryRuntime: 'python' | 'node' | 'powershell'

  scriptPath: string

  sha256: string
  toolId: string

  documentPath?: string
  documentKind?: string
}
export interface HostSandboxScriptRequest {
  context: RuntimeToolContext
  runner: RuntimeSandboxRunner
  input: Record<string, unknown>
}
export interface HostSandboxScriptResult {
  toolId: string; kind: 'script'; result: unknown; stdout: string; stderr: string; truncated: boolean;
  sandbox: { mode: string; denied?: boolean }
}
export interface RuntimeToolDefinition {
  steps?: readonly { tool: string; input: Record<string, unknown> }[];
  entryRuntime?: RuntimeSandboxRunner['entryRuntime'];
  scriptSha256?: string;
  name: string; description: string; inputSchema: Record<string, unknown>; effect: 'read' | 'write';

  sandboxRunner?: RuntimeSandboxRunner;

  resolveSandboxRunner?(context: RuntimeToolContext): Promise<RuntimeSandboxRunner>;
  execute(input: Record<string, unknown>, context: RuntimeToolContext): Promise<unknown>;
  catalogVersion?: string;

  childAccess?: 'page-proposal';

  imageOutput?: 'page-image';
}

export interface RuntimeCompletionContext { allowContinuation:boolean; continuationCount:number }
export interface RuntimeCompletionReport {
  status:'completed'|'partial'; detail?:string;

  continuation?:{prompt:string};
}
export interface RuntimeStartInput { scope: ConversationScope; requestId: string; prompt: string; userPrompt?: string; entryChannel: EntryChannel; expectedGeneration?: number; options?: RuntimeRunOptions; scopeQuote?: AgentSelectionQuote }
export interface RuntimeInteractionProjection {interactionId:string;runId:string;sessionId?:string;kind:'question'|'approval';prompt:string;options?:string[];questions?:AgentInteractionQuestion[];allowTask?:boolean;expiresAt:string}
export type RuntimeToolArgumentProjection = AgentToolArgumentProjection
export type RuntimeToolArgumentEvent = Omit<AgentToolArgumentProjection,'argumentsText'|'status'|'truncated'> & AgentToolArgumentUpdate
export type RuntimeUsageProjection = AgentUsageProjection
export interface RuntimeAdapter {
  start(run: RuntimeRun, target: ResolvedScope, prompt: string, emit: (kind: RuntimeEvent['kind'], payload: unknown) => void): Promise<{ sessionId: string; upstreamMessageId: string }>;
  cancel(run: RuntimeRun): Promise<void>;
  cancelSubtask?(run:RuntimeRun,childSessionId:string):Promise<{childSessionIds:string[];confirmed:true}>;
  steer(run: RuntimeRun, text: string): Promise<void | { messageId: string }>;
  history(scope: ResolvedScope, options: { cursor?: string; limit: number }): Promise<unknown>;
  subtaskHistory?(scope: ResolvedScope, childSessionId: string, options: { cursor?: string; limit: number }): Promise<AgentSubtaskTranscript>;
  answer?(input: {scope: ConversationScope;runId:string;interactionId:string;answer:string;decision?:'allow'|'allow-task'|'deny'|'cancel'}): Promise<void>;
  pendingInteractions?(scope:ConversationScope):RuntimeInteractionProjection[];
  toolArgumentStreams?(scope:ConversationScope):RuntimeToolArgumentProjection[];
  usage?(run:RuntimeRun):RuntimeUsageProjection;
  closeAdmission?(run:RuntimeRun):void;

  prewarm?(target: ResolvedScope): Promise<void>;

  hasPendingNewSessionAdmission?(scope:ConversationScope):boolean;
  close(): Promise<void>;
}
export class RuntimeError extends Error {
  constructor(public readonly code: string, message: string, public readonly sideEffect: 'none' | 'may-have-occurred' = 'none') { super(message); this.name = 'RuntimeError' }
}
export function scopeKey(scope: ConversationScope): string { return JSON.stringify([scope.accountScope, scope.conversationDocumentId ?? scope.documentId, scope.conversationId]) }
export function conversationWorkspaceKey(scope: ConversationScope): string { return scope.conversationWorkspaceId ?? scope.workspaceId }
export function sameConversationScope(a: ConversationScope, b: ConversationScope): boolean {
  return scopeKey(a) === scopeKey(b) && conversationWorkspaceKey(a) === conversationWorkspaceKey(b)
}
export function sameRunScope(a: ConversationScope, b: ConversationScope): boolean {
  return sameConversationScope(a, b) && a.documentId === b.documentId && a.workspaceId === b.workspaceId && a.editTargetPath === b.editTargetPath &&
    a.projectWorkspaceId === b.projectWorkspaceId && a.projectLocationVersion === b.projectLocationVersion
}
export function assertScope(input: ConversationScope): void {
  for (const key of ['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const) {
    if (typeof input?.[key] !== 'string' || input[key].length === 0 || input[key].length > 512) throw new RuntimeError('INVALID_ARGUMENT', `Invalid ${key}`)
  }
  for (const key of ['conversationDocumentId', 'conversationWorkspaceId', 'projectWorkspaceId', 'projectLocationVersion'] as const) {
    const value = input[key]
    if (value !== undefined && (typeof value !== 'string' || value.length === 0 || value.length > 512)) throw new RuntimeError('INVALID_ARGUMENT', `Invalid ${key}`)
  }
  if (input.editTargetPath != null && (typeof input.editTargetPath !== 'string' || !input.editTargetPath || input.editTargetPath.includes('\0')))
    throw new RuntimeError('INVALID_ARGUMENT', 'Invalid editTargetPath')
}
import type { AgentInteractionQuestion, AgentSelectionQuote, AgentSubtaskTranscript, AgentToolArgumentProjection, AgentToolArgumentUpdate, AgentUsageProjection } from './ui-contracts'
