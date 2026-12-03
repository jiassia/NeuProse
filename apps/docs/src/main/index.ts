import { app } from 'electron'
import { installStandaloneAgentRuntime } from '@neuprose/standalone-agent-runtime'
import { startDocsStandalone } from './docs-main'

if (process.env.NEUPROSE_USER_DATA) app.setPath('userData', process.env.NEUPROSE_USER_DATA)
startDocsStandalone()
void app.whenReady().then(() => installStandaloneAgentRuntime('docs'))
