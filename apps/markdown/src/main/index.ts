import { app } from 'electron'
import { installStandaloneAgentRuntime } from '@neuprose/standalone-agent-runtime'
import { startMarkdownStandalone } from './markdown-main'

if (process.env.NEUPROSE_USER_DATA) app.setPath('userData', process.env.NEUPROSE_USER_DATA)
startMarkdownStandalone()
void app.whenReady().then(() => installStandaloneAgentRuntime('markdown'))
