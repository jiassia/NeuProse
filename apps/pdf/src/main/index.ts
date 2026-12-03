import { app } from 'electron'
import { installStandaloneAgentRuntime } from '@neuprose/standalone-agent-runtime'
import { startPdfStandalone } from './pdf-main'

if (process.env.NEUPROSE_USER_DATA) app.setPath('userData', process.env.NEUPROSE_USER_DATA)
startPdfStandalone()
void app.whenReady().then(() => installStandaloneAgentRuntime('pdf'))
