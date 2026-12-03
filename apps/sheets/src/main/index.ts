import { app } from 'electron'
import { installStandaloneAgentRuntime } from '@neuprose/standalone-agent-runtime'
import { startSheetsStandalone } from './sheets-main'

if (process.env.NEUPROSE_USER_DATA) app.setPath('userData', process.env.NEUPROSE_USER_DATA)
startSheetsStandalone()
void app.whenReady().then(() => installStandaloneAgentRuntime('sheets'))
