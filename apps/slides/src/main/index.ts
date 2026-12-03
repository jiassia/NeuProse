import { app } from 'electron'
import { installStandaloneAgentRuntime } from '@neuprose/standalone-agent-runtime'
import { startSlidesStandalone } from './slides-main'

if (process.env.NEUPROSE_USER_DATA) app.setPath('userData', process.env.NEUPROSE_USER_DATA)
startSlidesStandalone()
void app.whenReady().then(() => installStandaloneAgentRuntime('slides'))
