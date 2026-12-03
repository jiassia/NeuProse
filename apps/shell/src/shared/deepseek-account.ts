export interface DeepSeekAccountState {
  status: 'signed-out' | 'credential-stored'
  attempt: {
    id: string
    phase: 'initializing' | 'waiting-browser' | 'exchanging' | 'committing' | 'succeeded' | 'cancelled' | 'expired' | 'failed'
    errorCode?: 'no-response' | 'network' | 'protocol' | 'expired' | 'storage'
  } | null
}
