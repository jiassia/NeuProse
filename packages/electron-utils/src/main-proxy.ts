import { EnvHttpProxyAgent, type Dispatcher } from 'undici'

export function mergeNoProxy(userNoProxy: string | undefined): string {
  return [userNoProxy, 'localhost', '127.0.0.1', '[::1]'].filter((v) => !!v).join(',')
}

export async function createMainProcessProxyDispatcher(proxyUrl: string): Promise<Dispatcher> {
  return new EnvHttpProxyAgent({
    httpProxy: proxyUrl,
    httpsProxy: proxyUrl,
    noProxy: mergeNoProxy(process.env.no_proxy ?? process.env.NO_PROXY),
  })
}
