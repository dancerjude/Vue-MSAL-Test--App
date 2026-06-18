const defaultAppConfig = {
  scopes: ['openid', 'profile', 'email', 'User.Read'],
}

const configSelectionStorageKey = 'sandbox.appConfigName'

function getSelectedConfigName() {
  const url = new URL(window.location.href)
  const configName = url.searchParams.get('config')?.trim()

  if (configName) {
    localStorage.setItem(configSelectionStorageKey, configName)
    return configName
  }

  return localStorage.getItem(configSelectionStorageKey)?.trim() || ''
}

async function loadAppConfig() {
  const selectedConfigName = getSelectedConfigName()
  const configFileName = selectedConfigName
    ? `/app-config.${selectedConfigName}.json`
    : '/app-config.json'

  const response = await fetch(configFileName, { cache: 'no-store' })

  if (!response.ok) {
    throw new Error(`Unable to load ${configFileName}: ${response.status}`)
  }

  const rawConfig = await response.json()
  const tenantId = rawConfig.tenantId
  const clientId = rawConfig.clientId
  const redirectUri = rawConfig.redirectUri
  const popupRedirectUri = rawConfig.popupRedirectUri

  if (!clientId) {
    throw new Error(`Missing clientId in ${configFileName}`)
  }

  if (!tenantId && !rawConfig.authority) {
    throw new Error(`Missing tenantId or authority in ${configFileName}`)
  }

  if (!redirectUri) {
    throw new Error(`Missing redirectUri in ${configFileName}`)
  }

  if (!popupRedirectUri) {
    throw new Error(`Missing popupRedirectUri in ${configFileName}`)
  }

  return {
    configName: selectedConfigName || 'default',
    clientId,
    tenantId,
    authority:
      rawConfig.authority || `https://login.microsoftonline.com/${tenantId}`,
    redirectUri,
    popupRedirectUri,
    scopes: rawConfig.scopes || defaultAppConfig.scopes,
  }
}

const appConfig = await loadAppConfig()

export { appConfig }