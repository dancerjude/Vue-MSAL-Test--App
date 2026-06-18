import { EventType, PublicClientApplication } from '@azure/msal-browser'
import { appConfig } from './app-config'

const { authority, clientId, configName, popupRedirectUri, redirectUri, scopes, tenantId } = appConfig
const logoutCompletionStorageKey = 'sandbox.msal.logoutComplete'
const interactionStatusStorageKey = 'msal.interaction.status'

function clearStaleSignoutInteraction() {
  for (const storage of [window.localStorage, window.sessionStorage]) {
    const rawValue = storage.getItem(interactionStatusStorageKey)

    if (!rawValue) {
      continue
    }

    try {
      const interaction = JSON.parse(rawValue)

      if (interaction?.clientId === clientId && interaction?.type === 'signout') {
        storage.removeItem(interactionStatusStorageKey)
      }
    } catch {
      storage.removeItem(interactionStatusStorageKey)
    }
  }
}

const msalInstance = new PublicClientApplication({
  auth: {
    clientId,
    authority,
    redirectUri,
  },
  cache: {
    cacheLocation: 'localStorage',
  },
})

const loginRequest = {
  scopes,
}

export {
  authority,
  clientId,
  configName,
  loginRequest,
  logoutCompletionStorageKey,
  popupRedirectUri,
  redirectUri,
  tenantId,
}

export async function initializeAuth() {
  await msalInstance.initialize()

  const account = msalInstance.getActiveAccount() ?? msalInstance.getAllAccounts()[0] ?? null

  if (account) {
    msalInstance.setActiveAccount(account)
  }

  return account
}

export async function signIn(overrideInteractionInProgress = false) {
  const response = await msalInstance.loginPopup({
    ...loginRequest,
    redirectUri: popupRedirectUri,
    overrideInteractionInProgress,
  })
  msalInstance.setActiveAccount(response.account)
  return response.account
}

export async function signOut() {
  const account = msalInstance.getActiveAccount()
  const logoutHint = account?.idTokenClaims?.login_hint
  let popupMonitorId = null

  const popupClosedPromise = new Promise((resolve) => {
    popupMonitorId = msalInstance.addEventCallback(
      (event) => {
        const popupWindow = event?.payload?.popupWindow

        if (!popupWindow) {
          return
        }

        const intervalId = window.setInterval(() => {
          if (!popupWindow.closed) {
            return
          }

          window.clearInterval(intervalId)
          resolve('popupClosed')
        }, 200)
      },
      [EventType.POPUP_OPENED],
    )
  })

  const logoutPromise = msalInstance.logoutPopup({
    account,
    logoutHint,
    postLogoutRedirectUri: popupRedirectUri,
  })

  logoutPromise.catch(() => {})

  try {
    const result = await Promise.race([
      logoutPromise.then(() => 'logoutComplete'),
      popupClosedPromise,
    ])

    if (result === 'popupClosed') {
      clearStaleSignoutInteraction()
    }
  } finally {
    if (popupMonitorId) {
      msalInstance.removeEventCallback(popupMonitorId)
    }
  }
}

export function clearLogoutCompletionMarker() {
  localStorage.removeItem(logoutCompletionStorageKey)
}

export function consumeLogoutCompletionMarker() {
  const marker = localStorage.getItem(logoutCompletionStorageKey)
  localStorage.removeItem(logoutCompletionStorageKey)
  return marker === '1'
}

export async function getGraphAccessToken() {
  const account = msalInstance.getActiveAccount() ?? msalInstance.getAllAccounts()[0]

  if (!account) {
    throw new Error('No signed-in account is available.')
  }

  const response = await msalInstance.acquireTokenSilent({
    ...loginRequest,
    account,
    redirectUri: popupRedirectUri,
  })

  return response.accessToken
}