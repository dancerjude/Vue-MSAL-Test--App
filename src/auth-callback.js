import { logoutCompletionStorageKey } from './auth'
import { broadcastResponseToMainFrame } from '@azure/msal-browser/redirect-bridge'

const params = new URLSearchParams(window.location.search)
const isLogoutCallback = !params.has('code') && !params.has('error')

if (isLogoutCallback) {
	localStorage.setItem(logoutCompletionStorageKey, '1')
}

broadcastResponseToMainFrame()