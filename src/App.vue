<script setup>
import { computed, onMounted, ref } from 'vue'
import {
  authority,
  clearLogoutCompletionMarker,
  clientId,
  configName,
  consumeLogoutCompletionMarker,
  getGraphAccessToken,
  initializeAuth,
  popupRedirectUri,
  redirectUri,
  signIn,
  signOut,
} from './auth'

const account = ref(null)
const profile = ref(null)
const errorMessage = ref('')
const isSigningIn = ref(false)
const isSigningOut = ref(false)
const isPopupContext = window.opener != null && window.opener !== window
const status = ref('Checking for an existing Microsoft session...')
const isBusy = computed(() => isSigningIn.value || isSigningOut.value)

const profileRows = computed(() => {
  if (!profile.value) {
    return []
  }

  return [
    {
      label: 'Name',
      value: profile.value.displayName || 'Not returned by Graph',
    },
    {
      label: 'Given name',
      value: profile.value.givenName || 'Not returned by Graph',
    },
    {
      label: 'Surname',
      value: profile.value.surname || 'Not returned by Graph',
    },
    {
      label: 'Email',
      value:
        profile.value.mail ||
        profile.value.userPrincipalName ||
        'Not returned by Graph',
    },
  ]
})

function formatError(error) {
  if (!error) {
    return 'Unknown authentication error.'
  }

  const message = error.message || String(error)

  if (message.includes('AADSTS500113')) {
    return `AADSTS500113: add ${redirectUri} as a Single-page application redirect URI in the Azure App Registration.`
  }

  return message
}

async function loadProfile() {
  const accessToken = await getGraphAccessToken()
  const response = await fetch(
    'https://graph.microsoft.com/v1.0/me?$select=displayName,givenName,surname,mail,userPrincipalName',
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
  )

  if (!response.ok) {
    const details = await response.text()
    throw new Error(`Graph request failed: ${response.status} ${details}`)
  }

  profile.value = await response.json()
  status.value = 'Profile loaded from Microsoft Graph.'
}

async function bootstrap() {
  isSigningIn.value = true
  errorMessage.value = ''

  try {
    account.value = await initializeAuth()

    if (account.value) {
      status.value = 'Session found. Loading profile...'
      await loadProfile()
    } else if (isPopupContext) {
      status.value = 'Authentication is running in this popup. Return to the original window.'
    } else {
      status.value = 'Sign in to fetch the user profile from Microsoft Graph.'
    }
  } catch (error) {
    errorMessage.value = formatError(error)
    status.value = 'Microsoft sign-in is not ready.'
  } finally {
    isSigningIn.value = false
  }
}

async function handleSignIn() {
  isSigningIn.value = true
  errorMessage.value = ''
  status.value = 'Opening Microsoft sign-in...'

  try {
    try {
      account.value = await signIn(false)
    } catch (error) {
      const message = error?.message || String(error)

      if (!message.includes('interaction_in_progress')) {
        throw error
      }

      status.value = 'Recovering the previous popup interaction...'
      account.value = await signIn(true)
    }

    status.value = 'Sign-in succeeded. Loading profile...'
    await loadProfile()
  } catch (error) {
    errorMessage.value = formatError(error)
    status.value = 'Unable to complete sign-in.'
  } finally {
    isSigningIn.value = false
  }
}

async function handleSignOut() {
  const previousAccount = account.value
  const previousProfile = profile.value

  isSigningOut.value = true
  errorMessage.value = ''
  status.value = 'Waiting for Microsoft sign-out to complete...'
  clearLogoutCompletionMarker()

  try {
    await signOut()
    if (consumeLogoutCompletionMarker()) {
      account.value = null
      profile.value = null
      status.value = 'Signed out.'
    } else {
      account.value = previousAccount
      profile.value = previousProfile
      status.value = 'Sign-out popup was closed before completion.'
    }
  } catch (error) {
    account.value = previousAccount
    profile.value = previousProfile
    errorMessage.value = formatError(error)
    status.value = 'Sign-out was cancelled or did not finish.'
  } finally {
    isSigningOut.value = false
  }
}

onMounted(() => {
  bootstrap()
})
</script>

<template>
  <main class="shell">
    <section class="hero-card">
      <p class="eyebrow">Vue.js test app</p>
      <h1>Microsoft sign-in profile demo</h1>
      <p class="lede">
        This sample uses the configured App Registration to sign in a user and read
        name, surname, and email details from Microsoft Graph.
      </p>

      <div class="meta-grid">
        <article>
          <span>Config</span>
          <strong>{{ configName }}</strong>
        </article>
        <article>
          <span>Client ID</span>
          <strong>{{ clientId }}</strong>
        </article>
        <article>
          <span>Authority</span>
          <strong>{{ authority }}</strong>
        </article>
        <article>
          <span>Redirect URI</span>
          <strong>{{ redirectUri }}</strong>
        </article>
        <article>
          <span>Popup callback</span>
          <strong>{{ popupRedirectUri }}</strong>
        </article>
      </div>

      <div class="actions">
        <button
          class="primary"
          type="button"
          :disabled="isBusy || isPopupContext || !!account"
          @click="handleSignIn"
        >
          {{
            isPopupContext
              ? 'Sign-in popup window'
              : isSigningIn
                ? 'Working...'
                : account
                  ? 'Already signed in'
                  : 'Sign in with Microsoft'
          }}
        </button>
        <button
          class="secondary"
          type="button"
          :disabled="isBusy || !account"
          @click="handleSignOut"
        >
          {{ isSigningOut ? 'Signing out...' : 'Sign out' }}
        </button>
      </div>

      <p class="status">{{ status }}</p>
      <p v-if="errorMessage" class="error">{{ errorMessage }}</p>
    </section>

    <section class="panel">
      <div class="panel-heading">
        <div>
          <p class="section-label">Account</p>
          <h2>Signed-in identity</h2>
        </div>
        <span class="badge" :class="{ live: account }">{{ account ? 'Active' : 'Guest' }}</span>
      </div>

      <dl v-if="profileRows.length" class="profile-grid">
        <div v-for="row in profileRows" :key="row.label" class="profile-row">
          <dt>{{ row.label }}</dt>
          <dd>{{ row.value }}</dd>
        </div>
      </dl>

      <div v-else class="empty-state">
        <p>No profile loaded yet.</p>
        <small>Complete sign-in to query Microsoft Graph /me.</small>
      </div>
    </section>
  </main>
</template>
