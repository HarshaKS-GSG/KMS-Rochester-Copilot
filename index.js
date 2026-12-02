/**
 * Copyright (c) Microsoft Corporation. All rights reserved.
 * Licensed under the MIT License.
 */

import {
  CopilotStudioClient,
  CopilotStudioWebChat,
} from '@microsoft/agents-copilotstudio-client'

import { acquireToken } from './acquireToken.js'
import { SampleConnectionSettings } from './settings.js'

const assistantStatus = document.getElementById('assistant-status')
const chatStatus = document.getElementById('chat-status')
const chatError = document.getElementById('chat-error')
const newChatButton = document.getElementById('new-chat')
const maximizeChatButton = document.getElementById('maximize-chat')
const loggedInUser = document.getElementById('logged-in-user')
const accountButton = document.getElementById('account-button')
const accountDropdown = document.getElementById('account-dropdown')
const accountEmail = document.getElementById('account-email')
const logoutButton = document.getElementById('logout-button')
const loginScreen = document.getElementById('login-screen')
const loginButton = document.getElementById('microsoft-login')
const loginStatus = document.getElementById('login-status')
const appShell = document.getElementById('app-shell')
const chatCard = document.querySelector('.chat-card')

const styleOptions = {
  accent: '#526fe6',
  backgroundColor: '#ffffff',
  primaryFont: "'DM Sans', 'Segoe UI', sans-serif",
  bubbleBackground: '#f2f4fa',
  bubbleTextColor: '#26334d',
  bubbleFontSize: '13px',
  bubbleBorderColor: '#edf0f6',
  bubbleBorderStyle: 'solid',
  bubbleBorderWidth: 1,
  bubbleBorderRadius: 16,
  bubbleFromUserBackground: '#526fe6',
  bubbleFromUserTextColor: '#ffffff',
  bubbleFromUserBorderRadius: 16,
  sendBoxBackground: '#ffffff',
  sendBoxBorderTop: '1px solid #eef0f5',
  sendBoxTextColor: '#26334d',
  sendBoxPlaceholderColor: '#929caf',
  sendBoxButtonColor: '#526fe6',
  sendBoxHeight: 54,
  suggestedActionBackground: '#ffffff',
  suggestedActionBorderColor: '#dce3f5',
  suggestedActionTextColor: '#526fe6',
}

let settings
let authSession = null
let client = null
let directLine = null
let chatGeneration = 0
let failedGeneration = null
let chatFailureSubscription = null
let retryTimer = null
let webChatMount = null
let responseTimer = null
let responsePhaseTimer = null
let waitingForResponse = false
const webChatElement = document.getElementById('webchat')
const maxChatRetries = 2

function clearResponseTimers () {
  waitingForResponse = false
  if (responseTimer !== null) {
    window.clearTimeout(responseTimer)
    responseTimer = null
  }
  if (responsePhaseTimer !== null) {
    window.clearTimeout(responsePhaseTimer)
    responsePhaseTimer = null
  }
}

function startResponseWatchdog () {
  clearResponseTimers()
  waitingForResponse = true
  setChatStatus('Assistant is thinking…')

  responsePhaseTimer = window.setTimeout(() => {
    if (waitingForResponse) {
      setChatStatus('Still working…')
    }
  }, 15000)

  responseTimer = window.setTimeout(() => {
    if (waitingForResponse) {
      setChatStatus('Response is taking longer than usual')
    }
  }, 45000)
}

function showAgentProgress (message) {
  if (!waitingForResponse) {
    return
  }
  if (responseTimer !== null) {
    window.clearTimeout(responseTimer)
    responseTimer = null
  }
  if (responsePhaseTimer !== null) {
    window.clearTimeout(responsePhaseTimer)
    responsePhaseTimer = null
  }
  setChatStatus(message)
}

function setChatStatus (message) {
  if (assistantStatus) {
    assistantStatus.textContent = message
  }
  if (chatStatus) {
    chatStatus.textContent = message
  }
}

function getActivityStreamType (activity) {
  const streamInfo = Array.isArray(activity.entities)
    ? activity.entities.find(entity => entity.type === 'streaminfo')
    : null
  return streamInfo?.streamType || activity.channelData?.streamType
}

function showChatError () {
  setChatStatus('Chat unavailable')
  newChatButton.disabled = !authSession
  if (chatError) {
    chatError.hidden = false
  }
}

function endChatConnection () {
  clearResponseTimers()
  if (!directLine) {
    return
  }

  const connection = directLine
  directLine = null
  try {
    connection.end()
  } catch (err) {
    console.error('Failed to close the previous chat connection:', err)
  }
}

function clearChatMount () {
  webChatElement.replaceChildren()
  webChatMount = null
}

function closeAccountDropdown () {
  accountDropdown.hidden = true
  accountButton.setAttribute('aria-expanded', 'false')
}

function showLoginScreen () {
  appShell.hidden = true
  loginScreen.hidden = false
  loginButton.focus()
}

function showApp () {
  loginScreen.hidden = true
  appShell.hidden = false
}

function showAccount (session) {
  loggedInUser.textContent = session.userName
  loggedInUser.title = session.userName
  accountEmail.textContent = session.email || 'Email address unavailable'
  accountButton.disabled = false
}

async function startAuthenticatedChat () {
  const session = await acquireToken(settings)
  authSession = session
  showAccount(session)
  showApp()
  startChatConnection()
}

async function handleMicrosoftLogin () {
  if (!settings?.appClientId || !settings?.tenantId) {
    loginStatus.textContent = 'Microsoft sign-in is not configured. Please contact your IT administrator.'
    loginStatus.classList.add('is-error')
    return
  }

  loginButton.disabled = true
  loginStatus.classList.remove('is-error')
  loginStatus.textContent = 'Connecting to Microsoft…'
  try {
    await startAuthenticatedChat()
  } catch (err) {
    console.error('Failed to sign in:', err)
    authSession = null
    loginStatus.textContent = 'Sign-in did not complete. Please try again.'
    loginStatus.classList.add('is-error')
  } finally {
    loginButton.disabled = false
  }
}

function handleChatConnectionFailure (generation, retryCount) {
  if (generation !== chatGeneration || failedGeneration === generation || !authSession) {
    return
  }

  failedGeneration = generation
  console.error('Copilot chat connection failed.')
  if (chatFailureSubscription) {
    chatFailureSubscription.unsubscribe()
    chatFailureSubscription = null
  }
  endChatConnection()
  clearChatMount()

  if (retryCount >= maxChatRetries) {
    showChatError()
    return
  }

  setChatStatus('Connection failed. Restarting chat…')
  newChatButton.disabled = true
  retryTimer = window.setTimeout(() => {
    retryTimer = null
    if (generation === chatGeneration && authSession) {
      startChatConnection(retryCount + 1)
    }
  }, 1000 * (retryCount + 1))
}

function startChatConnection (retryCount = 0) {
  if (retryTimer !== null) {
    window.clearTimeout(retryTimer)
    retryTimer = null
  }
  if (chatFailureSubscription) {
    chatFailureSubscription.unsubscribe()
    chatFailureSubscription = null
  }
  endChatConnection()

  const generation = ++chatGeneration
  failedGeneration = null
  try {
    client = new CopilotStudioClient(settings, authSession.accessToken)
    directLine = CopilotStudioWebChat.createConnection(client, {
      showTyping: false,
    })

    const handleConnectionFailure = () => {
      handleChatConnectionFailure(generation, retryCount)
    }

    chatFailureSubscription = directLine.connectionStatus$.subscribe((status) => {
      if (status === 4) {
        handleConnectionFailure()
      }
    })

    const store = window.WebChat.createStore({}, () => next => action => {
      const result = next(action)
      if (generation === chatGeneration && action.type === 'DIRECT_LINE/POST_ACTIVITY') {
        const activity = action.payload?.activity
        if (activity?.type === 'message' && activity.from?.role !== 'bot' && typeof activity.text === 'string') {
          startResponseWatchdog()
        }
      } else if (generation === chatGeneration && action.type === 'DIRECT_LINE/INCOMING_ACTIVITY') {
        const activity = action.payload?.activity
        if (activity?.from?.role === 'bot' && activity.type === 'typing') {
          const streamType = getActivityStreamType(activity)
          if (streamType === 'informative' && typeof activity.text === 'string' && activity.text.trim()) {
            showAgentProgress(activity.text.trim())
          }
        } else if (activity?.from?.role === 'bot' && activity.type === 'message') {
          const streamType = getActivityStreamType(activity)
          if (!streamType || streamType === 'final') {
            clearResponseTimers()
            setChatStatus('Ready to help')
          }
        }
      }

      if (generation === chatGeneration && action.type === 'DIRECT_LINE/CONNECT_REJECTED') {
        handleConnectionFailure()
      } else if (generation === chatGeneration && action.type === 'DIRECT_LINE/CONNECT_FULFILLED') {
        newChatButton.disabled = false
        if (chatError) {
          chatError.hidden = true
        }
        setChatStatus(retryCount > 0 ? 'Chat restarted' : 'Ready to help')
        document.querySelector('#webchat > *')?.focus()
      }
      return result
    })

    const mount = document.createElement('div')
    mount.className = 'webchat-mount'
    clearChatMount()
    webChatElement.appendChild(mount)
    webChatMount = mount
    newChatButton.disabled = true
    if (chatError) {
      chatError.hidden = true
    }
    setChatStatus(retryCount > 0 ? 'Restarting chat…' : 'Connecting…')

    window.WebChat.renderWebChat(
      {
        directLine,
        styleOptions,
        store,
      },
      webChatMount
    )
  } catch (err) {
    console.error('Failed to render Copilot chat:', err)
    handleChatConnectionFailure(generation, retryCount)
  }
}

newChatButton.addEventListener('click', () => {
  if (!authSession) {
    return
  }

  try {
    startChatConnection()
  } catch (err) {
    console.error('Failed to start a new chat:', err)
    showChatError()
  }
})

maximizeChatButton.addEventListener('click', () => {
  const isMaximized = chatCard.classList.toggle('is-maximized')
  document.body.classList.toggle('chat-maximized', isMaximized)
  maximizeChatButton.setAttribute('aria-pressed', String(isMaximized))
  maximizeChatButton.setAttribute('aria-label', isMaximized ? 'Restore chat size' : 'Maximize chat')
  maximizeChatButton.title = isMaximized ? 'Restore chat size' : 'Maximize chat'
})

document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && chatCard.classList.contains('is-maximized')) {
    chatCard.classList.remove('is-maximized')
    document.body.classList.remove('chat-maximized')
    maximizeChatButton.setAttribute('aria-pressed', 'false')
    maximizeChatButton.setAttribute('aria-label', 'Maximize chat')
    maximizeChatButton.title = 'Maximize chat'
    maximizeChatButton.focus()
  }
})

loginButton.addEventListener('click', handleMicrosoftLogin)

accountButton.addEventListener('click', async () => {
  if (authSession) {
    accountDropdown.hidden = !accountDropdown.hidden
    accountButton.setAttribute('aria-expanded', String(!accountDropdown.hidden))
    return
  }

  showLoginScreen()
})

logoutButton.addEventListener('click', async () => {
  if (!authSession) {
    return
  }

  logoutButton.disabled = true
  try {
    await authSession.logout()
    if (retryTimer !== null) {
      window.clearTimeout(retryTimer)
      retryTimer = null
    }
    chatGeneration++
    if (chatFailureSubscription) {
      chatFailureSubscription.unsubscribe()
      chatFailureSubscription = null
    }
    endChatConnection()
    authSession = null
    client = null
    clearChatMount()
    chatCard.classList.remove('is-maximized')
    document.body.classList.remove('chat-maximized')
    maximizeChatButton.setAttribute('aria-pressed', 'false')
    maximizeChatButton.setAttribute('aria-label', 'Maximize chat')
    maximizeChatButton.title = 'Maximize chat'
    newChatButton.disabled = true
    accountButton.disabled = true
    accountEmail.textContent = ''
    loggedInUser.textContent = 'Sign in'
    loggedInUser.title = ''
    closeAccountDropdown()
    setChatStatus('Signed out')
    if (chatError) {
      chatError.hidden = true
    }
    loginStatus.classList.remove('is-error')
    loginStatus.textContent = 'You’ve been signed out. Sign in to start a new conversation.'
    showLoginScreen()
  } catch (err) {
    console.error('Failed to log out:', err)
    setChatStatus('Logout failed')
  } finally {
    logoutButton.disabled = false
  }
})

document.addEventListener('click', (event) => {
  if (!event.target.closest('.account-menu')) {
    closeAccountDropdown()
  }
})

accountDropdown.addEventListener('keydown', (event) => {
  if (event.key === 'Escape') {
    closeAccountDropdown()
    accountButton.focus()
  }
})

try {
  settings = new SampleConnectionSettings()

  if (!settings.appClientId) {
    throw new Error('appClientId is required in settings.js')
  }
  if (!settings.tenantId) {
    throw new Error('tenantId is required in settings.js')
  }
  if (!settings.authority) {
    settings.authority = 'https://login.microsoftonline.com'
  }
  loginButton.disabled = false
  accountButton.disabled = true
} catch (err) {
  console.error('Failed to initialize:', err)
  setChatStatus('Chat unavailable')
  if (loginStatus) {
    loginStatus.textContent = 'Microsoft sign-in could not be initialized. Please contact your IT administrator.'
    loginStatus.classList.add('is-error')
  }
  loginButton.disabled = !settings?.appClientId || !settings?.tenantId
}
