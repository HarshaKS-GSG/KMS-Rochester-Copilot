/**
 * Copyright (c) Microsoft Corporation. All rights reserved.
 * Licensed under the MIT License.
 */

import { CopilotStudioClient } from '@microsoft/agents-copilotstudio-client'

export async function acquireToken (settings) {
  const msalInstance = new window.msal.PublicClientApplication({
    auth: {
      clientId: settings.appClientId,
      authority: `${settings.authority}/${settings.tenantId}`,
    },
  })

  await msalInstance.initialize()
  const loginRequest = {
    scopes: [CopilotStudioClient.scopeFromSettings(settings)],
    redirectUri: window.location.origin,
  }

  let account
  let accessToken
  try {
    const accounts = await msalInstance.getAllAccounts()
    if (accounts.length > 0) {
      const response = await msalInstance.acquireTokenSilent({
        ...loginRequest,
        account: accounts[0],
      })
      account = response.account || accounts[0]
      accessToken = response.accessToken
    }
  } catch (e) {
    if (!(e instanceof window.msal.InteractionRequiredAuthError)) {
      throw e
    }
  }

  if (!accessToken) {
    const response = await msalInstance.loginPopup(loginRequest)
    account = response.account
    accessToken = response.accessToken
  }

  if (!account) {
    throw new Error('Microsoft sign-in did not return an account.')
  }

  return {
    accessToken,
    userName: account?.name || account?.username || 'Signed in',
    email: account?.username || '',
    logout: () => msalInstance.logoutPopup({ account }),
  }
}
