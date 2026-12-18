import 'dotenv/config'
import express from 'express'
import { rateLimit } from 'express-rate-limit'
import Database from 'better-sqlite3'
import { google } from 'googleapis'
import { ImapFlow } from 'imapflow'
import { mkdirSync } from 'node:fs'
import { randomBytes } from 'node:crypto'
import { initializeDatabase } from './database.js'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import {
  constantTimeEqual,
  createSessionCookie,
  decryptToken,
  encryptToken,
  hashValue,
  readEncryptionKey,
  verifySessionCookie,
} from './security.js'

const port = Number(process.env.PORT ?? 3001)
const sessionSecret = process.env.APP_SESSION_SECRET
const dashboardPassword = process.env.DASHBOARD_PASSWORD
const apiKey = process.env.MAIL_API_KEY
const encryptionKey = readEncryptionKey(process.env.TOKEN_ENCRYPTION_KEY)
const cookieName = 'courrier_session'
const isProduction = process.env.NODE_ENV === 'production'
const secureCookie = process.env.COOKIE_SECURE === 'true' || (isProduction && process.env.COOKIE_SECURE !== 'false')
const host = process.env.HOST ?? 'localhost'
const appDirectory = resolve(dirname(fileURLToPath(import.meta.url)), '..')

if (!sessionSecret || sessionSecret.length < 32) {
  throw new Error('Set APP_SESSION_SECRET to a random secret of at least 32 characters.')
}
if (!dashboardPassword || dashboardPassword.length < 16) {
  throw new Error('Set DASHBOARD_PASSWORD to a password of at least 16 characters.')
}
if (!apiKey || apiKey.length < 32) {
  throw new Error('Set MAIL_API_KEY to a random secret of at least 32 characters.')
}

const databasePath = resolve(process.env.DATABASE_PATH ?? './data/courrier-central.sqlite')
mkdirSync(dirname(databasePath), { recursive: true })
const database = new Database(databasePath)
database.pragma('journal_mode = WAL')
initializeDatabase(database)

const app = express()
app.disable('x-powered-by')
app.use(express.json({ limit: '16kb' }))

function getCookie(req, name) {
  const entry = (req.headers.cookie ?? '').split(';').map((part) => part.trim()).find((part) => part.startsWith(`${name}=`))
  return entry ? decodeURIComponent(entry.slice(name.length + 1)) : ''
}

function currentSession(req) {
  const sessionId = verifySessionCookie(getCookie(req, cookieName), sessionSecret)
  if (!sessionId) return null
  const hash = hashValue(sessionId)
  const session = database.prepare('SELECT session_hash FROM sessions WHERE session_hash = ? AND expires_at > ?').get(hash, Date.now())
  return session ? { sessionId, hash } : null
}

function requireDashboard(req, res, next) {
  if (!currentSession(req)) return res.status(401).json({ error: 'Connecte-toi pour continuer.' })
  next()
}

function requireApiKey(req, res, next) {
  const authorization = req.get('authorization') ?? ''
  const supplied = authorization.startsWith('Bearer ') ? authorization.slice(7) : ''
  if (!constantTimeEqual(supplied, apiKey)) {
    return res.status(401).json({ error: 'Clé API invalide ou manquante.' })
  }
  next()
}

function oauthClient() {
  const { GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REDIRECT_URI } = process.env
  if (!GOOGLE_CLIENT_ID || !GOOGLE_CLIENT_SECRET || !GOOGLE_REDIRECT_URI) {
    throw new Error('Configure GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET et GOOGLE_REDIRECT_URI.')
  }
  return new google.auth.OAuth2(GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REDIRECT_URI)
}

function microsoftConfiguration() {
  const { MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, MICROSOFT_REDIRECT_URI } = process.env
  if (!MICROSOFT_CLIENT_ID || !MICROSOFT_CLIENT_SECRET || !MICROSOFT_REDIRECT_URI) {
    throw new Error('Configure MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET et MICROSOFT_REDIRECT_URI.')
  }
  return {
    clientId: MICROSOFT_CLIENT_ID,
    clientSecret: MICROSOFT_CLIENT_SECRET,
    redirectUri: MICROSOFT_REDIRECT_URI,
  }
}

function providerLabel(provider) {
  return provider === 'microsoft' ? 'Outlook' : 'Gmail'
}

function safeGmailError(error) {
  const status = error?.response?.status
  if (status === 401 || status === 403) return 'Autorisation expirée ou insuffisante. Reconnecte ce compte.'
  if (status === 429) return 'Limite temporaire de recherche Google atteinte. Réessaie dans un instant.'
  return 'Recherche impossible pour ce compte. Vérifie sa connexion et réessaie.'
}

function safeMicrosoftError(error) {
  if (error?.status === 401 || error?.status === 403) return 'Autorisation expirée ou insuffisante. Reconnecte ce compte Outlook.'
  if (error?.status === 429) return 'Limite temporaire Microsoft atteinte. Réessaie dans un instant.'
  return 'Recherche impossible pour ce compte Outlook. Vérifie sa connexion et réessaie.'
}

async function microsoftTokenRequest(parameters) {
  const { clientId, clientSecret } = microsoftConfiguration()
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    ...parameters,
  })
  const response = await fetch('https://login.microsoftonline.com/common/oauth2/v2.0/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body,
  })
  const result = await response.json()
  if (!response.ok) {
    const error = new Error('Microsoft OAuth token request failed.')
    error.status = response.status
    throw error
  }
  return result
}

function headerValue(headers, name) {
  return headers?.find((header) => header.name?.toLowerCase() === name.toLowerCase())?.value ?? ''
}

async function searchAccount(account, query, maxResults) {
  const token = decryptToken(account.refresh_token, encryptionKey)
  const auth = oauthClient()
  auth.setCredentials({ refresh_token: token })
  const gmail = google.gmail({ version: 'v1', auth })
  const listed = await gmail.users.messages.list({
    userId: 'me',
    q: query || 'newer_than:30d',
    maxResults,
  })

  const found = await Promise.all((listed.data.messages ?? []).map(async (item) => {
    const result = await gmail.users.messages.get({
      userId: 'me',
      id: item.id,
      format: 'metadata',
      metadataHeaders: ['From', 'To', 'Subject', 'Date'],
    })
    const message = result.data
    const headers = message.payload?.headers
    const timestamp = message.internalDate ? Number(message.internalDate) : Date.parse(headerValue(headers, 'Date'))
    return {
      id: message.id,
      threadId: message.threadId,
      account: account.email,
      provider: 'google',
      from: headerValue(headers, 'From'),
      to: headerValue(headers, 'To'),
      subject: headerValue(headers, 'Subject'),
      date: Number.isFinite(timestamp) ? new Date(timestamp).toISOString() : '',
      snippet: message.snippet ?? '',
    }
  }))
  return found
}

function outlookImapClient(email, accessToken) {
  return new ImapFlow({
    host: 'outlook.office365.com',
    port: 993,
    secure: true,
    auth: { user: email, accessToken },
    logger: false,
    connectionTimeout: 15_000,
    greetingTimeout: 15_000,
    socketTimeout: 20_000,
  })
}

function formatImapAddresses(addresses) {
  return (addresses ?? [])
    .map((address) => address.name ? `${address.name} <${address.address ?? ''}>` : address.address)
    .filter(Boolean)
    .join(', ')
}

function formatMessageDate(value) {
  if (!value) return ''
  const date = value instanceof Date ? value : new Date(value)
  return Number.isNaN(date.getTime()) ? '' : date.toISOString()
}

async function verifyOutlookMailbox(email, accessToken) {
  const client = outlookImapClient(email, accessToken)
  await client.connect()
  await client.logout()
}

async function searchOutlookAccount(account, query, maxResults) {
  microsoftConfiguration()
  const refreshToken = decryptToken(account.refresh_token, encryptionKey)
  const tokens = await microsoftTokenRequest({
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
    scope: 'offline_access https://outlook.office.com/IMAP.AccessAsUser.All',
  })
  if (typeof tokens.access_token !== 'string') {
    throw new Error('Microsoft OAuth response did not contain an access token.')
  }
  if (typeof tokens.refresh_token === 'string') {
    database.prepare('UPDATE accounts SET refresh_token = ? WHERE provider = ? AND email = ?')
      .run(encryptToken(tokens.refresh_token, encryptionKey), 'microsoft', account.email)
  }

  const client = outlookImapClient(account.email, tokens.access_token)
  const found = []
  await client.connect()
  try {
    const mailboxes = await client.list()
    const since = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000)
    const searchCriteria = query ? { text: query } : { since }
    for (const mailbox of mailboxes) {
      if (mailbox.flags.has('\\Noselect')) continue
      const lock = await client.getMailboxLock(mailbox.path)
      try {
        const uids = await client.search(searchCriteria, { uid: true })
        if (uids === false || uids === undefined) {
          throw new Error('Outlook IMAP search did not return results.')
        }
        if (uids.length === 0) continue
        for await (const message of client.fetch(uids.slice(-maxResults), {
          envelope: true,
          internalDate: true,
        }, { uid: true })) {
          found.push({
            id: `${mailbox.path}:${message.uid}`,
            threadId: `${mailbox.path}:${message.uid}`,
            account: account.email,
            provider: 'microsoft',
            from: formatImapAddresses(message.envelope?.from),
            to: formatImapAddresses(message.envelope?.to),
            subject: message.envelope?.subject ?? '',
            date: formatMessageDate(message.internalDate ?? message.envelope?.date),
            snippet: '',
          })
        }
      } finally {
        lock.release()
      }
    }
  } finally {
    if (client.usable) await client.logout()
  }
  found.sort((left, right) => right.date.localeCompare(left.date))
  return found.slice(0, maxResults)
}

async function searchMessages(req, res) {
  const query = typeof req.query.q === 'string' ? req.query.q.trim() : ''
  const accountFilter = typeof req.query.account === 'string' ? req.query.account.trim() : ''
  const maxResults = Number(req.query.maxResults ?? 10)
  if (query.length > 512) return res.status(400).json({ error: 'La recherche ne peut pas dépasser 512 caractères.' })
  if (!Number.isInteger(maxResults) || maxResults < 1 || maxResults > 20) {
    return res.status(400).json({ error: 'maxResults doit être un nombre entier entre 1 et 20 par compte.' })
  }
  if (accountFilter && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(accountFilter)) {
    return res.status(400).json({ error: 'Adresse de compte invalide.' })
  }

  const providerFilter = typeof req.query.provider === 'string' ? req.query.provider.trim().toLowerCase() : ''
  if (providerFilter && !['google', 'microsoft'].includes(providerFilter)) {
    return res.status(400).json({ error: 'Le fournisseur doit être google ou microsoft.' })
  }

  const allAccounts = database.prepare('SELECT provider, email, refresh_token FROM accounts ORDER BY email COLLATE NOCASE').all()
  const accounts = allAccounts.filter((account) =>
    (!accountFilter || account.email.toLowerCase() === accountFilter.toLowerCase())
    && (!providerFilter || account.provider === providerFilter))
  if (accountFilter && accounts.length === 0) {
    return res.status(404).json({ error: 'Aucun compte correspondant n’est connecté.' })
  }

  const outcomes = await Promise.all(accounts.map(async (account) => {
    try {
      const messages = account.provider === 'microsoft'
        ? await searchOutlookAccount(account, query, maxResults)
        : await searchAccount(account, query, maxResults)
      return { messages }
    } catch (error) {
      console.error(`${providerLabel(account.provider)} search failed`, { status: error?.response?.status ?? error?.status ?? 'unknown' })
      return {
        error: {
          email: account.email,
          provider: account.provider,
          error: account.provider === 'microsoft' ? safeMicrosoftError(error) : safeGmailError(error),
        },
      }
    }
  }))
  const messages = outcomes.flatMap((outcome) => outcome.messages ?? [])
  messages.sort((left, right) => right.date.localeCompare(left.date))
  return res.json({
    messages,
    accountErrors: outcomes.flatMap((outcome) => outcome.error ? [outcome.error] : []),
    query: query || 'newer_than:30d',
  })
}

app.get('/api/session', (req, res) => res.json({ authenticated: Boolean(currentSession(req)) }))

const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: 'draft-8',
  legacyHeaders: false,
  message: { error: 'Trop de tentatives. Réessaie dans 15 minutes.' },
})

app.post('/api/session/login', loginLimiter, (req, res) => {
  const suppliedPassword = typeof req.body?.password === 'string' ? req.body.password : ''
  if (!constantTimeEqual(suppliedPassword, dashboardPassword)) {
    return res.status(401).json({ error: 'Mot de passe incorrect.' })
  }
  const session = createSessionCookie(sessionSecret)
  database.prepare('DELETE FROM sessions WHERE expires_at <= ?').run(Date.now())
  database.prepare('INSERT INTO sessions (session_hash, expires_at) VALUES (?, ?)')
    .run(hashValue(session.sessionId), session.expiresAt)
  res.cookie(cookieName, session.cookie, {
    httpOnly: true,
    secure: secureCookie,
    sameSite: 'lax',
    path: '/',
    maxAge: session.expiresAt - Date.now(),
  })
  return res.json({ authenticated: true })
})

app.post('/api/session/logout', requireDashboard, (req, res) => {
  const session = currentSession(req)
  if (session) database.prepare('DELETE FROM sessions WHERE session_hash = ?').run(session.hash)
  res.clearCookie(cookieName, { httpOnly: true, secure: secureCookie, sameSite: 'lax', path: '/' })
  res.json({ authenticated: false })
})

app.get('/api/accounts', requireDashboard, (_req, res) => {
  const accounts = database.prepare('SELECT provider, email, connected_at AS connectedAt FROM accounts ORDER BY email COLLATE NOCASE').all()
  res.json({ accounts })
})

app.get('/auth/google/start', requireDashboard, (req, res) => {
  try {
    const session = currentSession(req)
    const targetEmail = typeof req.query.email === 'string' ? req.query.email.trim() : ''
    if (targetEmail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(targetEmail)) {
      return res.status(400).send('Adresse de compte Google invalide.')
    }
    const state = randomBytes(32).toString('base64url')
    database.prepare('DELETE FROM oauth_states WHERE expires_at <= ?').run(Date.now())
    database.prepare('INSERT INTO oauth_states (state_hash, session_hash, target_email, expires_at, provider) VALUES (?, ?, ?, ?, ?)')
      .run(hashValue(state), session.hash, targetEmail || null, Date.now() + 10 * 60 * 1000, 'google')
    const client = oauthClient()
    const authorizationUrl = client.generateAuthUrl({
      access_type: 'offline',
      prompt: 'consent select_account',
      scope: ['https://www.googleapis.com/auth/gmail.readonly'],
      state,
      ...(targetEmail ? { login_hint: targetEmail } : {}),
    })
    return res.redirect(authorizationUrl)
  } catch (error) {
    console.error('Google OAuth setup failed', error.message)
    return res.redirect('/?error=oauth')
  }
})

app.get('/auth/google/callback', async (req, res) => {
  const state = typeof req.query.state === 'string' ? req.query.state : ''
  const code = typeof req.query.code === 'string' ? req.query.code : ''
  const stateRow = state
    ? database.prepare('SELECT * FROM oauth_states WHERE state_hash = ? AND expires_at > ?').get(hashValue(state), Date.now())
    : null
  if (!stateRow || stateRow.provider !== 'google' || stateRow.session_hash !== currentSession(req)?.hash) {
    return res.redirect('/?error=oauth')
  }
  database.prepare('DELETE FROM oauth_states WHERE state_hash = ?').run(stateRow.state_hash)
  if (!code || req.query.error) return res.redirect('/?error=oauth')

  try {
    const client = oauthClient()
    const { tokens } = await client.getToken(code)
    client.setCredentials(tokens)
    const gmail = google.gmail({ version: 'v1', auth: client })
    const profile = await gmail.users.getProfile({ userId: 'me' })
    const email = profile.data.emailAddress?.trim().toLowerCase()
    if (!email || (stateRow.target_email && email !== stateRow.target_email.toLowerCase())) {
      return res.redirect('/?error=oauth')
    }
    const previous = database.prepare('SELECT refresh_token FROM accounts WHERE provider = ? AND email = ?').get('google', email)
    const refreshToken = tokens.refresh_token
      ? encryptToken(tokens.refresh_token, encryptionKey)
      : previous?.refresh_token
    if (!refreshToken) return res.redirect('/?error=oauth')
    database.prepare(`
      INSERT INTO accounts (provider, email, refresh_token, connected_at) VALUES (?, ?, ?, ?)
      ON CONFLICT(provider, email) DO UPDATE SET refresh_token = excluded.refresh_token, connected_at = excluded.connected_at
    `).run('google', email, refreshToken, new Date().toISOString())
    return res.redirect('/?connected=1')
  } catch (error) {
    console.error('Google OAuth callback failed', { status: error?.response?.status ?? 'unknown' })
    return res.redirect('/?error=oauth')
  }
})

app.get('/auth/microsoft/start', requireDashboard, (req, res) => {
  try {
    const session = currentSession(req)
    const targetEmail = typeof req.query.email === 'string' ? req.query.email.trim() : ''
    if (!targetEmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(targetEmail)) {
      return res.status(400).send('Adresse de compte Microsoft invalide.')
    }
    const { clientId, redirectUri } = microsoftConfiguration()
    const state = randomBytes(32).toString('base64url')
    database.prepare('DELETE FROM oauth_states WHERE expires_at <= ?').run(Date.now())
    database.prepare('INSERT INTO oauth_states (state_hash, session_hash, target_email, expires_at, provider) VALUES (?, ?, ?, ?, ?)')
      .run(hashValue(state), session.hash, targetEmail || null, Date.now() + 10 * 60 * 1000, 'microsoft')
    const authorize = new URL('https://login.microsoftonline.com/common/oauth2/v2.0/authorize')
    authorize.search = new URLSearchParams({
      client_id: clientId,
      response_type: 'code',
      redirect_uri: redirectUri,
      response_mode: 'query',
      scope: 'offline_access https://outlook.office.com/IMAP.AccessAsUser.All',
      state,
      prompt: 'select_account',
      ...(targetEmail ? { login_hint: targetEmail } : {}),
    }).toString()
    return res.redirect(authorize.toString())
  } catch (error) {
    console.error('Microsoft OAuth setup failed', error.message)
    return res.redirect('/?error=microsoft')
  }
})

app.get('/auth/microsoft/callback', async (req, res) => {
  const state = typeof req.query.state === 'string' ? req.query.state : ''
  const code = typeof req.query.code === 'string' ? req.query.code : ''
  const stateRow = state
    ? database.prepare('SELECT * FROM oauth_states WHERE state_hash = ? AND expires_at > ?').get(hashValue(state), Date.now())
    : null
  if (!stateRow || stateRow.provider !== 'microsoft' || stateRow.session_hash !== currentSession(req)?.hash) {
    return res.redirect('/?error=microsoft')
  }
  database.prepare('DELETE FROM oauth_states WHERE state_hash = ?').run(stateRow.state_hash)
  if (!code || req.query.error) return res.redirect('/?error=microsoft')

  try {
    const { redirectUri } = microsoftConfiguration()
    if (!stateRow.target_email) return res.redirect('/?error=microsoft')
    const tokens = await microsoftTokenRequest({
      grant_type: 'authorization_code',
      code,
      redirect_uri: redirectUri,
      scope: 'offline_access https://outlook.office.com/IMAP.AccessAsUser.All',
    })
    if (typeof tokens.access_token !== 'string' || typeof tokens.refresh_token !== 'string') {
      throw new Error('Microsoft OAuth response is missing required tokens.')
    }
    const email = stateRow.target_email.toLowerCase()
    await verifyOutlookMailbox(email, tokens.access_token)
    database.prepare(`
      INSERT INTO accounts (provider, email, refresh_token, connected_at) VALUES (?, ?, ?, ?)
      ON CONFLICT(provider, email) DO UPDATE SET refresh_token = excluded.refresh_token, connected_at = excluded.connected_at
    `).run('microsoft', email, encryptToken(tokens.refresh_token, encryptionKey), new Date().toISOString())
    return res.redirect('/?connected=microsoft')
  } catch (error) {
    console.error('Microsoft OAuth callback failed', { status: error?.status ?? 'unknown' })
    return res.redirect('/?error=microsoft')
  }
})

app.delete('/api/accounts/:provider/:email', requireDashboard, (req, res) => {
  const provider = req.params.provider
  const email = req.params.email.trim()
  if (!['google', 'microsoft'].includes(provider)) return res.status(400).json({ error: 'Fournisseur de messagerie invalide.' })
  const result = database.prepare('DELETE FROM accounts WHERE provider = ? AND email = ?').run(provider, email)
  if (!result.changes) return res.status(404).json({ error: `Ce compte ${providerLabel(provider)} n’est pas connecté.` })
  res.json({ removed: true })
})

app.delete('/api/accounts/:email', requireDashboard, (req, res) => {
  const email = req.params.email.trim()
  const result = database.prepare('DELETE FROM accounts WHERE provider = ? AND email = ?').run('google', email)
  if (!result.changes) return res.status(404).json({ error: 'Ce compte Gmail n’est pas connecté.' })
  res.json({ removed: true })
})

app.get('/api/messages', requireDashboard, (req, res) => searchMessages(req, res))
app.get('/api/v1/messages', requireApiKey, (req, res) => searchMessages(req, res))

app.use(express.static(resolve(appDirectory, 'dist'), { index: false, maxAge: isProduction ? '1h' : 0 }))
app.get('/', (_req, res) => res.sendFile(resolve(appDirectory, 'dist', 'index.html')))

app.listen(port, host, () => {
  console.log(`Courrier Central listening on http://${host}:${port}`)
})
