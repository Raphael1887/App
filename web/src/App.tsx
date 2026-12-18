import { useEffect, useState, type FormEvent } from 'react'
import './App.css'

interface Account {
  provider: 'google' | 'microsoft'
  email: string
  connectedAt: string
}

interface MailMessage {
  id: string
  threadId: string
  account: string
  provider: 'google' | 'microsoft'
  from: string
  to: string
  subject: string
  date: string
  snippet: string
}

interface SearchResult {
  messages: MailMessage[]
  accountErrors: { email: string; provider: 'google' | 'microsoft'; error: string }[]
}

type Section = 'inbox' | 'accounts' | 'api'

async function request<T>(url: string, init?: RequestInit): Promise<T> {
  const response = await fetch(url, {
    ...init,
    headers: { 'Content-Type': 'application/json', ...init?.headers },
  })
  const body = await response.json() as T & { error?: string }
  if (!response.ok) throw new Error(body.error || 'Une erreur est survenue.')
  return body
}

function App() {
  const [authenticated, setAuthenticated] = useState<boolean | null>(null)
  const [password, setPassword] = useState('')
  const [loginError, setLoginError] = useState('')
  const [serverError, setServerError] = useState('')
  const [section, setSection] = useState<Section>('inbox')
  const [accounts, setAccounts] = useState<Account[]>([])
  const [messages, setMessages] = useState<MailMessage[]>([])
  const [accountErrors, setAccountErrors] = useState<SearchResult['accountErrors']>([])
  const [query, setQuery] = useState('')
  const [microsoftEmail, setMicrosoftEmail] = useState('')
  const [activeQuery, setActiveQuery] = useState('')
  const [loading, setLoading] = useState(false)
  const [notice, setNotice] = useState(() => {
    const connected = new URLSearchParams(window.location.search).get('connected')
    return connected === 'microsoft' ? 'Compte Outlook connecté.' : connected === '1' ? 'Compte Gmail connecté.' : ''
  })
  const [error, setError] = useState(() => {
    const params = new URLSearchParams(window.location.search)
    if (params.get('error') === 'microsoft') return 'La connexion Microsoft a échoué. Vérifie la configuration OAuth et réessaie.'
    return params.has('error') ? 'La connexion Google a échoué. Vérifie la configuration OAuth et réessaie.' : ''
  })

  useEffect(() => {
    request<{ authenticated: boolean }>('/api/session')
      .then(({ authenticated: isAuthenticated }) => setAuthenticated(isAuthenticated))
      .catch(() => {
        setAuthenticated(false)
        setServerError('Impossible de joindre le serveur. Vérifie sa configuration et réessaie.')
      })
  }, [])

  useEffect(() => {
    if (!authenticated) return
    request<{ accounts: Account[] }>('/api/accounts')
      .then(({ accounts: connectedAccounts }) => setAccounts(connectedAccounts))
      .catch((cause: Error) => setError(cause.message))

    const params = new URLSearchParams(window.location.search)
    if (params.has('connected') || params.has('error')) {
      window.history.replaceState({}, '', window.location.pathname)
    }
  }, [authenticated])

  async function signIn(event: FormEvent<HTMLFormElement>) {
    event.preventDefault()
    setLoginError('')
    try {
      await request('/api/session/login', {
        method: 'POST',
        body: JSON.stringify({ password }),
      })
      setPassword('')
      setServerError('')
      setAuthenticated(true)
    } catch (cause) {
      setLoginError(cause instanceof Error ? cause.message : 'Connexion impossible.')
    }
  }

  async function signOut() {
    try {
      await request('/api/session/logout', { method: 'POST' })
      setAuthenticated(false)
      setAccounts([])
      setMessages([])
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Déconnexion impossible.')
    }
  }

  async function searchMail(event: FormEvent<HTMLFormElement>) {
    event.preventDefault()
    setLoading(true)
    setError('')
    setActiveQuery(query.trim())
    try {
      const params = new URLSearchParams()
      if (query.trim()) params.set('q', query.trim())
      const result = await request<SearchResult>(`/api/messages?${params}`)
      setMessages(result.messages)
      setAccountErrors(result.accountErrors)
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Recherche impossible.')
    } finally {
      setLoading(false)
    }
  }

  function connectMicrosoft(event: FormEvent<HTMLFormElement>) {
    event.preventDefault()
    setError('')
    const email = microsoftEmail.trim()
    window.location.assign(`/auth/microsoft/start?email=${encodeURIComponent(email)}`)
  }

  async function removeAccount(account: Account) {
    const { email, provider } = account
    if (!window.confirm(`Déconnecter ${email} ?`)) return
    setError('')
    try {
      await request(`/api/accounts/${provider}/${encodeURIComponent(email)}`, { method: 'DELETE' })
      setAccounts((current) => current.filter((item) => item.email !== email || item.provider !== provider))
      setMessages((current) => current.filter((message) => message.account !== email || message.provider !== provider))
      setNotice(`${email} a été déconnecté.`)
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Déconnexion du compte impossible.')
    }
  }

  if (authenticated === null) {
    return <main className="loading-screen"><span className="brand-symbol">M</span><p>Préparation de votre espace…</p></main>
  }

  if (!authenticated) {
    return (
      <main className="login-screen">
        <section className="login-card">
          <div className="brand-lockup"><span className="brand-symbol">M</span><span>Courrier<span className="brand-light">Central</span></span></div>
          <p className="eyebrow">VOTRE ESPACE PRIVÉ</p>
          <h1>Toutes vos boîtes.<br />Au même endroit.</h1>
          <p className="login-copy">Connectez-vous pour gérer vos comptes et rechercher vos messages en toute sécurité.</p>
          <form onSubmit={signIn} className="login-form">
            <label htmlFor="password">Mot de passe de l’espace</label>
            <input id="password" type="password" autoComplete="current-password" required value={password} onChange={(event) => setPassword(event.target.value)} />
            {serverError && <p className="form-error" role="alert">{serverError}</p>}
            {error && <p className="form-error" role="alert">{error}</p>}
            {loginError && <p className="form-error" role="alert">{loginError}</p>}
            <button className="button button-primary" type="submit">Ouvrir mon espace <span aria-hidden="true">→</span></button>
          </form>
          <p className="privacy-note"><span aria-hidden="true">◇</span> Accès privé · Gmail lecture seule · IMAP Outlook étendu</p>
        </section>
        <div className="login-decoration" aria-hidden="true"><div className="decoration-orbit orbit-one" /><div className="decoration-orbit orbit-two" /><span className="decoration-letter">M</span></div>
      </main>
    )
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <a className="brand-lockup" href="/" aria-label="Courrier Central, accueil"><span className="brand-symbol">M</span><span>Courrier<span className="brand-light">Central</span></span></a>
        <p className="nav-caption">ESPACE PERSONNEL</p>
        <nav className="side-nav" aria-label="Navigation principale">
          <button className={section === 'inbox' ? 'nav-link active' : 'nav-link'} onClick={() => setSection('inbox')}><span className="nav-icon">⌕</span> Recherche <span className="nav-shortcut">01</span></button>
          <button className={section === 'accounts' ? 'nav-link active' : 'nav-link'} onClick={() => setSection('accounts')}><span className="nav-icon">▣</span> Comptes mail <span className="nav-count">{accounts.length}</span></button>
          <button className={section === 'api' ? 'nav-link active' : 'nav-link'} onClick={() => setSection('api')}><span className="nav-icon">{'<>'}</span> API & intégration</button>
        </nav>
        <div className="sidebar-bottom">
          <div className="security-card"><span className="security-icon">✓</span><div><strong>Connexion sécurisée</strong><small>Gmail lecture seule · Outlook IMAP étendu</small></div></div>
          <button className="profile-button" onClick={signOut}><span className="profile-avatar">R</span><span className="profile-details"><strong>Espace personnel</strong><small>Se déconnecter</small></span><span className="logout-icon">↗</span></button>
        </div>
      </aside>

      <main className="main-area">
        <header className="topbar">
          <div className="breadcrumbs"><span>Mon espace</span><span className="crumb-slash">/</span><strong>{sectionTitle(section)}</strong></div>
          <div className="topbar-right"><span className="secure-label"><span /> Espace privé</span><span className="topbar-avatar">R</span></div>
        </header>

        <div className="content">
          {error && <div className="alert alert-error" role="alert"><span>{error}</span><button onClick={() => setError('')} aria-label="Fermer">×</button></div>}
          {notice && <div className="alert alert-success" role="status"><span>{notice}</span><button onClick={() => setNotice('')} aria-label="Fermer">×</button></div>}

          {section === 'inbox' && (
            <>
              <section className="page-heading heading-with-action">
                <div><p className="eyebrow">VUE UNIFIÉE</p><h1>Bonjour <span className="greeting-spark">✳</span></h1><p className="page-subtitle">Retrouvez vos messages de tous vos comptes Gmail et Outlook en un seul endroit.</p></div>
                <button className="button button-primary" onClick={() => setSection('accounts')}><span aria-hidden="true">＋</span> Connecter un compte</button>
              </section>

              <section className="overview-strip" aria-label="Résumé">
                <div className="overview-metric"><span className="metric-icon purple-icon">▣</span><span><small>Comptes connectés</small><strong>{accounts.length}<em> / 10+</em></strong></span></div>
                <span className="metric-divider" />
                <div className="overview-metric"><span className="metric-icon green-icon">⌕</span><span><small>Messages trouvés</small><strong>{messages.length}</strong></span></div>
                <div className="connected-avatars" aria-label={`${accounts.length} compte(s) de messagerie connecté(s)`}>{accounts.slice(0, 4).map((account, index) => <span className={`mini-avatar avatar-${index % 4}`} key={`${account.provider}-${account.email}`} title={`${providerName(account.provider)} · ${account.email}`}>{account.email.slice(0, 1).toUpperCase()}</span>)}{accounts.length > 4 && <span className="avatar-more">+{accounts.length - 4}</span>}</div>
              </section>

              <section className="search-panel">
                <div className="search-heading"><div><p className="eyebrow">RECHERCHE MULTI-COMPTES</p><h2>Que cherchez-vous ?</h2></div><span className="search-mark">⌕</span></div>
                <form className="search-form" onSubmit={searchMail}>
                  <label className="search-input-wrap"><span aria-hidden="true">⌕</span><input aria-label="Rechercher dans les messages" value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Expéditeur, sujet ou mot-clé…" /><kbd>↵</kbd></label>
                  <button className="button button-primary search-button" type="submit" disabled={loading || accounts.length === 0}>{loading ? 'Recherche…' : 'Rechercher'} <span aria-hidden="true">→</span></button>
                </form>
                <p className="search-hint">Recherche par mots-clés dans Gmail et Outlook. Les opérateurs avancés varient selon le fournisseur.</p>
              </section>

              <section className="results-section">
                <div className="section-title-row"><div><h2>{activeQuery ? 'Résultats de recherche' : 'Messages'}</h2><p>{activeQuery ? <>Recherche : <code>{activeQuery}</code></> : 'Vos messages apparaîtront ici après une recherche.'}</p></div>{messages.length > 0 && <span className="result-count">{messages.length} résultat{messages.length === 1 ? '' : 's'}</span>}</div>
                {accountErrors.map((item) => <div className="account-warning" key={`${item.provider}-${item.email}`}><span>!</span><p><strong>{item.email} ({providerName(item.provider)})</strong> — {item.error}</p></div>)}
                <div className="message-list">
                  {messages.map((message, index) => <article className="message-row" key={`${message.provider}-${message.account}-${message.id}`}>
                    <span className={`sender-avatar avatar-${index % 4}`}>{message.from.slice(0, 1).toUpperCase()}</span>
                    <div className="message-main"><div className="message-primary"><strong>{message.from || 'Expéditeur inconnu'}</strong><time dateTime={message.date}>{formatDate(message.date)}</time></div><div className="message-secondary"><strong>{message.subject || '(sans objet)'}</strong><span className="account-tag">{providerName(message.provider)} · {message.account}</span></div><p>{message.snippet || 'Aucun aperçu disponible.'}</p></div>
                  </article>)}
                  {messages.length === 0 && <div className="empty-results"><span className="empty-icon">{accounts.length === 0 ? '▣' : '⌕'}</span><strong>{accounts.length === 0 ? 'Commencez par connecter une messagerie' : activeQuery ? 'Aucun message trouvé' : 'Lancez votre première recherche'}</strong><p>{accounts.length === 0 ? 'Vous pourrez ensuite rechercher dans vos messages depuis cette page.' : activeQuery ? 'Essayez d’autres mots-clés ou vérifiez votre recherche.' : 'La recherche s’effectuera sur tous vos comptes connectés.'}</p><button className="text-button" onClick={() => setSection('accounts')}>{accounts.length === 0 ? 'Connecter une messagerie' : 'Gérer mes comptes'} <span>→</span></button></div>}
                </div>
              </section>
            </>
          )}

          {section === 'accounts' && (
            <>
              <section className="page-heading heading-with-action">
                <div><p className="eyebrow">VOS BOÎTES AUX LETTRES</p><h1>Comptes de messagerie</h1><p className="page-subtitle">Connectez vos comptes Gmail et Hotmail/Outlook. Les recherches n’altèrent pas les messages.</p></div>
                <div className="provider-actions"><a className="button button-primary" href="/auth/google/start">＋ Gmail</a><form className="microsoft-connect-form" onSubmit={connectMicrosoft}><label className="sr-only" htmlFor="microsoft-email">Adresse Hotmail ou Outlook</label><input id="microsoft-email" type="email" autoComplete="email" required value={microsoftEmail} onChange={(event) => setMicrosoftEmail(event.target.value)} placeholder="Adresse Hotmail / Outlook" /><button className="button button-secondary" type="submit">＋ Connecter</button></form></div>
              </section>
              <section className="account-intro-card"><span className="account-intro-icon">✉</span><div><strong>L’application ne modifie pas vos messages</strong><p>Gmail est autorisé en lecture seule. Microsoft IMAP accorde aussi des droits de création, modification et suppression (pas d’envoi). Le code actuel ne fait que rechercher et lire vos messages.</p></div><span className="permission-pill">Permission IMAP étendue</span></section>
              <section className="accounts-panel">
                <div className="section-title-row"><div><h2>Comptes connectés</h2><p>{accounts.length} compte{accounts.length === 1 ? '' : 's'} relié{accounts.length === 1 ? '' : 's'} à votre espace</p></div><span className="account-total">{accounts.length}</span></div>
                {accounts.length ? <div className="account-list">{accounts.map((account, index) => <div className="account-row" key={`${account.provider}-${account.email}`}><span className={`account-avatar avatar-${index % 4}`}>{account.provider === 'microsoft' ? 'O' : account.email.slice(0, 1).toUpperCase()}</span><div className="account-info"><strong>{account.email}</strong><small>{providerName(account.provider)} · connecté le {formatDate(account.connectedAt)}</small></div><span className="account-status"><span /> Connecté</span><button className="remove-button" onClick={() => removeAccount(account)} aria-label={`Déconnecter ${account.email}`}>Déconnecter</button></div>)}</div> : <div className="accounts-empty"><span className="empty-icon">▣</span><strong>Aucun compte pour le moment</strong><p>Connectez un compte Gmail ou Hotmail/Outlook pour rechercher vos e-mails.</p></div>}
                <div className="add-account-row"><span>＋</span> Ajouter une boîte : <a href="/auth/google/start">Gmail</a><span>·</span><a href="#microsoft-email">Hotmail / Outlook</a></div>
              </section>
              <p className="footnote"><span>◇</span> Les jetons de connexion sont chiffrés sur le serveur et ne sont pas accessibles depuis votre navigateur.</p>
            </>
          )}

          {section === 'api' && (
            <>
              <section className="page-heading"><p className="eyebrow">POUR VOS OUTILS</p><h1>API & intégration</h1><p className="page-subtitle">Interrogez vos comptes Gmail et Hotmail/Outlook depuis vos scripts ou applications privées.</p></section>
              <section className="api-status-card"><span className="api-status-icon">{'<>'}</span><div><strong>API REST personnelle</strong><p>Les appels sont protégés par une clé API conservée dans la configuration du serveur.</p></div><span className="api-secure-badge"><span /> Clé privée</span></section>
              <div className="api-layout">
                <section className="api-panel"><div className="api-panel-heading"><span className="step-badge">01</span><div><h2>Rechercher des messages</h2><p>La requête est envoyée à chaque boîte connectée.</p></div></div><div className="endpoint-line"><span className="method-badge">GET</span><code>/api/v1/messages</code></div><p className="field-label">PARAMÈTRES</p><div className="parameter-row"><code>q</code><span>Mots-clés; syntaxe variable selon le service.</span><em>optionnel</em></div><div className="parameter-row"><code>account</code><span>Limiter à l’adresse d’un compte connecté.</span><em>optionnel</em></div><div className="parameter-row"><code>provider</code><span>Limiter à google ou microsoft.</span><em>optionnel</em></div><div className="parameter-row"><code>maxResults</code><span>Nombre de messages par compte (1 à 20).</span><em>optionnel</em></div><p className="field-label auth-label">AUTHENTIFICATION</p><div className="code-block"><div className="code-caption"><span>HTTP header</span><span>Bearer token</span></div><pre><code>Authorization: Bearer {'<'}API_KEY{'>'}</code></pre></div></section>
                <section className="api-panel example-panel"><div className="api-panel-heading"><span className="step-badge">02</span><div><h2>Exemple d’appel</h2><p>Recherche un mot-clé dans tous les comptes.</p></div></div><div className="code-block code-example"><div className="code-caption"><span>cURL</span><span>Exemple</span></div><pre><code>{`curl \\
  -H "Authorization: Bearer $MAIL_API_KEY" \\
  --get "https://votre-domaine/api/v1/messages" \\
  --data-urlencode "q=facture" \\
  --data-urlencode "maxResults=10"`}</code></pre></div><div className="response-note"><span>i</span><p>La réponse inclut expéditeur, objet, date, compte et les éventuelles erreurs par compte. Le corps des e-mails n’est pas renvoyé.</p></div></section>
              </div>
              <section className="api-key-note"><span className="key-icon">◇</span><div><strong>Ne partage jamais ta clé API</strong><p>Configure <code>MAIL_API_KEY</code> dans les variables secrètes de ton hébergeur, puis transmets-la à tes scripts via un gestionnaire de secrets. Elle n’est pas affichée dans cette page.</p></div></section>
            </>
          )}

          <footer className="page-footer"><span>Courrier Central</span><span>Gmail lecture seule · Microsoft IMAP (accès étendu)</span></footer>
        </div>
      </main>
    </div>
  )
}

function sectionTitle(section: Section) {
  if (section === 'accounts') return 'Comptes de messagerie'
  if (section === 'api') return 'API & intégration'
  return 'Recherche'
}

function providerName(provider: Account['provider']) {
  return provider === 'microsoft' ? 'Outlook' : 'Gmail'
}

function formatDate(value: string) {
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return ''
  return new Intl.DateTimeFormat('fr-FR', { dateStyle: 'medium', timeStyle: 'short' }).format(date)
}

export default App
