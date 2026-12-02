/* Office Live MCP — WebSocket client */

var ws = null
var reconnectTimer = null
var reconnectAttempt = 0
var BASE_DELAY = 500
var MAX_DELAY = 30000
var officeReady = false
var AsyncFunction = (async () => {}).constructor

/* Office.js initialization */
Office.onReady((info) => {
  officeReady = true
  console.log('Office.js ready:', info.host, info.platform)
  initWebSocket()
})

/* Fallback for browser testing (no Office.js host) */
setTimeout(() => {
  if (!officeReady) {
    console.log('Office.js not detected — standalone mode')
    initWebSocket()
  }
}, 3000)

/* WebSocket connection with exponential backoff */
function initWebSocket() {
  connect()
}

function connect() {
  if (ws) return
  if (reconnectTimer !== null) {
    clearTimeout(reconnectTimer)
    reconnectTimer = null
  }
  updateStatus('connecting')

  var protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:'
  var host = window.location.host
  var socket
  try {
    socket = new WebSocket(`${protocol}//${host}`)
    ws = socket
  } catch (err) {
    console.error('WebSocket constructor error:', err)
    scheduleReconnect()
    return
  }

  socket.onopen = () => {
    if (ws !== socket) return
    reconnectAttempt = 0
    updateStatus('connected')
    updateBridgeUrl()
    console.log('WebSocket connected')
    var documentUrl = null
    try {
      documentUrl = Office.context.document.url || null
    } catch (_e) {
      // Not available in standalone/browser mode
    }
    var detected = detectHost()
    var hostName = detected ? detected.name : null
    socket.send(JSON.stringify({ type: 'ready', documentUrl: documentUrl, host: hostName }))

    // Enable auto-start on document open (shared runtime)
    try {
      if (Office.context.requirements.isSetSupported('SharedRuntime', '1.1')) {
        Office.addin.setStartupBehavior(Office.StartupBehavior.load)
      }
    } catch (_e) {
      // SharedRuntime not available — manual button still works
    }

    // Tag document for auto-show taskpane
    try {
      Office.context.document.settings.set('Office.AutoShowTaskpaneWithDocument', true)
      Office.context.document.settings.saveAsync()
    } catch (_e) {
      // Settings API not available in standalone mode
    }
  }

  socket.onclose = () => {
    if (ws !== socket) return
    ws = null
    updateStatus('disconnected')
    console.log('WebSocket closed')
    scheduleReconnect()
  }

  socket.onerror = (err) => {
    console.error('WebSocket error:', err)
  }

  socket.onmessage = (event) => {
    try {
      const message = JSON.parse(event.data)
      handleCommand(message)
    } catch (err) {
      console.error('Failed to parse message:', err)
    }
  }
}

function scheduleReconnect() {
  if (ws || reconnectTimer !== null) return
  var delay = Math.min(BASE_DELAY * 2 ** reconnectAttempt, MAX_DELAY)
  var jitter = Math.floor(Math.random() * 1000)
  reconnectAttempt++
  console.log(`Reconnecting in ${delay + jitter}ms (attempt ${reconnectAttempt})`)
  reconnectTimer = setTimeout(() => {
    reconnectTimer = null
    connect()
  }, delay + jitter)
}

/* Bridge URL display */
function updateBridgeUrl() {
  var el = document.getElementById('bridge-url')
  if (el) el.textContent = window.location.origin
}

/* Status display */
function updateStatus(state) {
  var el = document.getElementById('status')
  if (!el) return
  var labels = { connected: 'Connected', disconnected: 'Disconnected', connecting: 'Connecting...' }
  el.textContent = labels[state] || state
  el.className = `status ${state}`
}

/* Command queue — Office.js PowerPoint.run() calls must execute sequentially.
   Concurrent calls compete for the same COM context and can deadlock.
   A run that never settles (modal dialog, host hang) would otherwise block the
   queue for good, so every command carries a watchdog: after the server's own
   timeout plus slack the queue moves on. The hung run is not cancelled; if it
   ever completes, its response is still sent and the server logs it as late. */
var commandQueue = []
var commandRunning = false
var WATCHDOG_SLACK_MS = 2000
var DEFAULT_COMMAND_TIMEOUT_MS = 125000

function processQueue() {
  if (commandRunning || commandQueue.length === 0) return
  commandRunning = true
  var next = commandQueue.shift()
  var released = false
  var watchdog = null
  var release = () => {
    if (released) return
    released = true
    if (watchdog !== null) clearTimeout(watchdog)
    commandRunning = false
    processQueue()
  }
  watchdog = setTimeout(release, next.timeoutMs + WATCHDOG_SLACK_MS)
  next.run().finally(release)
}

/* Command handler — dispatches actions to execution functions */
function handleCommand(message) {
  if (message.type !== 'command' || !message.id) return

  if (message.action === 'ping') {
    /* Server liveness probe: answered immediately, OUTSIDE the command queue,
       so a busy queue (long export, hung run) cannot delay the server's
       stale-connection detection. Proves the JS handler is alive. */
    sendResponse(message.id, { pong: true })
    return
  }

  if (message.action === 'executeCode') {
    commandQueue.push({
      run: () => executeCode(message.params.code, message.id),
      timeoutMs:
        typeof message.timeoutMs === 'number' && message.timeoutMs > 0 ? message.timeoutMs : DEFAULT_COMMAND_TIMEOUT_MS,
    })
    processQueue()
  } else {
    sendError(message.id, { message: `Unknown action: ${message.action}` })
  }
}

/* Host detection — the same taskpane is sideloaded into PowerPoint, Word and
   Excel. Each host injects its own Office.js global (PowerPoint/Word/Excel). */
var HOST_GLOBALS = ['PowerPoint', 'Word', 'Excel']

function detectHost() {
  var i, name
  for (i = 0; i < HOST_GLOBALS.length; i++) {
    name = HOST_GLOBALS[i]
    if (typeof window[name] !== 'undefined') return { name: name, api: window[name] }
  }
  return null
}

/* Execute a code string inside Host.run() via AsyncFunction */
function executeCode(code, requestId) {
  var host = detectHost()
  if (!host) {
    sendError(requestId, {
      message: 'No Office host available — running in standalone mode',
      code: 'NotInOffice',
    })
    return Promise.resolve()
  }

  return host.api
    .run((context) => {
      var fn = new AsyncFunction('context', host.name, code)
      return fn(context, host.api)
    })
    .then((result) => {
      sendResponse(requestId, result === undefined ? null : result)
    })
    .catch((error) => {
      var errorObj = {
        message: error.message || String(error),
        code: error.code || 'UnknownError',
      }
      if (error.debugInfo) {
        errorObj.debugInfo = error.debugInfo
      }
      sendError(requestId, errorObj)
    })
}

/* Send a success response to the server */
function sendResponse(id, data) {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ type: 'response', id: id, data: data }))
  }
}

/* Send an error response to the server */
function sendError(id, error) {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ type: 'error', id: id, error: error }))
  }
}

/* Windows (WebView2) has no macOS personality menu above the pane — use the
   full height instead of the 38px top padding that macOS needs. */
if (typeof navigator !== 'undefined' && /Windows/i.test(navigator.userAgent)) document.body.classList.add('win')
