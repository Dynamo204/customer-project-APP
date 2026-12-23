import { createServer } from 'node:http'
import { loadEnvFromFile } from './src/config/loadEnv.js'

loadEnvFromFile()
const { routeRequest } = await import('./src/routes/projectRoutes.js')

const basePort = Number(process.env.PORT || 5000)
const autoPortFallback = process.env.AUTO_PORT_FALLBACK === 'true'
const maxPortSearch = Number(process.env.MAX_PORT_SEARCH || 20)

const server = createServer((request, response) => {
	const startedAt = Date.now()
	const requestId = Math.random().toString(36).slice(2, 10)
	const { method, url } = request
	response.setHeader('X-Request-Id', requestId)
	console.log(JSON.stringify({ level: 'info', event: 'request_start', requestId, method, path: String(url || '').split('?')[0] }))

	response.on('finish', () => {
		const elapsedMs = Date.now() - startedAt
		console.log(JSON.stringify({ level: response.statusCode >= 500 ? 'error' : 'info', event: 'request_finish', requestId, method, path: String(url || '').split('?')[0], status: response.statusCode, durationMs: elapsedMs }))
	})

	routeRequest(request, response)
})

function startServer(port, retriesLeft) {
	server.listen(port, () => {
		console.log(`Customer Project API listening on ${port}`)
	})

	server.once('error', error => {
		if (error?.code === 'EADDRINUSE') {
			if (autoPortFallback && retriesLeft > 0) {
				const nextPort = port + 1
				console.warn(`Port ${port} is already in use. Retrying on ${nextPort}...`)
				setTimeout(() => startServer(nextPort, retriesLeft - 1), 150)
				return
			}

			console.error(
				`Port ${port} is already in use. Stop the existing process or run with a different PORT.`,
			)
			process.exit(1)
		}

		console.error('Backend server failed to start:', error)
		process.exit(1)
	})
}

startServer(basePort, maxPortSearch)

let shuttingDown = false
function shutdown(signal) {
	if (shuttingDown) return
	shuttingDown = true
	console.log(JSON.stringify({ level: 'info', event: 'shutdown_start', signal }))
	server.close(error => {
		if (error) {
			console.error(JSON.stringify({ level: 'error', event: 'shutdown_error', message: error.message }))
			process.exitCode = 1
		}
	})
	const forceExit = setTimeout(() => server.closeAllConnections?.(), 10_000)
	forceExit.unref()
}
process.on('SIGTERM', () => shutdown('SIGTERM'))
process.on('SIGINT', () => shutdown('SIGINT'))
