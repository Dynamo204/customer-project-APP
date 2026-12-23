// Keep API calls on /api; the Vite or production server proxy selects the backend target.
export const API_BASE_URL = import.meta.env.VITE_API_BASE_URL ?? '/api'

let activeApiRequests = 0
const apiRequestListeners = new Set<() => void>()
const pendingGetRequests = new Map<string, Promise<unknown>>()
const readerIds = new WeakMap<Function, number>()
let nextReaderId = 1

function updateActiveApiRequests(change: number) {
  activeApiRequests = Math.max(0, activeApiRequests + change)
  apiRequestListeners.forEach(listener => listener())
}

export function subscribeToApiRequests(listener: () => void) {
  apiRequestListeners.add(listener)
  return () => apiRequestListeners.delete(listener)
}

export function getActiveApiRequestCount() {
  return activeApiRequests
}

export function apiUrl(path: string): string {
  const base = API_BASE_URL.replace(/\/$/, '')
  const normalizedPath = path.startsWith('/') ? path : `/${path}`

  if (base.endsWith('/api') && normalizedPath.startsWith('/api/')) {
    return `${base}${normalizedPath.slice(4)}`
  }

  return `${base}${normalizedPath}`
}
export class ApiError extends Error {
  status: number
  details: unknown

  constructor(status: number, message: string, details: unknown) {
    super(message)
    this.name = 'ApiError'
    this.status = status
    this.details = details
  }
}

const defaultReadResponse = (response: Response) => response.json()

export function currentUserHeaders(): Record<string, string> {
  const userId = import.meta.env.VITE_CURRENT_USER_ID || localStorage.getItem('currentUserId') || 'INF_SD02'
  const userEmail = import.meta.env.VITE_CURRENT_USER_EMAIL || localStorage.getItem('currentUserEmail') || ''
  const userName = import.meta.env.VITE_CURRENT_USER_NAME || localStorage.getItem('currentUserName') || 'Avula Murali'

  return {
    'X-User-Id': userId,
    'X-User-Email': userEmail,
    'X-User-Name': userName,
  }
}

export async function request<T>(
  path: string,
  options: RequestInit = {},
	readResponse: (response: Response) => Promise<T> = defaultReadResponse,
): Promise<T> {
	const method = String(options.method || 'GET').toUpperCase()
	const canDeduplicate = method === 'GET' && !options.signal
	let readerId = readerIds.get(readResponse)
	if (!readerId) { readerId = nextReaderId++; readerIds.set(readResponse, readerId) }
	const requestKey = canDeduplicate ? `${apiUrl(path)}:${JSON.stringify(options.headers || {})}:${readerId}` : ''
	const existing = requestKey ? pendingGetRequests.get(requestKey) : undefined
	if (existing) return existing as Promise<T>

  updateActiveApiRequests(1)
	const operation = (async () => {
	try {
    const response = await fetch(apiUrl(path), { ...options, headers: { 'Content-Type': 'application/json', ...options.headers } })
    if (!response.ok) {
      let details: unknown = null
      let message = `Request failed (${response.status})`
      try {
        details = await response.clone().json()
        if (typeof details === 'object' && details && 'message' in details && typeof (details as { message?: unknown }).message === 'string') {
          message = (details as { message: string }).message
        }
      } catch {
        const text = await response.text().catch(() => '')
        if (text) message = text
      }
      throw new ApiError(response.status, message, details)
    }
    return await readResponse(response)
  } finally {
    updateActiveApiRequests(-1)
  }
	})()
	if (requestKey) {
		pendingGetRequests.set(requestKey, operation)
		void operation.finally(() => { if (pendingGetRequests.get(requestKey) === operation) pendingGetRequests.delete(requestKey) }).catch(() => undefined)
	}
	return operation
}
