import { Readable } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import { sapProjectIntegration } from '../integrations/sapProjectIntegration.js'

const maxUploadBytes = 25 * 1024 * 1024

export async function handleProjectAttachments(request, response, url, send) {
	const projectId = url.searchParams.get('projectId')?.trim() || ''
	if (!projectId || !/^[^\x00-\x20/\\]{1,40}$/.test(projectId)) {
		return send(response, 400, { message: 'A valid project ID is required.' })
	}
	try {
		if (request.method === 'POST') {
			const fileName = url.searchParams.get('fileName') || ''
			if (!fileName.trim() || fileName.length > 255 || /[\x00-\x1f\x7f/\\]/.test(fileName)) {
				return send(response, 400, { message: 'A valid file name is required.' })
			}
			if (Number(request.headers['content-length']) > maxUploadBytes) {
				request.resume()
				return send(response, 413, { message: 'The file exceeds the 25 MB upload limit.' })
			}
			const chunks = []
			let size = 0
			for await (const chunk of request.iterator({ destroyOnReturn: false })) {
				size += chunk.length
				if (size > maxUploadBytes) {
					request.resume()
					return send(response, 413, { message: 'The file exceeds the 25 MB upload limit.' })
				}
				chunks.push(chunk)
			}
			if (!size) return send(response, 400, { message: 'Select a non-empty file.' })
			const slug = fileName.replace(/[^\x20-\x7e]/gu, character => encodeURIComponent(character))
			await sapProjectIntegration.uploadProjectAttachment(
				projectId, slug,
				request.headers['content-type'] || 'application/octet-stream', Buffer.concat(chunks, size),
			)
			return send(response, 201, { ok: true })
		}
		if (['DELETE', 'PATCH'].includes(request.method) || url.pathname.endsWith('/download')) {
			let keys
			try {
				keys = JSON.parse(url.searchParams.get('keys') || '')
			} catch {
				return send(response, 400, { message: 'Invalid attachment key.' })
			}
			if (request.method === 'PATCH') {
				const fileName = url.searchParams.get('fileName')?.trim() || ''
				if (!fileName || fileName.length > 255 || /[\x00-\x1f\x7f/\\]/.test(fileName)) {
					return send(response, 400, { message: 'A valid file name is required.' })
				}
				await sapProjectIntegration.renameProjectAttachment(projectId, keys, fileName)
				return send(response, 200, { ok: true })
			}
			if (request.method === 'DELETE') {
				await sapProjectIntegration.deleteProjectAttachment(projectId, keys)
				return send(response, 200, { ok: true })
			}
			const file = await sapProjectIntegration.downloadProjectAttachment(projectId, keys)
			response.writeHead(200, {
				'Content-Type': file.headers.get('content-type') || 'application/octet-stream',
				'Content-Disposition': 'attachment',
				'Cache-Control': 'no-store',
				'Access-Control-Allow-Origin': '*',
			})
			if (file.body) await pipeline(Readable.fromWeb(file.body), response)
			else response.end()
			return
		}
		response.setHeader('Cache-Control', 'no-store')
		return send(response, 200, await sapProjectIntegration.getProjectAttachments(projectId))
	} catch (error) {
		if (!response.headersSent && !response.destroyed) {
			return send(response, error.code === 'invalid-attachment' ? 400 : 502, { message: error.message })
		}
	}
}
