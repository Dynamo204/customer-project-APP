import http from 'k6/http'
import { check, sleep } from 'k6'
import { Rate, Trend } from 'k6/metrics'

const failures = new Rate('project_list_failures')
const projectListDuration = new Trend('project_list_duration', true)
const baseUrl = (__ENV.BASE_URL || '').replace(/\/$/, '')
const apiPath = __ENV.API_PATH || '/api/projects/recent'

export const options = {
  stages: [
    { duration: '1m', target: 20 }, { duration: '3m', target: 20 },
    { duration: '1m', target: 50 }, { duration: '3m', target: 50 },
    { duration: '1m', target: 100 }, { duration: '3m', target: 100 },
    { duration: '1m', target: 300 }, { duration: '3m', target: 300 },
    { duration: '1m', target: 600 }, { duration: '3m', target: 600 },
    { duration: '1m', target: 0 },
  ],
  thresholds: {
    project_list_failures: ['rate<0.01'],
    project_list_duration: ['p(95)<3000'],
    http_req_failed: ['rate<0.01'],
  },
  discardResponseBodies: true,
}

export default function () {
  if (!baseUrl) throw new Error('Set BASE_URL to the deployed frontend or API origin.')
  const headers = { Accept: 'application/json' }
  if (__ENV.AUTHORIZATION) headers.Authorization = __ENV.AUTHORIZATION
  const response = http.get(`${baseUrl}${apiPath}`, { headers, tags: { screen: 'project-overview' } })
  projectListDuration.add(response.timings.duration)
  const ok = check(response, { 'project list returns 200': result => result.status === 200 })
  failures.add(!ok)
  sleep(1)
}
