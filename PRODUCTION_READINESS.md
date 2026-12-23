# Production readiness and Cloud Foundry rollout

## Current bottlenecks found

- Project Overview started both `/api/projects/recent?summary=true` and `/api/projects/recent`. The detailed response also loads workforce, master data, and up to 5,000 sales orders to enrich the table.
- SAP project and sales-order reads use large `$top` values. Continuation links were not followed, so larger data sets could be incomplete.
- The server had only one CF instance in its manifest. Its master-data cache and request queues are in process memory, so separate instances do not share them.
- SAP reads could fan out without a per-instance concurrency cap. Existing SAP timeouts were present, but transient capacity errors were not retried.
- The custom frontend request helper had no in-flight GET deduplication. React Query was not installed.
- The backend already exposes `/health`; application code did not handle `SIGTERM` gracefully. The frontend is a small Node static server/proxy, not an SAP Application Router.

## Code changes in this branch

- Overview now makes a single detailed list request and shows a retry action after failure.
- Follow-up responsiveness change: Overview displays the summary response while the detailed enrichment request continues, then replaces it with enriched rows. Summary and detailed calls reuse the same SAP project read and raw project rows are cached for the same short window.
- Billing data is prefetched in the background when a customer project opens so the Billing and Billing Due Dates tabs can reuse it. The frontend shares the pending read and keeps the result for 15 seconds. The backend filters SAP sales orders by the selected project and expands the billing items, rather than downloading up to 5,000 orders first. Deferred work-package and billing-plan reads for each item now run in parallel. Simultaneous reads of one project's billing data are shared per backend instance. Attachments remain deferred until their tab is opened.
- The browser request helper shares identical in-flight GETs. POST/PATCH/DELETE behavior is unchanged, including bulk upload writes.
- SAP GET calls are capped at 12 concurrent requests per backend instance by default (`SAP_MAX_CONCURRENT_READS`). A single retry is made for HTTP 429/502/503/504. Writes are not automatically retried.
- Project and sales-order list reads follow SAP OData continuation links.
- The assembled detailed project list is cached for 30 seconds per backend instance (`RECENT_PROJECTS_CACHE_TTL_MS`).
- Concurrent master-data refreshes and workforce reads are shared per backend instance; workforce data is cached for 60 seconds (`WORKFORCE_CACHE_TTL_MS`).
- Backend logs are JSON request start/finish records with request IDs, route paths, status, and duration. Query strings are omitted.
- Backend responds to SIGTERM/SIGINT by draining requests before closing connections.
- Backend manifest starts three 1 GB instances. `autoscaler-policy.json` provides a 3–10 instance response-time policy.

These changes do not guarantee 600-user capacity. The SAP tenant, SAP API throttling, CF quota, and observed workload remain capacity limits. A per-instance SAP cap of 12 permits up to 36 simultaneous SAP reads at three instances, but higher instance counts increase that aggregate load.

## Cloud Foundry deployment

Review the route and memory against the target space first. From the `Backend` directory:

```sh
cf target
cf push -f manifest.yml
cf app customer-project-backend
```

Create and bind the Application Autoscaler service if it is available in the space. Check the marketplace and service plan first:

```sh
cf marketplace -e autoscaler
cf create-service autoscaler standard customer-project-autoscaler
cf bind-service customer-project-backend customer-project-autoscaler -c autoscaler-policy.json
cf restage customer-project-backend
```

If autoscaler was bound with an older policy, update it with the Autoscaler CLI plugin's policy command. Verify the effective policy and live instances in SAP BTP cockpit/Autoscaler dashboard. Autoscaler minimum and maximum are bounds used when scaling rules fire; set the initial count through the manifest or `cf scale` as well.

The current project does not include an SAP Application Router descriptor or Redis client/service binding. Keep the existing frontend route/proxy during this code rollout. For production identity and multi-instance shared caching, provision/configure the BTP Application Router and a supported Redis service separately, then route browser traffic through the authenticated router and configure Redis credentials through service bindings. Do not put credentials in manifests or source control. The current `X-User-*` browser headers are not authentication.

Redis is not enabled by this code change. The 30-second project cache is local to an instance and cold on restart. Enable shared caching only after selecting a BTP Redis offering, adding its supported Node client, defining cache keys/TTL/invalidation for project writes, and testing stale-data behavior. Never cache mutation responses as authoritative state.

## Load test plan

Use an approved non-production SAP tenant and a safe read-only project-list API. Do not use the production tenant for 600-user tests without SAP/BTP capacity approval. Start with a short 20-user run, inspect SAP and CF saturation, then continue through 50, 100, 300, and 600. Stop a stage if 5xx/429 rates rise or SAP latency becomes unstable. Include a separate read-heavy project workspace scenario after this overview baseline. Bulk upload is intentionally excluded.

From repository root, install k6 using your approved package manager, then run:

```sh
BASE_URL=https://customer-project-frontend.example.com k6 run loadtest/projects.js
```

If the route requires an authorization token, supply it via your CI secret store as `AUTHORIZATION` (for example, the complete `Bearer ...` value); never put it in the script or shell history. Alternatively set `API_PATH` to an authorized API route/origin. This script exercises the detailed Project Overview endpoint, ramps through 20/50/100/300/600 VUs, and records request latency and failures. Its initial gates are <1% failed requests and p95 below 3 seconds; tune these with product/SAP owners before calling the target met.

For each stage, capture CF instance count, CPU, memory, restarts, route 5xx, backend request p50/p95/p99, SAP response codes/latency, and SAP throttling. Compare those with the previous stage. At 600 users the app is accepted only if the business flow remains correct and SAP owners confirm the integration load is within their limits.

## Monitoring and operational checks

- Use `cf logs customer-project-backend --recent` and the SAP BTP cockpit/Cloud Logging service for the JSON request events.
- Alert on sustained backend 5xx, SAP 429/5xx, p95 latency above the agreed target, memory near the limit, and instance restarts.
- Keep the existing HTTP health check at `/health`; verify it after deploy with `curl https://<backend-route>/health`.
- Confirm minimum three healthy instances, autoscaler policy, route mapping, service bindings, SAP destinations/credentials, and Cloud Foundry quota before a concurrency run.
