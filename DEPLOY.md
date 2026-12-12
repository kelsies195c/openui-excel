# Deploy

Nothing here has been run. Two pieces go to Cloudflare under `example.com`: the static task pane (Pages) and the model proxy (a Worker on the same hostname, so the pane posts to `/api/chat` on its own origin).

## 0. One-time

```bash
npx wrangler login
```

## 1. Build the task pane for the hosted origin

```bash
npm ci
OPENUI_SOURCE_LOCATION=https://openui-excel.pages.dev npm run build
```

This runs the conformance suite, stamps `manifest.xml` and writes `dist/`, including the conformance footer. The stamped `manifest.xml` is the file judges upload with **Insert, Add-ins, Upload My Add-in**. Host it too if you want a download link: `cp manifest.xml dist/manifest.xml` before step 2.

## 2. Pages project

```bash
npx wrangler pages project create openui-excel --production-branch main
npx wrangler pages deploy dist --project-name openui-excel --branch main
npx wrangler pages domain add openui-excel openui-excel.pages.dev
```

If `pages domain add` is not available in your wrangler version, add the custom domain in the dashboard (Workers & Pages, openui-excel, Custom domains). DNS is on Cloudflare, so the CNAME is created for you. Keep the cloud grey if you proxy through another tool, orange is fine here.

## 3. Worker proxy

Fill in the upstream base URL once (an OpenAI-compatible root, with no `/chat/completions`) in `worker/wrangler.toml`, then:

```bash
cd worker
npx wrangler secret put OPENUI_LLM_API_KEY     # paste the key when asked, it is never written to a file
npx wrangler deploy
```

`wrangler.toml` routes `openui-excel.pages.dev/api/*` to the Worker. The Pages site answers every other path. The Worker rejects any `Origin` other than `OPENUI_ALLOWED_ORIGIN`, accepts only `messages` and `stream` from the client, forces the model from `OPENUI_LLM_MODEL`, caps `max_tokens`, and allows 30 requests per IP per hour per isolate (not a global quota).

## 4. Check

```bash
curl -s -o /dev/null -w '%{http_code}\n' https://openui-excel.pages.dev/taskpane.html          # 200
curl -s -o /dev/null -w '%{http_code}\n' -X POST https://openui-excel.pages.dev/api/chat       # 403, no Origin
```

Then sideload `manifest.xml` in Excel on the web and click **SaaS metrics** (offline), then draw a prompt (model).

## Teardown

```bash
npx wrangler delete --name openui-excel          # from worker/
npx wrangler pages project delete openui-excel
```
