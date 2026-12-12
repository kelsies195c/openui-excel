# Deploy

The hosted copy is one Cloudflare Pages project, `openui-excel`, at `https://openui-excel.pages.dev`. The static task pane and the model proxy share that origin: `worker/index.ts` is bundled into `dist/_worker.js`, answers `/api/chat`, and hands every other path to the static files.

## 0. One-time

```bash
npx wrangler login
npx wrangler pages project create openui-excel --production-branch main
```

The proxy reads four values. Set them as Pages secrets so none of them lands in a file:

```bash
npx wrangler pages secret put OPENUI_LLM_API_BASE   --project-name openui-excel   # OpenAI-compatible root, no /chat/completions
npx wrangler pages secret put OPENUI_LLM_API_KEY    --project-name openui-excel
npx wrangler pages secret put OPENUI_LLM_MODEL      --project-name openui-excel   # qwen3-next-80b-instruct
npx wrangler pages secret put OPENUI_ALLOWED_ORIGIN --project-name openui-excel   # https://openui-excel.pages.dev
```

## 1. Build

```bash
npm ci
OPENUI_SOURCE_LOCATION=https://openui-excel.pages.dev npm run build
npx esbuild worker/index.ts --bundle --format=esm --outfile=dist/_worker.js
cp manifest.xml dist/manifest.xml
cp preview/video/openui-excel-story.mp4 dist/story.mp4
```

`npm run build` runs the conformance suite, stamps `manifest.xml` and writes `dist/`: the add-in pane (`taskpane.html`) and the browser playground (`playground.html`, the second Vite input), which share one bundle. The stamped `manifest.xml` is the file judges upload with **Insert, Add-ins, Upload My Add-in**, and the copy in `dist/` makes it downloadable from the landing page (`public/index.html`), which also plays the story video.

## 2. Deploy

```bash
npx wrangler pages deploy dist --project-name openui-excel --branch main
```

The proxy rejects any `Origin` other than `OPENUI_ALLOWED_ORIGIN`, accepts only `messages` and `stream` from the client, forces the model from `OPENUI_LLM_MODEL`, caps `max_tokens`, and allows 120 requests per IP per hour per isolate (not a global quota).

## 3. Check

```bash
curl -s -o /dev/null -w '%{http_code}\n' https://openui-excel.pages.dev/taskpane.html          # 308 to /taskpane, which Office follows
curl -s -o /dev/null -w '%{http_code}\n' -X POST https://openui-excel.pages.dev/api/chat       # 403, no Origin
curl -s -o /dev/null -w '%{http_code}\n' https://openui-excel.pages.dev/playground              # 200, the browser playground
```

Then open `https://openui-excel.pages.dev/playground` and click **SaaS metrics**, then draw a prompt: the playground posts to the same `/api/chat`, from the allowed origin. Then sideload `manifest.xml` in Excel on the web and do the same there.

## Teardown

```bash
npx wrangler pages project delete openui-excel
```
