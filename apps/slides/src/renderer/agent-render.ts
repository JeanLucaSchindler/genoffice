/**
 * autarq patch: pictures of slides for a host's agent.
 *
 * The host (an app embedding this editor) asks for PNGs of some slides by
 * index. The render tree comes fresh from the session in main, so a change the
 * host just applied is in the picture even before this window's own state has
 * caught up; pictures are decoded and fonts settled first, like the headless
 * export. Rendering is offscreen: the user's view does not move.
 */
import type { RenderFill, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import {
  documentFontsSettled,
  pollUntilReady,
} from '@genoffice/electron-utils/headless-export'
import type { AgentRenderRequest } from '../shared/ipc'
import { renderSlidesToPngBase64 } from './export-render'
import { createImageLoader } from './image-loader'

/** Every image a page draws: pictures, picture fills, backgrounds, picture bullets (groups and tables included). */
export function collectImageUrls(slides: readonly RenderSlide[]): Set<string> {
  const urls = new Set<string>()
  const addFillUrl = (fill: RenderFill | undefined) => {
    if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
  }
  const addBulletUrls = (text: { lines: Array<{ runs: Array<{ image?: string }> }> } | undefined) => {
    for (const l of text?.lines ?? []) for (const r of l.runs) if (r.image) urls.add(r.image)
  }
  const walk = (nodes: readonly RenderNode[]) => {
    for (const n of nodes) {
      if (n.type === 'picture' && n.dataUrl) urls.add(n.dataUrl)
      if (n.type === 'shape' || n.type === 'text') {
        if (n.fill) addFillUrl(n.fill)
        addBulletUrls(n.text)
      }
      if (n.type === 'chart') {
        addFillUrl((n as { bgFill?: RenderFill }).bgFill)
        for (const b of (n as { bars: Array<{ fill?: RenderFill }> }).bars)
          if (b.fill) addFillUrl(b.fill)
      }
      if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
      if (n.type === 'table' && Array.isArray(n.cells)) {
        for (const c of n.cells) {
          if (c.fill) addFillUrl(c.fill)
          addBulletUrls(c.text)
        }
      }
    }
  }
  for (const s of slides) {
    addFillUrl(s.background)
    walk(s.nodes)
  }
  return urls
}

const IMAGE_TIMEOUT_MS = 20_000

async function renderForAgent(req: AgentRenderRequest): Promise<string[]> {
  const all: RenderSlide[] = (await window.slidesApi.getRenderSlides()) ?? []
  const wanted = req.slides.map((i) => {
    const s = all[i]
    if (!s) throw new Error(`there is no slide ${i} (the deck has ${all.length})`)
    return s
  })
  const images = new Map<string, HTMLImageElement>()
  const loader = createImageLoader((entries) => {
    for (const [k, v] of entries) images.set(k, v)
  })
  try {
    loader.load(collectImageUrls(wanted))
    await pollUntilReady(
      () => loader.pending() === 0,
      () => 'images never finished decoding',
      { timeoutMs: IMAGE_TIMEOUT_MS, pollMs: 50 },
    )
    await documentFontsSettled(5_000)
    return await renderSlidesToPngBase64(wanted, images, req.pixelRatio ?? 1)
  } finally {
    loader.dispose()
  }
}

/** Answer the host's render requests for as long as this window lives. */
export function installAgentRender(): void {
  const api = window.slidesApi
  if (!api?.onAgentRender || !api.agentRenderResult) return
  api.onAgentRender((req) => {
    renderForAgent(req)
      .then((pngs) => api.agentRenderResult!({ requestId: req.requestId, ok: true, pngs }))
      .catch((e: unknown) =>
        api.agentRenderResult!({
          requestId: req.requestId,
          ok: false,
          error: e instanceof Error ? e.message : String(e),
        }),
      )
  })
}
