import { Extension } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'

/**
 * Dictation from the app that hosts this editor: hold Space to speak, release to
 * insert. A quick tap still types a space; held past HOLD_MS the space is taken
 * back and the mic opens. While it listens, a small wave and the words so far sit
 * after the caret, shaded, and turn into text on release, as one undo step. Esc
 * cancels. The host turns speech into text (`window.hostDictate.transcribe`, a 16 kHz
 * WAV in, text out); with no `window.hostDictate` nothing here runs.
 *
 * The words are drawn like host-suggest.ts draws its suggestion: the pseudo-element
 * of an inline decoration on the character before the caret, out of the flow, so
 * they are in no node, measurement, save or export. In an empty paragraph there is
 * no such character; a widget out of the flow stands in.
 *
 * The host's chat boxes do the same (apps/desktop/src/renderer/features/voice/
 * dictation.ts in autarq); these few lines are a copy, as this editor can't import
 * from it.
 */

export const HOLD_MS = 400
const LOOK_MS = 700
const KEEP_AFTER_S = 8
const PAUSE_S = 0.35
const TARGET_RATE = 16_000

// ---- decisions that need no editor

/** the text with a space before and after it where the neighbours need one */
export function spaced(before: string, text: string, after: string): string {
  const pre = before && !/\s$/.test(before) ? ' ' : ''
  const post = after && !/^[\s.,;:!?)]/.test(after) ? ' ' : ''
  return pre + text + post
}

/** does the stretch end in a pause (its last chunks quiet next to the loudest sound so far)? */
export function pauseEnd(levels: number[], chunkSeconds: number, loudest: number): boolean {
  const need = Math.max(1, Math.ceil(PAUSE_S / chunkSeconds))
  if (levels.length < need || loudest <= 0) return false
  return levels.slice(-need).every((l) => l < loudest * 0.1)
}

export const joinText = (parts: string[]) =>
  parts
    .map((p) => p.trim())
    .filter(Boolean)
    .join(' ')

// ---- the mic

async function toWav(chunks: Float32Array[], rate: number): Promise<ArrayBuffer> {
  const total = chunks.reduce((n, c) => n + c.length, 0)
  const pcm = new Float32Array(total)
  let off = 0
  for (const c of chunks) {
    pcm.set(c, off)
    off += c.length
  }
  const outLen = Math.max(1, Math.round((total * TARGET_RATE) / rate))
  const ctx = new OfflineAudioContext(1, outLen, TARGET_RATE)
  const buf = ctx.createBuffer(1, total || 1, rate)
  buf.copyToChannel(pcm, 0)
  const src = ctx.createBufferSource()
  src.buffer = buf
  src.connect(ctx.destination)
  src.start()
  const out = (await ctx.startRendering()).getChannelData(0)
  const view = new DataView(new ArrayBuffer(44 + out.length * 2))
  const str = (o: number, s: string) => {
    for (let i = 0; i < s.length; i++) view.setUint8(o + i, s.charCodeAt(i))
  }
  str(0, 'RIFF')
  view.setUint32(4, 36 + out.length * 2, true)
  str(8, 'WAVE')
  str(12, 'fmt ')
  view.setUint32(16, 16, true)
  view.setUint16(20, 1, true)
  view.setUint16(22, 1, true)
  view.setUint32(24, TARGET_RATE, true)
  view.setUint32(28, TARGET_RATE * 2, true)
  view.setUint16(32, 2, true)
  view.setUint16(34, 16, true)
  str(36, 'data')
  view.setUint32(40, out.length * 2, true)
  for (let i = 0; i < out.length; i++) {
    const s = Math.max(-1, Math.min(1, out[i]))
    view.setInt16(44 + i * 2, s < 0 ? s * 0x8000 : s * 0x7fff, true)
  }
  return view.buffer
}

type Api = NonNullable<Window['hostDictate']>

/** one recording: words so far every LOOK_MS, the final text from `stop` */
class Recording {
  private stream: MediaStream | null = null
  private ctx: AudioContext | null = null
  private proc: ScriptProcessorNode | null = null
  private chunks: Float32Array[] = []
  private levels: number[] = []
  private loudest = 0
  private kept: string[] = []
  private from = 0
  private tail = ''
  private looking: Promise<void> | null = null
  private timer: ReturnType<typeof setInterval> | undefined
  private over = false

  constructor(
    private api: Api,
    private partial: (text: string) => void,
  ) {}

  async start(): Promise<void> {
    const stream = await navigator.mediaDevices.getUserMedia({
      audio: { channelCount: 1, echoCancellation: true, noiseSuppression: true, autoGainControl: true },
    })
    if (this.over) {
      stream.getTracks().forEach((t) => t.stop())
      return
    }
    const ctx = new AudioContext()
    const src = ctx.createMediaStreamSource(stream)
    const proc = ctx.createScriptProcessor(4096, 1, 1)
    proc.onaudioprocess = (e) => {
      const c = new Float32Array(e.inputBuffer.getChannelData(0))
      let sum = 0
      for (let i = 0; i < c.length; i++) sum += c[i] * c[i]
      const rms = Math.sqrt(sum / c.length)
      this.chunks.push(c)
      this.levels.push(rms)
      this.loudest = Math.max(this.loudest, rms)
    }
    const mute = ctx.createGain()
    mute.gain.value = 0
    src.connect(proc)
    proc.connect(mute).connect(ctx.destination)
    this.stream = stream
    this.ctx = ctx
    this.proc = proc
    this.timer = setInterval(() => {
      if (!this.looking)
        this.looking = this.look().finally(() => {
          this.looking = null
        })
    }, LOOK_MS)
  }

  async stop(): Promise<string> {
    const rate = this.ctx?.sampleRate ?? 48_000
    this.end()
    await this.looking
    const rest = this.chunks.slice(this.from)
    const seconds = rest.reduce((n, c) => n + c.length, 0) / rate
    const last = seconds >= 0.25 ? await this.decode(rest, rate) : ''
    return joinText([...this.kept, last])
  }

  cancel(): void {
    this.end()
  }

  private async look(): Promise<void> {
    const rate = this.ctx?.sampleRate
    if (!rate || this.over) return
    const upto = this.chunks.length
    const rest = this.chunks.slice(this.from, upto)
    const seconds = rest.reduce((n, c) => n + c.length, 0) / rate
    if (seconds < 0.5) return
    const keep =
      seconds >= KEEP_AFTER_S &&
      pauseEnd(this.levels.slice(this.from, upto), rest[0].length / rate, this.loudest)
    const text = await this.decode(rest, rate).catch(() => null)
    if (text === null || this.over) return
    if (keep) {
      this.kept.push(text)
      this.from = upto
      this.tail = ''
    } else this.tail = text
    this.partial(joinText([...this.kept, this.tail]))
  }

  private async decode(chunks: Float32Array[], rate: number): Promise<string> {
    const r = await this.api.transcribe(await toWav(chunks, rate))
    if (!r.ok) throw new Error(r.error)
    return r.value.trim()
  }

  private end(): void {
    this.over = true
    clearInterval(this.timer)
    if (this.proc) this.proc.onaudioprocess = null
    this.stream?.getTracks().forEach((t) => t.stop())
    this.ctx?.close().catch(() => undefined)
    this.stream = null
    this.ctx = null
    this.proc = null
  }
}

/** what the editor needs of a recording (tests give it a fake one) */
export interface Recorder {
  start(): Promise<void>
  stop(): Promise<string>
  cancel(): void
}
let record = (api: Api, partial: (text: string) => void): Recorder => new Recording(api, partial)
/** for tests: record with something else than the mic */
export function recordWith(f: typeof record): void {
  record = f
}

// ---- the editor side

interface Live {
  at: number
  text: string
  phase: 'listening' | 'finishing'
}

export const hostDictateKey = new PluginKey<Live | null>('hostDictate')

const host = () => (typeof window === 'undefined' ? undefined : window.hostDictate)

/** the newest words, so a long dictation stays on its line */
const tail = (t: string, max = 80) =>
  t.length > max ? `…${t.slice(t.length - max).replace(/^\S*\s/, '')}` : t

function widget(l: Live) {
  const el = document.createElement('span')
  el.className = `doc-host-dictate-widget ${l.phase}`
  el.setAttribute('aria-hidden', 'true')
  el.contentEditable = 'false'
  el.dataset.dictation = tail(l.text)
  return el
}

export const HostDictateExtension = Extension.create({
  name: 'hostDictate',
  // ahead of host-suggest (1002) and autocorrect (1001): Space and Esc are ours while dictating
  priority: 1003,

  addProseMirrorPlugins() {
    const found = host()
    if (!found) return []
    const api: Api = found
    let hold: { timer: ReturnType<typeof setTimeout>; at: number } | null = null
    let rec: Recorder | null = null
    let seq = 0

    const set = (view: EditorView, l: Live | null) => {
      if (!view.isDestroyed)
        view.dispatch(view.state.tr.setMeta(hostDictateKey, { set: l }).setMeta('addToHistory', false))
    }
    const live = (view: EditorView) => hostDictateKey.getState(view.state)
    const cancelHold = () => {
      if (hold) clearTimeout(hold.timer)
      hold = null
    }

    function begin(view: EditorView, at: number) {
      const id = ++seq
      set(view, { at, text: '', phase: 'listening' })
      void api.warm().catch(() => undefined)
      rec = record(api, (text) => {
        const l = live(view)
        if (l && id === seq) set(view, { ...l, text })
      })
      rec.start().catch(() => {
        if (id !== seq) return
        rec = null
        set(view, null)
      })
    }

    async function end(view: EditorView, insert: boolean) {
      const r = rec
      const l = live(view)
      rec = null
      if (!r || !l) return set(view, null)
      if (!insert) {
        r.cancel()
        seq++
        return set(view, null)
      }
      const id = seq
      set(view, { ...l, phase: 'finishing' })
      const text = await r.stop().catch(() => '')
      if (id !== seq || view.isDestroyed) return
      const now = live(view)
      if (!now || !text) return set(view, null)
      const at = Math.min(now.at, view.state.doc.content.size)
      const $at = view.state.doc.resolve(at)
      const before = $at.parent.textBetween(0, $at.parentOffset, ' ', ' ')
      const after = $at.parent.textBetween($at.parentOffset, $at.parent.content.size, ' ', ' ')
      // one undo step of its own; the marks at the spot carry over; track changes sees an ordinary insertion
      const tr = closeHistory(view.state.tr)
        .insertText(spaced(before, text, after), at)
        .setMeta(hostDictateKey, { set: null })
      view.dispatch(tr.scrollIntoView())
      view.dispatch(closeHistory(view.state.tr))
    }

    return [
      new Plugin<Live | null>({
        key: hostDictateKey,
        state: {
          init: () => null,
          apply(tr, l) {
            const meta = tr.getMeta(hostDictateKey) as { set: Live | null } | undefined
            if (meta) return meta.set
            return l && tr.docChanged ? { ...l, at: tr.mapping.map(l.at) } : l
          },
        },
        props: {
          decorations(state) {
            const l = hostDictateKey.getState(state)
            if (!l) return null
            const before = state.doc.resolve(l.at).nodeBefore?.text
            if (!before) {
              return DecorationSet.create(state.doc, [
                Decoration.widget(l.at, () => widget(l), { side: 1, key: `${l.phase}:${l.text}` }),
              ])
            }
            // the last character (whole: not half of a surrogate pair) carries the words
            const n = /[\ud800-\udbff][\udc00-\udfff]$/.test(before) ? 2 : 1
            return DecorationSet.create(state.doc, [
              Decoration.inline(l.at - n, l.at, {
                class: `doc-host-dictate ${l.phase}`,
                'data-dictation': tail(l.text),
              }),
            ])
          },
          handleKeyDown(view, e) {
            if (live(view)) {
              if (e.key === 'Escape') {
                e.preventDefault()
                e.stopPropagation()
                void end(view, false)
              }
              return true // nothing else types while dictating
            }
            if (e.key !== ' ' || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey || e.isComposing) {
              cancelHold()
              return false
            }
            if (e.repeat) return !!hold // no run of spaces while deciding
            if (!view.state.selection.empty || !view.editable) return false
            const at = view.state.selection.from
            cancelHold()
            hold = {
              at,
              timer: setTimeout(() => {
                const h = hold
                hold = null
                if (!h || view.isDestroyed || !view.hasFocus()) return
                // take back the space the key typed
                const size = view.state.doc.content.size
                if (view.state.doc.textBetween(h.at, Math.min(h.at + 1, size)) === ' ')
                  view.dispatch(view.state.tr.delete(h.at, h.at + 1).setMeta('addToHistory', false))
                begin(view, h.at)
              }, HOLD_MS),
            }
            return false // the space is typed now; it is taken back if this turns into a hold
          },
          handleDOMEvents: {
            keyup(view, e) {
              if (e.key !== ' ') return false
              if (hold) {
                cancelHold() // a tap: the space stays
                return false
              }
              if (live(view)?.phase === 'listening') {
                e.preventDefault()
                void end(view, true)
                return true
              }
              return false
            },
            blur(view) {
              cancelHold()
              if (live(view)?.phase === 'listening') void end(view, true)
              return false
            },
          },
        },
        view: () => ({
          destroy() {
            cancelHold()
            rec?.cancel()
            rec = null
            seq++
          },
        }),
      }),
    ]
  },
})
