import { Extension } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { ReplaceStep } from '@tiptap/pm/transform'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import { autoCompleteKey } from './autocorrect'

/**
 * Suggestions from the app that hosts this editor: grey text after the caret that
 * Tab takes, Ctrl+Right takes a word of, and Esc hides. The host owns the model
 * and the setting; with no `window.hostSuggest` (the editor on its own) nothing here
 * runs. The suggestion is a pseudo-element of an inline decoration on the last
 * character before the caret: no node of its own (a widget at the end of a line makes
 * ProseMirror add a trailing <br>, which a line measurement would see), so it is never
 * in the document, in a text node, in saved or exported text, or in any measurement.
 *
 * It takes no room, so it can't wrap: the words that fit on the line are shown, and the
 * rest follows once they are taken. When not even one word fits, it is drawn at the start
 * of the next line, if nothing is written there. The host may send a suggestion in steps,
 * each a longer start of the whole.
 */

const DELAY = 200
const MIN_TYPED = 3
const RECENT = 4000

// ---- decisions that need no editor (the host app has the same few lines for its other places)

export interface Caret {
  empty: boolean
  atEnd: boolean
  /** what is typed in this paragraph before the caret */
  typed: string
  composing: boolean
  editable: boolean
}

export const canAsk = (c: Caret) =>
  c.empty && c.atEnd && c.editable && !c.composing && c.typed.trim().length >= MIN_TYPED

/** what is left of `suggestion` after `typed` was typed at its start; null when the typing goes another way */
export function shrink(suggestion: string, typed: string): string | null {
  if (!typed || !suggestion.startsWith(typed)) return null
  return suggestion.slice(typed.length)
}

/** the first word with the space before it and the punctuation after it */
export const firstWord = (s: string) => /^\s*\S+/.exec(s)?.[0] ?? s

export const isWordKey = (
  e: { key: string; ctrlKey: boolean; metaKey: boolean; altKey: boolean; shiftKey: boolean },
  mac: boolean,
) =>
  e.key === 'ArrowRight' &&
  !e.altKey &&
  !e.shiftKey &&
  (mac ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey)

/** the whole words at the start of `text` that are at most `room` wide; a width of 0 is unknown and counts as fitting */
export function fitWords(text: string, room: number, width: (s: string) => number): string {
  if (width(text) <= room) return text
  let shown = ''
  for (const m of text.matchAll(/\s*\S+/g)) {
    const next = text.slice(0, m.index + m[0].length)
    if (width(next) > room) break
    shown = next
  }
  return shown
}

/**
 * The paragraphs before the caret, the last `max` characters of them. Walks back
 * from the caret's block, so a long document is never read whole.
 */
export function recentText(doc: PmNode, from: number, max = RECENT): string {
  const $from = doc.resolve(from)
  if ($from.depth === 0) return ''
  const own = doc.textBetween($from.before(1), from, '\n\n', '\n')
  const parts = [own]
  let total = own.length
  for (let i = $from.index(0) - 1; i >= 0 && total < max; i--) {
    const child = doc.child(i)
    const size = child.content.size
    const text = child.textBetween(Math.max(0, size - max * 4), size, '\n\n', '\n')
    parts.unshift(text)
    total += text.length + 2
  }
  const all = parts.join('\n\n')
  return all.length > max ? all.slice(all.length - max).replace(/^\S*\s?/, '') : all
}

/** the first heading or title-styled paragraph, else the file's name without its extension, else '' */
export function documentTitle(doc: PmNode, fileName: string): string {
  const n = Math.min(doc.childCount, 100)
  for (let i = 0; i < n; i++) {
    const child = doc.child(i)
    const named = child.type.name === 'docHeading' || child.attrs?.styleId === 'Title'
    const text = named ? child.textContent.trim() : ''
    if (text) return text.slice(0, 120)
  }
  return fileName.replace(/\.[^./\\]+$/, '').trim()
}

// ---- the editor side

interface Ghost {
  /** what is shown now, and what comes after it */
  text: string
  rest: string
  at: number
  /** what was typed or accepted of the suggestion so far */
  taken: string
  /** drawn at the start of the next line: how far left of and below the caret, in px */
  below?: { x: number; y: number }
}

export const hostSuggestKey = new PluginKey<Ghost | null>('hostSuggest')

const mac = typeof navigator !== 'undefined' && /^Mac/i.test(navigator.platform)
// marks the caret may not be in: fields, comments, deleted text, links
const NOT_IN_MARK = new Set([
  'comment',
  'del',
  'instrField',
  'refField',
  'ctrlCheckbox',
  'link',
  'docSym',
])
const BLOCKS = new Set(['docParagraph', 'docHeading'])

const host = () => (typeof window === 'undefined' ? undefined : window.hostSuggest)
let ids = 0

function fileName(): string {
  const t = typeof document === 'undefined' ? '' : document.title
  return t === 'GenOffice Docs' ? '' : t
}

/** the element holding the text before the caret, and its computed style */
function caretText(view: EditorView, at: number): { el: Element; cs: CSSStyleDeclaration } | null {
  try {
    const { node, offset } = view.domAtPos(at, -1)
    let el: Node | null = node.nodeType === 3 ? node : (node.childNodes[offset - 1] ?? node)
    while (el && el.nodeType !== 1) el = el.parentNode
    return el ? { el: el as Element, cs: getComputedStyle(el as Element) } : null
  } catch {
    return null
  }
}

function measure(text: string, cs: CSSStyleDeclaration): number {
  try {
    const ctx = document.createElement('canvas').getContext('2d')
    if (!ctx) return 0
    ctx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`
    return ctx.measureText(text).width
  } catch {
    return 0
  }
}

/** is there nothing written under the paragraph the caret is in? */
function freeBelow(doc: PmNode, at: number): boolean {
  const $at = doc.resolve(at)
  if ($at.depth !== 1) return false // a table cell, a text box: what is below is not known
  const next = doc.maybeChild($at.index(0) + 1)
  return !next || (next.isTextblock && next.content.size === 0)
}

/** which part of `all` can be shown after the caret, and where; null: none of it. What can't be measured fits. */
function place(
  view: EditorView,
  at: number,
  all: string,
): Pick<Ghost, 'text' | 'rest' | 'below'> | null {
  const whole = { text: all, rest: '', below: undefined }
  const here = caretText(view, at)
  const block = view.nodeDOM(view.state.doc.resolve(at).before()) as HTMLElement | null
  if (!here || !block?.getBoundingClientRect) return whole
  const cs = here.cs
  const b = getComputedStyle(block)
  // rectangles are in zoomed px (the page's CSS zoom), computed styles are not
  const zoom = (block as { currentCSSZoom?: number }).currentCSSZoom || 1
  const box = block.getBoundingClientRect()
  const right = box.right - (parseFloat(b.paddingRight) + parseFloat(b.borderRightWidth)) * zoom
  const x = view.coordsAtPos(at).left
  if (!Number.isFinite(right - x) || right === 0) return whole
  const width = (s: string) => measure(s, cs) * zoom
  const text = fitWords(all, right - x - 1, width)
  if (text) return { text, rest: all.slice(text.length), below: undefined }
  if (!/^\s/.test(all) || !freeBelow(view.state.doc, at)) return null
  const left = box.left + (parseFloat(b.paddingLeft) + parseFloat(b.borderLeftWidth)) * zoom
  const line = fitWords(all, right - left - 1, (s) => width(s.trimStart()))
  if (!line) return null
  const y = parseFloat(b.lineHeight) || parseFloat(cs.fontSize) * 1.2
  return { text: line, rest: all.slice(line.length), below: { x: (left - x) / zoom, y } }
}

const eligible = (view: EditorView): boolean => {
  const { $from, empty } = view.state.selection
  if (!empty || !BLOCKS.has($from.parent.type.name) || !$from.nodeBefore?.isText) return false
  for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === 'docProtected') return false
  if ($from.marks().some((m) => NOT_IN_MARK.has(m.type.name))) return false
  const block = view.nodeDOM($from.before()) as HTMLElement | null
  if (!block?.nodeType) return true
  const cs = getComputedStyle(block)
  return cs.direction !== 'rtl' && (cs.writingMode || 'horizontal-tb') === 'horizontal-tb'
}

export const HostSuggestExtension = Extension.create({
  name: 'hostSuggest',
  // ahead of autocorrect (1001), which owns Tab
  priority: 1002,

  addProseMirrorPlugins() {
    const found = host()
    if (!found) return []
    const api: NonNullable<typeof found> = found // (a const of its own: the functions below don't keep the check)
    let on = false
    let timer: ReturnType<typeof setTimeout> | undefined
    let live: number | null = null
    let seq = 0
    let warmed = false
    let quiet = false // after Esc, an undo or an accept: nothing new until the next key

    const set = (view: EditorView, g: Ghost | null) =>
      view.dispatch(
        view.state.tr.setMeta(hostSuggestKey, { set: g }).setMeta('addToHistory', false),
      )

    const cancel = () => {
      clearTimeout(timer)
      seq++
      if (live !== null) void api.cancel(live)
      live = null
    }

    function take(view: EditorView, text: string) {
      const g = hostSuggestKey.getState(view.state)
      if (!g) return
      const rest = g.text.slice(text.length) + g.rest
      quiet = !rest // before the dispatch: it calls refresh, which would ask again
      // one undo step of its own; the marks at the caret carry over; track changes sees an ordinary insertion
      const tr = closeHistory(view.state.tr).insertText(text, g.at)
      view.dispatch(
        tr.setMeta(hostSuggestKey, {
          set: rest
            ? {
                ...g,
                text: g.text.slice(text.length),
                at: g.at + text.length,
                taken: g.taken + text,
              }
            : null,
        }),
      )
      view.dispatch(closeHistory(view.state.tr))
    }

    /** show as much of `all` as there is room for, from `at` on */
    function show(view: EditorView, all: string, at: number, taken: string) {
      const old = hostSuggestKey.getState(view.state)
      const put = place(view, at, all)
      if (!put) {
        cancel()
        if (old) set(view, null)
        return
      }
      const same =
        old &&
        old.text === put.text &&
        old.rest === put.rest &&
        old.below?.x === put.below?.x &&
        old.below?.y === put.below?.y
      if (!same) set(view, { ...put, at, taken })
    }

    function refresh(view: EditorView) {
      const g = hostSuggestKey.getState(view.state)
      if (g) {
        // taken in part or typed along: there may be room for more of it, and more may be on its way
        show(view, g.text + g.rest, g.at, g.taken)
        return
      }
      cancel()
      if (!on || quiet || !view.editable || !view.hasFocus()) return
      if (autoCompleteKey.getState(view.state)) return // the AutoText tip is showing: it has the keys
      const { selection } = view.state
      if (!warmed) {
        // the first time in this document: the model loads and reads before the first pause
        warmed = true
        void api
          .warm({
            id: ++ids,
            kind: 'sentence',
            context: {
              place: 'document',
              title: documentTitle(view.state.doc, fileName()),
            },
            text: recentText(view.state.doc, selection.from),
          })
          .catch(() => undefined)
      }
      const $f = selection.$from
      const size = $f.parent.content.size
      const typed = size > 16 ? 'xxx' : $f.parent.textContent
      if (
        !canAsk({
          empty: selection.empty,
          atEnd: $f.parentOffset === size,
          typed,
          composing: view.composing,
          editable: view.editable,
        }) ||
        !eligible(view)
      )
        return
      const doc = view.state.doc
      const at = selection.from
      const mine = seq
      timer = setTimeout(async () => {
        const id = ++ids
        live = id
        /** `whole`: the suggestion so far, from where it began */
        const arrive = (whole: string) => {
          if (mine !== seq || view.isDestroyed || !view.hasFocus()) return
          const g = hostSuggestKey.getState(view.state)
          if (g) {
            if (whole.length > g.taken.length && whole.startsWith(g.taken))
              show(view, whole.slice(g.taken.length), g.at, g.taken)
          } else if (view.state.doc.eq(doc) && view.state.selection.from === at)
            show(view, whole, at, '')
        }
        const off = api.onGrowing?.((part) => {
          if (part.id === id && part.text) arrive(part.text)
        })
        const res = await api
          .complete({
            id,
            kind: 'sentence',
            context: { place: 'document', title: documentTitle(doc, fileName()) },
            text: recentText(doc, at),
          })
          .catch(() => null)
        off?.()
        if (live === id) live = null
        if (res?.text) arrive(res.text)
      }, DELAY)
    }

    return [
      new Plugin<Ghost | null>({
        key: hostSuggestKey,
        state: {
          init: () => null,
          apply(tr, g, _old, now) {
            const meta = tr.getMeta(hostSuggestKey) as { set: Ghost | null } | undefined
            if (meta) return meta.set
            if (!g) return null
            if (!tr.docChanged) return tr.selectionSet && now.selection.from !== g.at ? null : g
            // letters typed as the suggestion has them shrink it; anything else ends it
            const step = tr.steps[0]
            if (
              tr.steps.length === 1 &&
              step instanceof ReplaceStep &&
              step.from === g.at &&
              step.to === g.at
            ) {
              const typed = step.slice.content.textBetween(0, step.slice.content.size)
              if (shrink(g.text + g.rest, typed))
                return {
                  ...g,
                  text: g.text.slice(typed.length),
                  rest: g.rest.slice(Math.max(0, typed.length - g.text.length)),
                  at: g.at + typed.length,
                  taken: g.taken + typed,
                }
            }
            return null
          },
        },
        props: {
          decorations(state) {
            const g = hostSuggestKey.getState(state)
            const before = g && state.doc.resolve(g.at).nodeBefore?.text
            if (!g?.text || !before) return null
            // the last character (whole: not half of a surrogate pair) carries the text, in its own font and colour
            const n = /[\ud800-\udbff][\udc00-\udfff]$/.test(before) ? 2 : 1
            return DecorationSet.create(state.doc, [
              Decoration.inline(g.at - n, g.at, {
                class: g.below ? 'doc-host-suggest doc-host-suggest-below' : 'doc-host-suggest',
                'data-suggestion': g.below ? g.text.trimStart() : g.text,
                ...(g.below && {
                  style: `--suggest-x: ${g.below.x}px; --suggest-y: ${g.below.y}px`,
                }),
              }),
            ])
          },
          handleKeyDown(view, e) {
            if (e.isComposing) return false
            const g = hostSuggestKey.getState(view.state)
            if (g?.text) {
              const plain = !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey
              if (e.key === 'Tab' && plain) {
                take(view, g.text)
                return true
              }
              if (isWordKey(e, mac)) {
                take(view, firstWord(g.text))
                return true
              }
              if (e.key === 'Escape') {
                e.stopPropagation()
                cancel()
                set(view, null)
                quiet = true
                return true
              }
            }
            if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') quiet = true
            else if (
              e.key.length === 1 ||
              e.key === 'Backspace' ||
              e.key === 'Delete' ||
              e.key === 'Enter'
            )
              quiet = false
            return false
          },
          handleTextInput() {
            quiet = false
            return false
          },
          handleDOMEvents: {
            blur(view) {
              cancel()
              if (hostSuggestKey.getState(view.state)) set(view, null)
              return false
            },
            focus(view) {
              refresh(view)
              return false
            },
            compositionstart(view) {
              cancel()
              if (hostSuggestKey.getState(view.state)) set(view, null)
              return false
            },
          },
        },
        view: (view) => {
          const onResize = () => {
            cancel()
            if (hostSuggestKey.getState(view.state)) set(view, null)
          }
          window.addEventListener('resize', onResize)
          const apply = (s: { on: boolean; phase: string }) => {
            on = s.on && s.phase === 'ready'
            if (view.isDestroyed) return
            if (!on) {
              cancel()
              if (hostSuggestKey.getState(view.state)) set(view, null)
            } else refresh(view)
          }
          void api.state().then(apply, () => undefined)
          const off = api.onChanged(apply)
          return {
            update(v, prev) {
              if (prev.doc === v.state.doc && prev.selection.eq(v.state.selection)) return // our own ghost change
              refresh(v)
            },
            destroy() {
              off()
              cancel()
              window.removeEventListener('resize', onResize)
            },
          }
        },
      }),
    ]
  },
})
