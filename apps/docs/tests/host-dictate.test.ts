import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildBlankDocx, parseDocx } from '@genoffice/docx-engine'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import {
  HOLD_MS,
  hostDictateKey,
  joinText,
  pauseEnd,
  recordWith,
  spaced,
  type Recorder,
} from '../src/renderer/editor/host-dictate'

describe('host dictation decisions', () => {
  it('puts spaces where the neighbours need them', () => {
    expect(spaced('Hello', 'world', '.')).toBe(' world')
    expect(spaced('Hello ', 'world', 'again')).toBe('world ')
    expect(spaced('', 'Start', '')).toBe('Start')
  })
  it('finds a pause at the end of a stretch', () => {
    const speech = Array(20).fill(0.3)
    expect(pauseEnd([...speech, 0.01, 0.01, 0.01, 0.01, 0.01], 0.085, 0.3)).toBe(true)
    expect(pauseEnd([...speech, 0.01, 0.2, 0.01, 0.01], 0.085, 0.3)).toBe(false)
  })
  it('joins the kept stretches and the rest', () => {
    expect(joinText(['One. ', ' Two', ''])).toBe('One. Two')
  })
})

const editors: Editor[] = []

async function createEditor(paragraphs: string[]) {
  const { editorExtensions } = await import('../src/renderer/editor/extensions')
  const parsed = await parseDocx(await buildBlankDocx())
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({ element, extensions: editorExtensions })
  const doc = blocksToPmDoc(parsed.blocks) as { content?: unknown[] }
  const para = (text: string) => ({ type: 'docParagraph', content: text ? [{ type: 'text', text }] : [] })
  editor.commands.setContent({ ...doc, content: paragraphs.map(para) } as never)
  editor.view.dom.setAttribute('contenteditable', 'true')
  editors.push(editor)
  return editor
}

const textOf = (editor: Editor) => editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n')

describe('the extension', () => {
  let partial: (text: string) => void = () => undefined
  let final = 'over there'
  let cancelled = 0
  const fake = { warm: () => Promise.resolve(), transcribe: () => Promise.resolve({ ok: true as const, value: '' }) }
  recordWith((_api, p): Recorder => {
    partial = p
    return { start: () => Promise.resolve(), stop: () => Promise.resolve(final), cancel: () => void cancelled++ }
  })

  afterEach(() => {
    vi.useRealTimers()
    delete (window as { hostDictate?: unknown }).hostDictate
    while (editors.length) editors.pop()?.destroy()
    document.body.replaceChildren()
    cancelled = 0
    final = 'over there'
  })

  /** a Space keydown as the browser sends it: the editor's handler first, then the typed space */
  const spaceDown = (editor: Editor, repeat = false) => {
    const e = new KeyboardEvent('keydown', { key: ' ', bubbles: true, cancelable: true, repeat })
    const taken = editor.view.someProp('handleKeyDown', (f) => f(editor.view, e)) === true
    if (!taken && !repeat) editor.view.dispatch(editor.state.tr.insertText(' '))
    return taken
  }
  const spaceUp = (editor: Editor) =>
    editor.view.dom.dispatchEvent(new KeyboardEvent('keyup', { key: ' ', bubbles: true, cancelable: true }))
  const shown = (editor: Editor) =>
    editor.view.dom.querySelector<HTMLElement>('.doc-host-dictate, .doc-host-dictate-widget')?.dataset.dictation ?? null

  it('does nothing without a host: Space types a space', async () => {
    const editor = await createEditor(['Hello'])
    vi.useFakeTimers()
    editor.commands.focus('end')
    spaceDown(editor)
    await vi.advanceTimersByTimeAsync(HOLD_MS + 100)
    expect(hostDictateKey.getState(editor.state)).toBeUndefined()
    expect(textOf(editor)).toBe('Hello ')
  })

  it('a tap types a space', async () => {
    ;(window as { hostDictate?: unknown }).hostDictate = fake
    const editor = await createEditor(['Hello'])
    vi.useFakeTimers()
    editor.commands.focus('end')
    spaceDown(editor)
    spaceUp(editor)
    await vi.advanceTimersByTimeAsync(HOLD_MS + 100)
    expect(hostDictateKey.getState(editor.state)).toBeNull()
    expect(textOf(editor)).toBe('Hello ')
  })

  it('a hold takes the space back, shows the words outside the document, and inserts them on release', async () => {
    ;(window as { hostDictate?: unknown }).hostDictate = fake
    const editor = await createEditor(['Put it'])
    vi.useFakeTimers()
    editor.commands.focus('end')
    spaceDown(editor)
    expect(spaceDown(editor, true)).toBe(true) // no run of spaces while deciding
    await vi.advanceTimersByTimeAsync(HOLD_MS + 10)
    expect(textOf(editor)).toBe('Put it')
    expect(hostDictateKey.getState(editor.state)?.phase).toBe('listening')
    partial('over')
    expect(shown(editor)).toBe('over')
    expect(editor.getText()).not.toContain('over')
    spaceUp(editor)
    await vi.advanceTimersByTimeAsync(10)
    expect(textOf(editor)).toBe('Put it over there')
    expect(hostDictateKey.getState(editor.state)).toBeNull()
    editor.commands.undo()
    expect(textOf(editor)).toBe('Put it')
  })

  it('Esc cancels: nothing goes in', async () => {
    ;(window as { hostDictate?: unknown }).hostDictate = fake
    const editor = await createEditor([''])
    vi.useFakeTimers()
    editor.commands.focus('end')
    spaceDown(editor)
    await vi.advanceTimersByTimeAsync(HOLD_MS + 10)
    partial('never mind')
    expect(shown(editor)).toBe('never mind') // an empty paragraph: the widget stands in
    const esc = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
    expect(editor.view.someProp('handleKeyDown', (f) => f(editor.view, esc))).toBe(true)
    await vi.advanceTimersByTimeAsync(10)
    expect(cancelled).toBe(1)
    expect(textOf(editor)).toBe('')
    expect(hostDictateKey.getState(editor.state)).toBeNull()
  })
})
