import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildBlankDocx, parseDocx } from '@genoffice/docx-engine'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import {
  canAsk,
  documentTitle,
  firstWord,
  fitWords,
  hostSuggestKey,
  isWordKey,
  recentText,
  shrink,
} from '../src/renderer/editor/host-suggest'

const caret = { empty: true, atEnd: true, typed: 'Thanks for', composing: false, editable: true }

describe('host suggestion decisions', () => {
  it('asks at the end of a paragraph with enough typed', () => {
    expect(canAsk(caret)).toBe(true)
    expect(canAsk({ ...caret, typed: 'Hi!' })).toBe(true)
  })
  it.each([
    ['a selection', { empty: false }],
    ['the middle of a line', { atEnd: false }],
    ['fewer than 3 characters', { typed: 'Hi' }],
    ['spaces only', { typed: '    ' }],
    ['a composition', { composing: true }],
    ['a read-only editor', { editable: false }],
  ])('not with %s', (_name, change) => expect(canAsk({ ...caret, ...change })).toBe(false))

  it('shrinks by the letters typed, and ends when they differ', () => {
    expect(shrink(' Angebot machen', ' Ang')).toBe('ebot machen')
    expect(shrink('frage', 'frage')).toBe('')
    expect(shrink(' Angebot', ' Ant')).toBeNull()
    expect(shrink('abc', '')).toBeNull()
  })
  it('takes a word with its space and punctuation', () => {
    expect(firstWord(' Angebot, bitte')).toBe(' Angebot,')
    expect(firstWord('frage stellen')).toBe('frage')
  })
  it('knows Ctrl+Right, or Cmd+Right on a Mac', () => {
    const key = (o: object) => ({
      key: 'ArrowRight',
      ctrlKey: false,
      metaKey: false,
      altKey: false,
      shiftKey: false,
      ...o,
    })
    expect(isWordKey(key({ ctrlKey: true }), false)).toBe(true)
    expect(isWordKey(key({ metaKey: true }), false)).toBe(false)
    expect(isWordKey(key({ metaKey: true }), true)).toBe(true)
    expect(isWordKey(key({ ctrlKey: true, shiftKey: true }), false)).toBe(false)
  })
  it('shows the words that fit on the line', () => {
    const width = (s: string) => s.length
    expect(fitWords(' as soon as possible.', 50, width)).toBe(' as soon as possible.')
    expect(fitWords(' as soon as possible.', 10, width)).toBe(' as soon')
    expect(fitWords(' as soon as possible.', 2, width)).toBe('')
    expect(fitWords(' as soon', 2, () => 0)).toBe(' as soon') // unknown width
  })
})

const editors: Editor[] = []

async function createEditor(paragraphs: string[]) {
  const { editorExtensions } = await import('../src/renderer/editor/extensions')
  const parsed = await parseDocx(await buildBlankDocx())
  const element = document.createElement('div')
  document.body.append(element) // in the page, so that it can have the focus
  const editor = new Editor({ element, extensions: editorExtensions })
  const doc = blocksToPmDoc(parsed.blocks) as { content?: unknown[] }
  const para = (text: string) => ({
    type: 'docParagraph',
    content: text ? [{ type: 'text', text }] : [],
  })
  editor.commands.setContent({ ...doc, content: paragraphs.map(para) } as never)
  editor.view.dom.setAttribute('contenteditable', 'true')
  editors.push(editor)
  return editor
}

const textOf = (editor: Editor) =>
  editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n')

describe('recentText and documentTitle', () => {
  it('reads the paragraphs before the caret, the last characters only', async () => {
    const editor = await createEditor(['first paragraph', 'x'.repeat(5000), 'caret here'])
    const end = editor.state.doc.content.size - 1
    const text = recentText(editor.state.doc, end, 100)
    expect(text.length).toBeLessThanOrEqual(100)
    expect(text.endsWith('caret here')).toBe(true)
    expect(recentText(editor.state.doc, end, 4000).startsWith('first paragraph')).toBe(false)
    expect(recentText(editor.state.doc, end, 6000)).toContain('first paragraph\n\n')
    editor.destroy()
  })
  it('does not send what comes after the caret', async () => {
    const editor = await createEditor(['one', 'two', 'three'])
    const afterOne = 1 + 'one'.length
    expect(recentText(editor.state.doc, afterOne)).toBe('one')
    editor.destroy()
  })
  it('the title: the first heading, else the file name without its extension', async () => {
    const editor = await createEditor(['plain', 'text'])
    expect(documentTitle(editor.state.doc, 'Plan 2026.docx')).toBe('Plan 2026')
    expect(documentTitle(editor.state.doc, '')).toBe('')
    editor.destroy()
  })
})

describe('the extension', () => {
  type Req = { id: number; kind: string; context: { title: string }; text: string }
  let answer = ' as possible.'
  let calls: Req[] = []
  let warmed: Req[] = []
  const handlers = new Set<(s: { on: boolean; phase: string }) => void>()
  const changed = (s: { on: boolean; phase: string }) => handlers.forEach((h) => h(s))
  const fake = {
    state: () => Promise.resolve({ on: true, phase: 'ready' }),
    onChanged: (f: (s: { on: boolean; phase: string }) => void) => {
      handlers.add(f)
      return () => handlers.delete(f)
    },
    complete: (r: Req) => {
      calls.push(r)
      return Promise.resolve({ id: r.id, text: answer })
    },
    cancel: () => Promise.resolve(),
    warm: (r: Req) => {
      warmed.push(r)
      return Promise.resolve()
    },
  }

  beforeEach(() => {
    answer = ' as possible.'
    calls = []
    warmed = []
    handlers.clear()
  })
  afterEach(() => {
    vi.useRealTimers()
    delete (window as { hostSuggest?: unknown }).hostSuggest
    while (editors.length) editors.pop()?.destroy()
    document.body.replaceChildren()
  })

  /** type at the end of the last paragraph and let the pause and the answer pass */
  async function typeAndWait(editor: Editor, text: string) {
    vi.useFakeTimers() // after the editor exists: building one waits on real timers
    editor.commands.focus('end')
    editor.view.dispatch(editor.state.tr.insertText(text))
    await vi.advanceTimersByTimeAsync(400)
  }
  const ghostText = (editor: Editor) =>
    editor.view.dom.querySelector<HTMLElement>('.doc-host-suggest')?.dataset.suggestion ?? null
  const key = (editor: Editor, k: string, mods: object = {}) => {
    const event = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...mods })
    return editor.view.someProp('handleKeyDown', (f) => f(editor.view, event)) === true
  }

  it('does nothing, and throws nothing, without a host', async () => {
    const editor = await createEditor(['Thank you for your message'])
    expect(hostSuggestKey.getState(editor.state)).toBeUndefined()
    vi.useFakeTimers()
    editor.commands.focus('end')
    editor.view.dispatch(editor.state.tr.insertText('!'))
    await vi.advanceTimersByTimeAsync(400)
    expect(ghostText(editor)).toBeNull()
  })

  it('asks after a pause with the text so far, shows the suggestion outside the document, and Tab takes it', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor([
      'Plan',
      'Thank you for your message. I will get back to you as soon',
    ])
    const before = textOf(editor)
    await typeAndWait(editor, '')
    expect(calls).toHaveLength(1)
    expect(calls[0].text).toBe('Plan\n\nThank you for your message. I will get back to you as soon')
    expect(ghostText(editor)).toBe(' as possible.')
    expect(textOf(editor)).toBe(before) // not in the document
    expect(editor.getHTML()).not.toContain('as possible')
    expect(editor.getText()).not.toContain('as possible')
    expect(key(editor, 'Tab')).toBe(true)
    expect(textOf(editor)).toBe(`${before} as possible.`)
    expect(ghostText(editor)).toBeNull()
    // and stays quiet until something is typed: the next Tab is the editor's again
    await vi.advanceTimersByTimeAsync(1000)
    expect(calls).toHaveLength(1)
    expect(ghostText(editor)).toBeNull()
  })

  it('loads the model once per document, on the first use', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor(['Plan'])
    await typeAndWait(editor, ' one')
    await typeAndWait(editor, ' two')
    expect(warmed).toHaveLength(1)
  })

  it('Tab with nothing showing is not taken', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor(['Hi'])
    editor.commands.focus('end')
    const ours = editor.state.plugins.find((p) =>
      (p as unknown as { key: string }).key.startsWith('hostSuggest'),
    )!
    const press = (k: string) =>
      ours.props.handleKeyDown?.call(
        ours,
        editor.view,
        new KeyboardEvent('keydown', { key: k }),
      ) === true
    expect(press('Tab')).toBe(false) // with none showing the keys are the editor's, as before
    expect(press('Escape')).toBe(false)
    expect(press('ArrowRight')).toBe(false)
  })

  it('Ctrl+Right takes one word, Esc hides', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor([
      'Thank you for your message. I will get back to you as soon',
    ])
    const before = textOf(editor)
    await typeAndWait(editor, '')
    expect(key(editor, 'ArrowRight', { ctrlKey: true })).toBe(true)
    expect(textOf(editor)).toBe(`${before} as`)
    expect(ghostText(editor)).toBe(' possible.')
    expect(key(editor, 'Escape')).toBe(true)
    expect(ghostText(editor)).toBeNull()
  })

  it('typing its letters shrinks it, other typing ends it', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor([
      'Thank you for your message. I will get back to you as soon',
    ])
    await typeAndWait(editor, '')
    editor.view.dispatch(editor.state.tr.insertText(' as'))
    expect(ghostText(editor)).toBe(' possible.')
    editor.view.dispatch(editor.state.tr.insertText('x'))
    expect(ghostText(editor)).toBeNull()
  })

  it('grows as the host writes it, also while its letters are typed', async () => {
    let grow: (p: { id: number; text: string }) => void = () => undefined
    let finish: (r: { id: number; text: string }) => void = () => undefined
    ;(window as { hostSuggest?: unknown }).hostSuggest = {
      ...fake,
      complete: (r: Req) => {
        calls.push(r)
        return new Promise((resolve) => (finish = resolve))
      },
      onGrowing: (f: typeof grow) => {
        grow = f
        return () => (grow = () => undefined)
      },
    }
    const editor = await createEditor(['I will get back to you as soon'])
    await typeAndWait(editor, '')
    const id = calls[0].id
    grow({ id: id + 99, text: ' something else' })
    expect(ghostText(editor)).toBeNull()
    grow({ id, text: ' as' })
    expect(ghostText(editor)).toBe(' as')
    editor.view.dispatch(editor.state.tr.insertText(' a'))
    grow({ id, text: ' as possible' })
    expect(ghostText(editor)).toBe('s possible')
    finish({ id, text: ' as possible. Thank you.' })
    await vi.advanceTimersByTimeAsync(1)
    expect(ghostText(editor)).toBe('s possible. Thank you.')
    expect(calls).toHaveLength(1)
    key(editor, 'Tab')
    expect(textOf(editor)).toBe('I will get back to you as soon as possible. Thank you.')
    expect(ghostText(editor)).toBeNull()
  })

  it('accepting is one undo step', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor([
      'Thank you for your message. I will get back to you as soon',
    ])
    const before = textOf(editor)
    await typeAndWait(editor, '')
    key(editor, 'Tab')
    expect(editor.commands.undo()).toBe(true)
    expect(textOf(editor)).toBe(before)
  })

  it('a suggestion alone changes nothing the document would save', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor([
      'Thank you for your message. I will get back to you as soon',
    ])
    const json = JSON.stringify(editor.getJSON())
    let updates = 0
    editor.on('update', () => updates++)
    await typeAndWait(editor, '')
    expect(ghostText(editor)).not.toBeNull()
    expect(updates).toBe(0)
    expect(JSON.stringify(editor.getJSON())).toBe(json)
  })

  it('asks nothing in the middle of a line, with too little typed, or when the host is off', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor(['Hi'])
    const mid = await createEditor(['Thank you for your message'])
    await typeAndWait(editor, '')
    expect(calls).toHaveLength(0) // 2 characters
    mid.commands.focus('start')
    mid.view.dispatch(mid.state.tr.insertText('x'))
    await vi.advanceTimersByTimeAsync(400)
    expect(calls).toHaveLength(0) // not at the end of the line
    changed({ on: false, phase: 'ready' })
    await typeAndWait(editor, 'ere is more text')
    expect(calls).toHaveLength(0)
  })

  it('the AutoText tip has the keys: no suggestion while it shows', async () => {
    ;(window as { hostSuggest?: unknown }).hostSuggest = fake
    const editor = await createEditor(['Decem'])
    vi.useFakeTimers()
    editor.commands.focus('end')
    const { autoCompleteKey } = await import('../src/renderer/editor/autocorrect')
    editor.view.dispatch(
      editor.state.tr.setMeta(autoCompleteKey, { from: 1, to: 6, text: 'December' }),
    )
    editor.view.dispatch(editor.state.tr.setSelection(editor.state.selection)) // an update after the tip appeared
    await vi.advanceTimersByTimeAsync(400)
    expect(calls).toHaveLength(0)
  })
})
