// Modified for autarq (https://getautarq.com), 2026: changed from the original GenOffice file. See the git history.
/**
 * Speaker notes tests (Task 3):
 *  1. Read notes (pptx that has a notesSlide)
 *  2. Write new notes (blank deck, no notesSlide → part auto-created)
 *  3. Write to a real pptx fixture → save+reopen roundtrip
 *  4. Iron rule: notesSlide bytes of slides without written notes stay unchanged
 */
import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  createBlankPptx,
  getSlideNotes,
  openPptx,
  savePptx,
  setSlideNotes,
  insertBlankSlide,
} from '../src/index'
import { relsPathFor, resolveTarget } from '../src/zip'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

describe('speaker notes', () => {
  it('getSlideNotes returns empty string on a fresh deck without notes', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe('')
  })

  it('getSlideNotes reads back immediately after setSlideNotes', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(setSlideNotes(opened, 0, 'first line\nsecond line')).toBe(true)
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe(
      'first line\nsecond line',
    )
  })

  it('skips self-closing text runs when reading attributed text', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideNotes(opened, 0, 'placeholder')
    const slidePath = opened.deck.slides[0]!.path
    const notesRel = [...opened.archive.readRels(slidePath).values()].find((rel) =>
      rel.type.endsWith('/notesSlide'),
    )!
    const notesPath = `ppt/${notesRel.target.replace(/^\.\.\//, '')}`
    const xml = opened.archive.readText(notesPath)!
    opened.archive.entries.set(
      notesPath,
      Buffer.from(
        xml.replace(
          /<a:p>[\s\S]*?<\/a:p>/,
          '<a:p><a:r><a:rPr/><a:t/></a:r><a:r><a:rPr/><a:t xml:space="preserve">Hello world </a:t></a:r></a:p>',
        ),
      ),
    )
    expect(getSlideNotes(opened.archive, slidePath)).toBe('Hello world ')
  })
  it('replaces an empty notes-master list instead of duplicating it', async () => {
    const opened = await openPptx(await createBlankPptx())
    const presentationPath = 'ppt/presentation.xml'
    const presentation = opened.archive.readText(presentationPath)!
    opened.archive.entries.set(
      presentationPath,
      Buffer.from(
        presentation.replace('</p:sldMasterIdLst>', '</p:sldMasterIdLst><p:notesMasterIdLst/>'),
      ),
    )
    setSlideNotes(opened, 0, 'note')
    const updated = opened.archive.readText(presentationPath)!
    expect(updated.match(/<p:notesMasterIdLst\b/g)).toHaveLength(1)
    expect(updated).toMatch(
      /<p:notesMasterIdLst><p:notesMasterId r:id="rId\d+"\/><\/p:notesMasterIdLst>/,
    )
  })

  it('save → reopen persists notes (notesSlide part auto-created)', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideNotes(opened, 0, 'Introduce yourself first & special chars <test>')
    const reopened = await openPptx(await savePptx(opened))
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe(
      'Introduce yourself first & special chars <test>',
    )
    // notesSlide part is registered in [Content_Types].xml
    expect(reopened.archive.readText('[Content_Types].xml')).toContain('notesSlide+xml')
    // notesMaster has been created
    expect(reopened.archive.has('ppt/notesMasters/notesMaster1.xml')).toBe(true)
  })

  it('real pptx fixture → write notes → save+reopen correct', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    setSlideNotes(opened, 0, 'Speaker notes for the first slide')
    const reopened = await openPptx(await savePptx(opened))
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe(
      'Speaker notes for the first slide',
    )
    // Other slides' notes unmodified (no notesSlide, or original note bytes unchanged)
    if (opened.deck.slides.length > 1) {
      const slide1Before = getSlideNotes(opened.archive, opened.deck.slides[1]!.path)
      const slide1After = getSlideNotes(reopened.archive, reopened.deck.slides[1]!.path)
      expect(slide1After).toBe(slide1Before)
    }
  })

  it('clearing notes then saving: reopen returns empty string', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideNotes(opened, 0, 'temporary note')
    setSlideNotes(opened, 0, '')
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe('')
    const reopened = await openPptx(await savePptx(opened))
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe('')
  })

  it('iron rule: slides without written notes gain no notesSlide, existing notesSlide bytes unchanged', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const deck = opened.deck
    const _slidePath = deck.slides[0]!.path

    // If the fixture already has notesSlides, record the original bytes
    const notesPathBefore: string[] = []
    for (const s of deck.slides) {
      for (const rel of opened.archive.readRels(s.path).values()) {
        if (rel.type.endsWith('/notesSlide')) {
          const p = `ppt/${rel.target.replace(/^\.\.\//, '')}`
          notesPathBefore.push(p)
        }
      }
    }

    // Write notes only on page 0; leave other slides untouched
    setSlideNotes(opened, 0, 'only slide 0 changed')
    const saved = await savePptx(opened)
    const reopened = await openPptx(saved)

    // Multi-slide pptx: from slide 1 on, slides without written notes keep notesSlide bytes unchanged (or still absent)
    if (deck.slides.length > 1) {
      for (let i = 1; i < deck.slides.length; i++) {
        const sl = deck.slides[i]!
        let origNotes: string | null = null
        for (const rel of opened.archive.readRels(sl.path).values()) {
          if (rel.type.endsWith('/notesSlide')) {
            origNotes = opened.archive.readText(`ppt/${rel.target.replace(/^\.\.\//, '')}`)
          }
        }
        let afterNotes: string | null = null
        for (const rel of reopened.archive.readRels(reopened.deck.slides[i]!.path).values()) {
          if (rel.type.endsWith('/notesSlide')) {
            afterNotes = reopened.archive.readText(`ppt/${rel.target.replace(/^\.\.\//, '')}`)
          }
        }
        expect(afterNotes).toBe(origNotes)
      }
    }

    // Slide 0 notes were written correctly
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe(
      'only slide 0 changed',
    )
  })

  it('multiple slides: per-slide notes do not interfere', async () => {
    const opened = await openPptx(await createBlankPptx())
    // Insert a second slide
    insertBlankSlide(opened, 0)
    setSlideNotes(opened, 0, 'slide 0 notes')
    setSlideNotes(opened, 1, 'slide 1 notes')

    const reopened = await openPptx(await savePptx(opened))
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe('slide 0 notes')
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[1]!.path)).toBe('slide 1 notes')
  })
})

/**
 * The body placeholder was matched with type="body" only, so a deck that
 * single-quotes its attributes read as having no notes at all and gained a
 * second body shape on the next write.
 */
describe('notes body placeholder matching', () => {
  const notesPathOf = (opened: Awaited<ReturnType<typeof openPptx>>): string =>
    [...opened.archive.entries.keys()].find((p) =>
      /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(p),
    )!

  it('reads and rewrites a single-quoted body placeholder without adding a shape', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slidePath = opened.deck.slides[0]!.path
    setSlideNotes(opened, 0, 'first')
    const notesPath = notesPathOf(opened)

    const original = opened.archive.readText(notesPath)!
    const singleQuoted = original.replace(
      '<p:ph type="body" idx="1"/>',
      `<p:ph type='body' idx='1'/>`,
    )
    expect(singleQuoted).not.toBe(original)
    opened.archive.entries.set(notesPath, Buffer.from(singleQuoted))

    // the existing placeholder is found, so the notes are not reported empty
    expect(getSlideNotes(opened.archive, slidePath)).toBe('first')
    expect(setSlideNotes(opened, 0, 'second')).toBe(true)
    // and the write patched that placeholder instead of appending a second one
    expect(opened.archive.readText(notesPath)!.match(/type=["']body["']/g)).toHaveLength(1)
    expect(getSlideNotes(opened.archive, slidePath)).toBe('second')
  })

  it('adds a body shape only when the notesSlide has no placeholder at all', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slidePath = opened.deck.slides[0]!.path
    setSlideNotes(opened, 0, 'first')
    const notesPath = notesPathOf(opened)

    const stripped = opened.archive.readText(notesPath)!.replace(/<p:ph\b[^>]*\/>/g, '')
    opened.archive.entries.set(notesPath, Buffer.from(stripped))
    expect(getSlideNotes(opened.archive, slidePath)).toBe('')

    expect(setSlideNotes(opened, 0, 'added')).toBe(true)
    expect(opened.archive.readText(notesPath)!.match(/type=["']body["']/g)).toHaveLength(1)
    expect(getSlideNotes(opened.archive, slidePath)).toBe('added')
  })
})

/** PowerPoint refuses a package whose notes master shares a theme part with a slide master. */
describe('notes master theme part', () => {
  type Opened = Awaited<ReturnType<typeof openPptx>>
  const NOTES_MASTER = 'ppt/notesMasters/notesMaster1.xml'
  const themeOf = (opened: Opened, part: string): string => {
    const rel = [...opened.archive.readRels(part).values()].find((r) => r.type.endsWith('/theme'))!
    return resolveTarget(part, rel.target)
  }
  const partsIn = (opened: Opened, dir: string): string[] =>
    [...opened.archive.entries.keys()].filter((p) => p.startsWith(dir) && !p.includes('/_rels/'))
  const slideMasterTheme = (opened: Opened): string =>
    themeOf(opened, partsIn(opened, 'ppt/slideMasters/')[0]!)
  const expectOwnTheme = (opened: Opened): void => {
    const own = themeOf(opened, NOTES_MASTER)
    const source = slideMasterTheme(opened)
    expect(own).not.toBe(source)
    expect(opened.archive.readText(own)).toBe(opened.archive.readText(source))
    const overrides = opened.archive
      .readText('[Content_Types].xml')!
      .split(
        `<Override PartName="/${own}" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
      )
    expect(overrides).toHaveLength(2)
  }

  it('the first note gives the notes master a registered theme part of its own', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideNotes(opened, 0, 'first note')
    const reopened = await openPptx(await savePptx(opened))
    expectOwnTheme(reopened)
    expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe('first note')
  })

  it('copies the rels of a theme that references other parts', async () => {
    const opened = await openPptx(await createBlankPptx())
    const rels = Buffer.from('<Relationships/>')
    opened.archive.entries.set(relsPathFor(slideMasterTheme(opened)), rels)
    setSlideNotes(opened, 0, 'note')
    expect(opened.archive.readText(relsPathFor(themeOf(opened, NOTES_MASTER)))).toBe(
      '<Relationships/>',
    )
  })

  it('a second note adds neither a master nor a theme', async () => {
    const opened = await openPptx(await createBlankPptx())
    insertBlankSlide(opened, 0)
    setSlideNotes(opened, 0, 'one')
    const themes = partsIn(opened, 'ppt/theme/')
    expect(themes).toHaveLength(2)
    setSlideNotes(opened, 1, 'two')
    setSlideNotes(opened, 0, 'one again')
    expect(partsIn(opened, 'ppt/theme/')).toEqual(themes)
    expect(partsIn(opened, 'ppt/notesMasters/')).toEqual([NOTES_MASTER])
  })

  // slide 0 already has notes (overwrite path), slide 1 has none (create path)
  it.each([0, 1])(
    'repairs a deck saved with a shared theme when slide %i is written',
    async (i) => {
      const old = await openPptx(await createBlankPptx())
      insertBlankSlide(old, 0)
      setSlideNotes(old, 0, 'old note')
      const own = themeOf(old, NOTES_MASTER)
      const shared = slideMasterTheme(old)
      const relsPath = relsPathFor(NOTES_MASTER)
      const rels = old.archive.readText(relsPath)!
      old.archive.entries.set(
        relsPath,
        Buffer.from(rels.replace(own.slice(4), () => shared.slice(4))),
      )
      old.archive.entries.delete(own)
      const ct = old.archive.readText('[Content_Types].xml')!
      old.archive.entries.set(
        '[Content_Types].xml',
        Buffer.from(ct.replace(new RegExp(`<Override PartName="/${own}"[^>]*/>`), '')),
      )

      const opened = await openPptx(await savePptx(old))
      expect(themeOf(opened, NOTES_MASTER)).toBe(shared)
      setSlideNotes(opened, i, 'new note')
      const reopened = await openPptx(await savePptx(opened))
      expectOwnTheme(reopened)
      expect(partsIn(reopened, 'ppt/theme/')).toHaveLength(2)
      expect(getSlideNotes(reopened.archive, reopened.deck.slides[i]!.path)).toBe('new note')
      if (i === 1) {
        expect(getSlideNotes(reopened.archive, reopened.deck.slides[0]!.path)).toBe('old note')
      }
    },
  )
})
