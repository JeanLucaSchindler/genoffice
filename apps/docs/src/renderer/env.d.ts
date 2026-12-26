// Modified for autarq (https://getautarq.com), 2026: changed from the original GenOffice file. See the git history.
/// <reference types="vite/client" />

import type { DesktopApi } from '../shared/ipc'
import type { ProjectApi } from '@genoffice/project-store'

/** Suggestions offered by the app that hosts the editor (preload; editor/host-suggest.ts). Absent when there is none. */
interface HostSuggestApi {
  state(): Promise<{ on: boolean; phase: string }>
  onChanged(handler: (state: { on: boolean; phase: string }) => void): () => void
  /** the start of an answer still being written, each time longer */
  onGrowing?(handler: (part: { id: number; text: string }) => void): () => void
  complete(request: {
    id: number
    kind: 'sentence'
    context: { place: 'document'; title: string }
    text: string
  }): Promise<{ id: number; text: string; dropped?: boolean }>
  cancel(id: number): Promise<void>
  warm(request: unknown): Promise<void>
}

/** Speech to text offered by the app that hosts the editor (preload; editor/host-dictate.ts). Absent when there is none. */
interface HostDictateApi {
  warm(): Promise<unknown>
  /** a 16 kHz mono WAV in, its words out */
  transcribe(wav: ArrayBuffer): Promise<{ ok: true; value: string } | { ok: false; error: string }>
}

declare global {
  interface Window {
    hostSuggest?: HostSuggestApi
    hostDictate?: HostDictateApi
    desktop: DesktopApi
    projectApi: ProjectApi
  }
}

export {}
