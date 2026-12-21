/// <reference types="vite/client" />

import type { DesktopApi } from '../shared/ipc'
import type { ProjectApi } from '@genoffice/project-store'

/** Suggestions offered by the app that hosts the editor (preload; editor/host-suggest.ts). Absent when there is none. */
interface HostSuggestApi {
  state(): Promise<{ on: boolean; phase: string }>
  onChanged(handler: (state: { on: boolean; phase: string }) => void): () => void
  complete(request: {
    id: number
    kind: 'sentence'
    context: { place: 'document'; title: string }
    text: string
  }): Promise<{ id: number; text: string; dropped?: boolean }>
  cancel(id: number): Promise<void>
  warm(request: unknown): Promise<void>
}

declare global {
  interface Window {
    hostSuggest?: HostSuggestApi
    desktop: DesktopApi
    projectApi: ProjectApi
  }
}

export {}
