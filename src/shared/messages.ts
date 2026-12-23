import type { Rel } from './docxParse';
import type { StyleParts } from './styles';

export interface Comment {
  id: string;
  author: string;
  date: string;
  text: string;
  /** Id of the comment this one replies to. */
  parent?: string;
  done?: boolean;
}

/** A read-only part of the document, sent as XML and parsed by the webview. */
export interface Part {
  xml: string;
  rels: Record<string, Rel>;
}

export interface DisplaySettings {
  paper: boolean;
  spellcheck: boolean;
}

export interface DocPayload {
  /** The document as ProseMirror JSON. */
  doc: unknown;
  parts: StyleParts;
  /** Zip path → data: URI. */
  media: Record<string, string>;
  /** Relationships of the main part, for text boxes. */
  rels: Record<string, Rel>;
  header?: Part;
  footer?: Part;
  footnotes?: Part;
  endnotes?: Part;
  /** Footnote and endnote ids in the order they are referenced. */
  notes: { foot: string[]; end: string[] };
  comments: Comment[];
  warnings: string[];
}

export type ToHost =
  | { type: 'ready' }
  /** Document changes, as ProseMirror steps. `group` starts a new undo step. */
  | { type: 'steps'; epoch: number; version: number; steps: unknown[]; group: boolean }
  /** Everything typed so far has been sent. */
  | { type: 'flushed'; id: number }
  /** Reply to `resync`: the whole document. */
  | { type: 'doc'; epoch: number; doc: unknown }
  | { type: 'save' }
  | { type: 'undo' }
  | { type: 'redo' }
  | { type: 'setPaper'; on: boolean }
  | { type: 'openLink'; href: string }
  | { type: 'pickImage' }
  | { type: 'info'; message: string };

export type ToWebview =
  | { type: 'init'; epoch: number; fileName: string; readOnly: boolean; dirty: boolean; settings: DisplaySettings; payload: DocPayload }
  | { type: 'settings'; settings: DisplaySettings }
  | { type: 'dirty'; dirty: boolean }
  | { type: 'flush'; id: number }
  | { type: 'resync' }
  | { type: 'history'; op: 'undo' | 'redo'; id: number }
  | { type: 'image'; dataUri: string; name: string }
  | { type: 'command'; name: string; arg?: string };
