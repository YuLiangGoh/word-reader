// Dev harness: the real webview bundle in a browser, with a tiny stand-in for the
// extension host. Run: npm run dev  →  http://localhost:5318/?file=sample.docx
// (&light for a light theme, &dark for a dark page). DIR=… serves another folder.
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { extname, join } from 'node:path';
import type { Node as PMNode } from 'prosemirror-model';
import { Step } from 'prosemirror-transform';
import { DocxFile } from '../src/model/DocxFile';
import type { ToHost, ToWebview } from '../src/shared/messages';
import { schema } from '../src/shared/schema';

const root = join(__dirname, '..', '..');
const dir = process.env.DIR ?? join(root, 'test', 'fixtures');
const port = Number(process.env.PORT ?? 5318);
interface Doc { file: DocxFile; doc: PMNode; saved: PMNode; version: number; epoch: number }
const docs = new Map<string, Doc>();

async function handle(name: string, m: ToHost, paper: boolean): Promise<ToWebview[]> {
  let d = docs.get(name);
  if (!d || m.type === 'ready') {
    const file = await DocxFile.load(new Uint8Array(readFileSync(join(dir, name))));
    docs.set(name, (d = { file, doc: file.doc, saved: file.doc, version: 0, epoch: 1 }));
  }
  switch (m.type) {
    case 'ready':
      return [{ type: 'init', epoch: 1, fileName: name, readOnly: d.file.isProtected, dirty: false, settings: { paper, spellcheck: false }, payload: d.file.payload(d.doc) }];
    case 'steps':
      if (m.version !== d.version) throw new Error(`version ${m.version}, expected ${d.version}`);
      for (const s of m.steps) d.doc = Step.fromJSON(schema, s).apply(d.doc).doc!;
      d.version += m.steps.length;
      return [{ type: 'dirty', dirty: !d.doc.eq(d.saved) }];
    case 'undo':
    case 'redo':
      return [{ type: 'history', op: m.type, id: 1 }];
    case 'save':
      writeFileSync(process.env.OUT ?? join(root, 'dev', 'out', 'saved.docx'), await d.file.serialize(d.doc));
      d.saved = d.doc;
      return [{ type: 'flush', id: 1 }, { type: 'dirty', dirty: false }];
    case 'pickImage':
      return [{ type: 'image', name: 'dot.png', dataUri: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAYAAACNMs+9AAAAFUlEQVR42mNk+M9Qz0AEYBxVSF+FABJADveWkH6oAAAAAElFTkSuQmCC' }];
    default:
      return [];
  }
}

const DARK = `--vscode-editor-background:#1f1f1f;--vscode-editor-foreground:#cccccc;--vscode-descriptionForeground:#9d9d9d;--vscode-sideBar-background:#181818;
--vscode-focusBorder:#0078d4;--vscode-panel-border:#2b2b2b;--vscode-input-background:#313131;--vscode-input-foreground:#cccccc;--vscode-input-border:#3c3c3c;
--vscode-font-family:-apple-system,BlinkMacSystemFont,sans-serif;--vscode-menu-background:#1f1f1f;--vscode-menu-foreground:#cccccc;--vscode-menu-border:#454545;
--vscode-menu-selectionBackground:#0078d4;--vscode-menu-selectionForeground:#fff;--vscode-toolbar-hoverBackground:#5a5d5e50;--vscode-foreground:#cccccc;--vscode-button-background:#0078d4;`;
const LIGHT = `--vscode-editor-background:#ffffff;--vscode-editor-foreground:#3b3b3b;--vscode-descriptionForeground:#717171;--vscode-sideBar-background:#f8f8f8;
--vscode-focusBorder:#005fb8;--vscode-panel-border:#e5e5e5;--vscode-input-background:#ffffff;--vscode-input-foreground:#3b3b3b;--vscode-input-border:#cecece;
--vscode-font-family:-apple-system,BlinkMacSystemFont,sans-serif;--vscode-menu-background:#ffffff;--vscode-menu-foreground:#3b3b3b;--vscode-menu-border:#cecece;
--vscode-menu-selectionBackground:#005fb8;--vscode-menu-selectionForeground:#fff;--vscode-toolbar-hoverBackground:#b8b8b850;--vscode-foreground:#3b3b3b;--vscode-button-background:#005fb8;`;

const page = (file: string, q: URLSearchParams) => `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${file.replace(/[<&]/g, '')}</title>
<style>:root{${q.has('light') ? LIGHT : DARK}}</style><link rel="stylesheet" href="/media/styles.css"></head>
<body class="${q.has('light') ? 'vscode-light' : 'vscode-dark'}"><div id="app"></div><script>
const FILE=${JSON.stringify(file).replace(/</g, '\\u003c')};
window.sent=[];let chain=Promise.resolve();
window.acquireVsCodeApi=()=>({setState(){},getState(){},postMessage:(m)=>{sent.push(m);chain=chain.then(()=>send(m));}});
async function send(m){const r=await fetch('/msg?paper=${q.has('dark') ? 0 : 1}&file='+encodeURIComponent(FILE),{method:'POST',body:JSON.stringify(m)});
const t=await r.text();if(!r.ok){window.hostError=t;console.error('HOST',t);return;}for(const out of JSON.parse(t)) window.postMessage(out,'*');}
</script><script src="/dist/webview.js"></script></body></html>`;

createServer(async (req, res) => {
  const url = new URL(req.url!, 'http://x');
  try {
    if (url.pathname === '/msg') {
      let body = '';
      for await (const chunk of req) body += chunk;
      const out = await handle(url.searchParams.get('file')!, JSON.parse(body), url.searchParams.get('paper') === '1');
      res.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify(out));
    } else if (url.pathname === '/') {
      res.writeHead(200, { 'content-type': 'text/html' }).end(page(url.searchParams.get('file') ?? 'sample.docx', url.searchParams));
    } else if (/^\/(dist|media)\/[\w.]+$/.test(url.pathname) && existsSync(join(root, url.pathname))) {
      res.writeHead(200, { 'content-type': extname(url.pathname) === '.css' ? 'text/css' : 'text/javascript' }).end(readFileSync(join(root, url.pathname)));
    } else res.writeHead(404).end();
  } catch (e) {
    res.writeHead(500).end(String((e as Error).stack));
  }
}).listen(port, '127.0.0.1', () => console.log(`dev harness on http://localhost:${port}/?file=sample.docx`));
