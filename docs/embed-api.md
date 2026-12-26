# iframe Embed API

This project supports embedding into any web application via iframe. The recommended pattern is: **the parent system handles auth, file fetching, and upload; the iframe handles editing only.** Tokens, cookies, and business APIs stay in the parent — the editor never sees them.

A working demo is available at `/embed-demo.html` (includes sha256 logging for debugging).

---

## Embedding the editor

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1"
  style="width: 100%; height: 720px; border: 0"
></iframe>
```

> The editor lives at `/editor`; the homepage `/` is a static landing page. Older links to `/?embed=1`, `/?src=`, `/?file=` and `/?new=` still work -- `/` redirects them to `/editor` with the same query.

Commands are accepted only from the immediate parent window. Without
`embedOrigin`, the first accepted parent command fixes the origin for the lifetime
of the editor page; later commands from a different origin are ignored.
To restrict messages to a specific origin from startup, add `embedOrigin`:

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1&embedOrigin=https://your-system.example.com"
></iframe>
```

---

## Sending commands

Include an `id` on each command to match it to the response:

```js
const iframe = document.getElementById('documentEditor');
const editorOrigin = 'https://your-deployment';

function sendEditorCommand(type, payload = {}) {
  const id = `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  iframe.contentWindow.postMessage({ id, type, payload }, editorOrigin);
  return id;
}

window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { id, type, payload } = event.data || {};
  if (!type?.startsWith('document:')) return;

  switch (type) {
    case 'document:ready':
      console.log('Editor ready');
      break;
    case 'document:opened':
      console.log('Opened', id, payload);
      break;
    case 'document:saved':
      console.log('Saved', payload.fileName, payload.file);
      break;
    case 'document:error':
      console.error('Error', payload.message);
      break;
  }
});
```

---

## Opening a document

### From URL

> **The URL must allow CORS.** The browser -- not a server -- fetches the file,
> so the response needs an `Access-Control-Allow-Origin` header that covers the
> page the editor runs on. Without it the request is blocked before the editor
> sees a single byte, and the same is true of `?src=` and `?file=` on the URL.
> This is the single most common thing to get wrong when integrating: if a file
> opens when you download it by hand but not through the editor, check the
> response headers first. Cross-origin redirects have to keep the header too.
> When you cannot add it (a third-party host, a signed URL, anything behind
> auth), fetch the file in the parent page and pass the bytes with
> `document:open-buffer` instead.

Remote URL downloads are limited to **100 MiB of decoded response data** and
**60 seconds**, including the response body. Download larger files separately
and open them with `document:open-file` or `document:open-buffer`. These limits
apply to URL downloads, not local file opens.

A failed, timed-out or superseded URL open returns `document:error` for its
request ID. Opening another document cancels the older download; late responses
and pending conversions cannot replace the newer editor. Encoded `filename*`
response headers take precedence over `filename`.

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/files/demo.xlsx',
  fileName: 'demo.xlsx',
  readonly: false,
});
```

If the URL requires auth headers, pass `fetchOptions`. For protected files it is preferable to fetch in the parent system and pass the binary:

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/api/files/1',
  fileName: 'demo.xlsx',
  fetchOptions: { headers: { Authorization: `Bearer ${token}` } },
});
```

### From a file picker

```js
const input = document.createElement('input');
input.type = 'file';
input.accept = '.xlsx,.xls,.csv,.docx,.doc,.pptx,.ppt';
input.onchange = () => {
  sendEditorCommand('document:open-file', { file: input.files[0], readonly: false });
};
input.click();
```

### From an authenticated fetch (recommended for protected files)

```js
const response = await fetch('/api/files/1', {
  headers: { Authorization: `Bearer ${token}` },
});
const buffer = await response.arrayBuffer();
sendEditorCommand('document:open-buffer', { fileName: 'demo.xlsx', buffer, readonly: false });
```

---

## Read-only mode

Set at open time via the `readonly` field, or toggle at any time:

```js
sendEditorCommand('document:set-readonly', { readonly: true });
```

In read-only mode, editing is disabled. Export still works: `document:save`
returns the current bytes via `document:saved` (read-only blocks edits, not
downloads). The File tab's download control inside an embed iframe also
triggers a local download when the host has not armed a `document:save`.

---

## Saving and uploading

The save command exports the current document and returns a `File` via `document:saved`. Default format is the open document's own format (a `.docx` saves as DOCX, a `.csv` as CSV, ...); pass `targetExt` to change it.

```js
sendEditorCommand('document:save', { targetExt: 'XLSX' }); // XLSX, DOCX, PPTX, CSV
```

By default the command waits for the editor to return the **edited** file. If it times out, `document:error` is returned — this prevents accidentally uploading the original unchanged file. To opt in to returning the original on timeout:

```js
sendEditorCommand('document:save', { targetExt: 'XLSX', returnOriginalOnTimeout: true });
```

Upload from the parent:

```js
window.addEventListener('message', async (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type !== 'document:saved') return;

  await fetch('/api/files/1', {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}` },
    body: payload.file,
  });
});
```

> **Note:** Do not rely on `file.size` alone to detect changes. `.xlsx` is a zip archive — a minor edit can produce the exact same byte count. The built-in `/embed-demo.html` logs a `sha256` hash on every save for easier debugging.

---

## Query current state

```js
sendEditorCommand('document:get-state');
// Response: { type: 'document:state', payload: { readonly: false, hasDocument: true, dirty: false } }
```

---

## Tracking unsaved changes

The editor tells the parent whether the open document has edits the parent does not hold yet, so the parent can save when it matters (switching documents, an idle timer, closing its own page) without exporting documents nobody touched.

```js
window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type === 'document:dirty-changed') {
    console.log(payload.dirty ? 'Unsaved changes' : 'Everything saved');
  }
});
```

- `document:dirty-changed` is pushed when the flag flips, not on every keystroke: `{ dirty: true }` after the first edit, `{ dirty: false }` once a `document:save` covered every edit (or undo went back to the saved state).
- A successful `document:save` clears the flag: the parent now holds the bytes. Edits made while the export was running are not in those bytes, so they keep the document dirty -- check `payload.dirty` on `document:saved` and save again when it is `true`.
- If the upload on the parent side fails, the editor cannot know: keep your own "needs saving" state until the upload succeeds.
- `document:save` with `returnOriginalOnTimeout: true` never clears the flag, since the file returned on timeout may be the original.
- Opening another document resets the flag to `false`.

A save-on-idle loop for the parent could look like this:

```js
let idleTimer;
window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type === 'document:dirty-changed' && payload.dirty) {
    clearTimeout(idleTimer);
    idleTimer = setTimeout(() => sendEditorCommand('document:save'), 30_000);
  }
  if (type === 'document:saved' && payload.dirty) {
    // Edits landed during the export: they still need a save.
    clearTimeout(idleTimer);
    idleTimer = setTimeout(() => sendEditorCommand('document:save'), 30_000);
  }
});
```

---

## Message reference

| Direction       | Type                        | Description                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| --------------- | --------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| parent → iframe | `document:open-url`         | Open document from URL                                                                                                                                                                                                                                                                                                                                                                                                                             |
| parent → iframe | `document:open-file`        | Open document from `File` / `Blob`                                                                                                                                                                                                                                                                                                                                                                                                                 |
| parent → iframe | `document:open-buffer`      | Open document from `ArrayBuffer` / `Uint8Array`                                                                                                                                                                                                                                                                                                                                                                                                    |
| parent → iframe | `document:set-readonly`     | Set read-only or editable                                                                                                                                                                                                                                                                                                                                                                                                                          |
| parent → iframe | `document:save`             | Save and return `File`                                                                                                                                                                                                                                                                                                                                                                                                                             |
| parent → iframe | `document:get-state`        | Query current state                                                                                                                                                                                                                                                                                                                                                                                                                                |
| iframe → parent | `document:ready`            | Editor initialised (`{ hostBar: true, hostPiece: true, hostModule: true, hostComments: true, sheetContext: true, sheetValidations: true, sheetImport: true, sheetSelect: true, sheetSelectCell: true, contextChecked: true, writesReadOnly: true }`)                                                                                                                                                                                               |
| iframe → parent | `document:opened`           | Document opened                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| iframe → parent | `document:readonly-changed` | Read-only state changed                                                                                                                                                                                                                                                                                                                                                                                                                            |
| iframe → parent | `document:saved`            | Save complete, file returned (with `dirty`)                                                                                                                                                                                                                                                                                                                                                                                                        |
| iframe → parent | `document:dirty-changed`    | Unsaved-changes flag flipped (`{ dirty }`)                                                                                                                                                                                                                                                                                                                                                                                                         |
| iframe → parent | `document:open-failed`      | The file did not load after `document:opened` (`{ message }`)                                                                                                                                                                                                                                                                                                                                                                                      |
| iframe → parent | `document:state`            | Current state response                                                                                                                                                                                                                                                                                                                                                                                                                             |
| iframe → parent | `document:error`            | Operation failed                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| parent → iframe | `host:status`               | Host save state shown after the file name (`{ state: 'saved' \| 'saving' \| 'waiting' }`)                                                                                                                                                                                                                                                                                                                                                          |
| parent → iframe | `host:views`                | Host views, as a selector in the tab row (`{ items: [{ id, label }], current }`)                                                                                                                                                                                                                                                                                                                                                                   |
| parent → iframe | `host:piece`                | Host file state and action, right of the title row (`{ status: { label, tone } \| null, action: { id, label, disabled?, busy? } \| null }`)                                                                                                                                                                                                                                                                                                        |
| parent → iframe | `host:module`               | Host module, right of the title row instead of `host:piece` (`{ selectors: [{ id, label, items: [{ id, label }], current }], actions: [{ id, label, tone: 'primary' \| 'default', disabled?, busy?, hint? }], menu: { label, items: [{ id, label, disabled?, hint? } \| { separator: true }] } \| null }`, or `null` to remove it; `hint` is a one-sentence tooltip, such as why an action is disabled)                                            |
| iframe → parent | `host:action`               | Host action clicked (`{ id: 'retry' }`, the `host:piece` or `host:module` action id, or `{ id, context }` for a context menu entry)                                                                                                                                                                                                                                                                                                                |
| iframe → parent | `host:view`                 | Host view chosen (`{ id }`)                                                                                                                                                                                                                                                                                                                                                                                                                        |
| iframe → parent | `host:select`               | Module selector item chosen (`{ id: selectorId, value: itemId }`)                                                                                                                                                                                                                                                                                                                                                                                  |
| iframe → parent | `sheet:context`             | Right-click on a bound workbook (`{ requestId, feuille, lignes, colonnes }`, or `{ requestId, feuille, onglet: true }` on a sheet tab; `null` for an id Grolot does not know yet)                                                                                                                                                                                                                                                                  |
| parent → iframe | `host:context-items`        | Entries put at the top of that context menu (`{ requestId, items: [{ id, label, disabled?, checked?, children? } \| { separator: true }] }`; `checked: true` shows the editor's own check mark before the label, other entries keep the same indent); after 300 ms without an answer the editor menu opens alone                                                                                                                                   |
| parent → iframe | `host:comments`             | Complete set of Grolot comment threads, shown as editor comments on their cells (`{ fils: [{ id, feuille, ligne, colonne, auteur, date, texte, resolu, reponses: [{ id, auteur, date, texte }] }] }`, Grolot ids; a missing thread is removed, the same set changes nothing)                                                                                                                                                                       |
| iframe → parent | `sheet:comment-reply`       | Reply written on a Grolot thread (`{ fil, texte }`), shown at once until the next `host:comments`                                                                                                                                                                                                                                                                                                                                                  |
| iframe → parent | `sheet:comment-resolve`     | Grolot thread resolved or reopened (`{ fil, resolu }`), shown at once until the next `host:comments`                                                                                                                                                                                                                                                                                                                                               |
| parent → iframe | `sheet:import`              | Add the sheets of a local file after the bound workbook's sheets (`{ bytes: Uint8Array \| ArrayBuffer, fileName }`, `.xlsx`, `.xls` or `.ods`): read by the editor's converter, named as in the file (` (2)`, ` (3)`… when the name is taken, formulas between them follow), sent through `sheet:changes` like sheets the user pasted (`feuille.creer`, then rows, columns and cells), the first one opened (`sheet:shown`); one undo removes them |
| iframe → parent | `sheet:imported`            | Import done, same `id` (`{ feuilles: [id…] }`, Grolot ids of the added sheets)                                                                                                                                                                                                                                                                                                                                                                     |
| iframe → parent | `sheet:import:error`        | Nothing added, same `id` (`{ message }`, in French: `Fichier illisible.`, `Format non pris en charge.`, `Classeur en lecture seule.`, `Classeur protégé.`, `Aucun classeur ouvert.`, `Import interrompu.`)                                                                                                                                                                                                                                         |
| parent → iframe | `sheet:select`              | Open a bound sheet and select whole rows (`{ feuille, lignes: [id…], colonne? }`, Grolot ids; one range per run of rows, the first one active and scrolled into view; unknown ids ignored); with a `colonne` id the sheet knows, only the cells of that column in those rows (unknown column: whole rows); nothing is written, no `sheet:shown` echo                                                                                               |
| iframe → parent | `sheet:selected`            | Selection done, same `id` (`{ lignes: [id…], colonne }`, the rows found, and the column selected or `null` for whole rows)                                                                                                                                                                                                                                                                                                                         |
| iframe → parent | `sheet:select:error`        | No known row (or unknown sheet): nothing moves, same `id` (`{ message: 'Aucune ligne trouvée.' }`)                                                                                                                                                                                                                                                                                                                                                 |
