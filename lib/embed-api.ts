import { base64ToBytes, isInIframe, queryFlag } from 'ranuts/utils';
import { clearActiveSource } from './active-document-source';
import { clearDocumentSession } from './history/autosave';
import { beginDocumentOpen, commitDocumentOpen, isMountedDocumentOpen } from './document-open';
import { getDocmentObj, setDocmentObj } from '@ranuts/shared/store';
import { handleDocumentOperation, loadEditorApi } from './converter';
import { openDocumentFromUrl } from './document';
import { getReadonlyMode, requestSaveDocument, setReadonlyMode } from './onlyoffice-editor';
import { captureSavePoint, commitSavePoint } from './onlyoffice/save-point';
import { onDocumentOpenFailed } from './onlyoffice/open-state';
import { hasUnsavedChanges, markDocumentSaved, onUnsavedChangesChange } from './unsaved-guard';
import { PontGrolot } from './grolot/pont';
import { BarreHote } from './grolot/barre-hote';
import { GrilleBornee } from './grolot/grille';
import { InsertionGrille } from './grolot/insertion';
import { CommandesTableur } from './grolot/commandes';
import { installerAnnulationMatrices } from './grolot/annulation-matrices';
import { installerCasesSuivantes } from './grolot/cases-suivantes';
import { installerControleBoucle } from './grolot/controle-boucle';
import { installerCoupesEntreFeuilles } from './grolot/coupes-entre-feuilles';
import { installerEtenduesDeplacees } from './grolot/etendues-deplacees';
import { installerEtenduesTraversees } from './grolot/etendues-traversees';
import { installerFichesEtendues } from './grolot/fiches-etendues';
import { installerFonctionsInconnues } from './grolot/fonctions-inconnues';
import { installerFormulesPartageesDesQuePret } from './grolot/formules-partagees';
import { installerFormulesVolatiles } from './grolot/formules-volatiles';
import { installerListesSuivies } from './grolot/listes-suivies';
import { installerRecalculEtendues } from './grolot/recalcul-etendues';
import { installerRecopieMatrices } from './grolot/recopie-matrices';
import { installerSaisieEtendues } from './grolot/saisie-etendues';
import { installerRecalculTableaux } from './grolot/recalcul-tableaux';
import { nommerUtilisateur } from './grolot/annotations';
import { installerNomsCites } from './grolot/noms-cites';
import { installerPoignee } from './grolot/poignee';
import { cadre } from './grolot/editeur';
import { NomFeuille } from './grolot/nom-feuille';
import { LargeurAuto } from './grolot/largeur-auto';
import { GardeLignes } from './grolot/garde-lignes';
import { DemandesContexte } from './grolot/contexte';
import { ListeFonctions } from './grolot/liste-fonctions';
import { MenuContextuel } from './grolot/menu-contextuel';
import { FilsCommentaires } from './grolot/fils-commentaires';
import { ErreurImport, FICHIER_ILLISIBLE, ImportFeuilles } from './grolot/import-feuilles';

type EmbedMessageType =
  | 'document:open'
  | 'document:open-url'
  | 'document:open-file'
  | 'document:open-buffer'
  | 'document:set-readonly'
  | 'document:save'
  | 'document:get-state';

type EmbedMessage = {
  id?: string;
  type?: EmbedMessageType;
  payload?: Record<string, any>;
};

type EmbedResponsePayload = Record<string, any>;

const EMBED_QUERY_KEYS = ['embed', 'embedded'];

let initialized = false;
let parentOrigin = '*';
let acceptedParentOrigin: string | null = null;
let isEmbedMode = false;
const pontGrolot = new PontGrolot((type, payload, id) => postToParent(type, payload, id));
const barreHote = new BarreHote((type, payload) => postToParent(type, payload));
const grille = new GrilleBornee();
const insertion = new InsertionGrille();
const nomFeuille = new NomFeuille(document);
const largeurAuto = new LargeurAuto();
const commandes = new CommandesTableur();
const gardeLignes = new GardeLignes(pontGrolot, document);
const listeFonctions = new ListeFonctions();
const demandesContexte = new DemandesContexte((type, payload) => postToParent(type, payload));
const menuContextuel = new MenuContextuel(pontGrolot, demandesContexte, (type, payload) => postToParent(type, payload));
const filsCommentaires = new FilsCommentaires(pontGrolot, cadre, (type, payload) => postToParent(type, payload));
const importFeuilles = new ImportFeuilles(pontGrolot, cadre, getReadonlyMode);
/**
 * Annoncé à l'hôte : l'éditeur affiche son état d'enregistrement, ses vues, la pièce et le module (host:status,
 * host:views, host:piece, host:module), demande les entrées du clic droit (sheet:context), cochées comprises,
 * garde les listes de validation des feuilles, montre les fils de commentaires de Grolot (host:comments), ajoute les
 * feuilles d'un fichier du poste (sheet:import) et sélectionne des lignes de Grolot (sheet:select), ou leurs cases
 * d'une colonne. Une écriture de Grolot aboutit dans des feuilles en lecture (writesReadOnly).
 */
const FONCTIONS = {
  hostBar: true,
  hostPiece: true,
  hostModule: true,
  hostComments: true,
  sheetContext: true,
  sheetValidations: true,
  sheetImport: true,
  sheetSelect: true,
  sheetSelectCell: true,
  contextChecked: true,
  writesReadOnly: true,
};

function getQueryValue(key: string): string | null {
  return new URLSearchParams(window.location.search).get(key);
}

function detectEmbedMode(): boolean {
  return isInIframe() || EMBED_QUERY_KEYS.some((key) => queryFlag(key));
}

function normalizeTargetOrigin(origin: string): string {
  return origin && origin !== 'null' ? origin : '*';
}

function shouldAcceptMessage(event: MessageEvent): boolean {
  if (event.source !== window.parent) return false;
  const allowedOrigin = getQueryValue('embedOrigin');
  if (allowedOrigin && event.origin !== allowedOrigin) return false;
  return acceptedParentOrigin === null || event.origin === acceptedParentOrigin;
}

function postToParent(type: string, payload: EmbedResponsePayload = {}, id?: string): void {
  if (!isEmbedMode) {
    return;
  }

  window.parent.postMessage(
    {
      id,
      type,
      payload,
    },
    parentOrigin,
  );
}

function makeFileFromPayload(payload: Record<string, any>): File {
  const fileName = payload.fileName || payload.name || 'document.xlsx';

  if (payload.file instanceof File) {
    return payload.file;
  }

  if (payload.blob instanceof Blob) {
    return new File([payload.blob], fileName, {
      type: payload.blob.type || payload.mimeType || 'application/octet-stream',
    });
  }

  const buffer = payload.buffer || payload.arrayBuffer || payload.bytes || payload.data || payload.base64;
  if (buffer instanceof ArrayBuffer) {
    return new File([buffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  if (buffer instanceof Uint8Array) {
    const arrayBuffer = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength) as ArrayBuffer;
    return new File([arrayBuffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  if (typeof buffer === 'string') {
    const bytes = base64ToBytes(buffer);
    return new File([bytes.buffer as ArrayBuffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  throw new Error('document:open requires url, file, blob, buffer, arrayBuffer, bytes, data, or base64');
}

async function openFile(file: File, readonly = false): Promise<void> {
  const opening = beginDocumentOpen();
  await loadEditorApi();
  opening.assertCurrent();
  await handleDocumentOperation({
    fileName: file.name,
    file,
    isNew: false,
    readonly,
    signal: opening.signal,
    isCurrent: opening.isCurrent,
  });
  if (!commitDocumentOpen(opening.id)) throw new DOMException('Document open superseded', 'AbortError');
  setDocmentObj({ fileName: file.name, file });
  clearDocumentSession();
  await clearActiveSource();
  if (!isMountedDocumentOpen(opening.id)) throw new DOMException('Document open superseded', 'AbortError');
}

async function handleOpen(payload: Record<string, any>): Promise<void> {
  const readonly = Boolean(payload.readonly);

  if (payload.url) {
    await openDocumentFromUrl(String(payload.url), payload.fileName, {
      readonly,
      fetchOptions: payload.fetchOptions,
    });
    return;
  }

  await openFile(makeFileFromPayload(payload), readonly);
}

/** sheet:import : réponse sheet:imported, ou sheet:import:error au message montrable tel quel. */
async function importerFeuilles(payload: Record<string, any>, id?: string): Promise<void> {
  try {
    postToParent('sheet:imported', { feuilles: await importFeuilles.importer(payload) }, id);
  } catch (error) {
    const message = error instanceof ErreurImport ? error.message : FICHIER_ILLISIBLE;
    postToParent('sheet:import:error', { message }, id);
  }
}

async function handleMessage(event: MessageEvent): Promise<void> {
  const message = event.data as EmbedMessage;
  if (
    !message ||
    typeof message !== 'object' ||
    typeof message.type !== 'string' ||
    !(message.type.startsWith('document:') || message.type.startsWith('sheet:') || message.type.startsWith('host:'))
  ) {
    return;
  }

  if (!shouldAcceptMessage(event)) {
    return;
  }

  acceptedParentOrigin ??= event.origin;
  parentOrigin = normalizeTargetOrigin(acceptedParentOrigin);
  const payload = message.payload || {};

  try {
    if ((message.type as string) === 'host:context-items') {
      demandesContexte.repondre(payload);
      return;
    }
    if ((message.type as string) === 'host:comments') {
      filsCommentaires.definir(payload);
      return;
    }
    if (message.type.startsWith('host:')) {
      barreHote.recevoir(message.type, payload);
      return;
    }
    if ((message.type as string) === 'sheet:import') {
      await importerFeuilles(payload, message.id);
      return;
    }
    if (message.type.startsWith('sheet:')) {
      if (!(await pontGrolot.recevoir(message.type, payload, message.id))) {
        postToParent('sheet:error', { message: `Unknown message ${message.type}` }, message.id);
      }
      // Lignes reliées ou déplacées par Grolot : les fils suivent leurs cases.
      if (['sheet:bind', 'sheet:apply'].includes(message.type as string)) filsCommentaires.reconcilier();
      return;
    }
    if (message.type.startsWith('document:open')) {
      pontGrolot.delier();
      barreHote.reinitialiser();
      filsCommentaires.oublier();
    }
    switch (message.type) {
      case 'document:open':
      case 'document:open-url':
      case 'document:open-file':
      case 'document:open-buffer':
        await handleOpen(payload);
        postToParent('document:opened', { readonly: getReadonlyMode() }, message.id);
        break;

      case 'document:set-readonly':
        setReadonlyMode(Boolean(payload.readonly));
        postToParent('document:readonly-changed', { readonly: getReadonlyMode() }, message.id);
        break;

      case 'document:save': {
        // Default to the open document's own format: a bare document:save on
        // a docx/pptx used to ask x2t for XLSX, which fails (code 88) and
        // only surfaced as a save timeout.
        // Legacy binary formats (and HTML-as-xls, opened as XLSX) cannot be
        // written back by x2t; their natural target is the OOXML sibling.
        const currentExt = (getDocmentObj()?.fileName || '').split('.').pop()?.toUpperCase() || '';
        const LEGACY_TARGET: Record<string, string> = { XLS: 'XLSX', DOC: 'DOCX', PPT: 'PPTX' };
        const defaultExt = LEGACY_TARGET[currentExt] || currentExt || 'XLSX';
        const returnOriginalOnTimeout = Boolean(payload.returnOriginalOnTimeout);
        // Taken before the export starts: edits made while it runs are not in
        // the bytes the host receives, so they must keep the document dirty.
        const savePoint = captureSavePoint();
        const file = await requestSaveDocument(payload.targetExt || defaultExt, {
          returnOriginalOnTimeout,
        });
        // The host now holds the edited bytes. A timeout fallback may have
        // handed it the original file instead, which saves nothing -- the
        // request cannot tell the two apart, so that mode never clears the flag.
        if (!returnOriginalOnTimeout && commitSavePoint(savePoint)) {
          markDocumentSaved();
        }
        postToParent(
          'document:saved',
          {
            file,
            fileName: file.name,
            mimeType: file.type,
            size: file.size,
            dirty: hasUnsavedChanges(),
          },
          message.id,
        );
        break;
      }

      case 'document:get-state':
        postToParent(
          'document:state',
          {
            readonly: getReadonlyMode(),
            hasDocument: Boolean(window.editor),
            dirty: hasUnsavedChanges(),
            ...FONCTIONS,
          },
          message.id,
        );
        break;

      default:
        break;
    }
  } catch (error) {
    postToParent(
      message.type.startsWith('sheet:') ? 'sheet:error' : 'document:error',
      {
        message: error instanceof Error ? error.message : String(error),
      },
      message.id,
    );
  }
}

export function initEmbedApi(): void {
  if (initialized) {
    return;
  }

  initialized = true;
  isEmbedMode = detectEmbedMode();
  acceptedParentOrigin = getQueryValue('embedOrigin');
  if (acceptedParentOrigin) parentOrigin = normalizeTargetOrigin(acceptedParentOrigin);

  if (!isEmbedMode) {
    return;
  }

  document.body.classList.add('embed-mode');
  // Pushed, not polled: the host needs it to decide when to save (a tab
  // switch, an idle timer) without exporting documents nobody touched.
  onUnsavedChangesChange((dirty) => {
    postToParent('document:dirty-changed', { dirty });
  });
  // document:opened answers once the editor is built, before the file has
  // loaded: an open that fails after it must reach the host too, or the host
  // shows a document that never arrives.
  onDocumentOpenFailed((reason) => {
    postToParent('document:open-failed', { message: reason });
  });
  window.addEventListener('message', (event) => {
    void handleMessage(event);
  });
  // La barre de l'éditeur peut être construite après les premiers messages de l'hôte.
  window.addEventListener('document:content-ready', () => {
    barreHote.rendre();
    grille.installer(cadre());
    insertion.installer(cadre());
    nomFeuille.installer(cadre());
    largeurAuto.installer(cadre());
    commandes.installer(cadre());
    gardeLignes.installer(cadre());
    listeFonctions.installer(cadre());
    menuContextuel.installer(cadre());
    filsCommentaires.installer(cadre());
    installerPoignee(cadre());
    nommerUtilisateur(cadre());
    installerFormulesPartageesDesQuePret(cadre);
    installerControleBoucle(cadre());
    installerCoupesEntreFeuilles(cadre());
    installerFonctionsInconnues(cadre());
    installerNomsCites(cadre());
    installerCasesSuivantes(cadre());
    installerFichesEtendues(cadre());
    installerAnnulationMatrices(cadre());
    installerRecopieMatrices(cadre());
    installerFormulesVolatiles(cadre());
    installerRecalculEtendues(cadre());
    installerSaisieEtendues(cadre());
    installerEtenduesDeplacees(cadre());
    installerEtenduesTraversees(cadre());
    installerRecalculTableaux(cadre());
    installerListesSuivies(cadre());
  });

  window.addEventListener('load', () => {
    postToParent('document:ready', FONCTIONS);
  });
}
