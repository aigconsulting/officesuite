import { readCell, replaceCell, requireLiveCellApi } from './host-cell';
import { readSelection, replaceSelection, requireHostSelectionApi } from './host-selection';
import { insertTable, listTables, requireHostTables, updateTables } from './host-table';
import { insertField, listFields, requireHostFields, updateFields } from './host-field';
import { insertPicture, listPictures, requireHostPictures, updatePictures } from './host-picture';
import { hasUnsavedEdits, trackSave } from './host-saved-state';
import { hostSaveOrigin } from './host-save';
import { hostPrintEnabled } from './onlyoffice/guards/host-print';
import { hostDownloadEnabled } from './host-download';
import { cleanTitle, hostRenameEnabled, onRenameRequest, setEditorTitle } from './host-rename';
import { onDirtyChange } from './unsaved-guard';
import { getDocmentObj, setDocmentObj } from '@ranuts/shared/store';
import { handleDocumentOperation, loadEditorApi } from './converter';
import { openDocumentFromUrl } from './document';
import { getReadonlyMode, requestSaveDocument, setReadonlyMode } from './onlyoffice-editor';

type EmbedMessageType =
  | 'document:open'
  | 'document:open-url'
  | 'document:open-file'
  | 'document:open-buffer'
  | 'document:set-readonly'
  | 'document:save'
  | 'document:get-state'
  | 'document:selection-read'
  | 'document:selection-replace'
  | 'document:cell-read'
  | 'document:cell-replace'
  | 'document:picture-list'
  | 'document:picture-insert'
  | 'document:picture-update'
  | 'document:field-list'
  | 'document:field-insert'
  | 'document:field-update'
  | 'document:table-list'
  | 'document:table-insert'
  | 'document:table-update'
  | 'document:set-title';

type EmbedMessage = {
  id?: string;
  type?: EmbedMessageType;
  payload?: Record<string, any>;
};

type EmbedResponsePayload = Record<string, any>;

const EMBED_QUERY_KEYS = ['embed', 'embedded'];

let initialized = false;
let parentOrigin = '*';
let isEmbedMode = false;

function getQueryValue(key: string): string | null {
  return new URLSearchParams(window.location.search).get(key);
}

function detectEmbedMode(): boolean {
  if (window.parent !== window) {
    return true;
  }

  return EMBED_QUERY_KEYS.some((key) => {
    const value = getQueryValue(key);
    return value === '' || value === '1' || value === 'true';
  });
}

function normalizeTargetOrigin(origin: string): string {
  return origin && origin !== 'null' ? origin : '*';
}

function shouldAcceptMessage(event: MessageEvent): boolean {
  if (hostSaveOrigin() && event.source !== window.parent) return false;
  const allowedOrigin = getQueryValue('embedOrigin');
  if (!allowedOrigin) {
    return true;
  }

  return event.origin === allowedOrigin;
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

// Some hosts (e.g. a Qt WebEngine app driving the page via
// QWebEngineView.page().runJavaScript()) can only inject JSON-serializable
// literals -- there is no way to hand over a real ArrayBuffer from the host
// language. Base64-encoding the file content is the standard workaround, so
// accept a base64 string alongside the binary forms below. Strips an optional
// data-URL prefix ("data:...;base64,") for convenience.
function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const commaIndex = base64.indexOf(',');
  const raw = base64.startsWith('data:') && commaIndex !== -1 ? base64.slice(commaIndex + 1) : base64;
  const binaryString = atob(raw);
  const bytes = new Uint8Array(binaryString.length);
  for (let i = 0; i < binaryString.length; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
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
    const bytes = decodeBase64ToUint8Array(buffer);
    return new File([bytes.buffer as ArrayBuffer], fileName, {
      type: payload.mimeType || 'application/octet-stream',
    });
  }

  throw new Error('document:open requires url, file, blob, buffer, arrayBuffer, bytes, data, or base64');
}

async function openFile(file: File, readonly = false): Promise<void> {
  await loadEditorApi();
  setDocmentObj({
    fileName: file.name,
    file,
    url: URL.createObjectURL(file),
  });
  await handleDocumentOperation({
    fileName: file.name,
    file,
    isNew: false,
    readonly,
  });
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

async function handleMessage(event: MessageEvent): Promise<void> {
  const message = event.data as EmbedMessage;
  if (!message || typeof message !== 'object' || !message.type?.startsWith('document:')) {
    return;
  }

  if (!shouldAcceptMessage(event)) {
    return;
  }

  parentOrigin = normalizeTargetOrigin(event.origin);
  const payload = message.payload || {};

  try {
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
        const saved = hostSaveOrigin() && currentExt === 'DOCX' ? trackSave() : null;
        const file = await requestSaveDocument(payload.targetExt || defaultExt, {
          returnOriginalOnTimeout: Boolean(payload.returnOriginalOnTimeout),
        });
        postToParent(
          'document:saved',
          {
            file,
            fileName: file.name,
            mimeType: file.type,
            size: file.size,
          },
          message.id,
        );
        saved?.();
        break;
      }

      case 'document:selection-read':
      case 'document:selection-replace': {
        if (!hostSaveOrigin() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          throw new Error('Host selection access not enabled');
        }
        const format = (getDocmentObj()?.fileName || '').split('.').pop() || '';
        const api = requireHostSelectionApi(format);
        if (message.type === 'document:selection-read') {
          postToParent('document:selection', { text: readSelection(api, format) }, message.id);
        } else {
          await replaceSelection(api, payload.expected, payload.replacement, format);
          // The SDK callback is not confirmation of persistence.
          postToParent('document:selection-dispatched', {}, message.id);
        }
        break;
      }

      case 'document:cell-read':
      case 'document:cell-replace': {
        if (!hostSaveOrigin() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          throw new Error('Host cell access not enabled');
        }
        const format = (getDocmentObj()?.fileName || '').split('.').pop() || '';
        const api = requireLiveCellApi(format);
        if (message.type === 'document:cell-read') {
          postToParent('document:cell', { cell: readCell(api) }, message.id);
        } else {
          replaceCell(api, payload.expected, payload.value);
          postToParent('document:cell-dispatched', {}, message.id);
        }
        break;
      }
      case 'document:picture-list':
      case 'document:picture-insert':
      case 'document:picture-update': {
        if (!hostSaveOrigin() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          throw new Error('Host picture access not enabled');
        }
        const pictures = requireHostPictures((getDocmentObj()?.fileName || '').split('.').pop() || '');
        // Before the command: the host saves by itself only a document with nothing else to save.
        const unsaved = hasUnsavedEdits(pictures);
        let updated = 0;
        if (message.type === 'document:picture-insert') await insertPicture(pictures, payload);
        else if (message.type === 'document:picture-update') updated = await updatePictures(pictures, payload);
        // The answer always carries what the document holds now, read from the document itself.
        postToParent('document:pictures', { tags: listPictures(pictures), updated, unsaved }, message.id);
        break;
      }
      case 'document:field-list':
      case 'document:field-insert':
      case 'document:field-update': {
        if (!hostSaveOrigin() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          throw new Error('Host field access not enabled');
        }
        const fields = requireHostFields((getDocmentObj()?.fileName || '').split('.').pop() || '');
        const unsaved = hasUnsavedEdits(fields);
        let updated = 0;
        if (message.type === 'document:field-insert') insertField(fields, payload);
        else if (message.type === 'document:field-update') updated = updateFields(fields, payload);
        postToParent('document:fields', { fields: listFields(fields), updated, unsaved }, message.id);
        break;
      }
      case 'document:table-list':
      case 'document:table-insert':
      case 'document:table-update': {
        if (!hostSaveOrigin() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          throw new Error('Host table access not enabled');
        }
        const tables = requireHostTables((getDocmentObj()?.fileName || '').split('.').pop() || '');
        const unsaved = hasUnsavedEdits(tables);
        let updated = 0;
        if (message.type === 'document:table-insert') insertTable(tables, payload);
        else if (message.type === 'document:table-update') updated = updateTables(tables, payload);
        postToParent('document:tables', { tables: listTables(tables), updated, unsaved }, message.id);
        break;
      }
      case 'document:set-title': {
        if (!hostRenameEnabled() || event.source !== window.parent || event.origin !== hostSaveOrigin()) {
          break;
        }
        const current = getDocmentObj();
        const ext = (current?.fileName || '').split('.').pop() || '';
        if (setEditorTitle(window.editor as never, payload.title, ext)) {
          // Later saves carry the new name too.
          const title = cleanTitle(payload.title, ext)!;
          setDocmentObj({ ...current, fileName: ext ? `${title}.${ext}` : title });
        }
        break;
      }
      case 'document:get-state':
        postToParent(
          'document:state',
          { readonly: getReadonlyMode(), hasDocument: Boolean(window.editor) },
          message.id,
        );
        break;

      default:
        break;
    }
  } catch (error) {
    postToParent(
      'document:error',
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

  if (!isEmbedMode) {
    return;
  }

  document.body.classList.add('embed-mode');
  window.addEventListener('message', (event) => {
    void handleMessage(event);
  });

  window.addEventListener('load', () => {
    if (hostSaveOrigin()) {
      parentOrigin = hostSaveOrigin()!;
      // Tell the host when the document gains or loses unsaved edits, so it can
      // stop treating a merely opened document as one with work to protect.
      onDirtyChange((modified) => postToParent('document:changed', { modified }));
      if (hostRenameEnabled()) onRenameRequest((title) => postToParent('document:rename-request', { title }));
    }
    postToParent('document:ready', {
      hostSave: Boolean(hostSaveOrigin()),
      selectionEdit: Boolean(hostSaveOrigin()),
      cellEdit: Boolean(hostSaveOrigin()),
      changeEvents: Boolean(hostSaveOrigin()),
      pictures: Boolean(hostSaveOrigin()),
      fields: Boolean(hostSaveOrigin()),
      tables: Boolean(hostSaveOrigin()),
      hostPrint: hostPrintEnabled(),
      hostDownload: hostDownloadEnabled(),
      hostRename: hostRenameEnabled(),
    });
  });
}
