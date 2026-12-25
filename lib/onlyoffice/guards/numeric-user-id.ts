/**
 * Guard 19: sheets added after opening need a numeric id, or their comments never show.
 *
 * Every id the SDK creates once a document is open starts with the co-editing
 * user index that a Document Server hands out on connection. This build has no
 * server: the simulated connection answers without an index, and the SDK stores
 * the string "undefined". A sheet added through the API is then called
 * `undefined_4`, and the comments it holds `sheetundefined_4_<guid>`.
 *
 * The app layer files comments per sheet with `/^(doc|sheet[0-9_]+)_/`. That id
 * does not match, so the comment is filed nowhere: its corner is drawn on the
 * cell, but hovering shows nothing and the panel says the sheet has none. Sheets
 * read from a file keep a numeric id, which is why only the Grolot workbook,
 * whose sheets are all added by the bridge, was affected.
 *
 * "123" is the index the SDK gives itself when it knows it is offline.
 */
const OFFLINE_USER_INDEX = '123';

type IdCounter = {
  m_sUserId?: string | null;
  Set_UserId?: (id: string) => void;
  __numericUserId?: boolean;
};

export function installNumericUserId(win: Window): boolean {
  const ids = (win as unknown as { AscCommon?: { g_oIdCounter?: IdCounter } }).AscCommon?.g_oIdCounter;
  if (!ids || typeof ids.Set_UserId !== 'function') return false;
  if (!ids.__numericUserId) {
    const setUserId = ids.Set_UserId;
    ids.Set_UserId = function (id) {
      setUserId.call(this, /^\d+$/.test(id) ? id : OFFLINE_USER_INDEX);
    };
    ids.__numericUserId = true;
    // The connection may have answered before the guard landed. `null` means it
    // has not yet: the SDK relies on it to number what it reads from the file.
    if (ids.m_sUserId != null) ids.Set_UserId(ids.m_sUserId);
  }
  return true;
}
