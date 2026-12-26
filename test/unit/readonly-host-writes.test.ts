import { afterEach, describe, expect, it, vi } from 'vitest';
import { setReadonlyMode, setReadonlyState, writeDespiteReadonly } from '../../lib/onlyoffice/readonly';
import * as sdk from '../../lib/onlyoffice/sdk-api';

function editor() {
  let locked = false;
  const api = {
    asc_setRestriction: (value: number) => (locked = value === sdk.ASC_RESTRICTION_VIEW),
    asc_removeRestriction: () => (locked = false),
  };
  vi.spyOn(sdk, 'getSdkEditorApi').mockReturnValue(api as never);
  return () => locked;
}

describe('host write in a readonly document', () => {
  afterEach(() => {
    vi.restoreAllMocks();
    setReadonlyState(false);
  });

  it('lifts the restriction until the last write is over, even on an error', async () => {
    const locked = editor();
    setReadonlyMode(true);
    expect(locked()).toBe(true);
    let finish = () => {};
    const long = writeDespiteReadonly(() => new Promise<void>((done) => (finish = done)));
    await expect(writeDespiteReadonly(() => Promise.reject(new Error('refused')))).rejects.toThrow('refused');
    expect(locked()).toBe(false);
    finish();
    await long;
    expect(locked()).toBe(true);
  });

  it('closes unsaved a cell opened while the lock was off, never one of an editable document', async () => {
    const closed: unknown[] = [];
    const api = {
      asc_setRestriction: () => {},
      asc_removeRestriction: () => {},
      asc_closeCellEditor: (cancel: boolean) => closed.push(cancel),
      isCellEdited: true,
    };
    vi.spyOn(sdk, 'getSdkEditorApi').mockReturnValue(api as never);
    await writeDespiteReadonly(async () => {});
    expect(closed).toEqual([]);
    setReadonlyMode(true);
    await writeDespiteReadonly(async () => {});
    expect(closed).toEqual([true]);
  });

  it('a write cut short by a new editor does not leave the next one open to typing', async () => {
    const locked = editor();
    let finish = () => {};
    setReadonlyMode(true);
    const cut = writeDespiteReadonly(() => new Promise<void>((done) => (finish = done)));
    setReadonlyState(true);
    setReadonlyMode(true);
    expect(locked()).toBe(true);
    const next = writeDespiteReadonly(async () => expect(locked()).toBe(false));
    await next;
    expect(locked()).toBe(true);
    finish();
    await cut;
    expect(locked()).toBe(true);
  });
});
