import { describe, expect, it } from 'vitest';
import { installNumericUserId } from '../../lib/onlyoffice/guards/numeric-user-id';

/** The SDK counter: `Get_NewId` prefixes every id with the user index once the document is open. */
class IdCounter {
  m_sUserId: string | null = null;
  Set_UserId(id: string) {
    this.m_sUserId = id;
  }
}

const frame = (ids?: IdCounter) => ({ AscCommon: ids ? { g_oIdCounter: ids } : undefined }) as unknown as Window;

describe('installNumericUserId', () => {
  it('reports "not yet" while the SDK is absent', () => {
    expect(installNumericUserId(frame())).toBe(false);
  });

  it('numbers the user when the simulated connection answers without an index', () => {
    const ids = new IdCounter();
    expect(installNumericUserId(frame(ids))).toBe(true);
    ids.Set_UserId('undefined');
    expect(ids.m_sUserId).toBe('123');
  });

  it('repairs an index already stored when the guard lands', () => {
    const ids = new IdCounter();
    ids.Set_UserId('undefined');
    installNumericUserId(frame(ids));
    expect(ids.m_sUserId).toBe('123');
  });

  it('leaves the counter alone until the connection answers', () => {
    const ids = new IdCounter();
    installNumericUserId(frame(ids));
    expect(ids.m_sUserId).toBeNull();
  });

  it('keeps a numeric index, and patches the counter once', () => {
    const ids = new IdCounter();
    installNumericUserId(frame(ids));
    const patched = ids.Set_UserId;
    installNumericUserId(frame(ids));
    expect(ids.Set_UserId).toBe(patched);
    ids.Set_UserId('7');
    expect(ids.m_sUserId).toBe('7');
  });
});
