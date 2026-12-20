import { describe, expect, it, vi, beforeEach } from 'vitest';

const invokeMock = vi.fn();
const isTauriMock = vi.fn(() => false);

vi.mock('@tauri-apps/api/core', () => ({
  invoke: invokeMock,
}));

vi.mock('../runtime', () => ({
  isTauriRuntime: isTauriMock,
}));

describe('nativeZip bridge', () => {
  beforeEach(() => {
    invokeMock.mockReset();
    isTauriMock.mockReset();
    isTauriMock.mockReturnValue(false);
  });

  it('encodes binary ODZP patch frames with little-endian lengths', async () => {
    const { encodePatchFrame } = await import('../nativeZip');
    const orig = new Uint8Array([1, 2, 3]);
    const data = new Uint8Array([0x61, 0x62]);
    const frame = encodePatchFrame(orig, [{ path: 'mimetype', data, store: true }]);
    const view = new DataView(frame.buffer, frame.byteOffset, frame.byteLength);

    expect(new TextDecoder().decode(frame.slice(0, 4))).toBe('ODZP');
    expect(view.getUint32(4, true)).toBe(3);
    expect(frame.slice(8, 11)).toEqual(orig);
    expect(view.getUint32(11, true)).toBe(1);
    expect(view.getUint32(15, true)).toBe(8);
    expect(new TextDecoder().decode(frame.slice(19, 27))).toBe('mimetype');
    expect(frame[27]).toBe(1);
    expect(view.getUint32(28, true)).toBe(2);
    expect(frame.slice(32, 34)).toEqual(data);
    expect(frame.byteLength).toBe(34);
  });

  it('returns null outside Tauri runtime', async () => {
    const { patchZipPartsNative, inspectZipManifestNative } = await import('../nativeZip');
    const orig = new Uint8Array([1, 2, 3]);
    expect(await patchZipPartsNative(orig, [{ path: 'a.xml', data: new Uint8Array([4]) }])).toBeNull();
    expect(await inspectZipManifestNative(orig)).toBeNull();
    expect(invokeMock).not.toHaveBeenCalled();
  });

  it('invokes raw binary patch_zip_parts and inspect_zip_manifest with Uint8Array payloads', async () => {
    isTauriMock.mockReturnValue(true);
    const out = new Uint8Array([80, 75, 3, 4]);
    invokeMock.mockResolvedValueOnce(out.buffer);
    invokeMock.mockResolvedValueOnce([
      { name: 'mimetype', size: 19, compressedSize: 19, isDir: false },
    ]);

    const { encodePatchFrame, patchZipPartsNative, inspectZipManifestNative } = await import('../nativeZip');
    const orig = new Uint8Array([1, 2]);
    const updates = [{ path: 'mimetype', data: new Uint8Array([97]), store: true }];
    const res = await patchZipPartsNative(orig, updates);

    expect(invokeMock).toHaveBeenNthCalledWith(1, 'patch_zip_parts', encodePatchFrame(orig, updates));
    expect(invokeMock.mock.calls[0][1]).toBeInstanceOf(Uint8Array);
    expect(res).toEqual(out);

    const manifest = await inspectZipManifestNative(orig);
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'inspect_zip_manifest', orig);
    expect(invokeMock.mock.calls[1][1]).toBeInstanceOf(Uint8Array);
    expect(manifest).toEqual([{ name: 'mimetype', size: 19, compressedSize: 19, isDir: false }]);
  });

  it('falls back to null when native invoke rejects or returns non-binary data', async () => {
    isTauriMock.mockReturnValue(true);
    invokeMock.mockRejectedValueOnce(new Error('zip error'));

    const { patchZipPartsNative, inspectZipManifestNative } = await import('../nativeZip');
    expect(
      await patchZipPartsNative(new Uint8Array([1]), [{ path: 'x.xml', data: new Uint8Array([2]) }]),
    ).toBeNull();

    invokeMock.mockResolvedValueOnce(1);
    expect(
      await patchZipPartsNative(new Uint8Array([1]), [{ path: 'x.xml', data: new Uint8Array([2]) }]),
    ).toBeNull();

    invokeMock.mockRejectedValueOnce(new Error('manifest error'));
    expect(await inspectZipManifestNative(new Uint8Array([1]))).toBeNull();
  });
});
