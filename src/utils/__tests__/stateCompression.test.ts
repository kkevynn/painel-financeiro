import { describe, it, expect, afterEach } from 'vitest';
import {
  compressTextToGzipBytes,
  decodeDriveStateResponse,
  encodeDriveStatePayload,
  isGzipBytes,
  isGzipStateEnvelope,
  measureGzipPayloadSize,
} from '../stateCompression';

const originalCompressionStream = (globalThis as any).CompressionStream;

afterEach(() => {
  (globalThis as any).CompressionStream = originalCompressionStream;
});

describe('stateCompression — gzip para o estado do Drive com retrocompatibilidade JSON', () => {
  it('comprime e descomprime JSON grande via gzip (envelope v1) com forte redução de tamanho', async () => {
    const sampleState = {
      version: 1734400000000,
      totalFiles: 3,
      obs: Array.from({ length: 400 }, (_, i) => ({
        ob: `2026OB${String(i + 1).padStart(6, '0')}`,
        credor: 'DISTRIBUIDORA HOSPITALAR POTIGUAR LTDA',
        ug: '240131 Fundo de Saúde do RN - FUSERN',
        situacao: 'CB',
        valor: 12345.67,
        descricao: 'Aquisição de medicamentos e insumos hospitalares conforme processo SEI',
      })),
    };
    const jsonString = JSON.stringify(sampleState);

    const encoded = await encodeDriveStatePayload(jsonString);
    expect(encoded.compressed).toBe(true);
    expect(encoded.gzipBytes).toBeLessThan(encoded.rawBytes * 0.25);
    expect(encoded.encodedBytes).toBeLessThan(encoded.rawBytes * 0.35);

    const envelopeObj = JSON.parse(encoded.payload);
    expect(isGzipStateEnvelope(envelopeObj)).toBe(true);

    // Decodificação a partir de string, objeto e ArrayBuffer UTF-8 do envelope
    const decodedFromStr = await decodeDriveStateResponse(encoded.payload);
    expect(decodedFromStr).toEqual(sampleState);

    const decodedFromObj = await decodeDriveStateResponse(envelopeObj);
    expect(decodedFromObj).toEqual(sampleState);

    const utf8Buf = new TextEncoder().encode(encoded.payload).buffer;
    const decodedFromBuf = await decodeDriveStateResponse(utf8Buf);
    expect(decodedFromBuf).toEqual(sampleState);

    const measured = await measureGzipPayloadSize(jsonString);
    expect(measured.supported).toBe(true);
    expect(measured.gzipBytes).toBe(encoded.gzipBytes);
  });

  it('detecta assinatura mágica gzip (1f 8b) em ArrayBuffer/Uint8Array bruto e descomprime', async () => {
    const original = { version: 42, status: 'ok', rows: ['a', 'b', 'c'] };
    const gzBytes = await compressTextToGzipBytes(JSON.stringify(original));
    expect(gzBytes).not.toBeNull();
    expect(isGzipBytes(gzBytes!)).toBe(true);
    expect(gzBytes![0]).toBe(0x1f);
    expect(gzBytes![1]).toBe(0x8b);

    const decodedFromUint8 = await decodeDriveStateResponse(gzBytes!);
    expect(decodedFromUint8).toEqual(original);

    const arrayBuf = gzBytes!.buffer.slice(gzBytes!.byteOffset, gzBytes!.byteOffset + gzBytes!.byteLength);
    const decodedFromArrayBuf = await decodeDriveStateResponse(arrayBuf);
    expect(decodedFromArrayBuf).toEqual(original);
  });

  it('mantém retrocompatibilidade total com JSON legado não comprimido', async () => {
    const legacy = { version: 1, metrics: { grandTotalValue: 5000 }, filesSummary: [] };
    const legacyJson = JSON.stringify(legacy);

    expect(await decodeDriveStateResponse(legacyJson)).toEqual(legacy);
    expect(await decodeDriveStateResponse(legacy)).toEqual(legacy);
    expect(await decodeDriveStateResponse(new TextEncoder().encode(legacyJson))).toEqual(legacy);
  });

  it('faz fallback transparente para JSON puro quando CompressionStream não está disponível', async () => {
    (globalThis as any).CompressionStream = undefined;
    const payloadObj = { version: 99, items: Array.from({ length: 100 }, (_, i) => `item_${i}`) };
    const jsonString = JSON.stringify(payloadObj);

    const encoded = await encodeDriveStatePayload(jsonString);
    expect(encoded.compressed).toBe(false);
    expect(encoded.payload).toBe(jsonString);

    const decoded = await decodeDriveStateResponse(encoded.payload);
    expect(decoded).toEqual(payloadObj);
  });
});
