/**
 * Compressão gzip transparente para o estado sincronizado no Google Drive
 * (SESAP_PAINEL_STATE_V1.json), usando as APIs nativas CompressionStream /
 * DecompressionStream com retrocompatibilidade total para JSON puro legado.
 */

export interface GzipStateEnvelopeV1 {
  __gzip: 'v1';
  encoding: 'gzip+base64';
  rawBytes: number;
  gzipBytes: number;
  data: string;
}

export interface EncodedDrivePayloadResult {
  payload: string;
  compressed: boolean;
  rawBytes: number;
  gzipBytes: number;
  encodedBytes: number;
}

export function supportsGzipStreams(): boolean {
  return (
    typeof CompressionStream !== 'undefined' &&
    typeof DecompressionStream !== 'undefined'
  );
}

/**
 * Detecta assinatura mágica gzip (bytes 0x1f 0x8b).
 */
export function isGzipBytes(bytes: Uint8Array): boolean {
  return bytes.length >= 2 && bytes[0] === 0x1f && bytes[1] === 0x8b;
}

export function isGzipStateEnvelope(value: unknown): value is GzipStateEnvelopeV1 {
  if (!value || typeof value !== 'object') return false;
  const v = value as Record<string, unknown>;
  return (
    v.__gzip === 'v1' &&
    v.encoding === 'gzip+base64' &&
    typeof v.data === 'string' &&
    v.data.length > 0
  );
}

function uint8ArrayToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined' && typeof window === 'undefined') {
    return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64');
  }
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    binary += String.fromCharCode.apply(null, Array.from(slice));
  }
  return btoa(binary);
}

function base64ToUint8Array(base64: string): Uint8Array {
  if (typeof Buffer !== 'undefined' && typeof window === 'undefined') {
    const buf = Buffer.from(base64, 'base64');
    return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
  }
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function readStreamToUint8Array(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    if (value && value.byteLength > 0) {
      chunks.push(value);
      total += value.byteLength;
    }
  }
  const out = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out;
}

export async function compressTextToGzipBytes(text: string): Promise<Uint8Array | null> {
  if (!supportsGzipStreams()) return null;
  try {
    const inputBytes = new TextEncoder().encode(text);
    const cs = new CompressionStream('gzip');
    const writer = cs.writable.getWriter();
    const writePromise = writer.write(inputBytes).then(() => writer.close());
    const [compressed] = await Promise.all([readStreamToUint8Array(cs.readable), writePromise]);
    return compressed;
  } catch {
    return null;
  }
}

export async function decompressGzipBytesToText(bytes: Uint8Array): Promise<string> {
  if (!supportsGzipStreams()) {
    throw new Error('Navegador sem suporte a DecompressionStream para descompactar estado gzip.');
  }
  const ds = new DecompressionStream('gzip');
  const writer = ds.writable.getWriter();
  const writePromise = writer
    .write(new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength))
    .then(() => writer.close());
  const [decompressed] = await Promise.all([readStreamToUint8Array(ds.readable), writePromise]);
  return new TextDecoder('utf-8').decode(decompressed);
}

/**
 * Codifica uma string JSON para envio ao Google Drive.
 * Quando o navegador suporta CompressionStream('gzip') e a compressão reduz
 * efetivamente o tamanho, encapsula os bytes gzip (assinatura 1f 8b) em um
 * envelope JSON compatível com o endpoint Apps Script. Caso contrário, envia
 * o JSON puro sem compressão.
 */
export async function encodeDriveStatePayload(
  jsonString: string
): Promise<EncodedDrivePayloadResult> {
  const rawBytes = new TextEncoder().encode(jsonString).byteLength;
  if (!supportsGzipStreams() || rawBytes < 1024) {
    return {
      payload: jsonString,
      compressed: false,
      rawBytes,
      gzipBytes: rawBytes,
      encodedBytes: rawBytes,
    };
  }

  const gzBytes = await compressTextToGzipBytes(jsonString);
  if (!gzBytes || !isGzipBytes(gzBytes)) {
    return {
      payload: jsonString,
      compressed: false,
      rawBytes,
      gzipBytes: rawBytes,
      encodedBytes: rawBytes,
    };
  }

  const envelope: GzipStateEnvelopeV1 = {
    __gzip: 'v1',
    encoding: 'gzip+base64',
    rawBytes,
    gzipBytes: gzBytes.byteLength,
    data: uint8ArrayToBase64(gzBytes),
  };
  const payload = JSON.stringify(envelope);
  const encodedBytes = new TextEncoder().encode(payload).byteLength;

  if (encodedBytes >= rawBytes) {
    return {
      payload: jsonString,
      compressed: false,
      rawBytes,
      gzipBytes: gzBytes.byteLength,
      encodedBytes: rawBytes,
    };
  }

  return {
    payload,
    compressed: true,
    rawBytes,
    gzipBytes: gzBytes.byteLength,
    encodedBytes,
  };
}

/**
 * Decodifica qualquer resposta lida do Google Drive:
 * - Bytes gzip brutos (cabeçalho 0x1f 0x8b)
 * - Envelope JSON gzip+base64 (__gzip: 'v1')
 * - JSON puro legado (string ou objeto já parseado)
 */
export async function decodeDriveStateResponse(
  input: ArrayBuffer | Uint8Array | string | Record<string, unknown> | null | undefined
): Promise<any> {
  if (input === null || input === undefined) return null;

  let textOrObj: string | Record<string, unknown>;

  if (input instanceof ArrayBuffer || input instanceof Uint8Array) {
    const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
    if (bytes.byteLength === 0) return null;
    if (isGzipBytes(bytes)) {
      const plain = await decompressGzipBytesToText(bytes);
      return JSON.parse(plain);
    }
    textOrObj = new TextDecoder('utf-8').decode(bytes);
  } else {
    textOrObj = input;
  }

  const parsed = typeof textOrObj === 'string' ? JSON.parse(textOrObj) : textOrObj;

  if (isGzipStateEnvelope(parsed)) {
    const bytes = base64ToUint8Array(parsed.data);
    if (!isGzipBytes(bytes)) {
      throw new Error('Envelope gzip inválido (assinatura 1f 8b ausente).');
    }
    const plain = await decompressGzipBytesToText(bytes);
    return JSON.parse(plain);
  }

  return parsed;
}

/**
 * Mede o tamanho comprimido (gzip) de uma string JSON para exibição em
 * "Qualidade dos dados e armazenamento".
 */
export async function measureGzipPayloadSize(jsonString: string): Promise<{
  rawBytes: number;
  gzipBytes: number;
  encodedBytes: number;
  supported: boolean;
}> {
  const rawBytes = new TextEncoder().encode(jsonString).byteLength;
  const gzBytes = await compressTextToGzipBytes(jsonString);
  if (!gzBytes) {
    return {
      rawBytes,
      gzipBytes: rawBytes,
      encodedBytes: rawBytes,
      supported: false,
    };
  }
  // Base64 overhead (~4/3) + ~90 bytes de metadados do envelope
  const encodedBytes = Math.ceil(gzBytes.byteLength / 3) * 4 + 90;
  return {
    rawBytes,
    gzipBytes: gzBytes.byteLength,
    encodedBytes: Math.min(rawBytes, encodedBytes),
    supported: true,
  };
}
