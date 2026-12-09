const DB_NAME = "excel-sorteren-history";
const DB_VERSION = 1;
const KEY_STORE = "keys";
const RECORD_STORE = "records";
const DEVICE_KEY_ID = "history-device-key-v1";
const MAX_RECORDS = 5;
const RETENTION_MS = 7 * 24 * 60 * 60 * 1000;

export type CachedHistoryItem = {
  id: string;
  outputFilename: string;
  sourceFilename: string;
  macroFilename: string;
  provider: string;
  createdAt: string;
  expiresAt: string;
  xlsxBlob?: Blob;
  macroBlob?: Blob;
};

type EncryptedRecord = {
  storageId: string;
  savedAt: number;
  metadataIv: ArrayBuffer;
  metadataCipher: ArrayBuffer;
  xlsxIv?: ArrayBuffer;
  xlsxCipher?: ArrayBuffer;
  xlsxType?: string;
  macroIv?: ArrayBuffer;
  macroCipher?: ArrayBuffer;
  macroType?: string;
};

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const database = request.result;
      if (!database.objectStoreNames.contains(KEY_STORE)) database.createObjectStore(KEY_STORE);
      if (!database.objectStoreNames.contains(RECORD_STORE)) {
        database.createObjectStore(RECORD_STORE, { keyPath: "storageId" });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () =>
      reject(request.error ?? new Error("Lokale geschiedenis is niet beschikbaar."));
  });
}

function requestResult<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error("IndexedDB-bewerking is mislukt."));
  });
}

async function readKey(database: IDBDatabase): Promise<CryptoKey | null> {
  const transaction = database.transaction(KEY_STORE, "readonly");
  const value = await requestResult(transaction.objectStore(KEY_STORE).get(DEVICE_KEY_ID));
  return (value as CryptoKey | undefined) ?? null;
}

async function getOrCreateKey(database: IDBDatabase): Promise<CryptoKey> {
  const existing = await readKey(database);
  if (existing) return existing;
  const key = await crypto.subtle.generateKey({ name: "AES-GCM", length: 256 }, false, [
    "encrypt",
    "decrypt",
  ]);
  const transaction = database.transaction(KEY_STORE, "readwrite");
  await requestResult(transaction.objectStore(KEY_STORE).put(key, DEVICE_KEY_ID));
  return key;
}

async function encryptBytes(
  key: CryptoKey,
  bytes: ArrayBuffer,
): Promise<{
  iv: ArrayBuffer;
  cipher: ArrayBuffer;
}> {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const cipher = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, bytes);
  return { iv: iv.buffer, cipher };
}

async function decryptBytes(
  key: CryptoKey,
  iv: ArrayBuffer,
  cipher: ArrayBuffer,
): Promise<ArrayBuffer> {
  return crypto.subtle.decrypt({ name: "AES-GCM", iv: new Uint8Array(iv) }, key, cipher);
}

async function getAllRecords(database: IDBDatabase): Promise<EncryptedRecord[]> {
  const transaction = database.transaction(RECORD_STORE, "readonly");
  return requestResult(transaction.objectStore(RECORD_STORE).getAll()) as Promise<
    EncryptedRecord[]
  >;
}

async function deleteRecords(database: IDBDatabase, ids: string[]): Promise<void> {
  if (!ids.length) return;
  const transaction = database.transaction(RECORD_STORE, "readwrite");
  const store = transaction.objectStore(RECORD_STORE);
  ids.forEach((id) => store.delete(id));
  await new Promise<void>((resolve) => {
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => resolve();
  });
}

export async function cacheProcessedFiles(
  metadata: Omit<CachedHistoryItem, "xlsxBlob" | "macroBlob">,
  xlsxBlob?: Blob,
  macroBlob?: Blob,
): Promise<void> {
  if (!window.crypto?.subtle || !window.indexedDB) return;
  const database = await openDatabase();
  try {
    const key = await getOrCreateKey(database);
    const metadataBytes = new TextEncoder().encode(JSON.stringify(metadata));
    const encryptedMetadata = await encryptBytes(key, metadataBytes.buffer);
    const encryptedXlsx = xlsxBlob ? await encryptBytes(key, await xlsxBlob.arrayBuffer()) : null;
    const encryptedMacro = macroBlob
      ? await encryptBytes(key, await macroBlob.arrayBuffer())
      : null;
    const record: EncryptedRecord = {
      storageId: crypto.randomUUID(),
      savedAt: Date.now(),
      metadataIv: encryptedMetadata.iv,
      metadataCipher: encryptedMetadata.cipher,
      xlsxIv: encryptedXlsx?.iv,
      xlsxCipher: encryptedXlsx?.cipher,
      xlsxType: xlsxBlob?.type,
      macroIv: encryptedMacro?.iv,
      macroCipher: encryptedMacro?.cipher,
      macroType: macroBlob?.type,
    };
    const transaction = database.transaction(RECORD_STORE, "readwrite");
    await requestResult(transaction.objectStore(RECORD_STORE).put(record));

    const records = (await getAllRecords(database)).sort((a, b) => b.savedAt - a.savedAt);
    const expiredBefore = Date.now() - RETENTION_MS;
    const remove = records
      .filter((item, index) => item.savedAt < expiredBefore || index >= MAX_RECORDS)
      .map((item) => item.storageId);
    await deleteRecords(database, remove);
  } finally {
    database.close();
  }
}

export async function readCachedHistory(): Promise<CachedHistoryItem[]> {
  if (!window.crypto?.subtle || !window.indexedDB) return [];
  const database = await openDatabase();
  try {
    const key = await readKey(database);
    if (!key) return [];
    const records = (await getAllRecords(database)).sort((a, b) => b.savedAt - a.savedAt);
    const expiredBefore = Date.now() - RETENTION_MS;
    await deleteRecords(
      database,
      records.filter((record) => record.savedAt < expiredBefore).map((record) => record.storageId),
    );

    const activeRecords = records.filter((record) => record.savedAt >= expiredBefore).slice(0, 5);
    const items = await Promise.all(
      activeRecords.map(async (record): Promise<CachedHistoryItem | null> => {
        try {
          const metadataBuffer = await decryptBytes(key, record.metadataIv, record.metadataCipher);
          const metadata = JSON.parse(
            new TextDecoder().decode(metadataBuffer),
          ) as CachedHistoryItem;
          const xlsxBuffer =
            record.xlsxIv && record.xlsxCipher
              ? await decryptBytes(key, record.xlsxIv, record.xlsxCipher)
              : undefined;
          const macroBuffer =
            record.macroIv && record.macroCipher
              ? await decryptBytes(key, record.macroIv, record.macroCipher)
              : undefined;
          return {
            ...metadata,
            xlsxBlob: xlsxBuffer ? new Blob([xlsxBuffer], { type: record.xlsxType }) : undefined,
            macroBlob: macroBuffer
              ? new Blob([macroBuffer], { type: record.macroType })
              : undefined,
          };
        } catch {
          return null;
        }
      }),
    );
    return items.filter((item): item is CachedHistoryItem => item !== null);
  } finally {
    database.close();
  }
}

export async function clearCachedHistory(): Promise<void> {
  if (!window.indexedDB) return;
  const database = await openDatabase();
  try {
    const transaction = database.transaction([RECORD_STORE, KEY_STORE], "readwrite");
    transaction.objectStore(RECORD_STORE).clear();
    transaction.objectStore(KEY_STORE).delete(DEVICE_KEY_ID);
    await new Promise<void>((resolve) => {
      transaction.oncomplete = () => resolve();
      transaction.onerror = () => resolve();
    });
  } finally {
    database.close();
  }
}
