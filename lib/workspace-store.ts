'use client';

import { openDB } from 'idb';
import type { OperationRecord, WorkspaceFile } from './types';

const DB_NAME = 'agent-file-workbench';
const DB_VERSION = 1;

const database = () => openDB(DB_NAME, DB_VERSION, {
  upgrade(db) {
    db.createObjectStore('files', { keyPath: 'id' });
    db.createObjectStore('blobs');
    const history = db.createObjectStore('history', { keyPath: 'id' });
    history.createIndex('by-file', 'fileId');
  },
});

export async function loadFiles(): Promise<WorkspaceFile[]> {
  return (await database()).getAll('files');
}

export async function saveFile(meta: WorkspaceFile, blob?: Blob) {
  const db = await database();
  const tx = db.transaction(['files', 'blobs'], 'readwrite');
  await tx.objectStore('files').put(meta);
  if (blob) await tx.objectStore('blobs').put(blob, `${meta.id}:${meta.version}`);
  await tx.done;
}

export async function getFileBlob(id: string, version: number): Promise<Blob | undefined> {
  return (await database()).get('blobs', `${id}:${version}`);
}

export async function saveHistory(record: OperationRecord) {
  await (await database()).put('history', record);
}

export async function loadHistory(fileId?: string): Promise<OperationRecord[]> {
  const db = await database();
  const records = fileId
    ? await db.getAllFromIndex('history', 'by-file', fileId)
    : await db.getAll('history');
  return records.sort((a, b) => b.timestamp - a.timestamp);
}

export async function resetWorkspace() {
  const db = await database();
  const tx = db.transaction(['files', 'blobs', 'history'], 'readwrite');
  await Promise.all([
    tx.objectStore('files').clear(),
    tx.objectStore('blobs').clear(),
    tx.objectStore('history').clear(),
  ]);
  await tx.done;
}
