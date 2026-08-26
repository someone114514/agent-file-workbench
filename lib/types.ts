export type FileKind = 'docx' | 'pdf' | 'table' | 'image' | 'text' | 'pptx' | 'media';

export type WorkspaceFile = {
  id: string;
  name: string;
  mime: string;
  size: number;
  kind: FileKind;
  version: number;
  createdAt: number;
  updatedAt: number;
  demo?: boolean;
};

export type OperationRecord = {
  id: string;
  fileId: string;
  actor: 'human' | 'agent' | 'local';
  operation: string;
  summary: string;
  fromVersion: number;
  toVersion: number;
  timestamp: number;
  warnings?: string[];
};

export type Inspection = {
  title: string;
  facts: Array<{ label: string; value: string }>;
  warnings: string[];
  preview?: string;
};

export const FILE_ACCEPT = '.docx,.pdf,.csv,.json,.jsonl,.xlsx,.parquet,.png,.jpg,.jpeg,.webp,.txt,.md,.html,.tex,.pptx,.mp3,.wav,.mp4,.webm';

export function detectFileKind(name: string, mime = ''): FileKind {
  const extension = name.split('.').pop()?.toLowerCase();
  if (extension === 'docx') return 'docx';
  if (extension === 'pdf') return 'pdf';
  if (['csv', 'json', 'jsonl', 'xlsx', 'parquet'].includes(extension ?? '')) return 'table';
  if (['png', 'jpg', 'jpeg', 'webp'].includes(extension ?? '') || mime.startsWith('image/')) return 'image';
  if (extension === 'pptx') return 'pptx';
  if (['mp3', 'wav', 'mp4', 'webm', 'm4a'].includes(extension ?? '') || mime.startsWith('audio/') || mime.startsWith('video/')) return 'media';
  return 'text';
}

export function formatBytes(bytes: number) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}
