import { processUploadedFile, type ProcessFileProgressPayload } from './fileProcessor';
import type { AiUploadedFile } from './types';

interface WorkerInboundMessage {
  id: string;
  file: File;
  maxInMemoryRows?: number;
}

type WorkerOutboundMessage =
  | { id: string; type: 'progress'; payload: ProcessFileProgressPayload }
  | { id: string; type: 'success'; payload: AiUploadedFile }
  | { id: string; type: 'error'; error: string };

self.onmessage = async (event: MessageEvent<WorkerInboundMessage>) => {
  const { id, file, maxInMemoryRows } = event.data;
  try {
    const result = await processUploadedFile(file, {
      maxInMemoryRows,
      onProgress: (payload) => {
        const msg: WorkerOutboundMessage = { id, type: 'progress', payload };
        self.postMessage(msg);
      },
    });
    const doneMsg: WorkerOutboundMessage = { id, type: 'success', payload: result };
    self.postMessage(doneMsg);
  } catch (err) {
    const errMsg: WorkerOutboundMessage = {
      id,
      type: 'error',
      error: err instanceof Error ? err.message : 'Gagal membaca file besar di background worker.',
    };
    self.postMessage(errMsg);
  }
};
