import { describe, expect, it } from 'vitest';
import { CompareClient } from '../../src/producer/compare-client';
import type { ProducerRequest, ProducerResponse } from '../../src/producer/protocol';

interface MockWorkerRecord {
  worker: Worker;
  terminated: boolean;
  sent: ProducerRequest[];
  emit: (response: ProducerResponse) => void;
}

function makeMockWorkerFactory(): { records: MockWorkerRecord[]; create: () => Worker } {
  const records: MockWorkerRecord[] = [];
  const create = (): Worker => {
    const record: MockWorkerRecord = {
      worker: undefined as unknown as Worker,
      terminated: false,
      sent: [],
      emit: () => {},
    };
    const fake = {
      onmessage: null as ((event: MessageEvent<ProducerResponse>) => void) | null,
      onerror: null as ((event: ErrorEvent) => void) | null,
      onmessageerror: null as (() => void) | null,
      postMessage: (msg: ProducerRequest) => {
        record.sent.push(msg);
      },
      terminate: () => {
        record.terminated = true;
      },
    } as unknown as Worker;
    record.worker = fake;
    record.emit = (response: ProducerResponse) => {
      fake.onmessage?.({ data: response } as MessageEvent<ProducerResponse>);
    };
    records.push(record);
    return fake;
  };
  return { records, create };
}

describe('CompareClient worker crash recovery', () => {
  it('terminates the worker on fatal WASM failure and respawns a clean worker on the next request', async () => {
    const { records, create } = makeMockWorkerFactory();
    const client = new CompareClient(create);
    const bytes = new TextEncoder().encode('doc');

    const first = client.compare(bytes, bytes, 'rust');
    expect(records).toHaveLength(1);
    const req1 = records[0]!.sent[0]!;
    expect(req1.type).toBe('compare');
    if (req1.type === 'compare') {
      expect(req1.engine).toBe('rust');
    }

    records[0]!.emit({ type: 'failed', id: req1.id, message: 'unreachable', fatal: true });
    await expect(first).rejects.toThrow('unreachable');
    expect(records[0]!.terminated).toBe(true);

    const second = client.compare(bytes, bytes, 'docxodus');
    expect(records).toHaveLength(2);
    const req2 = records[1]!.sent[0]!;
    expect(req2.type).toBe('compare');
    if (req2.type === 'compare') {
      expect(req2.engine).toBe('docxodus');
    }

    const outBuf = bytes.slice().buffer;
    records[1]!.emit({ type: 'compared', id: req2.id, trackedChanges: outBuf, engineMs: 42 });
    const res = await second;
    expect(res.engineMs).toBe(42);
    expect(res.trackedChanges).toEqual(bytes);
    expect(records[1]!.terminated).toBe(false);

    client.terminate();
    expect(records[1]!.terminated).toBe(true);
  });

  it('keeps the same worker alive for non-fatal errors', async () => {
    const { records, create } = makeMockWorkerFactory();
    const client = new CompareClient(create);
    const bytes = new TextEncoder().encode('doc');

    const first = client.compare(bytes, bytes, 'rust');
    const req1 = records[0]!.sent[0]!;
    records[0]!.emit({ type: 'failed', id: req1.id, message: 'unsupported block element: w:foo' });
    await expect(first).rejects.toThrow('unsupported block element');
    expect(records[0]!.terminated).toBe(false);

    const second = client.compare(bytes, bytes, 'docxodus');
    expect(records).toHaveLength(1);
    const req2 = records[0]!.sent[1]!;
    records[0]!.emit({ type: 'compared', id: req2.id, trackedChanges: bytes.slice().buffer, engineMs: 7 });
    const res = await second;
    expect(res.engineMs).toBe(7);

    client.terminate();
  });

  it('defaults renderHtml to rust and forwards explicit docxodus fallback', async () => {
    const { records, create } = makeMockWorkerFactory();
    const client = new CompareClient(create);
    const bytes = new TextEncoder().encode('docx');

    const first = client.renderHtml(bytes);
    const req1 = records[0]!.sent[0]!;
    expect(req1.type).toBe('render-html');
    if (req1.type === 'render-html') expect(req1.engine).toBe('rust');
    records[0]!.emit({ type: 'rendered', id: req1.id, html: '<div>rust</div>' });
    expect(await first).toBe('<div>rust</div>');

    const second = client.renderHtml(bytes, 'docxodus');
    const req2 = records[0]!.sent[1]!;
    expect(req2.type).toBe('render-html');
    if (req2.type === 'render-html') expect(req2.engine).toBe('docxodus');
    records[0]!.emit({ type: 'rendered', id: req2.id, html: '<div>net</div>' });
    expect(await second).toBe('<div>net</div>');

    client.terminate();
  });
});
