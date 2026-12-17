import { parentPort } from 'node:worker_threads';
import { ServiceHost, type RpcRequest } from './rpc';

/** Worker thread entry: reads, compares and writes workbooks off the extension host's thread. */
const port = parentPort;
if (port === null) {
  throw new Error('worker.ts must run in a worker thread');
}
const host = new ServiceHost();
port.on('message', (request: RpcRequest) => {
  void host.handle(request).then((response) => {
    port.postMessage(response);
  });
});
