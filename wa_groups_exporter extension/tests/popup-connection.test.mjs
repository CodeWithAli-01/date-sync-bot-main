import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

const manifest = JSON.parse(readFileSync(new URL('../manifest.json', import.meta.url), 'utf8'));
const popup = readFileSync(new URL('../popup.js', import.meta.url), 'utf8');

function setup({ connected = false, jobError } = {}) {
  const events = [];
  const chrome = {
    runtime: { getManifest: () => manifest },
    tabs: {
      query: async () => [{ id: 1 }, { id: 2, active: true }],
      sendMessage: async (tabId, msg, { frameId }) => {
        assert.equal(tabId, 2);
        assert.equal(frameId, 0);
        events.push(msg.type);
        if (!connected) throw Error('Could not establish connection. Receiving end does not exist.');
        if (msg.type === 'START_JOB' && jobError) throw jobError;
        return { ok: true };
      },
    },
    scripting: {
      executeScript: async ({ target, files, world }) => {
        assert.equal(target.tabId, 2);
        assert.equal(target.frameIds[0], 0);
        events.push([world, ...files]);
        if (world === 'ISOLATED') connected = true;
      },
    },
  };
  const context = vm.createContext({ chrome });
  vm.runInContext(popup.slice(0, popup.indexOf('async function save()')), context);
  return { call: context.call, events };
}

test('a disconnected tab loads the manifest scripts once before concurrent commands', async () => {
  const { call, events } = setup();
  await Promise.all([call({ type: 'SYNC_GROUPS' }), call({ type: 'START_JOB' })]);
  assert.deepEqual(events, [
    'PING',
    ['MAIN', 'media-identity.js', 'group-diagnostic.js', 'page-bridge.js'],
    ['ISOLATED', 'content.js'],
    'PING',
    'SYNC_GROUPS',
    'START_JOB',
  ]);
});

test('an export command is sent only once if the response channel closes', async () => {
  const jobError = Error('The message port closed before a response was received.');
  const { call, events } = setup({ connected: true, jobError });
  await assert.rejects(call({ type: 'START_JOB' }), error => error === jobError);
  assert.deepEqual(events, ['PING', 'START_JOB']);
});
