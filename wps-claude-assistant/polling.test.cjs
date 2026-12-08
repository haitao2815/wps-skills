const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = readFileSync(join(__dirname, 'main.js'), 'utf8');

function setup() {
    const polls = [];
    const results = [];
    const timers = new Map();
    let timerId = 0;
    const doc = {
        Name: 'sleep-resume-test.docx',
        FullName: '/tmp/sleep-resume-test.docx',
        Paragraphs: { Count: 1 }
    };

    class MockRequest {
        open(method) { this.method = method; }
        setRequestHeader() {}
        send(body) {
            if (this.method === 'GET') polls.push(this);
            else results.push(JSON.parse(body));
        }
        abort() { this.onabort?.(); }
        respond(command) {
            this.status = 200;
            this.responseText = JSON.stringify({ command });
            this.onload?.();
        }
    }

    const addin = vm.createContext({
        Application: {
            Name: 'Microsoft Word',
            ActiveDocument: doc,
            Documents: { Count: 1, Item: () => doc }
        },
        console: { log() {}, error() {} },
        XMLHttpRequest: MockRequest,
        setTimeout(callback, delay) {
            timers.set(++timerId, { callback, delay });
            return timerId;
        },
        clearTimeout(id) { timers.delete(id); }
    });
    vm.runInContext(source, addin);
    addin.OnAddinLoad({});
    return {
        addin, polls, results, timers,
        runTimer(delay) {
            const entry = [...timers].find(([, timer]) => timer.delay === delay);
            assert.ok(entry, `expected a ${delay}ms timer`);
            const [id, timer] = entry;
            timers.delete(id);
            timer.callback();
        }
    };
}

const listDocuments = { action: 'getOpenDocuments', requestId: 'list-after-resume' };

test('an interrupted poll recovers and lists the document that stayed open', () => {
    const { polls, results, runTimer } = setup();
    polls[0].abort();
    runTimer(500);
    polls[1].respond(listDocuments);
    assert.equal(results.length, 1);
    assert.equal(results[0].requestId, listDocuments.requestId);
    assert.equal(results[0].result.success, true);
    assert.deepEqual(results[0].result.data.documents, [
        { name: 'sleep-resume-test.docx', path: '/tmp/sleep-resume-test.docx', paragraphs: 1, active: true }
    ]);
});

test('a silent request is retired and a late response cannot execute a command', () => {
    const { polls, results, runTimer } = setup();
    runTimer(5500);
    polls[0].respond(listDocuments);
    assert.equal(results.length, 0);
    runTimer(500);
    polls[1].respond(listDocuments);
    assert.equal(results.length, 1);
});

test('repeated load and overlapping completion signals leave one polling loop', () => {
    const { addin, polls, timers, runTimer } = setup();
    addin.OnAddinLoad({});
    assert.equal(polls.length, 1);
    polls[0].onerror();
    polls[0].ontimeout();
    assert.equal(timers.size, 1);
    runTimer(500);
    assert.equal(polls.length, 2);
});

test('stop discards pending work and an explicit restart polls once', () => {
    const { addin, polls, results, timers } = setup();
    addin.stopPolling();
    assert.equal(timers.size, 0);
    addin.startPolling();
    assert.equal(polls.length, 2);
    polls[0].respond(listDocuments);
    assert.equal(results.length, 0);
    polls[1].respond(listDocuments);
    assert.equal(results.length, 1);
    assert.equal(timers.size, 1);
    addin.stopPolling();
    assert.equal(timers.size, 0);
});

test('healthy, timed-out and unavailable-server polls keep the normal cadence', () => {
    const { polls, results, timers, runTimer } = setup();
    polls[0].respond();
    runTimer(500);
    polls[1].ontimeout();
    runTimer(500);
    polls[2].status = 503;
    polls[2].onload();
    runTimer(500);
    polls[3].respond(listDocuments);
    assert.equal(results.length, 1);
    assert.equal(timers.size, 1);
});
