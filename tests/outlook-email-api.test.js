const test = require('node:test');
const assert = require('node:assert/strict');

const helper = require('../lib/outlook-email-api.js');

test('normalizeBaseUrl keeps explicit scheme and trims slash', () => {
  assert.equal(
    helper.normalizeBaseUrl('http://192.168.20.183:5010/'),
    'http://192.168.20.183:5010'
  );
});

test('extractOtpCode matches ChatGPT code from subject text', () => {
  assert.equal(
    helper.extractOtpCode('Your ChatGPT code is 654321'),
    '654321'
  );
});

test('pollForOpenAIMessageCode ignores initial messages and reads junkemail', async () => {
  const payloads = [
    {
      success: true,
      emails: [
        {
          id: 'old-inbox',
          from: 'OpenAI <otp@tm1.openai.com>',
          subject: 'Your ChatGPT code is 111111',
          body_preview: 'Your ChatGPT code is 111111',
        },
      ],
    },
    { success: true, emails: [] },
    { success: true, emails: [] },
    {
      success: true,
      emails: [
        {
          id: 'new-junk',
          from: 'noreply@tm.openai.com',
          subject: 'Your ChatGPT code is 222222',
          body_preview: '<title>Your ChatGPT code is 222222</title>',
        },
      ],
    },
  ];

  const calls = [];
  const fetchImpl = async (url, options = {}) => {
    const parsed = new URL(url);
    calls.push(parsed.searchParams.get('folder'));
    const payload = payloads.shift();
    assert.ok(payload, 'unexpected extra fetch call');
    return {
      ok: true,
      status: 200,
      json: async () => payload,
    };
  };

  const code = await helper.pollForOpenAIMessageCode({
    baseUrl: 'http://example.test',
    apiKey: 'secret-key',
    email: 'demo_user@hotmail.com',
    timeoutMs: 10,
    intervalMs: 0,
    requestTimeoutMs: 1000,
    fetchImpl,
    sleep: async () => {},
  });

  assert.equal(code, '222222');
  assert.deepEqual(calls, ['inbox', 'junkemail', 'inbox', 'junkemail']);
});

test('pollForOpenAIMessageCode falls back to matching initial message after retry window', async () => {
  const payload = {
    success: true,
    emails: [
      {
        id: 'initial-junk',
        from: 'OpenAI <otp@tm1.openai.com>',
        subject: 'Your ChatGPT code is 333333',
        body_preview: '<title>Your ChatGPT code is 333333</title>',
      },
    ],
  };

  const fetchImpl = async () => ({
    ok: true,
    status: 200,
    json: async () => payload,
  });

  const code = await helper.pollForOpenAIMessageCode({
    baseUrl: 'http://example.test',
    apiKey: 'secret-key',
    email: 'demo_user@hotmail.com',
    timeoutMs: 20,
    intervalMs: 0,
    requestTimeoutMs: 1000,
    fetchImpl,
    sleep: async () => {},
  });

  assert.equal(code, '333333');
});

test('collectFolderMessages fetches inbox and junkemail in parallel', async () => {
  const starts = [];
  const resolvers = {};

  const fetchImpl = (url) => {
    const parsed = new URL(url);
    const folder = parsed.searchParams.get('folder');
    starts.push(folder);
    return new Promise((resolve) => {
      resolvers[folder] = () => resolve({
        ok: true,
        status: 200,
        json: async () => ({ success: true, emails: [] }),
      });
    });
  };

  const pending = helper.collectFolderMessages({
    baseUrl: 'http://example.test',
    apiKey: 'secret-key',
    email: 'demo_user@hotmail.com',
    requestTimeoutMs: 1000,
    fetchImpl,
  });

  await new Promise(resolve => setTimeout(resolve, 0));
  assert.deepEqual(new Set(starts), new Set(['inbox', 'junkemail']));

  resolvers.inbox();
  resolvers.junkemail();
  const messages = await pending;
  assert.deepEqual(messages, []);
});

test('pollForOpenAIMessageCode returns a recent initial message immediately', async () => {
  const calls = [];
  const payload = {
    success: true,
    emails: [
      {
        id: 'recent-initial',
        from: 'OpenAI <otp@tm1.openai.com>',
        subject: 'Your ChatGPT code is 444444',
        body_preview: 'Your ChatGPT code is 444444',
        date: 'Tue, 08 Apr 2026 10:58:00 +0800',
      },
    ],
  };

  const fetchImpl = async (url) => {
    const parsed = new URL(url);
    calls.push(parsed.searchParams.get('folder'));
    return {
      ok: true,
      status: 200,
      json: async () => payload,
    };
  };

  const code = await helper.pollForOpenAIMessageCode({
    baseUrl: 'http://example.test',
    apiKey: 'secret-key',
    email: 'demo_user@hotmail.com',
    timeoutMs: 1000,
    intervalMs: 0,
    requestTimeoutMs: 1000,
    notBeforeMs: Date.parse('Tue, 08 Apr 2026 10:00:00 +0800'),
    fetchImpl,
    sleep: async () => {},
  });

  assert.equal(code, '444444');
  assert.equal(calls.length, 2);
});

test('extractCodeFromMessages prefers the newest matching message across folders', () => {
  const code = helper.extractCodeFromMessages([
    {
      id: 'older-inbox',
      folder: 'inbox',
      from: 'OpenAI <otp@tm1.openai.com>',
      subject: 'Your ChatGPT code is 111111',
      body_preview: 'Your ChatGPT code is 111111',
      date: 'Tue, 08 Apr 2026 10:00:00 +0800',
    },
    {
      id: 'newer-junk',
      folder: 'junkemail',
      from: 'OpenAI <otp@tm1.openai.com>',
      subject: 'Your ChatGPT code is 222222',
      body_preview: 'Your ChatGPT code is 222222',
      date: 'Tue, 08 Apr 2026 10:05:00 +0800',
    },
  ]);

  assert.equal(code, '222222');
});

test('pollForOpenAIMessageCode prefers the newest message after trigger time', async () => {
  const payload = {
    success: true,
    emails: [
      {
        id: 'old-before-trigger',
        from: 'OpenAI <otp@tm1.openai.com>',
        subject: 'Your ChatGPT code is 123123',
        body_preview: 'Your ChatGPT code is 123123',
        date: 'Tue, 08 Apr 2026 09:59:00 +0800',
      },
      {
        id: 'new-after-trigger',
        from: 'OpenAI <otp@tm1.openai.com>',
        subject: 'Your ChatGPT code is 456456',
        body_preview: 'Your ChatGPT code is 456456',
        date: 'Tue, 08 Apr 2026 10:02:00 +0800',
      },
    ],
  };

  const fetchImpl = async () => ({
    ok: true,
    status: 200,
    json: async () => payload,
  });

  const code = await helper.pollForOpenAIMessageCode({
    baseUrl: 'http://example.test',
    apiKey: 'secret-key',
    email: 'demo_user@hotmail.com',
    timeoutMs: 1000,
    intervalMs: 0,
    requestTimeoutMs: 1000,
    notBeforeMs: Date.parse('Tue, 08 Apr 2026 10:00:30 +0800'),
    fetchImpl,
    sleep: async () => {},
  });

  assert.equal(code, '456456');
});
