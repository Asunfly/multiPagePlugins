(function(root, factory) {
  const exportsObject = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = exportsObject;
  }
  root.MultiPageOutlookEmailApi = exportsObject;
})(typeof globalThis !== 'undefined' ? globalThis : this, function() {
  const FOLDERS = ['inbox', 'junkemail'];

  function normalizeBaseUrl(rawValue) {
    const value = String(rawValue || '').trim();
    if (!value) return '';

    const candidate = /^[a-zA-Z][a-zA-Z\d+\-.]*:\/\//.test(value) ? value : `http://${value}`;
    try {
      const parsed = new URL(candidate);
      return parsed.origin.replace(/\/$/, '');
    } catch {
      return '';
    }
  }

  function extractOtpCode(content) {
    const text = String(content || '');
    if (!text) return '';

    const patterns = [
      /Your ChatGPT code is\s*(\d{6})/i,
      /ChatGPT code is\s*(\d{6})/i,
      /verification code to continue:\s*(\d{6})/i,
      /Subject:.*?(\d{6})/is,
    ];

    for (const pattern of patterns) {
      const match = text.match(pattern);
      if (match) return match[1];
    }

    const fallback = text.match(/(?<!\d)(\d{6})(?!\d)/);
    return fallback ? fallback[1] : '';
  }

  function buildMessageKey(folder, message) {
    return `${folder}:${message?.id || ''}`;
  }

  function composeMessageText(message) {
    return [
      String(message?.subject || ''),
      String(message?.body_preview || ''),
      String(message?.from || ''),
    ].join('\n');
  }

  function isOpenAIMessage(message) {
    const sender = String(message?.from || '').toLowerCase();
    const text = composeMessageText(message).toLowerCase();
    return sender.includes('openai') || text.includes('openai') || text.includes('chatgpt code');
  }

  function getMessageTimestamp(message) {
    const rawDate = message?.date;
    if (!rawDate) return 0;
    const parsed = Date.parse(String(rawDate));
    return Number.isFinite(parsed) ? parsed : 0;
  }

  function sortMessagesNewestFirst(messages) {
    return [...(messages || [])].sort((left, right) => {
      const rightTs = getMessageTimestamp(right);
      const leftTs = getMessageTimestamp(left);
      if (rightTs !== leftTs) return rightTs - leftTs;
      return String(right?.id || '').localeCompare(String(left?.id || ''));
    });
  }

  async function fetchFolderEmails({
    fetchImpl = fetch,
    baseUrl,
    apiKey,
    email,
    folder,
    requestTimeoutMs = 30000,
  }) {
    const normalizedBaseUrl = normalizeBaseUrl(baseUrl);
    if (!normalizedBaseUrl) {
      throw new Error('OutlookEmail API base URL is empty or invalid.');
    }
    if (!apiKey) {
      throw new Error('OutlookEmail API key is empty.');
    }
    if (!email) {
      throw new Error('Target email is empty.');
    }

    const url = new URL(`${normalizedBaseUrl}/api/external/emails`);
    url.searchParams.set('email', email);
    url.searchParams.set('folder', folder);

    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), requestTimeoutMs) : null;

    try {
      const response = await fetchImpl(url.toString(), {
        method: 'GET',
        headers: {
          'Accept': 'application/json',
          'X-API-Key': apiKey,
        },
        signal: controller ? controller.signal : undefined,
      });

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}`);
      }

      const payload = await response.json();
      if (!payload?.success) {
        throw new Error(payload?.error || `${folder} returned success=false`);
      }
      return payload;
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  async function collectFolderMessages(options) {
    const messages = [];
    let lastError = null;
    const results = await Promise.allSettled(
      FOLDERS.map((folder) => fetchFolderEmails({ ...options, folder }))
    );

    let hadSuccess = false;
    results.forEach((result, index) => {
      const folder = FOLDERS[index];
      if (result.status === 'fulfilled') {
        hadSuccess = true;
        for (const item of result.value.emails || []) {
          messages.push({ ...item, folder });
        }
      } else {
        lastError = result.reason;
      }
    });

    if (!hadSuccess && lastError) {
      throw lastError;
    }

    return messages;
  }

  function extractCodeFromNewMessages(messages, knownIds) {
    const nextMessages = [];
    for (const message of messages || []) {
      const key = buildMessageKey(message.folder || '', message);
      if (!key || knownIds.has(key)) continue;
      knownIds.add(key);
      nextMessages.push(message);
    }

    const prioritized = sortMessagesNewestFirst(nextMessages.filter(isOpenAIMessage));
    const fallback = sortMessagesNewestFirst(nextMessages.filter(message => !prioritized.includes(message)));

    for (const group of [prioritized, fallback]) {
      for (const message of group) {
        const code = extractOtpCode(composeMessageText(message));
        if (code) return code;
      }
    }

    return '';
  }

  function extractCodeFromMessages(messages) {
    const prioritized = sortMessagesNewestFirst((messages || []).filter(isOpenAIMessage));
    const fallback = sortMessagesNewestFirst((messages || []).filter(message => !prioritized.includes(message)));

    for (const group of [prioritized, fallback]) {
      for (const message of group) {
        const code = extractOtpCode(composeMessageText(message));
        if (code) return code;
      }
    }

    return '';
  }

  async function pollForOpenAIMessageCode({
    fetchImpl = fetch,
    baseUrl,
    apiKey,
    email,
    timeoutMs = 120000,
    intervalMs = 3000,
    requestTimeoutMs = 30000,
    notBeforeMs = 0,
    fallbackAfterAttempts = 3,
    sleep = (ms) => new Promise(resolve => setTimeout(resolve, ms)),
  }) {
    const knownIds = new Set();
    const initialMessages = await collectFolderMessages({
      fetchImpl,
      baseUrl,
      apiKey,
      email,
      requestTimeoutMs,
    });
    for (const message of initialMessages) {
      knownIds.add(buildMessageKey(message.folder || '', message));
    }

    if (notBeforeMs > 0) {
      const recentMessages = initialMessages.filter((message) => getMessageTimestamp(message) >= notBeforeMs);
      const recentCode = extractCodeFromMessages(recentMessages);
      if (recentCode) return recentCode;
    }

    const deadline = Date.now() + timeoutMs;
    let attempt = 0;
    while (Date.now() < deadline) {
      attempt += 1;
      const messages = await collectFolderMessages({
        fetchImpl,
        baseUrl,
        apiKey,
        email,
        requestTimeoutMs,
      });
      const code = extractCodeFromNewMessages(messages, knownIds);
      if (code) return code;
      if (attempt > fallbackAfterAttempts) {
        const fallbackCode = extractCodeFromMessages(messages);
        if (fallbackCode) return fallbackCode;
      }
      await sleep(intervalMs);
    }

    return '';
  }

  return {
    FOLDERS,
    normalizeBaseUrl,
    extractOtpCode,
    fetchFolderEmails,
    collectFolderMessages,
    extractCodeFromNewMessages,
    extractCodeFromMessages,
    sortMessagesNewestFirst,
    pollForOpenAIMessageCode,
  };
});
