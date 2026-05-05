/**
 * Gmail内の特定人物に関連するメールをOpenAI APIで分類し、スプレッドシートへ保存するGoogle Apps Scriptです。
 *
 * 使い方:
 * 1. Googleスプレッドシートを作成する
 * 2. 拡張機能 > Apps Script を開く
 * 3. このCode.gs全文を貼り付ける
 * 4. プロジェクトの設定 > スクリプト プロパティに OPENAI_API_KEY を追加する
 * 5. スプレッドシートを再読み込みし、上部メニュー「Gmail整理」から実行する
 */

const SHEET_NAMES = {
  settings: '設定',
  mails: 'メール一覧',
  extracts: '抽出リスト',
  peopleSummary: '人物別まとめ',
};

const SETTING_KEYS = {
  targetName: '対象者名',
  gmailQuery: 'Gmail検索条件',
  fetchCount: '取得件数',
  categories: '分類カテゴリ',
};

const DEFAULT_TARGET_NAME = '中島薫';
const DEFAULT_GMAIL_QUERY = '"中島薫" OR "中島 薫"';
const DEFAULT_FETCH_COUNT = 20;
const DEFAULT_CATEGORIES = [
  '食事の場所',
  'アーティスト',
  '本',
  '店',
  '人物',
  '名言',
  '考え方',
  'その他',
];

const OPENAI_MODEL = 'gpt-4.1-mini';
const OPENAI_ENDPOINT = 'https://api.openai.com/v1/chat/completions';
const MAX_BODY_CHARS = 12000;
const PROCESSED_MESSAGE_IDS_KEY = 'PROCESSED_GMAIL_MESSAGE_IDS';

/**
 * スプレッドシートを開いたときに上部メニューを追加します。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gmail整理')
    .addItem('中島薫さんのメールを整理する', 'organizeNakajimaKaoruEmails')
    .addSeparator()
    .addItem('初期設定シートを作成/更新する', 'setupSheets')
    .addToUi();
}

/**
 * 初回実行用: 必要なシート・見出し・初期設定を作成します。
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const settingsSheet = getOrCreateSheet_(ss, SHEET_NAMES.settings);
  ensureSettings_(settingsSheet);

  const mailsSheet = getOrCreateSheet_(ss, SHEET_NAMES.mails);
  ensureHeader_(mailsSheet, [
    'processedAt',
    'messageId',
    'threadId',
    'date',
    'from',
    'subject',
    'gmailUrl',
    'bodyPreview',
  ]);

  const extractsSheet = getOrCreateSheet_(ss, SHEET_NAMES.extracts);
  ensureHeader_(extractsSheet, [
    'processedAt',
    'messageId',
    'date',
    'from',
    'subject',
    'category',
    'title',
    'detail',
    'quote',
    'confidence',
  ]);

  const peopleSummarySheet = getOrCreateSheet_(ss, SHEET_NAMES.peopleSummary);
  ensureHeader_(peopleSummarySheet, [
    'person',
    'count',
    'latestDate',
    'titles',
    'details',
  ]);

  SpreadsheetApp.flush();
}

/**
 * メニューから実行するメイン関数です。
 */
function organizeNakajimaKaoruEmails() {
  try {
    setupSheets();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = readSettings_(ss.getSheetByName(SHEET_NAMES.settings));
    const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');

    if (!apiKey) {
      throw new Error('Script PropertiesにOPENAI_API_KEYが設定されていません。');
    }
    if (!settings.gmailQuery) {
      throw new Error('設定シートの「Gmail検索条件」が空です。');
    }

    const processedIds = getProcessedMessageIds_();
    const existingIds = getExistingMessageIds_(ss.getSheetByName(SHEET_NAMES.mails));
    existingIds.forEach(function (id) {
      processedIds[id] = true;
    });

    const threads = GmailApp.search(settings.gmailQuery, 0, settings.fetchCount);
    Logger.log('Gmail検索条件: %s / 取得スレッド数: %s', settings.gmailQuery, threads.length);

    const mailsSheet = ss.getSheetByName(SHEET_NAMES.mails);
    const extractsSheet = ss.getSheetByName(SHEET_NAMES.extracts);
    const now = new Date();
    const mailRows = [];
    const extractRows = [];
    let processedCount = 0;
    let skippedCount = 0;

    for (let i = 0; i < threads.length; i++) {
      const thread = threads[i];
      const messages = thread.getMessages();

      for (let j = 0; j < messages.length; j++) {
        const message = messages[j];
        const messageId = message.getId();

        if (processedIds[messageId]) {
          skippedCount++;
          continue;
        }

        try {
          const date = message.getDate();
          const from = message.getFrom();
          const subject = message.getSubject();
          const body = normalizeBody_(message.getPlainBody() || stripHtml_(message.getBody()));
          const bodyForOpenAI = body.substring(0, MAX_BODY_CHARS);
          const gmailUrl = buildGmailMessageUrl_(thread.getId());

          const extractedItems = classifyEmailWithOpenAI_({
            apiKey: apiKey,
            targetName: settings.targetName,
            categories: settings.categories,
            subject: subject,
            from: from,
            date: date,
            body: bodyForOpenAI,
          });

          mailRows.push([
            now,
            messageId,
            thread.getId(),
            date,
            from,
            subject,
            gmailUrl,
            body.substring(0, 500),
          ]);

          extractedItems.forEach(function (item) {
            extractRows.push([
              now,
              messageId,
              date,
              from,
              subject,
              sanitizeCategory_(item.category, settings.categories),
              item.title || '',
              item.detail || '',
              item.quote || '',
              normalizeConfidence_(item.confidence),
            ]);
          });

          processedIds[messageId] = true;
          processedCount++;
          Utilities.sleep(250);
        } catch (messageError) {
          Logger.log(
            'メール処理エラー messageId=%s subject=%s error=%s stack=%s',
            messageId,
            message.getSubject(),
            messageError.message,
            messageError.stack
          );
        }
      }
    }

    appendRows_(mailsSheet, mailRows);
    appendRows_(extractsSheet, extractRows);
    saveProcessedMessageIds_(processedIds);
    rebuildPeopleSummary_(ss);

    Logger.log(
      '完了: 新規処理メール=%s / スキップ=%s / 抽出件数=%s',
      processedCount,
      skippedCount,
      extractRows.length
    );
  } catch (error) {
    Logger.log('全体エラー: %s stack=%s', error.message, error.stack);
    throw error;
  }
}

/**
 * OpenAI APIでメール本文からカテゴリ別情報を抽出します。
 */
function classifyEmailWithOpenAI_(params) {
  const prompt = [
    '次のメール本文から、指定カテゴリに該当する情報を抽出してください。',
    '対象者名: ' + params.targetName,
    'カテゴリ: ' + params.categories.join(', '),
    '',
    'ルール:',
    '- 本文に明確に書かれている情報だけを抽出してください。',
    '- 1つのメールから複数件抽出して構いません。',
    '- 該当情報がない場合は items を空配列にしてください。',
    '- category は指定カテゴリのいずれかにしてください。',
    '- title は短い見出しにしてください。',
    '- detail は抽出内容の説明にしてください。',
    '- quote は根拠となる本文中の短い引用にしてください。',
    '- confidence は0から1の数値にしてください。',
    '',
    '件名: ' + params.subject,
    '差出人: ' + params.from,
    '日付: ' + Utilities.formatDate(params.date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
    '',
    '本文:',
    params.body,
  ].join('\n');

  const payload = {
    model: OPENAI_MODEL,
    temperature: 0.2,
    response_format: {
      type: 'json_schema',
      json_schema: {
        name: 'email_extraction_result',
        strict: true,
        schema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            items: {
              type: 'array',
              items: {
                type: 'object',
                additionalProperties: false,
                properties: {
                  category: { type: 'string', enum: params.categories },
                  title: { type: 'string' },
                  detail: { type: 'string' },
                  quote: { type: 'string' },
                  confidence: { type: 'number' },
                },
                required: ['category', 'title', 'detail', 'quote', 'confidence'],
              },
            },
          },
          required: ['items'],
        },
      },
    },
    messages: [
      {
        role: 'system',
        content: 'あなたは日本語メールから固有名詞・場所・人物・考え方・引用を正確に抽出するアシスタントです。必ずJSONスキーマに従って返答してください。',
      },
      {
        role: 'user',
        content: prompt,
      },
    ],
  };

  const response = UrlFetchApp.fetch(OPENAI_ENDPOINT, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + params.apiKey,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (statusCode < 200 || statusCode >= 300) {
    Logger.log('OpenAI APIエラー status=%s body=%s', statusCode, responseText);
    throw new Error('OpenAI APIエラー: HTTP ' + statusCode);
  }

  const apiResult = JSON.parse(responseText);
  const content = apiResult.choices && apiResult.choices[0] && apiResult.choices[0].message && apiResult.choices[0].message.content;

  if (!content) {
    Logger.log('OpenAI APIレスポンスにcontentがありません: %s', responseText);
    return [];
  }

  try {
    const parsed = JSON.parse(content);
    return Array.isArray(parsed.items) ? parsed.items : [];
  } catch (parseError) {
    Logger.log('OpenAI JSON解析エラー content=%s error=%s', content, parseError.message);
    return [];
  }
}

function readSettings_(settingsSheet) {
  const values = settingsSheet.getDataRange().getValues();
  const map = {};

  values.forEach(function (row) {
    const key = String(row[0] || '').trim();
    if (key) {
      map[key] = row[1];
    }
  });

  return {
    targetName: String(map[SETTING_KEYS.targetName] || DEFAULT_TARGET_NAME).trim(),
    gmailQuery: String(map[SETTING_KEYS.gmailQuery] || DEFAULT_GMAIL_QUERY).trim(),
    fetchCount: parsePositiveInteger_(map[SETTING_KEYS.fetchCount], DEFAULT_FETCH_COUNT),
    categories: parseCategories_(map[SETTING_KEYS.categories]),
  };
}

function ensureSettings_(sheet) {
  ensureHeader_(sheet, ['項目', '値']);
  const currentValues = sheet.getDataRange().getValues();
  const existingKeys = {};

  currentValues.forEach(function (row) {
    const key = String(row[0] || '').trim();
    if (key) {
      existingKeys[key] = true;
    }
  });

  const defaultRows = [
    [SETTING_KEYS.targetName, DEFAULT_TARGET_NAME],
    [SETTING_KEYS.gmailQuery, DEFAULT_GMAIL_QUERY],
    [SETTING_KEYS.fetchCount, DEFAULT_FETCH_COUNT],
    [SETTING_KEYS.categories, DEFAULT_CATEGORIES.join('\n')],
  ];

  const rowsToAppend = defaultRows.filter(function (row) {
    return !existingKeys[row[0]];
  });

  appendRows_(sheet, rowsToAppend);
  sheet.autoResizeColumns(1, 2);
}

function ensureHeader_(sheet, headers) {
  const currentHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  const hasHeaders = headers.every(function (header, index) {
    return currentHeaders[index] === header;
  });

  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
}

function getOrCreateSheet_(ss, sheetName) {
  return ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
}

function appendRows_(sheet, rows) {
  if (!rows || rows.length === 0) {
    return;
  }

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function getExistingMessageIds_(sheet) {
  const ids = {};
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return ids;
  }

  const values = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  values.forEach(function (row) {
    const messageId = String(row[0] || '').trim();
    if (messageId) {
      ids[messageId] = true;
    }
  });

  return ids;
}

function getProcessedMessageIds_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROCESSED_MESSAGE_IDS_KEY);
  if (!raw) {
    return {};
  }

  try {
    return JSON.parse(raw);
  } catch (error) {
    Logger.log('処理済みIDの読み込みに失敗しました。初期化します。error=%s raw=%s', error.message, raw);
    return {};
  }
}

function saveProcessedMessageIds_(processedIds) {
  const ids = Object.keys(processedIds).slice(-5000);
  const compact = {};
  ids.forEach(function (id) {
    compact[id] = true;
  });

  PropertiesService.getScriptProperties().setProperty(PROCESSED_MESSAGE_IDS_KEY, JSON.stringify(compact));
}

function rebuildPeopleSummary_(ss) {
  const extractsSheet = ss.getSheetByName(SHEET_NAMES.extracts);
  const summarySheet = ss.getSheetByName(SHEET_NAMES.peopleSummary);
  const lastRow = extractsSheet.getLastRow();

  if (lastRow < 2) {
    return;
  }

  const values = extractsSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const summary = {};

  values.forEach(function (row) {
    const date = row[2];
    const category = row[5];
    const title = String(row[6] || '').trim();
    const detail = String(row[7] || '').trim();

    if (category !== '人物' || !title) {
      return;
    }

    if (!summary[title]) {
      summary[title] = {
        count: 0,
        latestDate: date,
        titles: {},
        details: [],
      };
    }

    summary[title].count++;
    summary[title].titles[title] = true;
    if (detail && summary[title].details.indexOf(detail) === -1) {
      summary[title].details.push(detail);
    }
    if (date && (!summary[title].latestDate || date > summary[title].latestDate)) {
      summary[title].latestDate = date;
    }
  });

  summarySheet.clearContents();
  ensureHeader_(summarySheet, ['person', 'count', 'latestDate', 'titles', 'details']);

  const rows = Object.keys(summary)
    .sort()
    .map(function (person) {
      const item = summary[person];
      return [
        person,
        item.count,
        item.latestDate,
        Object.keys(item.titles).join(', '),
        item.details.slice(0, 10).join('\n'),
      ];
    });

  appendRows_(summarySheet, rows);
}

function parseCategories_(value) {
  const raw = String(value || DEFAULT_CATEGORIES.join('\n'));
  const categories = raw
    .split(/[\n,、]/)
    .map(function (category) {
      return category.trim();
    })
    .filter(function (category, index, self) {
      return category && self.indexOf(category) === index;
    });

  return categories.length > 0 ? categories : DEFAULT_CATEGORIES;
}

function parsePositiveInteger_(value, defaultValue) {
  const parsed = parseInt(value, 10);
  return parsed > 0 ? parsed : defaultValue;
}

function sanitizeCategory_(category, categories) {
  return categories.indexOf(category) >= 0 ? category : 'その他';
}

function normalizeConfidence_(confidence) {
  const numberValue = Number(confidence);
  if (isNaN(numberValue)) {
    return '';
  }
  return Math.max(0, Math.min(1, numberValue));
}

function normalizeBody_(body) {
  return String(body || '')
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function stripHtml_(html) {
  return String(html || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

function buildGmailMessageUrl_(threadId) {
  return 'https://mail.google.com/mail/u/0/#all/' + encodeURIComponent(threadId);
}
