/**
 * 求人ボックス向け求人XMLフィード生成スクリプト（MVP / 手動反映型）
 *
 * セットアップ手順:
 *   1. 求人マスタ用スプレッドシートを用意し、シート名 "jobs" を作成する
 *   2. 1行目に以下のヘッダを設定する（順序は自由）:
 *      job_id, title, description, company_name, location, salary,
 *      employment_type, category, job_url, publish_flag, updated_at, status
 *   3. スプレッドシートのメニュー → 拡張機能 → Apps Script で本ファイル群を貼り付ける
 *   4. 「デプロイ」→「新しいデプロイ」→「ウェブアプリ」で公開する
 *      - 次のユーザーとして実行: 自分
 *      - アクセスできるユーザー: 全員
 *   5. 発行された URL を開き「反映する」ボタンで XML を再生成する
 *   6. XML フィードは `<ウェブアプリURL>?feed=xml` で取得できる
 */

const SHEET_NAME = 'jobs';
const CACHE_XML_KEY = 'published_xml';
const CACHE_UPDATED_KEY = 'published_xml_updated_at';

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.feed === 'xml') {
    return serveXml_();
  }
  return serveUi_();
}

function serveUi_() {
  const props = PropertiesService.getScriptProperties();
  const tpl = HtmlService.createTemplateFromFile('index');
  tpl.xmlUrl = ScriptApp.getService().getUrl() + '?feed=xml';
  tpl.updatedAt = props.getProperty(CACHE_UPDATED_KEY) || '(未反映)';
  return tpl.evaluate()
    .setTitle('求人ボックス向けフィード管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function serveXml_() {
  const xml = PropertiesService.getScriptProperties().getProperty(CACHE_XML_KEY)
    || '<?xml version="1.0" encoding="UTF-8"?>\n<jobs/>';
  return ContentService.createTextOutput(xml)
    .setMimeType(ContentService.MimeType.XML);
}

/**
 * 「反映」ボタンから呼び出される。
 * スプレッドシートの最新状態から XML を生成し、ScriptProperties に保存する。
 */
function refreshFeed() {
  const result = generateXml_();
  const props = PropertiesService.getScriptProperties();
  const now = Utilities.formatDate(
    new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'
  );
  props.setProperty(CACHE_XML_KEY, result.xml);
  props.setProperty(CACHE_UPDATED_KEY, now);
  return {
    ok: true,
    updatedAt: now,
    jobCount: result.count,
    xmlLength: result.xml.length
  };
}

function generateXml_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error('シート "' + SHEET_NAME + '" が見つかりません。');
  }
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return { xml: '<?xml version="1.0" encoding="UTF-8"?>\n<jobs/>', count: 0 };
  }

  const headers = values[0].map(function(h) { return String(h).trim(); });
  const col = {};
  headers.forEach(function(name, i) { col[name] = i; });

  const required = [
    'job_id', 'title', 'description', 'company_name',
    'location', 'job_url', 'publish_flag', 'updated_at'
  ];
  required.forEach(function(name) {
    if (!(name in col)) {
      throw new Error('必須カラム "' + name + '" がヘッダにありません。');
    }
  });

  const tz = Session.getScriptTimeZone();
  const seen = Object.create(null);
  const items = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowNum = i + 1;
    const jobId = String(row[col.job_id] == null ? '' : row[col.job_id]).trim();
    if (!jobId) continue;

    if (seen[jobId]) {
      throw new Error('job_id が重複しています: ' + jobId + '（行 ' + rowNum + '）');
    }
    seen[jobId] = true;

    const publishFlag = String(row[col.publish_flag]).trim();
    if (publishFlag !== '1') continue;

    if ('status' in col) {
      const status = String(row[col.status] || '').trim().toLowerCase();
      if (status && status !== 'active') continue;
    }

    for (let j = 0; j < required.length; j++) {
      const name = required[j];
      if (name === 'publish_flag') continue;
      const v = row[col[name]];
      if (v === '' || v == null) {
        throw new Error('必須項目 "' + name + '" が空です（job_id: ' + jobId + ', 行 ' + rowNum + '）');
      }
    }

    items.push(buildJobXml_(row, col, tz));
  }

  const xml =
    '<?xml version="1.0" encoding="UTF-8"?>\n' +
    '<jobs>\n' +
    (items.length ? items.join('\n') + '\n' : '') +
    '</jobs>';

  return { xml: xml, count: items.length };
}

function buildJobXml_(row, col, tz) {
  const get = function(name) {
    return name in col ? row[col[name]] : '';
  };
  return [
    '  <job>',
    '    <id>' + esc_(get('job_id')) + '</id>',
    '    <title>' + esc_(get('title')) + '</title>',
    '    <description>' + esc_(get('description')) + '</description>',
    '    <company>' + esc_(get('company_name')) + '</company>',
    '    <location>' + esc_(get('location')) + '</location>',
    '    <salary>' + esc_(get('salary')) + '</salary>',
    '    <employment_type>' + esc_(get('employment_type')) + '</employment_type>',
    '    <category>' + esc_(get('category')) + '</category>',
    '    <url>' + esc_(get('job_url')) + '</url>',
    '    <updated_at>' + esc_(formatDate_(get('updated_at'), tz)) + '</updated_at>',
    '  </job>'
  ].join('\n');
}

function formatDate_(value, tz) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  }
  return String(value == null ? '' : value);
}

function esc_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}
