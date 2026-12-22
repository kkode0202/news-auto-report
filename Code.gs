/**
 * 関心分野ニュース 自動収集・要約・週間トレンド分析（v2）
 * 分野：食品・フードテック / AI / 株式
 * 収集（Google News RSS）→ AIによる要約・分類・キーワード抽出 → シートに蓄積 → 毎日メール配信 ＋ 毎週トレンドレポート
 *
 * 初回のみ、以下の順に実行：
 *  1) setApiKey()        … APIキーをスクリプトプロパティに保存（保存済みなら不要）
 *  2) setupSheets()      … 全記事シート・分野別タブ・週間シートを作成
 *  3) runBackfill()      … 直近7日分の記事を一括収集（メールが1通届く）
 *  4) runWeeklyTrend()   … 週間トレンドレポートのテスト（メールが1通届く）
 *  5) createTriggers()   … 毎日8時 runDaily ／ 毎週月曜9時 runWeeklyTrend を自動実行
 */

// ===== 設定 =====
const CONFIG = {
  LANG: 'ja',               // 要約・メールの言語：'ja' 日本語 ／ 'ko' 韓国語
  FIELDS: {
    food:  { name: '食品・フードテック', keywords: ['食品 DX', 'フードテック', '給食 AI', '健康 食事 アプリ'] },
    ai:    { name: 'AI',               keywords: ['生成AI', 'AI 導入 企業', 'データ分析 AI'] },
    stock: { name: '株式',             keywords: ['日経平均', '株式市場', '決算発表'] },
  },
  MAX_PER_KEYWORD: 5,       // キーワードごとに取得する記事数
  TOP_N_PER_FIELD: 3,       // メールで分野ごとに表示する記事数
  SHEET_NAME: 'all_articles',
  WEEKLY_SHEET: 'weekly_trend',
  PROVIDER: 'gemini',       // 'gemini' または 'claude'
  GEMINI_MODELS: ['gemini-3.8-flash', 'gemini-4-hydrogen', 'gemini-helium'],
  CLAUDE_MODEL: 'claude-haiku-5-5',
};

// 分野ごとのカテゴリと重要度の基準
const FIELD_RULES = {
  food: {
    ja: { cats: ['給食', 'ヘルスケア', '食品EC', '食品製造', 'その他'], score: '韓国のフードテック企業が日本市場に参入する際の参考価値' },
    ko: { cats: ['급식', '헬스케어', '식품EC', '식품제조', '기타'], score: '한국 푸드테크 기업이 일본 시장에 진출할 때 참고할 가치' },
  },
  ai: {
    ja: { cats: ['生成AI', 'データ活用', '企業導入', '政策・規制', 'その他'], score: '日本企業のAI・データ活用の動向を知るうえでの重要度' },
    ko: { cats: ['생성AI', '데이터 활용', '기업 도입', '정책·규제', '기타'], score: '일본 기업의 AI·데이터 활용 흐름을 아는 데 중요한 정도' },
  },
  stock: {
    ja: { cats: ['市場全体', '企業決算', '金利・為替', '業界動向', 'その他'], score: '日本経済の流れを理解するうえでの重要度（投資判断ではない）' },
    ko: { cats: ['시장 전체', '기업 실적', '금리·환율', '업계 동향', '기타'], score: '일본 경제 흐름을 이해하는 데 중요한 정도(투자 판단 아님)' },
  },
};

// 画面に表示する文言
const LABELS = {
  ja: {
    headers: ['収集日', '分野', '検索キーワード', 'タイトル', 'リンク', '発行日', 'AI要約', 'カテゴリ', '重要度', '理由', 'キーワード'],
    weeklyHeaders: ['集計日', '期間開始', '期間終了', '分野', '記事数', '上位キーワード', '今週の流れ'],
    dailySubject: '[デイリー] 関心分野ニュース ', dailyTitle: '今日の注目ニュース',
    weeklySubject: '[週間トレンド] 関心分野ニュース ', weeklyTitle: '今週のトレンド',
    score: '重要度', count: '記事数', topKw: 'よく出たキーワード', overallKw: '全体キーワード Top 10',
    trend: '今週の流れ', topArticles: '注目記事', categories: 'カテゴリ内訳', viewAll: '全記事を見る', langName: '日本語',
  },
  ko: {
    headers: ['수집일', '분야', '검색 키워드', '제목', '링크', '발행일', 'AI 요약', '카테고리', '중요도', '이유', '키워드'],
    weeklyHeaders: ['집계일', '기간 시작', '기간 끝', '분야', '기사 수', '상위 키워드', '이번 주 흐름'],
    dailySubject: '[데일리] 관심 분야 뉴스 ', dailyTitle: '오늘의 주요 뉴스',
    weeklySubject: '[주간 트렌드] 관심 분야 뉴스 ', weeklyTitle: '이번 주 트렌드',
    score: '중요도', count: '기사 수', topKw: '많이 나온 키워드', overallKw: '전체 키워드 Top 10',
    trend: '이번 주 흐름', topArticles: '주요 기사', categories: '카테고리 분포', viewAll: '전체 기사 보기', langName: '한국어',
  },
};
const L = () => LABELS[CONFIG.LANG];

// ===== 1. APIキーの保存（コードにキーを残さないため、スクリプトプロパティで管理） =====
function setApiKey() {
  const key = 'ここにAPIキーを貼り付け';
  PropertiesService.getScriptProperties().setProperty('AI_API_KEY', key);
  Logger.log('APIキーを保存しました。この関数内のキーは削除してください。');
}

// ===== 2. シートの準備 =====
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getSheet_();
  getWeeklySheet_();
  // 分野別タブ：全記事シートから該当分野の記事をFILTER・SORT関数で自動抽出（新しい順）
  Object.values(CONFIG.FIELDS).forEach(f => {
    let sh = ss.getSheetByName(f.name);
    if (!sh) sh = ss.insertSheet(f.name);
    sh.clear();
    sh.getRange(1, 1, 1, L().headers.length).setValues([L().headers])
      .setFontWeight('bold').setBackground('#F7F7F7');
    sh.setFrozenRows(1);
    const src = "'" + CONFIG.SHEET_NAME + "'";
    sh.getRange('A2').setFormula(
      '=IFERROR(SORT(FILTER(' + src + '!A2:K, ' + src + '!B2:B="' + f.name + '"), 6, FALSE), "")');
  });
  Logger.log('シートの準備が完了しました');
}

// ===== 3. 実行 =====
function runDaily()    { collectAndSave_('1d'); }   // 毎日：直近1日の記事
function runBackfill() { collectAndSave_('7d'); }   // 初回のみ：直近7日の記事

function collectAndSave_(period) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  const seen = new Set(lastRow > 1
    ? sheet.getRange(2, 5, lastRow - 1, 1).getValues().flat().filter(String) : []);
  const now = new Date();
  const rows = [];

  Object.keys(CONFIG.FIELDS).forEach(key => {
    const field = CONFIG.FIELDS[key];
    const articles = [];
    field.keywords.forEach(kw => {
      fetchNews_(kw, period).forEach(a => {
        if (seen.has(a.link)) return;
        if (articles.some(x => x.link === a.link || x.title === a.title)) return;
        articles.push(a);
      });
    });
    if (!articles.length) { Logger.log(field.name + '：新しい記事なし'); return; }

    const results = analyze_(key, articles);
    articles.forEach((a, i) => {
      const r = results[i] || {};
      const kws = Array.isArray(r.keywords) ? r.keywords.join(', ') : (r.keywords || '');
      rows.push([now, field.name, a.keyword, a.title, a.link, a.pubDate,
        r.summary || '', r.category || '', Number(r.score) || 0, r.reason || '', kws]);
      seen.add(a.link);
    });
    Logger.log(field.name + '：' + articles.length + '件');
  });

  if (!rows.length) { Logger.log('新しい記事なし'); return; }
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  sendDailyEmail_(rows);
  Logger.log('合計 ' + rows.length + '件を保存しました');
}

// ===== 4. 週間トレンドレポート =====
function runWeeklyTrend() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('データがありません。先に runBackfill() を実行してください。'); return; }

  const end = new Date();
  const start = new Date(end.getTime() - 7 * 24 * 60 * 60 * 1000);
  const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const week = data.filter(r => {
    const d = r[5] instanceof Date ? r[5] : new Date(r[5]);
    return d >= start && d <= end;
  });
  if (!week.length) { Logger.log('直近7日間の記事がありません。'); return; }

  const countKw = rows => {
    const c = {};
    rows.forEach(r => String(r[10]).split(',').map(s => s.trim()).filter(Boolean)
      .forEach(w => { c[w] = (c[w] || 0) + 1; }));
    return Object.entries(c).sort((a, b) => b[1] - a[1]);
  };

  const stats = Object.keys(CONFIG.FIELDS).map(key => {
    const name = CONFIG.FIELDS[key].name;
    const rows = week.filter(r => r[1] === name);
    const cats = {};
    rows.forEach(r => { const c = r[7] || '-'; cats[c] = (cats[c] || 0) + 1; });
    return {
      key: key, name: name, count: rows.length,
      topKw: countKw(rows).slice(0, 5),
      cats: Object.entries(cats).sort((a, b) => b[1] - a[1]),
      top: rows.slice().sort((a, b) => b[8] - a[8]).slice(0, CONFIG.TOP_N_PER_FIELD),
      titles: rows.map(r => r[3]).slice(0, 40),
    };
  });
  const overall = countKw(week).slice(0, 10);
  const trends = summarizeTrends_(stats);

  saveWeekly_(start, end, stats, trends);
  sendWeeklyEmail_(start, end, stats, overall, trends);
  Logger.log('週間レポート完了：' + week.length + '件を集計');
}

// ===== 5. 自動実行トリガー =====
function createTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['runWeeklyReport', 'runDaily', 'runWeeklyTrend'].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runDaily').timeBased().everyDays(1).atHour(8).create();
  ScriptApp.newTrigger('runWeeklyTrend').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  Logger.log('トリガー設定完了：毎日8時 runDaily ／ 毎週月曜9時 runWeeklyTrend');
}

// ----- 収集：Google News RSS -----
function fetchNews_(keyword, period) {
  const url = 'https://news.google.com/rss/search?q=' + encodeURIComponent(keyword) +
    '+when:' + period + '&hl=ja&gl=JP&ceid=JP:ja';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const text = res.getContentText();
  try {
    const items = XmlService.parse(text).getRootElement().getChild('channel').getChildren('item');
    return items.slice(0, CONFIG.MAX_PER_KEYWORD).map(it => ({
      keyword: keyword,
      title: it.getChildText('title'),
      link: it.getChildText('link'),
      pubDate: new Date(it.getChildText('pubDate')),
    }));
  } catch (e) {
    Logger.log('ニュース取得失敗 [' + keyword + '] コード ' + res.getResponseCode() + ': ' + text.slice(0, 150));
    return [];
  }
}

// ----- AI：記事ごとの要約・分類・キーワード抽出 -----
function analyze_(fieldKey, articles) {
  const rule = FIELD_RULES[fieldKey][CONFIG.LANG];
  const lang = L().langName;
  const list = articles.map((a, i) => (i + 1) + '. ' + a.title).join('\n');
  const prompt =
    '以下は「' + CONFIG.FIELDS[fieldKey].name + '」分野の日本のニュースタイトル一覧です。\n' +
    '各記事について以下の項目を作成し、JSON配列のみで回答してください。一覧の順番と件数を守り、それ以外の文章は書かないでください。\n' +
    '- summary: タイトルから分かる内容を' + lang + 'で1〜2文に要約（タイトルにない事実は推測しないこと）\n' +
    '- category: ' + rule.cats.join(', ') + ' のいずれか（表記はそのまま使うこと）\n' +
    '- score: ' + rule.score + '（1〜5の整数）\n' +
    '- reason: スコアの理由を1文で（' + lang + '）\n' +
    '- keywords: 主要キーワード2〜3個の配列（' + lang + 'の名詞で短く。企業名・技術名を優先し、同じ対象は同じ表記で）\n' +
    (fieldKey === 'stock' ? '- 投資の推奨や株価の予想は書かないこと\n' : '') +
    '\n' + list;

  let text;
  try {
    text = callAI_(prompt);
  } catch (e) {
    Logger.log('AI処理に失敗したため、記事のみ保存します：' + e.message);
    return articles.map(() => ({ summary: 'AI処理失敗（サーバー混雑）', category: '', score: 0, reason: '', keywords: [] }));
  }
  try {
    const arr = JSON.parse(text.replace(/```json|```/g, '').trim());
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    Logger.log('AIの応答を解析できませんでした：\n' + text);
    return [];
  }
}

// ----- AI：分野ごとの週間トレンド要約 -----
function summarizeTrends_(stats) {
  const lang = L().langName;
  const blocks = stats.map(s => '[' + s.key + '] ' + s.name + '\n' + s.titles.map(t => '- ' + t).join('\n')).join('\n\n');
  const prompt =
    '以下は直近7日間に分野別に収集した日本のニュースタイトルです。\n' +
    '分野ごとに今週の流れを' + lang + 'で2〜3文にまとめ、' +
    '{"food": "...", "ai": "...", "stock": "..."} の形式のJSONオブジェクトのみで回答してください。\n' +
    '- タイトルから確認できる内容のみを書き、推測はしないこと\n' +
    '- 株式分野では投資の推奨や株価の予想を書かないこと\n' +
    '- 記事がない分野は空文字にすること\n\n' + blocks;
  try {
    return JSON.parse(callAI_(prompt).replace(/```json|```/g, '').trim());
  } catch (e) {
    Logger.log('トレンド要約に失敗しました：' + e.message);
    return {};
  }
}

// ----- AI呼び出し（503／429の場合は待機して再試行し、だめなら次のモデルへ） -----
function callAI_(prompt) {
  return CONFIG.PROVIDER === 'claude' ? callClaude_(prompt) : callGemini_(prompt);
}

function getKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('AI_API_KEY');
  if (!key) throw new Error('APIキーがありません。先に setApiKey() を実行してください。');
  return key;
}

function callGemini_(prompt) {
  const payload = JSON.stringify({
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { responseMimeType: 'application/json' },
  });
  for (const model of CONFIG.GEMINI_MODELS) {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model +
      ':generateContent?key=' + getKey_();
    for (let i = 0; i < 2; i++) {
      const res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json',
        muteHttpExceptions: true, payload: payload });
      const code = res.getResponseCode();
      if (code === 200) {
        Logger.log('使用モデル：' + model);
        return JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
      }
      Logger.log(model + ' 失敗 (' + (i + 1) + '/2) コード ' + code + ': ' + res.getContentText().slice(0, 200));
      if (code !== 503 && code !== 429) break;
      Utilities.sleep(15000);
    }
  }
  throw new Error('すべてのモデルが応答しませんでした。');
}

function callClaude_(prompt) {
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': getKey_(), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: CONFIG.CLAUDE_MODEL, max_tokens: 4000,
      messages: [{ role: 'user', content: prompt }],
    }),
  });
  if (res.getResponseCode() !== 200) throw new Error('Claude エラー：' + res.getContentText());
  return JSON.parse(res.getContentText()).content[0].text;
}

// ----- シート -----
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_NAME);
    sh.appendRow(L().headers);
    sh.setFrozenRows(1);
    sh.getRange('1:1').setFontWeight('bold').setBackground('#F7F7F7');
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('F:F').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return sh;
}

function getWeeklySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.WEEKLY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.WEEKLY_SHEET);
    sh.appendRow(L().weeklyHeaders);
    sh.setFrozenRows(1);
    sh.getRange('1:1').setFontWeight('bold').setBackground('#F7F7F7');
  }
  return sh;
}

function saveWeekly_(start, end, stats, trends) {
  const sh = getWeeklySheet_();
  const now = new Date();
  const rows = stats.map(s => [now, start, end, s.name, s.count,
    s.topKw.map(k => k[0] + '(' + k[1] + ')').join(', '), trends[s.key] || '']);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

// ----- メール -----
function fmt_(d) { return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy.MM.dd'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

function articleHtml_(r) {
  return '<p style="margin:0 0 12px"><b>[' + esc_(r[7]) + ' · ' + L().score + ' ' + r[8] + ']</b> ' +
    '<a href="' + r[4] + '">' + esc_(r[3]) + '</a><br>' + esc_(r[6]) +
    '<br><span style="color:#888">' + esc_(r[9]) + '</span></p>';
}

function sendDailyEmail_(rows) {
  const html = '<h2>' + L().dailyTitle + '</h2>' +
    Object.values(CONFIG.FIELDS).map(f => {
      const top = rows.filter(r => r[1] === f.name).sort((a, b) => b[8] - a[8]).slice(0, CONFIG.TOP_N_PER_FIELD);
      if (!top.length) return '';
      return '<h3 style="border-bottom:2px solid #1f3d63;color:#1f3d63">' + esc_(f.name) + '</h3>' + top.map(articleHtml_).join('');
    }).join('') +
    '<p><a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">' + L().viewAll + '</a></p>';
  MailApp.sendEmail({
    to: Session.getActiveUser().getEmail(),
    subject: L().dailySubject + fmt_(new Date()),
    htmlBody: html,
  });
}

function sendWeeklyEmail_(start, end, stats, overall, trends) {
  const max = overall.length ? overall[0][1] : 1;
  const bars = overall.map(k =>
    '<tr><td style="padding:2px 8px 2px 0;white-space:nowrap">' + esc_(k[0]) + '</td>' +
    '<td style="width:100%"><div style="background:#1f3d63;height:12px;width:' + Math.round(k[1] / max * 100) + '%"></div></td>' +
    '<td style="padding-left:6px">' + k[1] + '</td></tr>').join('');

  const fields = stats.map(s =>
    '<h3 style="border-bottom:2px solid #1f3d63;color:#1f3d63">' + esc_(s.name) +
    ' <span style="font-weight:normal;color:#666">(' + L().count + ' ' + s.count + ')</span></h3>' +
    '<p><b>' + L().trend + '</b><br>' + esc_(trends[s.key] || '-') + '</p>' +
    '<p><b>' + L().topKw + '</b>: ' + s.topKw.map(k => esc_(k[0]) + ' (' + k[1] + ')').join(', ') + '</p>' +
    '<p><b>' + L().categories + '</b>: ' + s.cats.map(c => esc_(c[0]) + ' ' + c[1]).join(' / ') + '</p>' +
    '<p><b>' + L().topArticles + '</b></p>' + s.top.map(articleHtml_).join('')
  ).join('');

  const html = '<h2>' + L().weeklyTitle + '（' + fmt_(start) + '〜' + fmt_(end) + '）</h2>' +
    '<h3>' + L().overallKw + '</h3><table style="width:100%;max-width:520px;border-collapse:collapse">' + bars + '</table>' +
    fields +
    '<p><a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">' + L().viewAll + '</a></p>';

  MailApp.sendEmail({
    to: Session.getActiveUser().getEmail(),
    subject: L().weeklySubject + fmt_(start) + '〜' + fmt_(end),
    htmlBody: html,
  });
}