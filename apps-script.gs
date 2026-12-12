// Google Apps Script: nhận đăng ký từ landing page "Hoocmon Hạnh Phúc",
// ghi vào Google Sheet và gửi email xác nhận cho người đăng ký.

const SHEET_NAME = 'Dang ky';
const HEADERS = ['Thời gian', 'Họ tên', 'SĐT (Zalo)', 'Năm sinh', 'Câu hỏi cho bác sĩ',
                 'Nguồn', 'Đồng ý tổng hợp quiz', 'Điểm quiz', 'Mức quiz', 'Người giới thiệu',
                 'Email', 'Đã gửi email xác nhận', 'Hình thức tham dự', 'Bạn đi cùng', 'Đã xác nhận'];

const EVENT = {
  title: 'Hoocmon Hạnh Phúc · Workshop sức khoẻ nữ giới',
  when: '8:30 – 11:00, Thứ Bảy 12/12/2026',
  startUtc: '20261212T013000Z',   // 8:30 giờ Việt Nam
  endUtc: '20261212T040000Z',     // 11:00 giờ Việt Nam
  place: 'Phòng Event 1-2, Tầng 2, Toà MClass, 106 Chùa Láng, Hà Nội',
  speaker: 'TS.BS Phan Chí Thành – Bác sĩ sản phụ khoa, sức khỏe sinh sản và y học giới tính, Bệnh viện Phụ sản Trung ương',
  host: 'Nguyễn Thị Lan Hương – Trưởng phòng Kinh doanh cấp cao, Manulife Vietnam',
  organizer: 'Phòng Hương Nguyễn HN26 – Manulife Việt Nam',
  site: 'https://workshop.huongbaohiem.com',
  banner: 'https://workshop.huongbaohiem.com/assets/email-banner.png'
};

function doPost(e) {
  const p0 = (e && e.parameter) || {};
  if (p0.type === 'quiz' || p0.type === 'quiz_contact') return handleQuiz_(p0);
  if (p0.type === 'survey') return handleSurvey_(p0);
  if (String(p0.type || '').indexOf('ci_') === 0) return handleCheckin_(p0);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let row, sheet;
  const p = (e && e.parameter) || {};
  try {
    sheet = getSheet_();
    const consent = p.consent === 'yes';
    sheet.appendRow([
      Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'),
      clean_(p.name), "'" + String(p.phone || '').slice(0, 20), clean_(p.birthYear), clean_(p.question),
      clean_(p.source), consent ? 'yes' : 'no',
      consent ? clean_(p.quizScore) : '', consent ? clean_(p.quizLevel) : '',
      clean_(p.referrer), clean_(p.email), '', clean_(p.attend), clean_(p.friend)
    ]);
    row = sheet.getLastRow();
  } finally {
    lock.releaseLock();
  }

  let sent = 'không có email';
  const email = String(p.email || '').trim();
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    try {
      sendConfirmation_(email, p);
      sent = 'đã gửi';
    } catch (err) {
      sent = 'lỗi: ' + String(err).slice(0, 200);
    }
  }
  sheet.getRange(row, 12).setValue(sent);
  try {
    const n = row - 1;
    const friends = n > 0 ? sheet.getRange(2, 14, n, 1).getValues().filter(function (r) { return String(r[0]).trim(); }).length : 0;
    notifyTelegram_(p, n, sent, n + friends);
  } catch (err) { console.error('Telegram: ' + err); }

  return ContentService.createTextOutput(JSON.stringify({ ok: true, email: sent }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME, 0);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  } else {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sheet;
}

function clean_(v) {
  return String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&");
}

function esc_(v) {
  return String(v || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function calendarLink_() {
  const q = {
    action: 'TEMPLATE',
    text: EVENT.title,
    dates: EVENT.startUtc + '/' + EVENT.endUtc,
    details: 'Diễn giả: ' + EVENT.speaker + '\nChương trình do ' + EVENT.organizer + ' tổ chức.\n' + EVENT.site,
    location: EVENT.place,
    ctz: 'Asia/Ho_Chi_Minh'
  };
  return 'https://calendar.google.com/calendar/render?' +
    Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
}

function icsBlob_() {
  const ics = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Hoocmon Hanh Phuc//VN', 'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    'UID:hoocmon-hanh-phuc-20261212@hoocmonhanhphuc.vercel.app',
    'DTSTAMP:' + Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'"),
    'DTSTART:' + EVENT.startUtc, 'DTEND:' + EVENT.endUtc,
    'SUMMARY:' + EVENT.title,
    'LOCATION:' + EVENT.place.replace(/,/g, '\\,'),
    'DESCRIPTION:Diễn giả: ' + EVENT.speaker.replace(/,/g, '\\,') + '\\n' + EVENT.site,
    'BEGIN:VALARM', 'TRIGGER:-P1D', 'ACTION:DISPLAY', 'DESCRIPTION:Ngày mai: Hoocmon Hạnh Phúc', 'END:VALARM',
    'END:VEVENT', 'END:VCALENDAR'
  ].join('\r\n');
  return Utilities.newBlob(ics, 'text/calendar', 'Hoocmon-Hanh-Phuc-12-12-2026.ics');
}

function sendConfirmation_(email, p) {
  const name = esc_(String(p.name || '').trim() || 'bạn');
  const maps = 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent('Toà MClass, 106 Chùa Láng, Hà Nội');
  const cal = calendarLink_();

  let quiz = '';
  if (p.quizLevel) {
    quiz =
      '<tr><td style="padding:0 32px 8px">' +
      '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#2E1A2F;border-radius:18px">' +
      '<tr><td style="padding:24px 24px 22px;color:#FBEFF3;font-family:Arial,Helvetica,sans-serif">' +
      '<p style="margin:0;font-size:11px;letter-spacing:3px;color:#D8B57A">CHỈ SỐ HOOCMON HẠNH PHÚC CỦA BẠN</p>' +
      '<p style="margin:8px 0 6px;font-family:Georgia,serif;font-style:italic;font-size:24px;line-height:1.25;color:#F7A8C0">' + esc_(p.quizLevel) + '</p>' +
      (p.quizScore !== undefined && p.quizScore !== '' ? '<p style="margin:0 0 10px;font-size:13px;color:#E3CBD6">Điểm: ' + esc_(p.quizScore) + '/20</p>' : '') +
      '<p style="margin:0;font-size:15px;line-height:1.6;color:#FBEFF3">' + esc_(p.quizText || '') + '</p>' +
      '<p style="margin:12px 0 0;font-size:12px;color:#CDB3C0">Kết quả chỉ mang tính tham khảo, không thay thế chẩn đoán y khoa. Tại workshop, bác sĩ sẽ giải thích vì sao những thay đổi này xảy ra và bạn có thể làm gì.</p>' +
      '</td></tr></table></td></tr>';
  }

  const row = (label, value) =>
    '<tr><td style="padding:10px 0;border-bottom:1px solid #F3D9E2;font-size:13px;color:#8A5A72;width:96px;vertical-align:top">' + label +
    '</td><td style="padding:10px 0;border-bottom:1px solid #F3D9E2;font-size:15px;color:#2E1A2F;vertical-align:top">' + value + '</td></tr>';

  const html =
    '<!doctype html><html><body style="margin:0;padding:0;background:#F6E7EC">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#F6E7EC"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="600" cellspacing="0" cellpadding="0" style="width:100%;max-width:600px;background:#FDEEF2;border-radius:24px;overflow:hidden;font-family:Arial,Helvetica,sans-serif">' +
    '<tr><td style="background:#2E1A2F"><img src="' + EVENT.banner + '" width="600" alt="" style="display:block;width:100%;max-width:600px;height:auto;border:0"></td></tr>' +
    '<tr><td style="background:#2E1A2F;padding:0 32px 30px;color:#FBEFF3">' +
    '<p style="margin:0;font-size:11px;letter-spacing:3px;color:#D8B57A">ĐÃ NHẬN ĐĂNG KÝ</p>' +
    '<p style="margin:8px 0 0;font-family:Georgia,serif;font-size:36px;line-height:1.05">Hoocmon <i style="color:#F7A8C0">Hạnh Phúc</i></p>' +
    '<p style="margin:6px 0 0;font-family:Georgia,serif;font-style:italic;font-size:18px;color:#FBCFDC">Hiểu mình từ thuở 30</p>' +
    '</td></tr>' +
    '<tr><td style="padding:28px 32px 8px;color:#2E1A2F">' +
    '<p style="margin:0 0 10px;font-size:17px">Chào ' + name + ',</p>' +
    '<p style="margin:0 0 10px;font-size:15px;line-height:1.65">Cảm ơn bạn đã quan tâm và đăng ký tham dự workshop <b>Hoocmon Hạnh Phúc – Hiểu mình từ thuở 30</b>.</p>' +
    '<p style="margin:0 0 10px;font-size:15px;line-height:1.65">Ban tổ chức đã nhận được thông tin đăng ký của bạn. Vì số lượng chỗ ngồi có hạn, BTC sẽ liên hệ với bạn qua Zalo hoặc điện thoại để xác nhận tham gia.</p>' +
    '<p style="margin:0;font-size:15px;line-height:1.65">Dưới đây là thông tin chương trình:</p>' +
    '</td></tr>' +
    '<tr><td style="padding:12px 32px 4px"><table role="presentation" width="100%" cellspacing="0" cellpadding="0">' +
    row('Thời gian', '<b>' + EVENT.when + '</b>') +
    row('Địa điểm', EVENT.place + '<br><a href="' + maps + '" style="color:#B0446A;font-size:13px">Xem bản đồ</a>') +
    row('Diễn giả', EVENT.speaker) +
    row('Host', EVENT.host) +
    (p.attend ? row('Hình thức', '<b>' + esc_(p.attend) + '</b>' + (p.friend ? '<br><span style="font-size:13px;color:#8A5A72">Bạn đi cùng: ' + esc_(p.friend) + '</span>' : '')) : '') +
    '</table></td></tr>' +
    '<tr><td style="padding:18px 32px 0"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#FFFFFF;border:1px solid #F3D3DE;border-radius:16px"><tr><td style="padding:16px 18px;font-size:14px;line-height:1.6;color:#2E1A2F">' +
    '<p style="margin:0 0 6px;font-size:11px;letter-spacing:2.5px;color:#9A7A3E">PHÍ THAM DỰ</p>' +
    '<p style="margin:0"><b style="color:#D9638A">Miễn phí</b> cho khách hàng của Phòng Hương Nguyễn – Manulife Việt Nam.</p>' +
    '<p style="margin:4px 0 0"><b style="color:#D9638A">Miễn phí</b> khi đi cùng một cô bạn thân: rủ thêm một người bạn cùng đăng ký, cả hai cùng tham dự miễn phí.</p>' +
    '<p style="margin:4px 0 0"><b>100.000đ/người</b> cho các trường hợp còn lại, dành cho hậu cần và tiệc trà.</p>' +
    '<p style="margin:8px 0 0;font-size:12.5px;color:#8A5A72"><i>BTC sẽ liên hệ qua Zalo để xác nhận chỗ ngồi và hình thức tham dự của bạn.</i></p>' +
    '</td></tr></table></td></tr>' +
    '<tr><td align="center" style="padding:22px 32px 26px">' +
    '<a href="' + cal + '" style="display:inline-block;background:#F29CB5;color:#2E1A2F;text-decoration:none;font-weight:bold;font-size:15px;padding:14px 28px;border-radius:999px">Lưu lịch vào Google Calendar</a>' +
    '<p style="margin:10px 0 0;font-size:12px;color:#8A5A72">Dùng iPhone hoặc Outlook? Mở tệp lịch (.ics) đính kèm.</p>' +
    '</td></tr>' +
    quiz +
    '<tr><td style="padding:20px 32px 8px;color:#2E1A2F;font-size:14px;line-height:1.65">' +
    '<p style="margin:0 0 6px"><b>Những bước tiếp theo</b></p>' +
    '<p style="margin:0">• BTC sẽ liên hệ xác nhận chỗ ngồi của bạn trong thời gian sớm nhất. Bạn để ý giúp tin nhắn Zalo nhé.<br>• Bạn có thể gửi trước câu hỏi muốn bác sĩ giải đáp. Mọi câu hỏi đều được giữ ẩn danh.<br>• Rủ thêm cô bạn thân cùng đăng ký: <a href="' + EVENT.site + '/kham-pha" style="color:#B0446A">' + EVENT.site.replace('https://', '') + '/kham-pha</a></p>' +
    '<p style="margin:16px 0 0;font-family:Georgia,serif;font-style:italic;font-size:18px;color:#B0446A">Hẹn gặp bạn tại chương trình!</p>' +
    '</td></tr>' +
    '<tr><td style="padding:24px 32px 28px;font-size:12px;line-height:1.6;color:#8A5A72;border-top:1px solid #F3D9E2">' +
    'Thông tin của bạn được bảo mật và chỉ dùng cho chương trình này.' +
    '</td></tr>' +
    '</table></td></tr></table></body></html>';

  const plain =
    'Chào ' + (String(p.name || '').trim() || 'bạn') + ',\n\n' +
    'Cảm ơn bạn đã quan tâm và đăng ký tham dự workshop Hoocmon Hạnh Phúc – Hiểu mình từ thuở 30.\n' +
    'Ban tổ chức đã nhận được thông tin đăng ký của bạn. Vì số lượng chỗ ngồi có hạn, BTC sẽ liên hệ với bạn qua Zalo hoặc điện thoại để xác nhận tham gia.\n\n' +
    'Thời gian: ' + EVENT.when + '\nĐịa điểm: ' + EVENT.place + '\nDiễn giả: ' + EVENT.speaker + '\nHost: ' + EVENT.host + (p.attend ? '\nHình thức tham dự: ' + p.attend + (p.friend ? ' (bạn đi cùng: ' + p.friend + ')' : '') : '') + '\n\n' +
    'Phí tham dự: Miễn phí cho khách hàng của Phòng Hương Nguyễn; miễn phí khi đi cùng một cô bạn thân; 100.000đ/người cho các trường hợp còn lại (hậu cần và tiệc trà).\n\n' +
    'Lưu lịch vào Google Calendar: ' + cal + '\n\n' +
    (p.quizLevel ? 'Chỉ số Hoocmon Hạnh Phúc của bạn: ' + p.quizLevel + '\n' + (p.quizText || '') + '\n\n' : '') +
    'Hẹn gặp bạn tại chương trình!';

  MailApp.sendEmail({
    to: email,
    subject: 'Hoocmon Hạnh Phúc · BTC đã nhận đăng ký của bạn',
    name: 'Hoocmon Hạnh Phúc',
    body: plain,
    htmlBody: html,
    attachments: [icsBlob_()]
  });
}

// Chạy hàm này một lần trong trình soạn thảo để cấp quyền gửi email.
function authorizeMail() {
  MailApp.getRemainingDailyQuota();
  getSheet_();
}


// ===== Thông báo Telegram khi có đăng ký mới =====
// Cần 2 Script properties (Project Settings > Script properties):
//   TELEGRAM_TOKEN   : token bot lấy từ @BotFather
//   TELEGRAM_CHAT_ID : ID nhóm/người nhận (chạy getTelegramChatId để lấy)
function tg_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) throw new Error('Chưa có TELEGRAM_TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload || {}), muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

function h_(v) {
  return String(v || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function notifyTelegram_(p, total, sent, people) {
  const props = PropertiesService.getScriptProperties();
  const chatId = props.getProperty('TELEGRAM_CHAT_ID');
  if (!props.getProperty('TELEGRAM_TOKEN') || !chatId) return;
  const phone = String(p.phone || '').replace(/\D/g, '');
  const lines = [
    '🌙 <b>Đăng ký mới · Hoocmon Hạnh Phúc</b>  #' + total,
    people ? '📈 Tổng: <b>' + total + '</b> lượt đăng ký · <b>' + people + '</b> khách (gồm bạn đi cùng)' : null,
    '',
    '👤 <b>' + h_(p.name) + '</b>' + (p.birthYear ? ' · ' + h_(p.birthYear) : ''),
    '📞 ' + h_(p.phone) + (phone ? '  ·  <a href="https://zalo.me/' + phone + '">Nhắn Zalo</a>' : ''),
    p.email ? '✉️ ' + h_(p.email) : null,
    p.attend ? '🎟 ' + h_(p.attend) : null,
    p.friend ? '👭 Bạn đi cùng: ' + h_(p.friend) : null,
    p.referrer ? '🤝 Giới thiệu: ' + h_(p.referrer) : null,
    p.source ? '🔗 Nguồn: ' + h_(p.source) : null,
    (p.consent === 'yes' && p.quizLevel) ? '🌗 Quiz: ' + h_(p.quizLevel) + (p.quizScore ? ' (' + h_(p.quizScore) + ' điểm)' : '') : null,
    p.question ? '💬 Câu hỏi: <i>' + h_(String(p.question).slice(0, 300)) + '</i>' : null,
    '',
    '📧 Email xác nhận: ' + h_(sent)
  ].filter(function (l) { return l !== null; });
  const msg = { chat_id: chatId, text: lines.join('\n'), parse_mode: 'HTML', disable_web_page_preview: true };
  if (phone) msg.reply_markup = { inline_keyboard: [[{ text: '✅ Đã gọi xác nhận', callback_data: 'cf:' + phone }]] };
  tg_('sendMessage', msg);
}

// Chạy hàm này 1 lần sau khi đã nhắn cho bot (hoặc thêm bot vào nhóm và nhắn 1 tin trong nhóm).
// Xem kết quả trong Execution log để lấy chat ID.
function getTelegramChatId() {
  const r = tg_('getUpdates', {});
  const seen = {};
  (r.result || []).forEach(function (u) {
    const c = (u.message || u.my_chat_member || u.channel_post || {}).chat;
    if (c && !seen[c.id]) { seen[c.id] = 1; console.log('chat_id = ' + c.id + '  ·  ' + (c.title || ((c.first_name || '') + ' ' + (c.last_name || ''))) + '  (' + c.type + ')'); }
  });
  if (!Object.keys(seen).length) console.log('Chưa thấy tin nhắn nào. Hãy nhắn cho bot 1 tin rồi chạy lại.');
}

// Gửi thử 1 thông báo mẫu.
function testTelegram() {
  notifyTelegram_({ name: 'Khách thử nghiệm', phone: '0900000000', email: 'test@example.com', birthYear: '1990',
    attend: 'Đi cùng bạn thân', friend: 'Thu Hà', referrer: 'Yến Lê', source: 'test' }, 0, 'đã gửi');
  console.log('Đã gửi thử. Kiểm tra Telegram.');
}


// Xem tên bot và link mở bot
function getTelegramBotInfo() {
  const r = tg_('getMe', {});
  console.log(r.ok ? ('Bot: @' + r.result.username + '  ·  Mở: https://t.me/' + r.result.username) : JSON.stringify(r));
}


// ===================================================================
// TELEGRAM NÂNG CAO: báo cáo 21h, nhắc việc 9h, xếp hạng, nút xác nhận, lệnh tra nhanh
// Chạy setupTelegramFeatures() 1 lần trong editor để bật (Google sẽ hỏi quyền tạo trigger).
// ===================================================================
const TARGET_REG = 150;
const COL_CONFIRM = 15;
const EVENT_DAY = new Date(2026, 11, 12);

function setupTelegramFeatures() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['dailyReport', 'morningReminder', 'pollTelegram'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyReport').timeBased().atHour(21).everyDays(1).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('morningReminder').timeBased().atHour(9).everyDays(1).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('pollTelegram').timeBased().everyMinutes(1).create();
  getSheet_();
  tg_('setMyCommands', { commands: [
    { command: 'thongke', description: 'Số liệu đăng ký hiện tại' },
    { command: 'bxh', description: 'Bảng xếp hạng người mời' },
    { command: 'chuaxacnhan', description: 'Danh sách khách chưa gọi xác nhận' }
  ] });
  console.log('Đã bật: báo cáo 21h, nhắc việc 9h, nút xác nhận và lệnh /thongke /bxh /chuaxacnhan.');
}

function rows_() {
  const sh = getSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COL_CONFIRM).getValues().map(function (r, i) {
    return { row: i + 2, time: r[0], name: String(r[1]), phone: String(r[2]).replace(/^'/, ''), source: String(r[5]),
      referrer: String(r[9]), attend: String(r[12]), friend: String(r[13]).trim(), confirmed: String(r[14]).trim() };
  });
}

function normName_(s) {
  s = String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().trim();
  s = s.replace(/^(fb|facebook|zalo)\s+/, '').replace(/^(ban cua|chi|em|anh|co|ms\.?|mrs\.?|mr\.?|ban)\s+/, '').replace(/[^a-z0-9 ]/g, '').trim();
  return s;
}

function stats_() {
  const R = rows_();
  const people = R.length + R.filter(function (r) { return r.friend; }).length;
  const byAttend = {}, byRef = {}, labels = {};
  R.forEach(function (r) {
    const a = r.attend || 'Chưa chọn';
    byAttend[a] = (byAttend[a] || 0) + 1 + (r.friend ? 1 : 0);
    const key = normName_(r.referrer) || normName_(r.source) || 'khong ro';
    byRef[key] = (byRef[key] || 0) + 1 + (r.friend ? 1 : 0);
    if (!labels[key]) labels[key] = (r.referrer || r.source || 'Không rõ').trim();
  });
  const rank = Object.keys(byRef).map(function (k) { return [labels[k], byRef[k]]; }).sort(function (a, b) { return b[1] - a[1]; });
  const unconf = R.filter(function (r) { return !r.confirmed; });
  const today = new Date(Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy/MM/dd'));
  const days = Math.round((EVENT_DAY - today) / 86400000);
  return { R: R, reg: R.length, people: people, byAttend: byAttend, rank: rank, unconf: unconf, days: days };
}

function statsText_(st, title) {
  const out = [title, ''];
  out.push('📝 Lượt đăng ký: <b>' + st.reg + '</b>/' + TARGET_REG + (st.reg < TARGET_REG ? ' · còn thiếu <b>' + (TARGET_REG - st.reg) + '</b>' : ' · ĐÃ ĐẠT MỤC TIÊU 🎉'));
  out.push('👥 Tổng khách (gồm bạn đi cùng): <b>' + st.people + '</b>');
  out.push('☎️ Chưa gọi xác nhận: <b>' + st.unconf.length + '</b>');
  if (st.days > 0) out.push('⏳ Còn <b>' + st.days + '</b> ngày đến sự kiện');
  else if (st.days === 0) out.push('🌙 Hôm nay là ngày sự kiện!');
  out.push('', '<b>Theo hình thức tham dự</b>');
  Object.keys(st.byAttend).sort(function (a, b) { return st.byAttend[b] - st.byAttend[a]; })
    .forEach(function (k) { out.push('• ' + h_(k) + ': ' + st.byAttend[k]); });
  return out;
}

function rankText_(st, top) {
  const medals = ['🥇', '🥈', '🥉'];
  const out = ['<b>🏆 Bảng xếp hạng người mời</b> (tính cả bạn đi cùng)'];
  st.rank.slice(0, top || 10).forEach(function (r, i) { out.push((medals[i] || (i + 1) + '.') + ' ' + h_(r[0]) + ': <b>' + r[1] + '</b>'); });
  if (!st.rank.length) out.push('Chưa có dữ liệu.');
  return out;
}

function unconfText_(st, max) {
  max = max || 15;
  const out = ['<b>☎️ Khách chưa gọi xác nhận (' + st.unconf.length + ')</b>'];
  st.unconf.slice(0, max).forEach(function (r) {
    const ph = r.phone.replace(/\D/g, '');
    out.push('• ' + h_(r.name) + ' · <a href="https://zalo.me/' + ph + '">' + h_(r.phone) + '</a>' + (r.friend ? ' (+1)' : ''));
  });
  if (st.unconf.length > max) out.push('… và ' + (st.unconf.length - max) + ' khách nữa trong Sheet.');
  if (!st.unconf.length) out.push('Tất cả đã được xác nhận 👏');
  return out;
}

function send_(lines, chatId) {
  chatId = chatId || PropertiesService.getScriptProperties().getProperty('TELEGRAM_CHAT_ID');
  if (!chatId) return;
  tg_('sendMessage', { chat_id: chatId, text: lines.join('\n'), parse_mode: 'HTML', disable_web_page_preview: true });
}

function dailyReport() {
  const st = stats_();
  if (st.days < -1) return;
  send_(statsText_(st, '📊 <b>Báo cáo cuối ngày · Hoocmon Hạnh Phúc</b>').concat([''], rankText_(st, 5)));
}

function morningReminder() {
  const st = stats_();
  if (st.days < 0) return;
  const head = st.days > 0 ? '⏰ <b>Chào buổi sáng! Còn ' + st.days + ' ngày đến Hoocmon Hạnh Phúc</b>' : '🌙 <b>Hôm nay là ngày sự kiện!</b> 8:30 tại Toà MClass';
  send_([head, '📝 ' + st.reg + '/' + TARGET_REG + ' lượt đăng ký · 👥 ' + st.people + ' khách', ''].concat(unconfText_(st, 15)));
}

function pollTelegram() {
  const props = PropertiesService.getScriptProperties();
  const chatId = String(props.getProperty('TELEGRAM_CHAT_ID') || '');
  if (!props.getProperty('TELEGRAM_TOKEN') || !chatId) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const offset = Number(props.getProperty('TG_OFFSET') || 0);
    const r = tg_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message', 'callback_query'] });
    let next = offset;
    (r.result || []).forEach(function (u) {
      next = Math.max(next, u.update_id + 1);
      try {
        if (u.callback_query) handleCallback_(u.callback_query, chatId);
        else if (u.message && String(u.message.chat.id) === chatId && u.message.text) handleCommand_(u.message.text, chatId);
      } catch (err) { console.error(err); }
    });
    if (next !== offset) props.setProperty('TG_OFFSET', String(next));
  } finally { lock.releaseLock(); }
}

function handleCommand_(text, chatId) {
  const cmd = text.trim().split(/[\s@]/)[0].toLowerCase();
  if (cmd === '/thongke') send_(statsText_(stats_(), '📊 <b>Số liệu hiện tại</b>'), chatId);
  else if (cmd === '/bxh') send_(rankText_(stats_(), 10), chatId);
  else if (cmd === '/chuaxacnhan') send_(unconfText_(stats_(), 30), chatId);
}

function handleCallback_(q, chatId) {
  const msg = q.message || {};
  if (String((msg.chat || {}).id) !== chatId || !/^cf:/.test(q.data || '')) {
    try { tg_('answerCallbackQuery', { callback_query_id: q.id }); } catch (e) {}
    return;
  }
  const phone = q.data.slice(3);
  const sh = getSheet_();
  const R = rows_();
  let target = null;
  for (let i = R.length - 1; i >= 0; i--) {
    if (R[i].phone.replace(/\D/g, '') === phone) { if (!R[i].confirmed) { target = R[i]; break; } if (!target) target = R[i]; }
  }
  const who = ((q.from || {}).first_name || 'team') + (q.from && q.from.last_name ? ' ' + q.from.last_name : '');
  const when = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM');
  if (target && !target.confirmed) sh.getRange(target.row, COL_CONFIRM).setValue('✅ ' + who + ' · ' + when);
  try { tg_('answerCallbackQuery', { callback_query_id: q.id, text: target ? 'Đã đánh dấu xác nhận ✅' : 'Không tìm thấy khách trong Sheet' }); } catch (e) {}
  if (target) tg_('editMessageReplyMarkup', { chat_id: chatId, message_id: msg.message_id,
    reply_markup: { inline_keyboard: [[{ text: '✅ Đã xác nhận · ' + who + ' · ' + when, callback_data: 'done' }]] } });
}


// ===== Quiz độc lập (workshop.huongbaohiem.com/quiz) → tab "Quiz" =====
const QUIZ_SHEET = 'Quiz';
const QUIZ_HEADERS = ['Thời gian', 'Mã lượt', 'Điểm', 'Mức', 'Đáp án 10 câu (0-2)', 'Nguồn',
                      'Họ tên', 'SĐT (Zalo)', 'Muốn giữ chỗ', 'Thời gian để lại liên hệ'];

function quizSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(QUIZ_SHEET);
  if (!sh) {
    sh = ss.insertSheet(QUIZ_SHEET);
    sh.appendRow(QUIZ_HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function handleQuiz_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  const now = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  const qid = clean_(p.qid).slice(0, 40);
  let total = 0;
  try {
    const sh = quizSheet_();
    if (p.type === 'quiz') {
      sh.appendRow([now, qid, clean_(p.score), clean_(p.level), "'" + clean_(p.answers), clean_(p.source), '', '', '', '']);
    } else {
      const n = sh.getLastRow() - 1;
      let row = 0;
      if (n > 0 && qid) {
        const ids = sh.getRange(2, 2, n, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === qid) { row = i + 2; break; } }
      }
      const contact = [clean_(p.name), "'" + String(p.phone || '').slice(0, 20), clean_(p.join), now];
      if (row) sh.getRange(row, 7, 1, 4).setValues([contact]);
      else sh.appendRow([now, qid, clean_(p.score), clean_(p.level), "'" + clean_(p.answers), clean_(p.source)].concat(contact));
    }
    total = sh.getLastRow() - 1;
  } finally {
    lock.releaseLock();
  }
  if (p.type === 'quiz_contact') {
    try {
      send_([
        '🌙 <b>Lead mới từ Quiz</b> · Hoocmon Hạnh Phúc',
        '👤 ' + h_(p.name) + ' · 📱 ' + h_(p.phone),
        '🔮 ' + h_(p.level) + ' (' + h_(p.score) + '/20)',
        '🎟 Muốn giữ chỗ: ' + h_(p.join),
        '🔗 Nguồn: ' + h_(p.source),
        '📊 Tổng lượt làm quiz: ' + total
      ]);
    } catch (err) { console.error('Telegram quiz: ' + err); }
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}


// ===== Khảo sát sau workshop (workshop.huongbaohiem.com/khao-sat) → tab "Khao sat" =====
const SURVEY_SHEET = 'Khao sat';
const SURVEY_HEADERS = ['Thời gian', 'Họ tên', 'SĐT (Zalo)', 'Điểm (1-10)', 'Lý do chấm điểm', 'Nội dung ấn tượng',
  'Muốn nghe thêm', 'Hành động tiếp theo', 'Nhu cầu tài chính', 'Thời gian thuận tiện', 'Hình thức',
  'Tư vấn viên mong muốn', 'Đồng ý liên hệ', 'Nguồn', 'Đã liên hệ'];

function handleSurvey_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  const now = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  let n = 0;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SURVEY_SHEET);
    if (!sh) { sh = ss.insertSheet(SURVEY_SHEET); sh.appendRow(SURVEY_HEADERS); sh.setFrozenRows(1); }
    sh.appendRow([now, clean_(p.name), p.phone ? "'" + String(p.phone).slice(0, 20) : '', clean_(p.score), clean_(p.why),
      clean_(p.topics), clean_(p.topicOther), clean_(p.actions), clean_(p.finance), clean_(p.slots), clean_(p.modes),
      clean_(p.advisor), clean_(p.consent), clean_(p.source), '']);
    n = sh.getLastRow() - 1;
  } finally {
    lock.releaseLock();
  }
  try {
    const booking = /Tư vấn/.test(String(p.actions || ''));
    const lines = [
      (booking ? '📅 <b>Đặt lịch tư vấn mới</b>' : '📝 <b>Khảo sát mới</b>') + ' · Hoocmon Hạnh Phúc #' + n,
      '⭐ Điểm: <b>' + h_(p.score) + '/10</b>' + (p.why ? ' · ' + h_(p.why) : '')
    ];
    if (p.name || p.phone) lines.push('👤 ' + h_(p.name) + (p.phone ? ' · 📱 ' + h_(p.phone) : ''));
    if (p.topics) lines.push('💡 Ấn tượng: ' + h_(p.topics));
    if (p.actions) lines.push('➡️ ' + h_(p.actions));
    if (p.finance) lines.push('💼 Tài chính: ' + h_(p.finance));
    if (p.advisor) lines.push('🤝 Muốn gặp: ' + h_(p.advisor));
    if (p.slots || p.modes) lines.push('🕒 ' + h_([p.slots, p.modes].filter(String).join(' · ')));
    if (p.topicOther) lines.push('🗒 Muốn nghe thêm: ' + h_(p.topicOther));
    send_(lines);
  } catch (err) { console.error('Telegram survey: ' + err); }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}


// ===================== CHECK-IN NỘI BỘ (trang /checkin) =====================
// Mã truy cập không lưu trong code: chỉ lưu SHA-256 của mã.
const CHECKIN_KEY_SHA256 = '53686f0b355cdca3cd66d7fd46bc0a9e1d6131257be48d085f9320e26bdd86d3';
const CHECKIN_SHEET = 'Check-in';
const CHECKIN_HEADERS = ['Thời gian', 'Mã khách', 'Họ tên', 'SĐT', 'Loại', 'Người giới thiệu', 'Ghi chú', 'Trạng thái', 'Thiết bị'];

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s || ''), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function phoneKey_(s) {
  const d = String(s || '').replace(/\D/g, '');
  return d.length >= 9 ? d.slice(-9) : '';
}
function ciSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CHECKIN_SHEET);
  if (!sh) { sh = ss.insertSheet(CHECKIN_SHEET); sh.appendRow(CHECKIN_HEADERS); sh.setFrozenRows(1); }
  return sh;
}
function ciEvents_() {
  const sh = ciSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CHECKIN_HEADERS.length).getValues().map(function (r) {
    const t = r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Ho_Chi_Minh', 'HH:mm') : (String(r[0]).match(/(\d{1,2}:\d{2}):\d{2}/) || ['', ''])[1];
    return { time: t, id: String(r[1]), name: String(r[2]), phone: String(r[3]).replace(/^'/, ''),
      kind: String(r[4]), ref: String(r[5]), note: String(r[6]), status: String(r[7]) };
  });
}

// Danh sách khách đã loại trùng (theo SĐT, nếu không có SĐT thì theo tên)
function ciGuests_() {
  const guests = [], byKey = {}, byName = {};
  rows_().forEach(function (r) {
    if (!String(r.name).trim()) return;
    const pk = phoneKey_(r.phone), nk = normName_(r.name);
    let g = (pk && byKey[pk]) || (!pk && byName[nk]);
    if (!g) {
      g = { id: 'r:' + (pk || nk), name: r.name.trim(), phone: r.phone, ref: r.referrer, attend: r.attend,
        kind: 'Đăng ký', dup: 0, regTime: String(r.time) };
      guests.push(g);
      if (pk) byKey[pk] = g;
      byName[nk] = g;
    } else { g.dup++; }
    const f = String(r.friend || '').trim();
    if (f && !/^(không|khong|ko|0|-|no)$/i.test(f)) {
      const fpk = phoneKey_(f);
      const fname = f.replace(/[\d\s.+()\-]{8,}/g, ' ').replace(/\s+/g, ' ').replace(/[\s\u2013\u2014\-,:;.]+$/, '').trim() || f;
      const fk = fpk || normName_(fname);
      if (fpk && fpk === pk) { /* SĐT bạn đi cùng trùng người đăng ký: vẫn tính là 1 khách riêng theo tên */ }
      const fid = 'f:' + (pk || nk) + ':' + normName_(fname);
      if (fpk && byKey[fpk] && fpk !== pk) return; // bạn đi cùng đã tự đăng ký
      if (guests.some(function (x) { return x.id === fid; })) return;
      if (normName_(fname) === nk || (fpk && fpk === pk && (' ' + nk).slice(-(normName_(fname).length + 1)) === ' ' + normName_(fname))) return; // tự ghi tên mình vào ô bạn đi cùng
      guests.push({ id: fid, name: fname, phone: fpk && fpk !== pk ? f.replace(/[^\d+]/g, '') : '', ref: r.referrer,
        attend: r.attend, kind: 'Đi cùng', with: r.name.trim(), dup: 0 });
    }
  });
  // bỏ bạn đi cùng nếu người đó cũng tự đăng ký (trùng SĐT, hoặc không SĐT mà trùng nguyên họ tên)
  for (let i = guests.length - 1; i >= 0; i--) {
    const g = guests[i];
    if (g.kind !== 'Đi cùng') continue;
    const k = phoneKey_(g.phone);
    const hit = guests.some(function (x) {
      return x.kind === 'Đăng ký' && ((k && phoneKey_(x.phone) === k) || (!k && normName_(x.name) === normName_(g.name) && normName_(g.name).indexOf(' ') > 0));
    });
    if (hit) guests.splice(i, 1);
  }
  // Đánh dấu khách VIP (tab "VIP": Họ tên | SĐT | Ghi chú) để tặng quà
  try {
    const vs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('VIP');
    if (vs && vs.getLastRow() > 1) {
      const V = vs.getRange(2, 1, vs.getLastRow() - 1, 3).getValues();
      const vp = {}, vn = {};
      V.forEach(function (r) {
        const k = phoneKey_(r[1]), note = String(r[2] || 'VIP').trim();
        if (k) vp[k] = note; else if (String(r[0]).trim()) vn[normName_(r[0])] = note;
      });
      guests.forEach(function (g) {
        const k = phoneKey_(g.phone);
        const hit = (k && vp[k]) || (!k && vn[normName_(g.name)]);
        if (hit) g.vip = hit;
      });
    }
  } catch (err) { console.error('VIP: ' + err); }
  const ev = ciEvents_(), state = {}, calls = {};
  ev.forEach(function (e) {
    if (e.id.indexOf('w:') === 0 && !state[e.id] && e.status !== 'out') {
      guests.push({ id: e.id, name: e.name, phone: e.phone, ref: e.ref, kind: 'Khách thêm', note: e.note, dup: 0 });
    }
    if (e.status === 'call' || e.status === 'uncall') {
      calls[e.id] = e.status === 'call' ? { time: e.time, by: e.note } : null;
      return;
    }
    state[e.id] = { status: e.status, time: e.time };
  });
  guests.forEach(function (g) {
    const s = state[g.id];
    g.in = !!(s && s.status === 'in');
    g.at = g.in ? s.time : '';
    const c = calls[g.id];
    g.called = c ? c.time : '';
    g.calledBy = c ? c.by : '';
  });
  return guests.filter(function (g) { return !(g.kind === 'Khách thêm' && state[g.id] && state[g.id].status === 'del'); });
}

function handleCheckin_(p) {
  // Không yêu cầu mã truy cập (theo yêu cầu BTC). Trang /checkin không đăng công khai.
  const now = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  if (p.type === 'ci_list') return json_({ ok: true, guests: ciGuests_(), now: now });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ciSheet_();
    const dev = clean_(p.dev).slice(0, 40);
    if (p.type === 'ci_set') {
      const st = ['out', 'call', 'uncall'].indexOf(p.status) >= 0 ? p.status : (p.status === 'del' && String(p.id).indexOf('w:') === 0 ? 'del' : 'in');
      sh.appendRow([now, clean_(p.id), clean_(p.name), p.phone ? "'" + String(p.phone).slice(0, 20) : '', clean_(p.kind), clean_(p.ref), clean_(p.by), st, dev]);
    } else if (p.type === 'ci_add') {
      const name = String(p.name || '').trim();
      if (!name) return json_({ ok: false, err: 'name' });
      const pk = phoneKey_(p.phone);
      const exist = ciGuests_().filter(function (g) {
        return (pk && phoneKey_(g.phone) === pk) || normName_(g.name) === normName_(name) && (!pk || !g.phone);
      })[0];
      if (exist && p.force !== '1') return json_({ ok: false, err: 'dup', guest: exist });
      const id = 'w:' + Date.now();
      sh.appendRow([now, id, clean_(name), p.phone ? "'" + String(p.phone).slice(0, 20) : '', 'Khách thêm', clean_(p.ref), clean_(p.note), 'in', dev]);
    }
  } finally { lock.releaseLock(); }
  return json_({ ok: true, guests: ciGuests_(), now: now });
}
