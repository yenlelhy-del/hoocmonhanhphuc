// Google Apps Script: nhận đăng ký từ landing page "Hoocmon Hạnh Phúc",
// ghi vào Google Sheet và gửi email xác nhận cho người đăng ký.

const SHEET_NAME = 'Dang ky';
const HEADERS = ['Thời gian', 'Họ tên', 'SĐT (Zalo)', 'Năm sinh', 'Câu hỏi cho bác sĩ',
                 'Nguồn', 'Đồng ý tổng hợp quiz', 'Điểm quiz', 'Mức quiz', 'Người giới thiệu',
                 'Email', 'Đã gửi email xác nhận', 'Hình thức tham dự', 'Bạn đi cùng'];

const EVENT = {
  title: 'Hoocmon Hạnh Phúc · Workshop sức khoẻ nữ giới',
  when: '8:30 – 11:00, Thứ Bảy 12/12/2026',
  startUtc: '20261212T013000Z',   // 8:30 giờ Việt Nam
  endUtc: '20261212T040000Z',     // 11:00 giờ Việt Nam
  place: 'Phòng Event 1-2, Tầng 2, Toà MClass, 106 Chùa Láng, Hà Nội',
  speaker: 'TS.BS Phan Chí Thành – Trưởng khoa Nam học và Y học giới tính, Bệnh viện Phụ sản Trung ương',
  host: 'Nguyễn Thị Lan Hương – Trưởng phòng Kinh doanh cấp cao, Manulife Vietnam',
  organizer: 'Phòng Hương Nguyễn HN26 – Manulife Việt Nam',
  site: 'https://workshop.huongbaohiem.com',
  banner: 'https://workshop.huongbaohiem.com/assets/email-banner.png'
};

function doPost(e) {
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
  tg_('sendMessage', { chat_id: chatId, text: lines.join('\n'), parse_mode: 'HTML', disable_web_page_preview: true });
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
