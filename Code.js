/**************************************
 * Mama Mansion LINE BOT (Apps Script)
 * ROLE: Heavy tasks only (push-only)
 **************************************/

const PROPS = PropertiesService.getScriptProperties();
const WORKER_SECRET = PROPS.getProperty('WORKER_SECRET') || '';
const CHANNEL_ACCESS_TOKEN = PROPS.getProperty('CHANNEL_ACCESS_TOKEN');
const LINE_NOTIFY_TOKEN = PROPS.getProperty('LINE_NOTIFY_TOKEN'); // create a LINE Notify token for admin/group

const SHEET_ID            = PROPS.getProperty('SHEET_ID');
const SHEET_NAME          = PROPS.getProperty('SHEET_NAME') || 'Sheet1';
const MM_V2_SPREADSHEET_ID = String(PROPS.getProperty('MM_V2_SPREADSHEET_ID') || '1kNjvjm-fO2-5syBDhYjeoOZ3ZkHFuEVnax2S4rNj23s').trim();
const MM_V2_RESERVATIONS_SHEET = PROPS.getProperty('MM_V2_RESERVATIONS_SHEET') || 'Reservations';

// 🔸 NEW: Payment Slip folders
const SLIP_FOLDER_ID      = PROPS.getProperty('SLIP_FOLDER_ID');
const TEMP_SLIP_FOLDER_ID = PROPS.getProperty('TEMP_SLIP_FOLDER_ID');

// 🔸 NEW: ID Card folders
const ID_FOLDER_ID        = PROPS.getProperty('ID_FOLDER_ID');
const TEMP_ID_FOLDER_ID   = PROPS.getProperty('TEMP_ID_FOLDER_ID');

const QR_IMAGE_FILE_ID    = PROPS.getProperty('QR_IMAGE_FILE_ID');
const QR_IMAGE_URL = `https://drive.google.com/uc?export=view&id=${QR_IMAGE_FILE_ID}`;

const REVENUE_SHEET_ID    = PROPS.getProperty('REVENUE_SHEET_ID');

// 🔸 NEW: Google Calendar for check-in events
const CHECKIN_CALENDAR_ID = PROPS.getProperty('CHECKIN_CALENDAR_ID') || 'primary';
const CHECKIN_CALENDAR_SUBJECT_TEMPLATE =
  PROPS.getProperty('CHECKIN_CALENDAR_SUBJECT_TEMPLATE') || '\u2705{{roomId}} CheckIn';

// Reconcile sheets
const SH_HORGA_BILLS   = 'Horga_Bills';
const SH_PAYMENTS_IN   = 'Payments_Inbox';
const SH_REVIEW_QUEUE  = 'Review_Queue';

// TH months map for OCR parsing
const TH_MONTHS = {
  'ม.ค.':1,'มกราคม':1,
  'ก.พ.':2,'กุมภาพันธ์':2,
  'มี.ค.':3,'มีนาคม':3,
  'เม.ย.':4,'เมษายน':4,
  'พ.ค.':5,'พฤษภาคม':5,
  'มิ.ย.':6,'มิถุนายน':6,
  'ก.ค.':7,'กรกฎาคม':7,
  'ส.ค.':8,'สิงหาคม':8,
  'ก.ย.':9,'กันยายน':9,
  'ต.ค.':10,'ตุลาคม':10,
  'พ.ย.':11,'พฤศจิกายน':11,
  'ธ.ค.':12,'ธันวาคม':12
};

const ADMIN_GROUP_ID = PropertiesService.getScriptProperties().getProperty('ADMIN_GROUP_ID');
const FRONTEND_BASE = PROPS.getProperty('FRONTEND_BASE') || 'https://mama-moveout.pages.dev/';

// Check-in picker configuration
const CHECKIN_PICKER_TIMEZONE = 'Asia/Bangkok';
const CHECKIN_PICKER_TZ_OFFSET = '+07:00';
const CHECKIN_PICKER_EARLIEST_MINUTES = 10 * 60;
const CHECKIN_PICKER_EARLIEST_TIME_LABEL = '10:00';
const CHECKIN_PICKER_LATEST_MINUTES = (16 * 60) + 30;
const CHECKIN_PICKER_LATEST_TIME_LABEL = '16:30';
const CHECKIN_PICKER_COMMAND_KEYWORDS = [
  'เปลี่ยนวันเช็คอิน',
  'เปลี่ยนวันที่เช็คอิน',
  'เปลี่ยนวันทีเช็คอิน',
  'เปลี่ยนวันเชคอิน',
  'เปลี่ยนเวลาเช็คอิน',
  'เปลี่ยนเวลาเชคอิน',
  'changecheckindate',
  'changecheckintime'
];
const OCCUPIED_STATUS_KEYWORDS = ['reserved','occupied','จอง','soon','checked in','check in'];

// กติกาเปลี่ยนวันเช็คอิน (เจ้าของกำหนด 2026-11-21 หลังเคส A207 เลื่อนคืนก่อนเข้า)
// - เลือกครั้งแรกไม่นับ, เปลี่ยนวันได้ 1 ครั้ง (เปลี่ยนแค่เวลาในวันเดิมไม่นับ)
// - ต้องเหลืออย่างน้อย 7 วันก่อนวันเดิม และวันใหม่ต้องห่างจากวันนี้อย่างน้อย 7 วัน
// - เลื่อนช้ากว่าเดิม ค่าเช่ายังเริ่มจากวันเดิม; เลื่อนเร็วขึ้น ค่าเช่าเริ่มวันใหม่
// - ทุกครั้งที่เปลี่ยน/ถูกปฏิเสธ ลงแท็บ Checkin_Changes ใน MM_V2 และแจ้งกลุ่มเจ้าหน้าที่
const CHECKIN_CHANGE_MIN_DAYS = 7;
const CHECKIN_CHANGE_MAX = 1;
const CHECKIN_CHANGE_LOG_SHEET = 'Checkin_Changes';
const CHECKIN_CHANGE_LOG_HEADERS = ['Timestamp', 'ReservationID', 'RoomID', 'LineUserId', 'FromDate', 'FromTime', 'ToDate', 'ToTime', 'RentStartDate', 'Result', 'Note'];
const CHECKIN_CHANGE_STAFF_GROUP_ID = 'C355d5b5c8a01d88bf61296b4e10f1575'; // กลุ่ม MM เจ้าหน้าที่



function doGet(e) {
  const action = (e.parameter.action || '').toLowerCase();

  if (action === 'rooms') {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName('Rooms');
    const vals = sh.getDataRange().getValues();
    const hdr  = vals.shift().map(h => String(h || '').trim());

    const cRoom = colEq_(hdr, 'RoomId');
    const cSt   = colEq_(hdr, 'Status');
    const cMo   = colEq_(hdr, 'Move-out Date');
    const cNext = colEq_(hdr, 'Next Available');

    const rooms = vals.map(r => ({
      roomId:        cRoom > -1 ? String(r[cRoom] || '').toUpperCase().trim() : '',
      status:        cSt   > -1 ? String(r[cSt] || '').toLowerCase().trim()   : '',
      moveoutDate:   cMo   > -1 ? toIso_(r[cMo])                               : '',
      nextAvailable: cNext > -1 ? toIso_(r[cNext])                             : ''
    }));

    return ContentService
      .createTextOutput(JSON.stringify({ rooms }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput('Alive');
}

function doPost(e) {
  try {
    if (!e?.postData?.contents) {
      return ContentService.createTextOutput('OK');
    }

const headers = e?.headers || {};
const body    = JSON.parse(e.postData.contents || '{}');

const secretFromHeader = headers['X-Worker-Secret'] || headers['x-worker-secret'] || '';
const secretFromBody   = body.workerSecret || body.secret || '';
const provided         = String(secretFromHeader || secretFromBody || '');

// Mama Jarvis (owner's iPhone via n8n) has its own key, separate from the worker secret.
if (body.act === 'jarvis_checkin' || body.act === 'jarvis_room_open' || body.act === 'jarvis_read') {
  const out = body.act === 'jarvis_checkin' ? _jarvisCheckin_(body)
    : body.act === 'jarvis_room_open' ? _jarvisRoomOpen_(body) : _jarvisRead_(body);
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

const isEdgeCall = !!body.act;           // our Worker’s direct calls (e.g. moveout)
const isEvents   = Array.isArray(body.events); // Worker forward of LINE events

// before checking secret
console.log('ACT_WEBHOOK', JSON.stringify({
  act: body?.act, bodyKeys: Object.keys(body||{}), hdr: Object.keys(headers||{})
}));

if (!provided || provided !== WORKER_SECRET) {
  console.error('FORBIDDEN_WORKER_SECRET', {
    where: isEdgeCall ? 'edge' : (isEvents ? 'events' : 'unknown'),
    got: provided ? '(present)' : '(empty)'
  });
  return ContentService
    .createTextOutput(JSON.stringify({ ok:false, error:'forbidden' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- routing after passing the single check ----
if (isEdgeCall) {
  if (body.act === 'checkin_rent_notice') {
    return ContentService
      .createTextOutput(JSON.stringify(_checkinRentNotice_(body.roomId, body.lineUserId)))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (body.act === 'moveout') {
    const ok = handleMoveoutFromWorker_(body);
    return ContentService
      .createTextOutput(JSON.stringify({ ok }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService
    .createTextOutput(JSON.stringify({ ok:false, error:'unknown_act' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// LINE events forwarded from Worker
if (isEvents) {
  const events = body.events;
  events.forEach(ev => {
    try {
      if (ev.type === 'message') {
        if (ev.message?.type === 'text')  handleTextPush_(ev); // <— new push-only handler
        if (ev.message?.type === 'image') handleImage(ev);     // already push in rent flow
      } else if (ev.type === 'postback') {
        handlePostback(ev); // your postback paths mostly push already
      }
    } catch (inner) {
      console.error('EVENT_ERROR_FWD', inner, JSON.stringify(ev));
    }
  });
  return ContentService.createTextOutput('OK');
}



    // LINE webhook ปกติ
    const events = Array.isArray(body.events) ? body.events : [];
    events.forEach(ev => {
      try {
        if (ev.type === 'message') {
          if (ev.message?.type === 'text')  handleText(ev);
          if (ev.message?.type === 'image') handleImage(ev);
        } else if (ev.type === 'postback') {
          handlePostback(ev);
        }
      } catch (inner) {
        console.error('EVENT_ERROR', inner, JSON.stringify(ev));
      }
    });

    return ContentService.createTextOutput('OK');
  } catch (err) {
    console.error('MM_LINE: EVENT_HANDLER_ERROR ' + err);
    return ContentService.createTextOutput('OK');
  }
}

/*************** CHAT-LOG MIRROR ***************/
// Pushes/replies made here go straight to LINE, so the worker never sees them and
// the staff inbox would miss the check-in picker card and the ack texts.
// Mirror each 1:1 message to MM_LOG (handler reservation_gas → MM_LOG forwards to inbox).
const MM_LOG_WEBHOOK_URL_ = 'https://n8n.srv1112305.hstgr.cloud/webhook/MM_LOG';

function _summarizePushForChatLog_(messages) {
  return (messages || []).map(function (m) {
    if (!m) return '';
    if (m.type === 'text') return String(m.text || '');
    if (m.type === 'template' && m.template) {
      const labels = (m.template.actions || []).map(function (a) { return a && a.label; }).filter(Boolean).join(' / ');
      return '[การ์ด] ' + String(m.template.text || m.altText || '') + (labels ? '\n[ปุ่ม: ' + labels + ']' : '');
    }
    if (m.altText) return '[' + m.type + '] ' + m.altText;
    return '[' + (m.type || 'message') + ']';
  }).join('\n---\n').slice(0, 1500);
}

function _mirrorPushToChatLog_(targetId, messages, eventType) {
  try {
    const id = String(targetId || '');
    if (id.charAt(0) !== 'U') return;
    let cards = '';
    try { const j = JSON.stringify(messages || []); cards = j.length <= 50000 ? j : ''; } catch (_e) {}
    UrlFetchApp.fetch(MM_LOG_WEBHOOK_URL_, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        timestamp: new Date().toISOString(),
        direction: 'OUT',
        eventType: eventType || 'push',
        messageType: (messages || []).map(function (m) { return (m && m.type) || ''; }).join(','),
        text: _summarizePushForChatLog_(messages),
        userId: id,
        chatId: id,
        sourceType: 'user',
        handler: 'reservation_gas',
        logId: 'gas:' + Utilities.getUuid(),
        messages: cards
      })
    });
  } catch (_err) { /* logging must never block the push */ }
}

/*************** 3) LINE PUSH / LOADING HELPERS **************/
function pushMessage(to, messages) {
  if (!to) return;
  const url = 'https://api.line.me/v2/bot/message/push';
  const options = {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify({ to, messages }),
    muteHttpExceptions: true
  };
  const res = UrlFetchApp.fetch(url, options);
  console.log('PUSH_STATUS code=' + res.getResponseCode() + ' body=' + res.getContentText());
  if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) _mirrorPushToChatLog_(to, messages, 'push');
}

/*************** LINE REPLY HELPER ***************/
function replyMessage(replyToken, messages) {
  if (!replyToken) return;
  const url = 'https://api.line.me/v2/bot/message/reply';
  const options = {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify({ replyToken, messages }),
    muteHttpExceptions: true
  };
  const res = UrlFetchApp.fetch(url, options);
  console.log('REPLY_STATUS code=' + res.getResponseCode() + ' body=' + res.getContentText());
}


function pushWithLoading(to, messages, seconds) {
  if (!to) return;
  safeStartLoading(to, seconds || 5);
  try { Utilities.sleep(300); } catch (e) {}
  return pushMessage(to, messages);
}

function safeStartLoading(userId, seconds) {
  try { if (userId) startLoading(userId, seconds || 5); } catch (e) { Logger.log('LOAD_ERR ' + e); }
}

function startLoading(userId, seconds) {
  const secs = Math.max(5, Math.min(seconds || 5, 60));
  const url = 'https://api.line.me/v2/bot/chat/loading/start';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN },
    payload: JSON.stringify({ chatId: userId, loadingSeconds: secs }),
    muteHttpExceptions: true
  });
  console.log('LOADING status=' + res.getResponseCode() + ' ' + res.getContentText());
}


/*************** 4) MESSAGE ROUTING ****************/

function handleText(event) {
  const userId     = event.source?.userId || '';
  const replyToken = event.replyToken;
  const userText   = (event.message?.text || '').trim();

  if (handleCheckinPickerTextCommand_(event)) return;

  // Rent flow intercepts
  if (rentTextGate_(event)) return;

  // Booking code flow
  const m = userText.match(/^#?\s*MM\d{3,}$/i);
  if (!m) return;

  const codeDisplay = m[0].toUpperCase().replace(/\s/g, '');
  const codeKey     = codeDisplay.replace(/^#/, '');
  const row = findBookingRow(codeKey);
  if (!row) {
    return replyMessage(replyToken, [{ type:'text', text:'ไม่พบข้อมูลรหัสนี้' }]);
  }

  return replyMessage(replyToken, [{
    type:'template',
    altText:'ยืนยันการจอง',
    template:{
      type:'buttons',
      text:([
        `รหัส: ${codeDisplay}`,
        `ห้อง: ${row.roomId || '-'}`,
        `ชื่อ: ${row.name}`
      ].join('\n')).slice(0,160),
      actions:[ { type:'postback', label:'ยืนยัน', data:'act=confirm&code='+codeKey } ]
    }
  }]);
}


function rentTextGate_(event) {
  const userId = event.source?.userId || '';
  const txtRaw = (event.message?.text || '').trim();
  if (!userId || !txtRaw) return false;

  const cache = CacheService.getUserCache();
  let flow = {};
  try { flow = JSON.parse(cache.get(userId + ':rent_flow') || '{}'); } catch (e) {}

  if (!flow.step) return false;

  // cancel
  if (/^(ยกเลิก|cancel)$/i.test(txtRaw)) {
    cache.remove(userId + ':rent_flow');
    pushWithLoading(userId, [{ type:'text', text:'ยกเลิกขั้นตอนชำระค่าเช่าแล้วครับ' }]);
    return true;
  }

  if (flow.step === 'await_room') {
    const room = txtRaw.toUpperCase().replace(/\s/g,'');
    if (!/^[A-Z]?\d{3,4}$/.test(room)) {
      pushWithLoading(userId, [{ type:'text', text:'รูปแบบห้องไม่ถูกต้อง ลองอีกครั้ง เช่น A101' }]);
      return true;
    }
    flow.room = room;
    flow.step = 'await_rent_slip';
    cache.put(userId + ':rent_flow', JSON.stringify(flow), 2 * 60 * 60);

    pushWithLoading(userId, [{ type:'text', text:`ห้อง ${room} ครับ\nโปรดส่ง “รูปสลิปค่าเช่า” 1 รูปได้เลย` }]);
    return true;
  }

  return false;
}

function handleRentSlipImage_(event) {
  const userId = event.source?.userId || '';
  const messageId = event.message?.id;
  const cache = CacheService.getUserCache();
  let flow = {};
  try { flow = JSON.parse(cache.get(userId + ':rent_flow') || '{}'); } catch(e) {}

  if (flow.step !== 'await_rent_slip') {
    return pushWithLoading(userId, [{ type:'text', text:'กรุณาพิมพ์เบอร์ห้องก่อน (เช่น A101)' }]);
  }

  safeStartLoading(userId, 5);
  try {
    const blob = fetchLineContentAsBlob_(messageId);
    const type = (blob.getContentType() || '').toLowerCase();
    const size = blob.getBytes().length;
    if (!/^image\/(jpeg|png)$/.test(type)) return pushWithLoading(userId, [{ type:'text', text:'รองรับเฉพาะภาพ jpg/png ครับ' }]);
    if (size > 10 * 1024 * 1024)         return pushWithLoading(userId, [{ type:'text', text:'ไฟล์ใหญ่เกิน 10MB ครับ' }]);

    const ts  = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH-mm-ss");
    const ext = type === 'image/png' ? 'png' : 'jpg';
    blob.setName(`${flow.room || 'ROOM'}_SLIP_${ts}.${ext}`);

    const tempFileId = DriveApp.getFolderById(TEMP_SLIP_FOLDER_ID).createFile(blob).getId();
    const publicUrl  = `https://drive.google.com/uc?export=view&id=${tempFileId}`;

    let res = { ok:false };
    try {
      res = tryMatchAndConfirm_({
        room:       flow.room,
        slipUrl:    publicUrl,
        lineUserId: userId,
        fileId:     tempFileId     // ← เพิ่มบรรทัดนี้
      }) || { ok:false };
    } catch (e) { Logger.log('tryMatchAndConfirm_ error: ' + e); }

    cache.remove(userId + ':rent_flow');

    if (res.ok) {
      try { moveFileToFolder_(tempFileId, TEMP_SLIP_FOLDER_ID, SLIP_FOLDER_ID); } catch(e) {}
      return pushWithLoading(userId, [{ type:'text', text:'✅ รับสลิปแล้ว ยืนยันการชำระเรียบร้อย ขอบคุณครับ' }]);
    }

    if (res.reason === 'no_open_bill')   return pushWithLoading(userId, [{ type:'text', text:'⏳ ได้รับสลิปแล้ว แต่ยังไม่พบบิลของเดือนนี้ กำลังตรวจสอบ' }]);
    if (res.reason === 'unknown_room')   return pushWithLoading(userId, [{ type:'text', text:'⏳ รับข้อมูลแล้ว ทีมงานจะตรวจสอบห้องอีกครั้ง' }]);
    return pushWithLoading(userId, [{ type:'text', text:'⏳ ได้รับสลิปแล้ว กำลังตรวจสอบโดยเจ้าหน้าที่' }]);

  } catch (e) {
    console.error('RENT_SLIP_SAVE_ERROR ' + e);
    return pushWithLoading(userId, [{ type:'text', text:'บันทึกไฟล์ไม่สำเร็จ โปรดลองใหม่ครับ' }]);
  }
}


/* 4.2) IMAGE FLOW */
function handleImage(event) {
  const userId = event.source?.userId || '';
  const messageId = event.message?.id;
  if (!userId || !messageId) {
    return pushWithLoading(userId, [{ type:'text', text:'รับไฟล์ไม่สำเร็จ ลองอีกครั้งนะคะ' }]);
  }

  // === RENT image gate (run FIRST) ===
  try {
    const userCache = CacheService.getUserCache();
    let rentFlow = {};
    try { rentFlow = JSON.parse(userCache.get(userId + ':rent_flow') || '{}'); } catch(e) {}
    if (rentFlow.step === 'await_rent_slip') {
      return handleRentSlipImage_(event);
    }
  } catch(e) { Logger.log('rent-image-gate ' + e); }

  // existing booking/ID routing (keep)
  const awaiting = CacheService.getUserCache().get(userId + ':awaiting');
  if (awaiting === 'id') return handleIdImage_(event);
  return handleSlipImage_(event);
}

function handleSlipImage_(event) {
  const userId    = event.source?.userId || '';
  const messageId = event.message?.id;

  if (!userId || !messageId) {
    return send_(event, [{ type:'text', text:'รับไฟล์ไม่สำเร็จ ลองอีกครั้งนะคะ' }], 3);
  }

  try {
    const blob = fetchLineContentAsBlob_(messageId);
    const type = (blob.getContentType() || '').toLowerCase();
    const size = blob.getBytes().length;

    // validate type/size
    if (!/^image\/(jpeg|png)$/.test(type)) {
      return send_(event, [{ type:'text', text:'รองรับเฉพาะภาพ jpg/png ค่ะ' }], 0);
    }
    if (size > 10 * 1024 * 1024) {
      return send_(event, [{ type:'text', text:'ไฟล์ใหญ่เกิน 10MB ค่ะ' }], 0);
    }

  // find the booking row awaiting payment from this user
  const found = findAwaitingRowByUser_(userId);
  if (!found) {
    // Not in reservation flow; respond with a generic helper message
    return send_(event, [{
      type:'text',
      text:'ตอนนี้ยังไม่ได้อยู่ในสเต็ปใด ถ้าต้องการส่งสลิปจองพิมพ์รหัส เช่น #MM123 หรือบอกขั้นตอนที่ต้องการค่ะ'
    }], 0);
  }

    // save slip image into temp folder
    const codeDisplay = '#' + found.code;
    const tempFileId  = saveSlipToSpecificFolder_(codeDisplay, blob, TEMP_SLIP_FOLDER_ID);
    const publicUrl   = `https://drive.google.com/uc?export=view&id=${tempFileId}`;

    // keep state for confirm step
    const cache = CacheService.getUserCache();
    cache.put(
      userId,
      JSON.stringify({ fileId: tempFileId, code: found.code, rowIndex: found.rowIndex, kind: 'slip' }),
      2 * 60 * 60
    );

    // ask user to confirm the slip (push-friendly)
    return send_(event, [{
      type: 'template',
      altText: 'ยืนยันสลิป',
      template: {
        type: 'confirm',
        text: `ใช้ภาพนี้เป็นสลิปของรหัส ${codeDisplay} ใช่ไหม?`,
        actions: [
          { type: 'postback', label: 'ใช่',   data: 'act=slip_yes' },
          { type: 'postback', label: 'ไม่ใช่', data: 'act=slip_no'  }
        ]
      }
    }], 5); // show loading briefly then push confirm card

  } catch (e) {
    console.error('SLIP_SAVE_ERROR ' + e);
    return send_(event, [{ type:'text', text:'บันทึกไฟล์ไม่สำเร็จ โปรดลองใหม่อีกครั้งค่ะ' }], 0);
  }
}


function handleIdImage_(event) {
  const userId    = event.source?.userId || '';
  const messageId = event.message?.id;

  if (!userId || !messageId) {
    return send_(event, [{ type: 'text', text: 'รับไฟล์ไม่สำเร็จ ลองอีกครั้งนะคะ' }], 0);
  }

  try {
    const blob = fetchLineContentAsBlob_(messageId);
    const type = (blob.getContentType() || '').toLowerCase();
    const size = blob.getBytes().length;

    // validate type/size
    if (!/^image\/(jpeg|png)$/.test(type)) {
      return send_(event, [{ type: 'text', text: 'รองรับเฉพาะภาพ jpg/png ค่ะ' }], 0);
    }
    if (size > 10 * 1024 * 1024) {
      return send_(event, [{ type: 'text', text: 'ไฟล์ใหญ่เกิน 10MB ค่ะ' }], 0);
    }

    // read state saved from slip confirmation step
    const cache = CacheService.getUserCache();
    let slipInfo = {};
    try { slipInfo = JSON.parse(cache.get(userId) || '{}'); } catch (e) {}

    if (!slipInfo.code || !slipInfo.rowIndex) {
      return send_(event, [{
        type: 'text',
        text: 'ยังไม่พบรายการ กรุณาพิมพ์รหัสจอง เช่น #MM123 เพื่อเริ่มใหม่ แล้วส่งสลิปก่อนค่ะ'
      }], 0);
    }

    // save ID image into temp folder
    const codeDisplay = '#' + slipInfo.code;
    const tempFileId  = saveIdToSpecificFolder_(codeDisplay, blob, TEMP_ID_FOLDER_ID);

    // keep state for confirm step
    cache.put(
      userId,
      JSON.stringify({ fileId: tempFileId, code: slipInfo.code, rowIndex: slipInfo.rowIndex, kind: 'id' }),
      2 * 60 * 60
    );

    // ask user to confirm the ID photo
    return send_(event, [{
      type: 'template',
      altText: 'ยืนยันรูปบัตร',
      template: {
        type: 'confirm',
        text: `ใช้ภาพนี้เป็น "บัตรประชาชนของผู้ที่จะลงนาม" สำหรับรหัส ${codeDisplay} ใช่ไหม?`,
        actions: [
          { type: 'postback', label: 'ใช่',   data: 'act=id_yes' },
          { type: 'postback', label: 'ไม่ใช่', data: 'act=id_no'  }
        ]
      }
    }], 5); // brief loading then push confirm

  } catch (e) {
    console.error('ID_SAVE_ERROR ' + e);
    return send_(event, [{ type: 'text', text: 'บันทึกไฟล์ไม่สำเร็จ โปรดลองใหม่อีกครั้งค่ะ' }], 0);
  }
}



function handlePostback(event) {
  if (handleCheckinPickerPostback_(event)) return;

  const userId = event.source?.userId || '';
  const data   = parseKv(event.postback?.data || '');

  // === RENT CANCEL ===
  if (data.act === 'rent_cancel') {
    if (userId) {
      const cache = CacheService.getUserCache();
      cache.remove(userId + ':rent_flow');
      cache.remove(userId + ':awaiting');
    }
    return; // nothing to say to user here
  }

  // === RENT FLOW START ===
  if (data.act === 'pay_rent') {
    if (!userId) return;
    const cache = CacheService.getUserCache();
    cache.put(userId + ':rent_flow', JSON.stringify({ step: 'await_room' }), 2 * 60 * 60);
    return send_(event, [{ type:'text', text:'พิมพ์เบอร์ห้องของคุณ (เช่น A101)' }], 3);
  }

  // Worker-answered postbacks → ignore locally
  if (data.act && (data.act.startsWith('ROOM_') || data.act.startsWith('FIX_') || data.act.startsWith('RES_'))) {
    return;
  }

  // === GROUP APPROVAL / REJECT ===
  if (data.act === 'mgr_approve' || data.act === 'mgr_reject') {
    const groupId = event.source?.groupId || '';
    const billId  = String(data.bill || '').trim();
    const slipId  = String(data.slip || '').trim();
    const room    = String(data.room || '').trim();

    if (!billId || !slipId) {
      if (groupId) pushMessage(groupId, [{ type:'text', text:'ไม่พบข้อมูลบิล/สลิปในคำสั่งนี้' }]);
      return;
    }

    if (data.act === 'mgr_approve') {
      try {
        setBillSlipReceived_(billId, slipId, 'Slip Received (Group Approved)');
        const inbox = findInboxRowBySlipId_(slipId);
        if (inbox) {
          const sh  = openRevenueSheetByName_('Payments_Inbox');
          const hdr = getHeaders_(sh);
          const cSt = idxOf_(hdr, 'matchstatus');
          const cCf = idxOf_(hdr, 'confidence');
          const cNt = idxOf_(hdr, 'notes');
          if (cSt>-1) sh.getRange(inbox.rowIndex, cSt+1).setValue('approved_group');
          if (cCf>-1) sh.getRange(inbox.rowIndex, cCf+1).setValue(1.0);
          if (cNt>-1) sh.getRange(inbox.rowIndex, cNt+1).setValue('approved by group');
        }

        const MANAGER_USER_ID = PROPS.getProperty('MANAGER_USER_ID') || '';
        if (MANAGER_USER_ID) {
          pushMessage(MANAGER_USER_ID, [{
            type:'text',
            text:`🧾 ยืนยันการจ่ายเงิน\nห้อง: ${room || '-'}\nบิล: ${billId}\nสลิป: ${slipId}\n\nโปรดกดยืนยันในแอพ Horganice`
          }]);
        }

        if (groupId) pushMessage(groupId, [{ type:'text', text:'✅ บันทึกอนุมัติแล้ว แจ้งผู้จัดการให้ยืนยันใน Horganice' }]);
      } catch (e) {
        if (groupId) pushMessage(groupId, [{ type:'text', text:'เกิดข้อผิดพลาดขณะอนุมัติ โปรดลองอีกครั้ง' }]);
      }
      return;
    }

    if (data.act === 'mgr_reject') {
      enqueueReview_({ room, billId, reason: 'group_reject', slipId, note: 'rejected in group' });
      if (groupId) pushMessage(groupId, [{ type:'text', text:'❌ ปฏิเสธแล้ว — ส่งเข้า Review Queue' }]);
      return;
    }
  }

  // === BOOKING CONFIRM ===
  if (data.act === 'confirm' && data.code) {
    const userCache = CacheService.getUserCache();
    userCache.remove(userId + ':awaiting');

    safeStartLoading(userId, 5);
    try {
      const codeKey = String(data.code || '').toUpperCase();
      const info = getBookingByCode_(codeKey);
      if (!info) {
        return send_(event, [{ type: 'text', text: 'ไม่พบข้อมูลรหัสนี้' }], 0);
      }

      const st = (info.status || '').toLowerCase();

      if (st === 'paid' || st === 'จ่ายแล้ว') {
        return send_(event, [{ type: 'text', text: 'รหัสนี้ชำระเงินเรียบร้อยแล้ว ✅' }], 0);
      }

      if (st === 'expired' || st === 'cancelled' || st === 'ยกเลิก') {
        const current = getRoomStatus_(info.roomId);
        if (current === 'avail') {
          try { setRoomStatus_(info.roomId, 'hold'); } catch (e) {}
          const sh = openSheet_();
          const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(h => String(h||'').trim());
          const cStatus = hdrIdx(headers, ['status','สถานะ']);
          const cConfAt = hdrIdx(headers, ['confirmed at','ยืนยันเมื่อ']);
          const cUserId = hdrIdx(headers, ['line user id','ผู้ใช้ไลน์']);
          if (cStatus > -1) sh.getRange(info.rowIndex, cStatus+1).setValue('Awaiting Payment');
          if (cConfAt > -1) sh.getRange(info.rowIndex, cConfAt+1).setValue(new Date());
          if (cUserId > -1) sh.getRange(info.rowIndex, cUserId+1).setValue(userId);

          return send_(event, [
            { type: 'text', text: 'รหัสนี้เคยหมดอายุ แต่ห้องยังว่างอยู่ → เปิดให้ยืนยันอีกครั้งแล้วค่ะ กรุณาโอนตาม QR และส่งสลิปกลับมาในแชทนี้' },
            { type: 'image', originalContentUrl: QR_IMAGE_URL, previewImageUrl: QR_IMAGE_URL }
          ], 5);
        } else {
          return send_(event, [{ type: 'text', text: 'ขออภัย รหัสนี้หมดอายุและห้องถูกจองแล้วค่ะ กรุณาจองห้องใหม่ผ่านทางเว็บไซต์' }], 0);
        }
      }

      const ok = updateRowOnConfirm(codeKey, userId);
      if (!ok) throw new Error('Row not found for code ' + codeKey);

      const userCache2 = CacheService.getUserCache();
      userCache2.put(userId + ':awaiting', 'slip', 2 * 60 * 60);

      return send_(event, [
        { type: 'text',
          text: '✅ ยืนยันการจองเรียบร้อย\nกรุณาชำระค่าจอง 2000 บาท และส่งสลิปกลับมาที่แชทนี้\nทีมงานจะตรวจสอบและยืนยันให้ภายใน 24 ชม.' },
        { type: 'image', originalContentUrl: QR_IMAGE_URL, previewImageUrl: QR_IMAGE_URL }
      ], 5);

    } catch (e) {
      console.error('CONFIRM_ERROR ' + e);
      return send_(event, [{ type: 'text', text: 'บันทึกไม่สำเร็จ โปรดลองอีกครั้งค่ะ' }], 0);
    }
  }

  // === SLIP CONFIRM YES/NO ===
  if (data.act === 'slip_yes' || data.act === 'slip_no') {
    const userCache = CacheService.getUserCache();
    const cached = userCache.get(userId);
    if (!cached) {
      return send_(event, [{ type: 'text', text: 'หมดเวลายืนยันสลิป กรุณาส่งภาพสลิปใหม่อีกครั้งค่ะ' }], 0);
    }

    const info = JSON.parse(cached); // { fileId, code, rowIndex, kind }
    const fileId   = info.fileId;
    const rowIndex = info.rowIndex;

    if (data.act === 'slip_no') {
      try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
      userCache.remove(userId);
      return send_(event, [{ type: 'text', text: 'ลบรูปแล้วค่ะ โปรดส่งภาพสลิปใหม่อีกครั้ง' }], 0);
    }

    safeStartLoading(userId, 5);
    try {
      moveFileToFolder_(fileId, TEMP_SLIP_FOLDER_ID, SLIP_FOLDER_ID);
      const fileUrl = `https://drive.google.com/uc?export=view&id=${fileId}`;
      updateSheetOnSlipReceived_(rowIndex, fileUrl);

      // keep booking info and mark awaiting ID
      const idInfo = { fileId, code: info.code, rowIndex, kind: 'id' };
      userCache.put(userId, JSON.stringify(idInfo), 2 * 60 * 60);
      userCache.put(userId + ':awaiting', 'id', 2 * 60 * 60);

      return send_(event, [
        { type: 'text', text: 'ได้รับสลิปแล้วค่ะ ขอบคุณค่ะ 🙏' },
        { type: 'text', text: '📸 ขั้นตอนถัดไป: โปรดส่ง “ภาพบัตรประชาชนของผู้ที่จะลงนามในสัญญาเช่า” มาในแชทนี้นะคะ' }
      ], 3);
    } catch (e) {
      console.error('SLIP_CONFIRM_ERROR ' + e);
      return send_(event, [{ type: 'text', text: 'มีข้อผิดพลาด โปรดลองใหม่อีกครั้งค่ะ' }], 0);
    }
  }

  // === ID CONFIRM YES/NO ===
  if (data.act === 'id_yes' || data.act === 'id_no') {
    const userCache = CacheService.getUserCache();
    const cached = userCache.get(userId);
    if (!cached) {
      return send_(event, [{ type: 'text', text: 'หมดเวลายืนยันรูป โปรดส่งภาพบัตรประชาชนใหม่อีกครั้งค่ะ' }], 0);
    }

    const info = JSON.parse(cached); // { fileId, code, rowIndex, kind:'id' }
    const fileId   = info.fileId;
    const rowIndex = info.rowIndex;

    if (data.act === 'id_no') {
      try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
      userCache.remove(userId);
      return send_(event, [{ type: 'text', text: 'ลบรูปแล้วค่ะ โปรดส่งภาพบัตรประชาชนใหม่อีกครั้ง' }], 0);
    }

    safeStartLoading(userId, 5);
    try {
      moveFileToFolder_(fileId, TEMP_ID_FOLDER_ID, ID_FOLDER_ID);
      const fileUrl = `https://drive.google.com/uc?export=view&id=${fileId}`;
      updateSheetOnIdReceived_(rowIndex, fileUrl);

      userCache.remove(userId);
      userCache.remove(userId + ':awaiting');

      return send_(event, [
        { type: 'text', text: 'ได้รับภาพบัตรประชาชนเรียบร้อยค่ะ ✅ เจ้าหน้าที่จะตรวจสอบและยืนยันการจองโดยเร็ว' }
      ], 3);
    } catch (e) {
      console.error('ID_CONFIRM_ERROR ' + e);
      return send_(event, [{ type: 'text', text: 'มีข้อผิดพลาด โปรดลองใหม่อีกครั้งค่ะ' }], 0);
    }
  }
}

function handleCheckinPickerPostback_(event) {
  if (!event || String(event.type || '').toLowerCase() !== 'postback') return false;
  const payload = event.postback || {};
  const data = _parsePostbackData_(payload.data || '');
  if (String(data.act || '').trim().toLowerCase() !== 'checkin_pick') return false;

  const params = payload.params || {};
  const datetimeRaw = _lineDatetimeFromParams_(params);
  const source = event.source || {};
  const userId = String(source.userId || '').trim();
  const roomId = String(data.room || '').trim() || (userId ? _findRoomByUserId_(userId) : '');
  const pushUserText = (txt) => {
    if (userId && txt) {
      pushMessage(userId, [{ type: 'text', text: txt }]);
    }
  };

  if (!datetimeRaw) {
    pushUserText('ระบบไม่พบวัน–เวลาเช็คอินที่เลือก กรุณากดเลือกใหม่อีกครั้งค่ะ 🙏');
    if (userId && roomId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  const clockMinutes = _clockMinutesFromLineDatetime_(datetimeRaw);
  const chosenTimeText = (datetimeRaw.split('T')[1] || '').slice(0, 5);
  if (!Number.isFinite(clockMinutes)) {
    pushUserText('รูปแบบเวลาไม่ถูกต้อง กรุณาเลือกใหม่อีกครั้งค่ะ 🙏');
    if (userId && roomId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  if (clockMinutes < CHECKIN_PICKER_EARLIEST_MINUTES) {
    pushUserText(
      `เวลาที่เลือก (${chosenTimeText || 'ไม่ระบุ'}) ก่อน ${CHECKIN_PICKER_EARLIEST_TIME_LABEL} น.\n` +
      `กรุณาเลือกช่วง ${CHECKIN_PICKER_EARLIEST_TIME_LABEL}-${CHECKIN_PICKER_LATEST_TIME_LABEL} น. เท่านั้นค่ะ 🙏`
    );
    if (userId && roomId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  if (clockMinutes > CHECKIN_PICKER_LATEST_MINUTES) {
    pushUserText(
      `เวลาที่เลือก (${chosenTimeText || 'ไม่ระบุ'}) หลัง ${CHECKIN_PICKER_LATEST_TIME_LABEL} น.\n` +
      `กรุณาเลือกช่วง ${CHECKIN_PICKER_EARLIEST_TIME_LABEL}-${CHECKIN_PICKER_LATEST_TIME_LABEL} น. เท่านั้นค่ะ 🙏`
    );
    if (userId && roomId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  const selected = _parseLineDatetimeValue_(datetimeRaw);
  if (!selected) {
    pushUserText('ไม่สามารถอ่านค่าวันที่/เวลาได้ กรุณาเลือกใหม่ค่ะ 🙏');
    if (userId && roomId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  if (!roomId) {
    pushUserText('ระบบไม่พบห้องที่เชื่อมกับบัญชี LINE นี้ กรุณาติดต่อแอดมินเพื่อให้ช่วยบันทึกวันเช็คอินค่ะ 🙏');
    return true;
  }

  // วันหยุดเจ้าหน้าที่ดูแลตึก (A=อาทิตย์ B=เสาร์) ไม่รับนัด — เจ้าของสั่ง 3 ธ.ค. 2026 (กฎเดียวกับนัดย้ายออก/เซ็นต่อสัญญา)
  const offDay = _checkinOffDay_(roomId, selected);
  if (offDay) {
    pushUserText(
      `ขออภัยค่ะ ตึก ${offDay.building} ไม่รับเช็คอินวัน${offDay.dayName} (วันหยุดเจ้าหน้าที่ดูแลตึก)\n` +
      `วันที่เลือก: ${_thaiDate_(selected)} ${chosenTimeText} น.\n` +
      'รบกวนเลือกวันอื่นค่ะ 🙏'
    );
    if (userId) sendCheckinPickerToUser(userId, roomId);
    return true;
  }

  const dateOnly = new Date(selected.getFullYear(), selected.getMonth(), selected.getDate());
  const dateText = Utilities.formatDate(selected, CHECKIN_PICKER_TIMEZONE, 'yyyy-MM-dd');
  const timeText = Utilities.formatDate(selected, CHECKIN_PICKER_TIMEZONE, 'HH:mm');
  const reservationId = String(
    data.reservationId || data.reservation_id || data.resId || data.res_id || data.reservation || data.res || ''
  ).trim();

  // กันกดซ้ำพร้อมกันจนนับสิทธิ์เปลี่ยนวันพลาด
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (_errLock) {
    pushUserText('ระบบกำลังบันทึกรายการก่อนหน้า กรุณากดเลือกใหม่อีกครั้งในอีกสักครู่ค่ะ 🙏');
    return true;
  }
  try {
    return _applyCheckinPick_({ roomId, userId, reservationId, dateOnly, dateText, timeText, pushUserText });
  } finally {
    lock.releaseLock();
  }
}

function _applyCheckinPick_(ctx) {
  const { roomId, userId, reservationId, dateOnly, dateText, timeText, pushUserText } = ctx;

  const state = _readV2ReservationCheckinState_({ roomId, userId, reservationId });
  const gate = _checkinChangeGate_(state, dateText, timeText);
  if (!gate.allowed) {
    pushUserText(gate.tenantText);
    _logCheckinChange_(state, { roomId, userId, reservationId, toDate: dateText, toTime: timeText, result: gate.result, note: gate.note || '' });
    // วันใหม่ใกล้เกินไป = ลูกค้ากดเลือกใหม่เองได้ ไม่ต้องรบกวนเจ้าหน้าที่
    if (gate.result !== 'REJECTED_NEWDATE') _notifyStaffCheckinChange_([
      `⛔ ห้อง ${roomId} ขอเปลี่ยนวันเช็คอิน แต่ผิดกติกา ระบบไม่ได้เปลี่ยนให้`,
      `ขอ: ${_isoToThai_(state.currentDate)} ${state.currentTime || ''} → ${_isoToThai_(dateText)} ${timeText}`.trim(),
      `เหตุผล: ${gate.note}`,
      'ถ้าจะยอมให้เปลี่ยน ให้แก้ Reservations.ConfirmedMoveIn/Time ใน MM_V2 และย้าย event ในปฏิทินเอง'
    ].join('\n'));
    return true;
  }

  const updateResult = _updateRoomCheckinSelection_(roomId, { dateOnly, timeText });

  if (!updateResult.ok) {
    pushUserText('ระบบบันทึกวันเช็คอินไม่สำเร็จ กรุณาติดต่อแอดมินเพื่อให้ช่วยตรวจสอบค่ะ 🙏');
    console.log('Check-in picker: failed to write to sheet for room ' + roomId);
    return true;
  }

  // Best-effort: also update MM_V2 Reservations sheet (if configured)
  const resUpdate = _updateV2ReservationCheckin_({
    roomId,
    userId,
    reservationId,
    dateOnly,
    dateText,
    timeText
  });
  if (!resUpdate.ok) {
    console.warn('MM_V2 reservation update skipped', resUpdate);
  }

  const thaiDate = _thaiDate_(dateOnly);
  if (gate.kind === 'first') {
    pushUserText([
      `บันทึกวันเช็คอินของห้อง ${roomId} แล้วค่ะ 🙏`,
      `🗓️ ${thaiDate} เวลา ${timeText} น.`,
      '',
      _checkinChangeRulesText_(dateText)
    ].join('\n'));
  } else if (gate.kind === 'time_only') {
    pushUserText([
      `เปลี่ยนเวลาเช็คอินของห้อง ${roomId} แล้วค่ะ 🙏`,
      `🗓️ ${thaiDate} เวลา ${timeText} น. (วันเดิม ไม่นับเป็นการเปลี่ยนวัน)`
    ].join('\n'));
  } else {
    const later = gate.rentStart !== dateText;
    pushUserText([
      `เปลี่ยนวันเช็คอินของห้อง ${roomId} แล้วค่ะ 🙏`,
      `🗓️ เดิม ${_isoToThai_(state.currentDate)} → ใหม่ ${thaiDate} เวลา ${timeText} น.`,
      '',
      later
        ? `💰 ค่าเช่ายังคิดตั้งแต่ ${_isoToThai_(gate.rentStart)} ตามวันที่ลงไว้ครั้งแรกค่ะ เนื่องจากทางหอได้จัดคิวและเร่งงานแม่บ้านทำความสะอาดเตรียมห้องให้พร้อมแล้ว คุณสามารถเข้าอยู่ช้ากว่านั้นได้ตามวันใหม่ค่ะ`
        : `💰 ค่าเช่าเริ่มคิดตั้งแต่วันใหม่ ${thaiDate} ค่ะ`,
      '',
      '⚠️ ใช้สิทธิ์เปลี่ยนวันเช็คอินครบ 1 ครั้งแล้ว หากจำเป็นต้องเปลี่ยนอีก กรุณาพิมพ์แจ้งเจ้าหน้าที่ในแชทนี้ค่ะ'
    ].join('\n'));
    _logCheckinChange_(state, { roomId, userId, reservationId, toDate: dateText, toTime: timeText, rentStart: gate.rentStart, result: 'CHANGED' });
    _notifyStaffCheckinChange_([
      `🔁 ห้อง ${roomId} เปลี่ยนวันเช็คอิน (ใช้สิทธิ์ 1/1)`,
      `${_isoToThai_(state.currentDate)} ${state.currentTime || ''} → ${thaiDate} ${timeText}`,
      `💰 คิดค่าเช่าตั้งแต่ ${_isoToThai_(gate.rentStart)}${later ? ' (วันเดิม เพราะเลื่อนช้าลง)' : ''}`
    ].join('\n'));
  }
  const caretaker = CHECKIN_CARETAKER_[String(roomId || '').trim().charAt(0).toUpperCase()];
  pushUserText([
    ...(caretaker ? [`📞 วันเช็คอิน เมื่อมาถึงหอแล้ว กรุณาโทรหาเจ้าหน้าที่ดูแลตึก ${caretaker.building} ${caretaker.name} ${caretaker.phone} ค่ะ`, ''] : []),
    'หมายเหตุ: หากมาถึงหลังเวลา 18:00 น. ทางหอขออนุญาตเก็บค่าบริการนอกเวลาทำการของเจ้าหน้าที่ 100 บาทค่ะ',
    '',
    'เราเข้าใจว่าบางครั้งอาจมีเหตุสุดวิสัยจริงๆ แต่เนื่องจากเป็นช่วงนอกเวลาทำการของเจ้าหน้าที่ จึงจำเป็นต้องมีค่าบริการส่วนนี้ค่ะ 🙏'
  ].join('\n'));
  console.log(`Check-in picker saved for ${roomId}: ${thaiDate} ${timeText}`);

  // 🔸 NEW: Create Google Calendar event for this check-in
  const calendarCreated = _createCheckinCalendarEvent_(
    roomId,
    dateOnly,
    timeText,
    updateResult.prevEventId,
    { reservationId, userId }
  );
  if (!calendarCreated.ok) {
    console.warn(`Check-in calendar event creation failed for room ${roomId}`);
    pushUserText('⚠️ หมายเหตุ: บันทึกปฏิทินไม่สำเร็จ แต่ได้บันทึกวันเช็คอินแล้ว');
  } else if (calendarCreated.eventId) {
    _saveRoomCheckinEventId_(updateResult.row, calendarCreated.eventId);
  }

  return true;
}

/*************** เจ้าของเปลี่ยนวันเช็คอินผ่าน Mama Jarvis ***************/
// เจ้าของข้ามกติกาลูกค้า (1 ครั้ง / ล็อก 7 วัน) ได้ บันทึก Result=OWNER_CHANGE จึงไม่กินสิทธิ์ของลูกค้า
// ไม่ส่งข้อความหาผู้เช่า แจ้งเฉพาะกลุ่มเจ้าหน้าที่
const JARVIS_KEY_SHA256 = 'cfdcb5175d25dbf4d1dc641fed743b5a1c031ba7ebcea57f5882dec972bf135e';

function _jarvisKeyOk_(body) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(body.jarvisKey || ''), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
  return digest === JARVIS_KEY_SHA256;
}

// Owner-only read gateway for Mama Jarvis.  This action never calls setValue,
// appendRow, or other write APIs; each result is deliberately small enough for
// a spoken answer and carries its source and Bangkok check time.
function _jarvisRead_(body) {
  if (!_jarvisKeyOk_(body)) return { ok: false, error: 'forbidden' };
  const tool = String(body.tool || '');
  const args = body.args && typeof body.args === 'object' ? body.args : {};
  const checkedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ssXXX");
  const cap = (rows, warning) => ({ ok: true, tool, source: _jarvisReadSource_(tool), checkedAt,
    totalCount: rows.length, data: rows.slice(0, 50), ...(rows.length > 50 ? {truncated: true} : {}), ...(warning ? {warning} : {}) });
  const norm = v => String(v || '').trim().toUpperCase();
  const room = norm(args.room);
  const table = (id, name) => { const sh = SpreadsheetApp.openById(id).getSheetByName(name); if (!sh) throw new Error('ไม่พบแท็บ ' + name); const v = sh.getDataRange().getValues(); return {h:v[0], r:v.slice(1)}; };
  const objects = t => t.r.map(r => t.h.reduce((o, h, i) => { if (h) o[h] = r[i]; return o; }, {}));
  const pick = (o, names) => names.reduce((v, n) => v === undefined ? o[n] : v, undefined);
  try {
    if (tool === 'room.lookup') {
      if (!/^[AB]\d{3}$/.test(room)) return {ok:false, tool, error:'ต้องระบุเลขห้อง'};
      const rooms = objects(table(MM_V2_SPREADSHEET_ID, 'Rooms')).filter(x => norm(x.RoomID) === room)
        .map(x => ({room:x.RoomID, status:x.Status || '', statusNote:x.StatusNote || '', baseRentTHB:x.BaseRentTHB || '', availableFrom:x.AvailableFrom || ''}));
      const bookings = objects(table(MM_V2_SPREADSHEET_ID, MM_V2_RESERVATIONS_SHEET)).filter(x => norm(x.RoomID) === room && ['CONFIRMED','HOLD'].includes(norm(x.Status)))
        .map(x => ({reservationId:x.ReservationID || '', status:x.Status || '', moveIn:x.ConfirmedMoveIn || x.DesiredMoveInDate || '', name:x.CustomerName || ''}));
      return cap(rooms.concat(bookings.map(x => ({booking:x}))));
    }
    if (tool === 'tenant.current') {
      if (!/^[AB]\d{3}$/.test(room)) return {ok:false, tool, error:'ต้องระบุเลขห้อง'};
      const people = objects(table(MM_V2_SPREADSHEET_ID, 'People'));
      const rows = objects(table(MM_V2_SPREADSHEET_ID, 'Leases')).filter(x => norm(x.RoomID) === room && norm(x.Status) === 'ACTIVE').map(x => {
        const p = people.find(y => String(y.PersonID || '') === String(x.PersonID || '')) || {};
        return {room:x.RoomID, leaseId:x.LeaseID || '', name:p.FullName || '', phone:p.Phone || '', startDate:x.StartDate || '', endDate:x.EndDate || ''};
      });
      return cap(rows, rows.length > 1 ? 'พบสัญญา ACTIVE มากกว่า 1 แถว' : '');
    }
    if (tool === 'bill.current') {
      const bills = objects(table(REVENUE_SHEET_ID, 'Horga_Bills'));
      const filtered = room ? bills.filter(x => norm(x.Room) === room) : bills.filter(x => norm(x.Status) === 'UNPAID');
      const latest = room ? filtered.sort((a,b) => String(b.Month || '').localeCompare(String(a.Month || ''))).slice(0,1) : filtered;
      const rows = latest.map(x => ({room:x.Room || '', month:x.Month || '', amountDue:x.AmountDue || 0, status:x.Status || '', lateFee:x.LateFee || 0, dueDate:x.DueDate || ''}));
      const total = rows.reduce((n, x) => n + Number(x.amountDue || 0), 0);
      return {...cap(rows), totalUnpaid: room ? undefined : total};
    }
    if (tool === 'booking.lookup') {
      const date = String(args.date || '').trim();
      const bookings = objects(table(MM_V2_SPREADSHEET_ID, MM_V2_RESERVATIONS_SHEET)).filter(x => {
        if (room && norm(x.RoomID) !== room) return false;
        if (date && String(x.ConfirmedMoveIn || x.DesiredMoveInDate || '').slice(0,10) !== date) return false;
        return ['CONFIRMED','HOLD'].includes(norm(x.Status));
      }).map(x => ({room:x.RoomID || '', status:x.Status || '', moveIn:x.ConfirmedMoveIn || x.DesiredMoveInDate || '', name:x.CustomerName || ''}));
      const notices = objects(table('1n1fh3v5rDSIFWwjuXOHZ5fmE5TIaaWQmiSWF-UGekfA', 'MoveOut_Notices')).filter(x => (!room || norm(x.RoomId) === room) && (!date || String(x.MoveOutDate || '').slice(0,10) === date))
        .map(x => ({moveOutRoom:x.RoomId || '', moveOutDate:x.MoveOutDate || '', status:x.Status || '', reason:x.Reason || ''}));
      return cap(bookings.concat(notices));
    }
    if (tool === 'finance.month') {
      const ym = String(args.ym || '').trim(); if (!/^\d{4}-\d{2}$/.test(ym)) return {ok:false, tool, error:'ต้องระบุเดือน YYYY-MM'};
      const revenue = objects(table(REVENUE_SHEET_ID, 'Revenue_Normalized')).filter(x => String(x.YM || '') === ym && String(x.ImpactType || '').toUpperCase() === 'REVENUE' && String(x.IncludeInDashboard || '').toUpperCase() !== 'FALSE');
      const expense = objects(table(REVENUE_SHEET_ID, 'Expense_Ledger')).filter(x => String(x.YM || '') === ym && !['TRANSFER','INVESTMENT'].includes(norm(x.Category)));
      const sum = rows => rows.reduce((n,x) => n + Number(String(x.Amount || 0).replace(/[^0-9.-]/g,'' ) || 0), 0);
      const by = (rows, key) => rows.reduce((o,x) => { const k=String(x[key] || 'อื่น ๆ'); o[k]=(o[k]||0)+Number(String(x.Amount || 0).replace(/[^0-9.-]/g,'')||0); return o; }, {});
      return {ok:true, tool, source:_jarvisReadSource_(tool), checkedAt, data:{ym, revenueTotal:sum(revenue), expenseTotal:sum(expense), revenueByCategory:by(revenue,'RevenueGroup'), expenseByCategory:by(expense,'Category')}};
    }
    if (tool === 'maintenance.open') {
      const open = s => !['DONE','MERGED','CLOSED','CANCELLED'].includes(norm(s));
      const tasks = objects(table('1OFRzgqulnc2SgqyN83jqEEa_6XHNursoCRUy2_mHjE0', 'Staff_Tasks')).filter(x => open(x.Status) && (!room || String(x.Room || '').toUpperCase().includes(room))).map(x => ({type:'staff', no:x.No || '', room:x.Room || '', detail:x.Detail || '', status:x.Status || ''}));
      const repairs = objects(table('1OFRzgqulnc2SgqyN83jqEEa_6XHNursoCRUy2_mHjE0', 'Repairs')).filter(x => open(x.Status) && (!room || norm(x.RoomID) === room)).map(x => ({type:'repair', id:x.TicketID || '', room:x.RoomID || '', detail:x.Description || '', status:x.Status || ''}));
      return cap(tasks.concat(repairs));
    }
    if (tool === 'policy.lookup') {
      const q = String(args.topic || '').trim().toLowerCase();
      const terms = [q, q.replace(/^ค่า/, '')].filter(Boolean);
      const rows = objects(table('1Jns8JUsnU8M1hpTo2IxbWwg4hcIGoLXO86z_60Ocj08', 'AI_Config')).filter(x => !terms.length || terms.some(term => (String(x.Topic || x[''] || '') + ' ' + Object.values(x).join(' ')).toLowerCase().includes(term))).map(x => ({topic:pick(x,['Topic','หัวข้อ','A']) || Object.values(x)[0] || '', policy:pick(x,['Policy','คำตอบ','B']) || Object.values(x)[1] || ''}));
      return cap(rows);
    }
    return {ok:false, tool, error:'ไม่รู้จักเครื่องมือ'};
  } catch (err) { return {ok:false, tool, error:String(err && err.message || err)}; }
}

function _jarvisReadSource_(tool) {
  return ({'room.lookup':'MM_V2!Rooms, Reservations','tenant.current':'MM_V2!Leases, People','bill.current':'Revenue Master!Horga_Bills','booking.lookup':'MM_V2!Reservations, CheckOut!MoveOut_Notices','finance.month':'Revenue Master!Revenue_Normalized, Expense_Ledger','maintenance.open':'Management!Staff_Tasks, Repairs','policy.lookup':'LINE_CHAT_LOGS!AI_Config'})[tool] || '';
}

// เปิดห้องบนเว็บจอง: เว็บ (website-backend computeRoomStatus_) ซ่อนห้องเมื่อ Rooms.Status = OWNER_LOCK/RESERVED/NOTIFY
// และโชว์ "ใกล้ว่าง" จาก Leases.AvailableFrom ของสัญญาล่าสุดที่จบแล้วเมื่อวันนั้นยังไม่ถึง
function _jarvisRoomOpen_(body) {
  if (!_jarvisKeyOk_(body)) return { ok: false, error: 'forbidden' };
  const roomId = String(body.roomId || '').trim().toUpperCase();
  const dateText = String(body.date || '').trim();
  if (!/^[AB]\d{3}$/.test(roomId)) return { ok: false, error: 'ไม่รู้จักห้อง ' + (body.roomId || '') };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateText) || _isoAddDays_(dateText, 0) !== dateText) return { ok: false, error: 'วันที่ไม่ถูกต้อง' };
  const today = _todayIsoBangkok_();
  const future = dateText > today;

  const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const table = name => { const sh = ss.getSheetByName(name); return { sh, v: sh.getDataRange().getValues() }; };
  const norm = x => String(x || '').trim().toUpperCase();

  const rooms = table('Rooms');
  const rc = n => colEq_(rooms.v[0], n);
  const rRow = rooms.v.findIndex((r, i) => i > 0 && norm(r[rc('RoomID')]) === roomId);
  if (rRow < 0) return { ok: false, error: 'ไม่พบห้อง ' + roomId + ' ในแท็บ Rooms' };
  const oldStatus = norm(rooms.v[rRow][rc('Status')]);
  const oldNote = String(rooms.v[rRow][rc('StatusNote')] || '');
  const price = rooms.v[rRow][rc('BaseRentTHB')];
  if (oldStatus === 'RESERVED') return { ok: false, error: `ห้อง ${roomId} ถูกกันไว้ให้ใบจอง (${oldNote}) ต้องแก้ในชีทเอง` };

  const resv = table(MM_V2_RESERVATIONS_SHEET);
  const vc = n => colEq_(resv.v[0], n);
  const booked = resv.v.slice(1).filter(r => norm(r[vc('RoomID')]) === roomId && ['CONFIRMED', 'HOLD'].includes(norm(r[vc('Status')])));
  if (booked.length) return { ok: false, error: `ห้อง ${roomId} มีใบจองอยู่ ${booked.map(r => r[vc('ReservationID')]).join(', ')}` };

  const leases = table('Leases');
  const lc = n => colEq_(leases.v[0], n);
  const active = ['ACTIVE', 'NOTICE_GIVEN', 'CHECKOUT_IN_PROGRESS', 'NOTIFY', 'RESERVED', 'OWNER_LOCK', 'OWNER_LOCKED'];
  let lastRow = -1;
  for (let i = 1; i < leases.v.length; i++) {
    const r = leases.v[i];
    if (norm(r[lc('RoomID')]) !== roomId) continue;
    if (active.includes(norm(r[lc('Status')])) && !r[lc('ActualMoveOutDate')]) {
      return { ok: false, error: `ห้อง ${roomId} ยังมีผู้เช่า (${r[lc('LeaseID')]} ${r[lc('Status')]})` };
    }
    lastRow = i;
  }
  const leaseId = lastRow > 0 ? String(leases.v[lastRow][lc('LeaseID')]) : '';
  const oldAvailableFrom = lastRow > 0 ? _sheetDateToIso_(leases.v[lastRow][lc('AvailableFrom')], tz) : '';
  if (future && lastRow < 0) return { ok: false, error: `ห้อง ${roomId} ไม่มีสัญญาเก่าให้ตั้งวันว่างล่วงหน้า สั่งเปิดตั้งแต่วันนี้ได้` };

  const plan = { ok: true, roomId, price, oldStatus, oldNote, leaseId, oldAvailableFrom, date: dateText, future };
  if (body.dryRun) return plan;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (lastRow > 0) {
      const cell = leases.sh.getRange(lastRow + 1, lc('AvailableFrom') + 1);
      cell.setValue(dateText);
      cell.setNumberFormat('yyyy-mm-dd');
    }
    rooms.sh.getRange(rRow + 1, rc('Status') + 1).setValue('');
    rooms.sh.getRange(rRow + 1, rc('StatusNote') + 1).setValue(
      `เปิดโดยคุณมา (Jarvis) ${today} ว่าง ${dateText}` + (oldStatus ? ` · เดิม ${oldStatus} ${oldNote}` : ''));
    SpreadsheetApp.flush();
    return plan;
  } finally {
    lock.releaseLock();
  }
}

function _jarvisCheckin_(body) {
  if (!_jarvisKeyOk_(body)) return { ok: false, error: 'forbidden' };

  const roomId = String(body.roomId || '').trim().toUpperCase();
  const dateText = String(body.date || '').trim();
  if (!/^[AB]\d{3}$/.test(roomId)) return { ok: false, error: 'ไม่รู้จักห้อง ' + (body.roomId || '') };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateText) || _isoAddDays_(dateText, 0) !== dateText) return { ok: false, error: 'วันที่ไม่ถูกต้อง' };

  const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const range = ss.getSheetByName(MM_V2_RESERVATIONS_SHEET).getDataRange();
  const values = range.getValues();
  const display = range.getDisplayValues();
  const H = values[0];
  const col = name => colEq_(H, name);
  const [cRoom, cStatus, cId, cUser, cDate, cTime, cName] =
    ['RoomID', 'Status', 'ReservationID', 'LineUserId', 'ConfirmedMoveIn', 'ConfirmedMoveInTime', 'CustomerName'].map(col);
  if ([cRoom, cStatus, cId, cDate].includes(-1)) return { ok: false, error: 'หาคอลัมน์ใน Reservations ไม่ครบ' };
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][cRoom] || '').trim().toUpperCase() === roomId &&
        String(values[i][cStatus] || '').trim().toUpperCase() === 'CONFIRMED') rows.push(i);
  }
  if (!rows.length) return { ok: false, error: `ห้อง ${roomId} ไม่มีการจองที่ยืนยันแล้ว` };
  if (rows.length > 1) return { ok: false, error: `ห้อง ${roomId} มีการจองยืนยันอยู่ ${rows.length} ใบ ต้องแก้ในชีทเอง` };
  const r = rows[0];
  const reservationId = String(values[r][cId] || '').trim();
  const userId = cUser >= 0 ? String(values[r][cUser] || '').trim() : '';
  const fromDate = _sheetDateToIso_(values[r][cDate], tz);
  const fromTime = cTime >= 0 ? _sheetTimeToText_(values[r][cTime], display[r][cTime]) : '';
  const name = cName >= 0 ? String(values[r][cName] || '').trim() : '';
  let timeText = String(body.time || '').trim() || fromTime || '14:00';
  const tm = timeText.match(/^(\d{1,2}):(\d{2})$/);
  if (!tm || Number(tm[1]) > 23 || Number(tm[2]) > 59) return { ok: false, error: 'เวลาไม่ถูกต้อง' };
  timeText = ('0' + tm[1]).slice(-2) + ':' + tm[2];
  const rentStart = fromDate && dateText > fromDate ? fromDate : dateText;
  const plan = { ok: true, roomId, reservationId, name, fromDate, fromTime, toDate: dateText, toTime: timeText, rentStart };
  if (body.dryRun) return plan;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const [y, m, d] = dateText.split('-').map(Number);
    const dateOnly = new Date(y, m - 1, d);
    const v2 = _updateV2ReservationCheckin_({ roomId, userId, reservationId, dateOnly, dateText, timeText });
    if (!v2.ok) return { ok: false, error: 'บันทึก Reservations ไม่สำเร็จ (' + v2.reason + ')' };
    const rooms = _updateRoomCheckinSelection_(roomId, { dateOnly, timeText });
    const cal = _createCheckinCalendarEvent_(roomId, dateOnly, timeText, rooms.ok ? rooms.prevEventId : '', { reservationId, userId });
    if (cal && cal.ok && cal.eventId && rooms.ok) _saveRoomCheckinEventId_(rooms.row, cal.eventId);
    _logCheckinChange_({ reservationId, currentDate: fromDate, currentTime: fromTime },
      { roomId, userId, reservationId, toDate: dateText, toTime: timeText, rentStart, result: 'OWNER_CHANGE', note: 'สั่งผ่าน Mama Jarvis' });
    _notifyStaffCheckinChange_([
      `🔁 ห้อง ${roomId} เปลี่ยนวันเช็คอิน (คุณมาสั่ง)`,
      `${fromDate ? _isoToThai_(fromDate) + ' ' + fromTime : '(ยังไม่มีวัน)'} → ${_isoToThai_(dateText)} ${timeText}`.trim(),
      `💰 คิดค่าเช่าตั้งแต่ ${_isoToThai_(rentStart)}`
    ].join('\n'));
    plan.calendar = !!(cal && cal.ok);
    return plan;
  } finally {
    lock.releaseLock();
  }
}

/*************** กติกาเปลี่ยนวันเช็คอิน ***************/
function _isoDayNumber_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return NaN;
  return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000;
}

function _isoAddDays_(iso, days) {
  const n = _isoDayNumber_(iso);
  if (!Number.isFinite(n)) return '';
  return new Date((n + days) * 86400000).toISOString().slice(0, 10);
}

function _todayIsoBangkok_() {
  return Utilities.formatDate(new Date(), CHECKIN_PICKER_TIMEZONE, 'yyyy-MM-dd');
}

function _isoToThai_(iso) {
  const n = _isoDayNumber_(iso);
  if (!Number.isFinite(n)) return String(iso || '-');
  return _thaiDate_(new Date(String(iso).slice(0, 10) + 'T12:00:00+07:00'));
}

// ค่าในชีทเป็น Date (ตาม timezone ของสเปรดชีต) หรือข้อความ ISO / M/d/yyyy
function _sheetDateToIso_(value, ssTimeZone) {
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, ssTimeZone || CHECKIN_PICKER_TIMEZONE, 'yyyy-MM-dd');
  }
  const s = String(value || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${('0' + m[2]).slice(-2)}-${('0' + m[3]).slice(-2)}`;
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${('0' + m[1]).slice(-2)}-${('0' + m[2]).slice(-2)}`;
  return '';
}

function _sheetTimeToText_(value, displayValue) {
  const d = String(displayValue || '').trim();
  const m = d.match(/^(\d{1,2}):(\d{2})/);
  if (m) return `${('0' + m[1]).slice(-2)}:${m[2]}`;
  return String(value || '').trim();
}

// วันคิดค่าเช่าบนการ์ดเริ่มเช็คอิน ต้องตรงกับการจองที่ยังยืนยันอยู่
function _checkinRentNotice_(roomId, lineUserId) {
  try {
    const norm = value => String(value || '').trim().toUpperCase();
    const room = norm(roomId);
    const user = String(lineUserId || '').trim();
    if (!room) return { ok: false };
    const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
    const tz = ss.getSpreadsheetTimeZone();
    const isoDate = value => {
      const iso = _sheetDateToIso_(value, tz);
      return iso && _isoAddDays_(iso, 0) === iso ? iso : '';
    };
    const bookingKey = value => norm(value).replace(/^#/, '');
    const bookings = ss.getSheetByName(MM_V2_RESERVATIONS_SHEET).getDataRange().getValues();
    const [roomCol, statusCol, userCol, idCol, moveInCol] =
      ['RoomID', 'Status', 'LineUserId', 'ReservationID', 'ConfirmedMoveIn'].map(name => colEq_(bookings[0], name));
    if ([roomCol, statusCol, userCol, idCol, moveInCol].includes(-1)) return { ok: false };
    const confirmed = bookings.slice(1).filter(row => norm(row[roomCol]) === room && norm(row[statusCol]) === 'CONFIRMED');
    const own = user ? confirmed.filter(row => String(row[userCol] || '').trim() === user) : [];
    const candidates = own.length ? own : confirmed;
    if (candidates.length !== 1) return { ok: false };
    const reservationId = bookingKey(candidates[0][idCol]);
    const moveIn = isoDate(candidates[0][moveInCol]);
    if (!reservationId || !moveIn) return { ok: false };

    const changes = ss.getSheetByName(CHECKIN_CHANGE_LOG_SHEET).getDataRange().getValues();
    const [changeRoom, changeId, result, from, to, start] =
      ['RoomID', 'ReservationID', 'Result', 'FromDate', 'ToDate', 'RentStartDate'].map(name => colEq_(changes[0], name));
    if ([changeRoom, changeId, result, from, to, start].includes(-1)) return { ok: false };
    const accepted = changes.slice(1).filter(row => norm(row[changeRoom]) === room &&
      bookingKey(row[changeId]) === reservationId && ['CHANGED', 'OWNER_CHANGE'].includes(norm(row[result])));
    const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
    if (!accepted.length) return { ok: true, change: null, lines: _checkinAmountLines_(ss, room, moveIn, today) };
    if (accepted.length !== 1) return { ok: false };
    const row = accepted[0];
    const fromDate = isoDate(row[from]);
    const toDate = isoDate(row[to]);
    const rentStart = isoDate(row[start]);
    if (!fromDate || toDate !== moveIn || fromDate === toDate ||
        rentStart !== (fromDate < toDate ? fromDate : toDate)) return { ok: false };
    return { ok: true, change: { moveIn, rentStart }, lines: _checkinAmountLines_(ss, room, rentStart, today) };
  } catch (err) {
    console.warn('_checkinRentNotice_: lookup failed');
    return { ok: false };
  }
}

// ยอดที่ควรเก็บตอนเช็คอิน (เจ้าของสั่ง 16 ธ.ค. 69): ประกัน + ค่าเช่ารายวันถึงสิ้นเดือน
// เข้าตั้งแต่วันที่ 20 เก็บค่าเช่าเดือนหน้าด้วย แล้วบิลเดือนหน้าคิดแค่ค่าน้ำค่าไฟ
// ค่าเช่าต่อเดือน = Rooms.BaseRentTHB + ค่าส่วนกลาง 200 · ไม่รวมค่าจอดรถ/เช่ากุญแจ
const CHECKIN_DEPOSIT_ = 4000;
const CHECKIN_COMMON_FEE_ = 200;
const CHECKIN_NEXT_MONTH_FROM_DAY_ = 20;
function _checkinAmountLines_(ss, room, rentStart, today) {
  try {
    const values = ss.getSheetByName('Rooms').getDataRange().getValues();
    const roomCol = colEq_(values[0], 'RoomID');
    const rentCol = colEq_(values[0], 'BaseRentTHB');
    if (roomCol < 0 || rentCol < 0) return [];
    const found = values.slice(1).find(r => String(r[roomCol] || '').trim().toUpperCase() === room);
    const base = Number(String(found ? found[rentCol] : '').replace(/,/g, ''));
    if (!(base > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(rentStart)) return [];
    const monthly = base + CHECKIN_COMMON_FEE_;
    const [y, m, d] = rentStart.split('-').map(Number);
    const dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const days = dim - d + 1;
    const prorate = Math.round(monthly * days / dim);
    // วันเข้าจริงคือวันที่เริ่มเช็คอิน ถ้าอยู่เดือนเดียวกับวันเริ่มค่าเช่า
    const arrival = today.slice(0, 7) === rentStart.slice(0, 7) ? Number(today.slice(8)) : d;
    const next = arrival >= CHECKIN_NEXT_MONTH_FROM_DAY_;
    const th = (n) => Number(n).toLocaleString('en-US');
    const monthTh = (mm) => ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'][(mm + 11) % 12];
    const nextMonth = monthTh(m + 1);
    const total = CHECKIN_DEPOSIT_ + prorate + (next ? monthly : 0);
    return [
      '🧮 ยอดที่ควรเก็บ (ค่าห้อง ' + th(base) + ' + ส่วนกลาง ' + CHECKIN_COMMON_FEE_ + ')',
      '• ประกัน ' + th(CHECKIN_DEPOSIT_),
      '• ค่าเช่า ' + d + '–' + dim + ' ' + monthTh(m) + ' ' + days + ' วัน ' + th(prorate),
      next ? '• ค่าเช่า ' + nextMonth + ' ' + th(monthly) + ' (เข้าตั้งแต่วันที่ ' + CHECKIN_NEXT_MONTH_FROM_DAY_ + ' เก็บล่วงหน้า บิล ' + nextMonth + ' เหลือแค่ค่าน้ำค่าไฟ)'
        : '• บิล ' + nextMonth + ' คิดค่าเช่าเต็มเดือนตามปกติ',
      'รวม ' + th(total) + ' บาท (ยังไม่รวมค่าจอดรถ/เช่ากุญแจ)'
    ];
  } catch (err) {
    console.warn('_checkinAmountLines_: failed');
    return [];
  }
}

function _readV2ReservationCheckinState_(opts) {
  const state = { found: false, reservationId: String(opts.reservationId || '').trim(), currentDate: '', currentTime: '', changesUsed: 0 };
  try {
    if (!MM_V2_SPREADSHEET_ID) return state;
    const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
    const sh = ss.getSheetByName(MM_V2_RESERVATIONS_SHEET);
    if (!sh) return state;
    const range = sh.getDataRange();
    const values = range.getValues();
    const display = range.getDisplayValues();
    if (values.length < 2) return state;
    const headers = values[0].map(h => String(h || '').trim());
    const rowIndex = _findV2ReservationRowIndex_(values, headers, opts);
    if (rowIndex < 0) return state;

    const colResId = hdrIdx(headers, ['reservationid', 'reservation id', 'res id', 'resid', 'booking id', 'booking', 'code', 'รหัสการจอง', 'รหัสจอง']);
    const colConf = hdrIdx(headers, ['confirmedmovein', 'confirmed movein', 'confirmed move in', 'confirmed move-in']);
    const colConfTime = hdrIdx(headers, ['confirmedmoveintime', 'confirmed movein time', 'confirmed move in time', 'confirmed time']);
    const row = values[rowIndex - 1];
    const rowDisplay = display[rowIndex - 1];

    state.found = true;
    if (colResId >= 0 && String(row[colResId] || '').trim()) state.reservationId = String(row[colResId]).trim();
    if (colConf >= 0) state.currentDate = _sheetDateToIso_(row[colConf], ss.getSpreadsheetTimeZone());
    if (colConfTime >= 0) state.currentTime = _sheetTimeToText_(row[colConfTime], rowDisplay[colConfTime]);
    state.changesUsed = _countCheckinChanges_(ss, state.reservationId, opts.roomId, opts.userId);
  } catch (err) {
    console.warn('_readV2ReservationCheckinState_ error: ' + err);
  }
  return state;
}

function _countCheckinChanges_(ss, reservationId, roomId, userId) {
  const sh = ss.getSheetByName(CHECKIN_CHANGE_LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return 0;
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, CHECKIN_CHANGE_LOG_HEADERS.length).getValues();
  const norm = v => String(v || '').trim().toUpperCase().replace(/^#/, '');
  const wantRes = norm(reservationId);
  const wantRoom = norm(roomId);
  const wantUser = String(userId || '').trim();
  let count = 0;
  values.forEach(r => {
    if (String(r[9] || '').trim().toUpperCase() !== 'CHANGED') return;
    const match = wantRes
      ? norm(r[1]) === wantRes
      : (norm(r[2]) === wantRoom && String(r[3] || '').trim() === wantUser);
    if (match) count += 1;
  });
  return count;
}

// คืน { allowed, kind: first|time_only|change, rentStart } หรือ { allowed:false, result, note, tenantText }
function _checkinChangeGate_(state, newDate, newTime, todayOpt) {
  if (!state || !state.found || !state.currentDate) return { allowed: true, kind: 'first', rentStart: newDate };
  if (newDate === state.currentDate) return { allowed: true, kind: 'time_only', rentStart: newDate };

  const today = todayOpt || _todayIsoBangkok_();
  const curThai = _isoToThai_(state.currentDate);
  const curTime = state.currentTime ? ` เวลา ${state.currentTime} น.` : '';
  const contact = 'หากจำเป็นต้องเปลี่ยนจริง ๆ กรุณาพิมพ์แจ้งเจ้าหน้าที่ในแชทนี้ค่ะ 🙏';

  if (state.changesUsed >= CHECKIN_CHANGE_MAX) {
    return {
      allowed: false, result: 'REJECTED_LIMIT', note: `ใช้สิทธิ์เปลี่ยนวันครบ ${CHECKIN_CHANGE_MAX} ครั้งแล้ว`,
      tenantText: [
        `ห้องนี้ใช้สิทธิ์เปลี่ยนวันเช็คอินไปแล้ว (เปลี่ยนได้ ${CHECKIN_CHANGE_MAX} ครั้ง) ระบบจึงยังไม่เปลี่ยนให้ค่ะ`,
        `🗓️ วันเช็คอินยังเป็น ${curThai}${curTime} เหมือนเดิม`,
        contact
      ].join('\n')
    };
  }

  const daysToCurrent = _isoDayNumber_(state.currentDate) - _isoDayNumber_(today);
  if (daysToCurrent < CHECKIN_CHANGE_MIN_DAYS) {
    return {
      allowed: false, result: 'REJECTED_7D', note: `เหลือ ${daysToCurrent} วันก่อนวันเช็คอินเดิม (ต้องอย่างน้อย ${CHECKIN_CHANGE_MIN_DAYS})`,
      tenantText: [
        `ตอนนี้เหลือไม่ถึง ${CHECKIN_CHANGE_MIN_DAYS} วันก่อนวันเช็คอิน (${curThai}) ทางหอได้จัดคิวแม่บ้านเตรียมห้องให้แล้ว จึงเปลี่ยนวันผ่านระบบไม่ได้ค่ะ`,
        `🗓️ วันเช็คอินยังเป็น ${curThai}${curTime} และค่าเช่าเริ่มคิดตั้งแต่วันนั้นตามที่ลงไว้`,
        '(ถ้าต้องการเปลี่ยนแค่เวลา ให้กดเลือกวันเดิมแล้วเปลี่ยนเวลาได้)',
        contact
      ].join('\n')
    };
  }

  const daysToNew = _isoDayNumber_(newDate) - _isoDayNumber_(today);
  if (daysToNew < CHECKIN_CHANGE_MIN_DAYS) {
    const earliest = _isoAddDays_(today, CHECKIN_CHANGE_MIN_DAYS);
    return {
      allowed: false, result: 'REJECTED_NEWDATE', note: `วันใหม่ห่างจากวันนี้ ${daysToNew} วัน (ต้องอย่างน้อย ${CHECKIN_CHANGE_MIN_DAYS})`,
      tenantText: [
        `วันใหม่ต้องห่างจากวันนี้อย่างน้อย ${CHECKIN_CHANGE_MIN_DAYS} วัน เพื่อให้แม่บ้านเตรียมห้องได้ทันค่ะ`,
        `เลือกได้ตั้งแต่ ${_isoToThai_(earliest)} เป็นต้นไป กดเลือกใหม่จากปุ่มเดิมได้เลย (ครั้งนี้ยังไม่นับสิทธิ์)`,
        `🗓️ ตอนนี้วันเช็คอินยังเป็น ${curThai}${curTime}`
      ].join('\n')
    };
  }

  const rentStart = newDate > state.currentDate ? state.currentDate : newDate;
  return { allowed: true, kind: 'change', rentStart };
}

function _checkinChangeRulesText_(pickedIso, todayOpt) {
  const today = todayOpt || _todayIsoBangkok_();
  const deadline = _isoAddDays_(pickedIso, -CHECKIN_CHANGE_MIN_DAYS);
  const lines = [
    '📌 เงื่อนไขการเปลี่ยนวันเช็คอิน',
    `• เปลี่ยนวันได้ ${CHECKIN_CHANGE_MAX} ครั้ง โดยกดเลือกใหม่จากปุ่มเดิม`,
    `• ต้องเปลี่ยนก่อนวันเช็คอินอย่างน้อย ${CHECKIN_CHANGE_MIN_DAYS} วัน และวันใหม่ต้องห่างจากวันที่เปลี่ยนอย่างน้อย ${CHECKIN_CHANGE_MIN_DAYS} วัน`,
    `• หากเลื่อนให้ช้าลง ค่าเช่ายังคิดตั้งแต่ ${_isoToThai_(pickedIso)} ตามที่เลือกไว้ เพราะทางหอจัดคิวแม่บ้านเตรียมห้องให้ตามวันนี้`,
    `• ภายใน ${CHECKIN_CHANGE_MIN_DAYS} วันก่อนเข้าอยู่ เปลี่ยนวันผ่านระบบไม่ได้ (เปลี่ยนเฉพาะเวลาในวันเดิมได้)`
  ];
  if (deadline && deadline < today) {
    lines.push(`⚠️ วันที่เลือกเหลือไม่ถึง ${CHECKIN_CHANGE_MIN_DAYS} วัน จึงเปลี่ยนวันผ่านระบบไม่ได้แล้ว`);
  } else if (deadline) {
    lines.push(`⏰ เปลี่ยนวันได้ถึง ${_isoToThai_(deadline)}`);
  }
  return lines.join('\n');
}

function _logCheckinChange_(state, entry) {
  try {
    if (!MM_V2_SPREADSHEET_ID) return;
    const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
    let sh = ss.getSheetByName(CHECKIN_CHANGE_LOG_SHEET);
    if (!sh) {
      sh = ss.insertSheet(CHECKIN_CHANGE_LOG_SHEET);
      sh.getRange(1, 1, 1, CHECKIN_CHANGE_LOG_HEADERS.length).setValues([CHECKIN_CHANGE_LOG_HEADERS]);
    }
    sh.appendRow([
      Utilities.formatDate(new Date(), CHECKIN_PICKER_TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      (state && state.reservationId) || entry.reservationId || '',
      entry.roomId || '',
      entry.userId || '',
      (state && state.currentDate) || '',
      (state && state.currentTime) || '',
      entry.toDate || '',
      entry.toTime || '',
      entry.rentStart || '',
      entry.result || '',
      entry.note || ''
    ]);
  } catch (err) {
    console.warn('_logCheckinChange_ error: ' + err);
  }
}

function _notifyStaffCheckinChange_(text) {
  try {
    pushMessage(CHECKIN_CHANGE_STAFF_GROUP_ID, [{ type: 'text', text }]);
  } catch (err) {
    console.warn('_notifyStaffCheckinChange_ error: ' + err);
  }
}

function _findV2ReservationRowIndex_(values, headers, opts) {
  const roomId = String(opts.roomId || '').trim().toUpperCase();
  const userId = String(opts.userId || '').trim();
  const colResId = hdrIdx(headers, ['reservationid', 'reservation id', 'res id', 'resid', 'booking id', 'booking', 'code', 'รหัสการจอง', 'รหัสจอง']);
  const colRoom = hdrIdx(headers, ['roomid', 'room id', 'room', 'ห้อง']);
  const colLine = hdrIdx(headers, ['lineuserid', 'line user id', 'line user', 'lineid', 'line id', 'ผู้ใช้ไลน์']);
  const wantRes = String(opts.reservationId || '').trim().toUpperCase().replace(/^#/, '');

  if (wantRes && colResId >= 0) {
    const idx = _findReservationRowById_(values, colResId, wantRes);
    if (idx >= 0) return idx;
  }
  const scan = (pred) => {
    for (let i = values.length - 1; i >= 1; i--) {
      const rowRoom = colRoom >= 0 ? String(values[i][colRoom] || '').trim().toUpperCase() : '';
      const rowUser = colLine >= 0 ? String(values[i][colLine] || '').trim() : '';
      if (pred(rowRoom, rowUser)) return i + 1;
    }
    return -1;
  };
  let idx = -1;
  if (roomId && userId) idx = scan((r, u) => r === roomId && u === userId);
  if (idx < 0 && roomId) idx = scan((r) => r === roomId);
  if (idx < 0 && userId) idx = scan((_r, u) => u === userId);
  return idx;
}

function _updateRoomCheckinSelection_(roomId, selection) {
  if (!roomId || !selection) return { ok: false };
  const { sh, H, Hl } = _roomsHeaders_();
  const cRoom = Hl.findIndex(h => h.includes('room')) + 1;
  if (!cRoom) return { ok: false };
  const cDate = H.indexOf('CheckinDate') + 1;
  const cTime = H.indexOf('CheckinTime') + 1;
  const cConf = H.indexOf('CheckinConfirmed') + 1;
  const cAt   = H.indexOf('ConfirmedAt') + 1;
  const cEvent = H.indexOf('CheckinEventId') + 1;
  if (!cDate && !cTime && !cConf && !cAt && !cEvent) return { ok: false };

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { ok: false };

  const rooms = sh.getRange(2, cRoom, lastRow - 1, 1).getValues();
  const target = String(roomId).trim().toUpperCase();
  for (let i = 0; i < rooms.length; i++) {
    const id = String(rooms[i][0] || '').trim().toUpperCase();
    if (!id || id !== target) continue;
    const row = i + 2;
    const prevEventId = cEvent ? String(sh.getRange(row, cEvent).getValue() || '').trim() : '';
    if (cDate) sh.getRange(row, cDate).setValue(selection.dateOnly);
    if (cTime) sh.getRange(row, cTime).setValue(selection.timeText);
    if (cConf) sh.getRange(row, cConf).setValue(true);
    if (cAt) sh.getRange(row, cAt).setValue(new Date());
    if (cEvent && selection.hasOwnProperty('eventId')) {
      sh.getRange(row, cEvent).setValue(selection.eventId || '');
    }
    return { ok: true, row, prevEventId };
  }
  return { ok: false };
}

function _saveRoomCheckinEventId_(row, eventId) {
  if (!row) return false;
  const { sh, H } = _roomsHeaders_();
  const cEvent = H.indexOf('CheckinEventId') + 1;
  if (!cEvent) return false;
  sh.getRange(row, cEvent).setValue(eventId || '');
  return true;
}

function _updateV2ReservationCheckin_(opts) {
  const payload = opts || {};
  const roomId = String(payload.roomId || '').trim().toUpperCase();
  const userId = String(payload.userId || '').trim();
  const reservationId = String(payload.reservationId || '').trim();
  const dateOnly = payload.dateOnly instanceof Date ? payload.dateOnly : null;
  const dateText = String(payload.dateText || '').trim();
  const timeText = String(payload.timeText || '').trim();

  if (!MM_V2_SPREADSHEET_ID) {
    return { ok: false, reason: 'missing_MM_V2_SPREADSHEET_ID' };
  }
  const ss = SpreadsheetApp.openById(MM_V2_SPREADSHEET_ID);
  const sh = ss.getSheetByName(MM_V2_RESERVATIONS_SHEET);
  if (!sh) return { ok: false, reason: 'missing_Reservations_sheet' };

  const values = sh.getDataRange().getValues();
  if (values.length < 2) return { ok: false, reason: 'no_rows' };

  const headers = values[0].map(h => String(h || '').trim());
  const colConf = hdrIdx(headers, [
    'confirmedmovein',
    'confirmed movein',
    'confirmed move in',
    'confirmed move-in',
    'confirmedmoveindate',
    'confirmed movein date',
    'confirmed move-in date',
    'confirmed date',
    'วันเข้าอยู่จริง',
    'วันเข้าอยู่ยืนยัน'
  ]);
  const colConfTime = hdrIdx(headers, [
    'confirmedmoveintime',
    'confirmed movein time',
    'confirmed time',
    'movein time',
    'checkin time',
    'เวลาเข้าอยู่'
  ]);

  if (colConf < 0 && colConfTime < 0) {
    return { ok: false, reason: 'missing_confirmed_columns' };
  }

  const rowIndex = _findV2ReservationRowIndex_(values, headers, { roomId, userId, reservationId });

  if (rowIndex < 0) {
    return { ok: false, reason: 'no_matching_row', roomId, userId, reservationId };
  }

  if (colConf >= 0) {
    if (dateText) {
      const cell = sh.getRange(rowIndex, colConf + 1);
      cell.setValue(dateText);
      cell.setNumberFormat('yyyy-mm-dd');
    } else if (dateOnly) {
      sh.getRange(rowIndex, colConf + 1).setValue(dateOnly);
    }
  }
  if (colConfTime >= 0 && timeText) {
    const cell = sh.getRange(rowIndex, colConfTime + 1);
    cell.setValue(timeText);
    cell.setNumberFormat('hh:mm');
  }
  return { ok: true, rowIndex };
}

function _findReservationRowById_(values, colResId, wantRes) {
  if (!Array.isArray(values) || colResId < 0 || !wantRes) return -1;
  for (let i = values.length - 1; i >= 1; i--) {
    const cell = String(values[i][colResId] || '').trim().toUpperCase().replace(/^#/, '');
    if (cell === wantRes) return i + 1;
  }
  return -1;
}

function _timeToSheetValue_(timeText) {
  const raw = String(timeText || '').trim();
  const match = raw.match(/^(\d{1,2}):(\d{2})$/);
  if (!match) return null;
  const hours = Number(match[1]);
  const minutes = Number(match[2]);
  if (!Number.isFinite(hours) || !Number.isFinite(minutes)) return null;
  if (hours < 0 || hours > 23 || minutes < 0 || minutes > 59) return null;
  // Use Sheets' time-only convention (base date 1899-12-30)
  return new Date(1899, 11, 30, hours, minutes, 0, 0);
}

function _thaiDate_(date) {
  if (!(date instanceof Date)) return '';
  return Utilities.formatDate(date, CHECKIN_PICKER_TIMEZONE, 'dd MMM yyyy');
}

// ผู้ดูแลตึกที่ผู้เช่าโทรหาเมื่อมาถึงหอ (เจ้าของสั่ง 10 ธ.ค. 69) — เบอร์เดียวกับ _Config_Renewal
const CHECKIN_CARETAKER_ = {
  A: { building: 'A', name: 'พี่ก้อย', phone: '080-649-0441 หรือ 092-284-4122' },
  B: { building: 'B', name: 'พี่ยุ', phone: '083-742-0760' }
};

// วันหยุดผู้ดูแลตึก: A=อาทิตย์ (พี่ก้อย) B=เสาร์ (พี่ยุ) — คืน null ถ้าไม่ใช่วันหยุด
const CHECKIN_OFF_DAY_ = { A: 7, B: 6 }; // ISO day: 6=เสาร์ 7=อาทิตย์
function _checkinOffDay_(roomId, date) {
  const b = String(roomId || '').trim().charAt(0).toUpperCase();
  const off = CHECKIN_OFF_DAY_[b];
  if (!off || !(date instanceof Date)) return null;
  const dow = Number(Utilities.formatDate(date, CHECKIN_PICKER_TIMEZONE, 'u'));
  return dow === off ? { building: b, dayName: off === 7 ? 'อาทิตย์' : 'เสาร์' } : null;
}

function handleCheckinPickerTextCommand_(event) {
  if (!event || String(event.type || '').toLowerCase() !== 'message') return false;
  const message = event.message || {};
  if (String(message.type || '').toLowerCase() !== 'text') return false;

  const rawText = String(message.text || '').trim();
  if (!rawText) return false;

  const collapsed = rawText.toLowerCase().replace(/\s+/g, '');
  const matched = CHECKIN_PICKER_COMMAND_KEYWORDS.some(keyword => collapsed.includes(keyword));
  if (!matched) return false;

  const source = event.source || {};
  const userId = String(source.userId || '').trim();
  const replyTargetId = String(source.userId || source.groupId || source.roomId || '').trim();
  if (!replyTargetId) return false;

  if (!userId) {
    pushMessage(replyTargetId, [{
      type: 'text',
      text: 'ระบบต้องการข้อมูลบัญชี LINE เพื่อส่งปุ่มเลือกวันเช็คอิน กรุณาเริ่มแชตกับบอทในห้องส่วนตัวก่อนนะคะ 🙏'
    }]);
    return true;
  }

  const roomId = _findRoomByUserId_(userId);
  if (!roomId) {
    pushMessage(replyTargetId, [{
      type: 'text',
      text: 'ระบบไม่พบห้องที่เชื่อมกับบัญชี LINE นี้ กรุณาติดต่อแอดมินเพื่อให้ช่วยตรวจสอบนะคะ 🙏'
    }]);
    return true;
  }

  pushMessage(replyTargetId, [{
    type: 'text',
    text: `ส่งปุ่มเลือกวัน–เวลาเช็คอินของห้อง ${roomId} ให้แล้วค่ะ 🙏\nกดเลือกจากปุ่มล่าสุดได้เลย`
  }]);
  sendCheckinPickerToUser(userId, roomId);
  return true;
}

/**
 * Create a Google Calendar event for check-in
 * @param {string} roomId - Room identifier
 * @param {Date} dateOnly - Check-in date
 * @param {string} timeText - Check-in time (HH:mm format)
 * @param {string=} oldEventId - Previous event ID to delete
 * @param {{reservationId?:string,userId?:string}=} meta - Parsed postback metadata
 * @returns {{ok:boolean, eventId?:string}} - Success status and eventId
 */
function _createCheckinCalendarEvent_(roomId, dateOnly, timeText, oldEventId, meta) {
  try {
    if (!CHECKIN_CALENDAR_ID || !roomId || !dateOnly || !timeText) {
      console.warn('_createCheckinCalendarEvent_: missing required params', {
        hasCalendarId: !!CHECKIN_CALENDAR_ID,
        roomId,
        hasDate: !!dateOnly,
        timeText
      });
      return false;
    }

    // Parse time (HH:mm) into hours and minutes
    const timeParts = String(timeText).split(':');
    const hours = parseInt(timeParts[0] || '0', 10);
    const minutes = parseInt(timeParts[1] || '0', 10);

    // Create start datetime (date + time)
    const startDateTime = new Date(dateOnly);
    startDateTime.setHours(hours, minutes, 0, 0);

    // Create end datetime (1 hour after start)
    const endDateTime = new Date(startDateTime);
    endDateTime.setHours(endDateTime.getHours() + 1);

    const reservationId = String(meta?.reservationId || '').trim();
    const dateText = Utilities.formatDate(startDateTime, CHECKIN_PICKER_TIMEZONE, 'yyyy-MM-dd');
    const eventTitle = _renderCheckinCalendarSubject_({
      roomId,
      reservationId,
      date: dateText,
      time: timeText,
      lineUserId: String(meta?.userId || '').trim()
    });
    const descriptionLines = [`Tenant check-in for room ${roomId}`];
    if (reservationId) descriptionLines.push(`Reservation ID: ${reservationId}`);
    descriptionLines.push(`Check-in time: ${timeText} น.`);

    const event = {
      title: eventTitle,
      description: descriptionLines.join('\n'),
      location: `Room ${roomId}`,
      start: { dateTime: startDateTime.toISOString(), timeZone: CHECKIN_PICKER_TIMEZONE },
      end: { dateTime: endDateTime.toISOString(), timeZone: CHECKIN_PICKER_TIMEZONE }
    };

    // Create event in calendar
    const calendar = CalendarApp.getCalendarById(CHECKIN_CALENDAR_ID);
    if (!calendar) {
      console.error('_createCheckinCalendarEvent_: Calendar not found with ID ' + CHECKIN_CALENDAR_ID);
      return { ok: false };
    }

    const createdEvent = calendar.createEvent(
      event.title,
      startDateTime,
      endDateTime,
      { description: event.description, location: event.location }
    );

    try {
      if (createdEvent.setColor) createdEvent.setColor(CalendarApp.EventColor.GREEN);
    } catch (colorErr) {
      console.warn('Could not set event color', String(colorErr));
    }

    const eventId = createdEvent.getId();
    if (oldEventId) {
      try {
        const oldEvent = calendar.getEventById(oldEventId);
        if (oldEvent) {
          oldEvent.deleteEvent();
          console.log('Deleted previous check-in calendar event', { roomId, oldEventId });
        }
      } catch (delErr) {
        console.warn('Could not delete previous check-in event', { roomId, oldEventId, err: String(delErr) });
      }
    }
    console.log('Check-in calendar event created:', {
      eventId,
      roomId,
      date: dateOnly.toISOString().split('T')[0],
      time: timeText,
      subject: eventTitle,
      reservationId
    });

    return { ok: true, eventId };
  } catch (err) {
    console.error('_createCheckinCalendarEvent_ error:', String(err));
    return { ok: false };
  }
}

function _renderCheckinCalendarSubject_(context) {
  const values = {
    roomId: String(context?.roomId || '').trim(),
    reservationId: String(context?.reservationId || '').trim(),
    date: String(context?.date || '').trim(),
    time: String(context?.time || '').trim(),
    lineUserId: String(context?.lineUserId || '').trim()
  };
  const fallback = values.roomId ? `\u2705${values.roomId} CheckIn` : '\u2705 CheckIn';
  const template = String(CHECKIN_CALENDAR_SUBJECT_TEMPLATE || '').trim() || '\u2705{{roomId}} CheckIn';
  const rendered = template.replace(/\{\{\s*(roomId|reservationId|date|time|lineUserId)\s*\}\}/g, function (_, key) {
    return values[key] || '-';
  }).trim();
  return rendered || fallback;
}

// Manual runner to force Calendar OAuth consent and verify access
function grantCalendarPermissionTest_() {
  const calendarId = CHECKIN_CALENDAR_ID;
  if (!calendarId) throw new Error('Missing CHECKIN_CALENDAR_ID script property');
  const cal = CalendarApp.getCalendarById(calendarId);
  if (!cal) throw new Error('Calendar not found for ID: ' + calendarId);

  const today = new Date();
  const title = 'MM Test - Calendar access check';
  cal.createAllDayEvent(title, today);

  Logger.log('Created test event "%s" on %s in calendar %s', title, today.toDateString(), calendarId);
  return true;
}

/*************** 5) SHEET HELPERS (booking, rooms, hdr) **************/
function openSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Sheet not found: ' + SHEET_NAME);
  return sh;
}

// Rooms helpers
function _normStatus_(s) {
  s = String(s || '').toLowerCase().trim();
  if (['reserved','จองแล้ว'].includes(s)) return 'reserved';
  if (['hold','ถือห้อง','ถือจอง'].includes(s)) return 'hold';
  return 'avail';
}

function getRoomStatus_(roomId) {
  if (!roomId) return '';
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Rooms');
  if (!sh) return '';
  const values = sh.getDataRange().getValues();
  const header = values.shift().map(h => String(h||'').trim());
  const iId  = header.findIndex(h => h.toLowerCase().includes('room'));
  const iSt  = header.findIndex(h => h.toLowerCase().includes('status') || h.includes('สถานะ'));
  for (let r = 0; r < values.length; r++) {
    const id = String(values[r][iId] || '').trim();
    if (id === roomId) {
      return _normStatus_(values[r][iSt] || '');
    }
  }
  return '';
}

function setRoomStatus_(roomId, newStatus) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Rooms');
  if (!sh) throw new Error('Rooms sheet not found');
  const values = sh.getDataRange().getValues();
  const header = values.shift().map(String);
  const iId  = header.findIndex(h => h.toLowerCase().includes('room'));
  const iSt  = header.findIndex(h => h.toLowerCase().includes('status') || h.includes('สถานะ'));
  if (iId < 0 || iSt < 0) throw new Error('Rooms columns not found');
  for (let r = 0; r < values.length; r++) {
    const id = String(values[r][iId] || '').trim();
    if (id === roomId) {
      sh.getRange(r + 2, iSt + 1).setValue(newStatus);
      return true;
    }
  }
  return false;
}

// Booking helpers
function getBookingByCode_(codeKey) {
  const sh = openSheet_();
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2) return null;

  const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => (h || '').toString().trim());
  const idx = {
    code:        hdrIdx(headers, ['รหัสการจอง','code','booking']),
    name:        hdrIdx(headers, ['ชื่อ-นามสกุล','ชื่อ','name']),
    room:        hdrIdx(headers, ['room','room id','ห้อง']),
    status:      hdrIdx(headers, ['status','สถานะ']),
    confirmedAt: hdrIdx(headers, ['confirmed at','ยืนยันเมื่อ']),
    userId:      hdrIdx(headers, ['line user id','ผู้ใช้ไลน์']),
  };
  if (idx.code < 0) idx.code = 0;

  const values = sh.getRange(2,1,lastRow-1,lastCol).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rowCode = (row[idx.code] || '').toString().trim().toUpperCase().replace(/^#/, '');
    if (rowCode === codeKey) {
      return {
        rowIndex:    i + 2,
        code:        rowCode,
        name:        (row[idx.name] || '').toString().trim(),
        roomId:      (idx.room > -1 ? (row[idx.room] || '').toString().trim() : ''),
        status:      (idx.status > -1 ? (row[idx.status] || '').toString().trim() : ''),
        confirmedAt: (idx.confirmedAt > -1 && (row[idx.confirmedAt] instanceof Date)) ? row[idx.confirmedAt] : null,
        userId:      (idx.userId > -1 ? (row[idx.userId] || '').toString().trim() : '')
      };
    }
  }
  return null;
}

function findBookingRow(codeKey) {
  const sh = openSheet_();
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2) return null;

  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim());
  const idx = {
    code: hdrIdx(headers, ['รหัสการจอง','code','booking']),
    name: hdrIdx(headers, ['ชื่อ-นามสกุล','ชื่อ','name']),
    room: hdrIdx(headers, ['room','room id','ห้อง'])
  };
  if (idx.code < 0) idx.code = 0;

  const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rowCode = (row[idx.code] || '').toString().trim().toUpperCase().replace(/^#/, '');
    if (rowCode === codeKey) {
      return {
        rowIndex: i + 2,
        code: rowCode,
        name: (row[idx.name] || '').toString().trim(),
        roomId: (idx.room > -1 ? (row[idx.room] || '').toString().trim() : '')
      };
    }
  }
  return null;
}

function updateRowOnConfirm(codeKey, userId) {
  const sh = openSheet_();
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return false;

  const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => (h||'').toString().trim());
  const idx = {
    code:        hdrIdx(headers, ['รหัสการจอง','code','booking']),
    status:      hdrIdx(headers, ['status','สถานะ']),
    confirmedAt: hdrIdx(headers, ['confirmed at','ยืนยันเมื่อ']),
    userId:      hdrIdx(headers, ['line user id','ผู้ใช้ไลน์'])
  };
  if (idx.code < 0) idx.code = 0;

  const values = sh.getRange(2,1,lastRow-1,lastCol).getValues();
  for (let r = 0; r < values.length; r++) {
    const rowCode = (values[r][idx.code] || '').toString().trim().toUpperCase().replace(/^#/, '');
    if (rowCode === codeKey) {
      if (idx.status      > -1) sh.getRange(r+2, idx.status+1).setValue('Awaiting Payment');
      if (idx.confirmedAt > -1) sh.getRange(r+2, idx.confirmedAt+1).setValue(new Date());
      if (idx.userId      > -1) sh.getRange(r+2, idx.userId+1).setValue(userId);
      return true;
    }
  }
  return false;
}

function findAwaitingRowByUser_(userId) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return null;

  const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => String(h||'').trim());
  const colCode = Math.max(
    hdrIdx(headers, ['รหัสการจอง', 'reservation id', 'booking code', 'code', 'booking']),
    0
  ) + 1;
  const colStatus = hdrIdx(headers, ['status', 'สถานะ']) + 1;
  const colUserId = hdrIdx(headers, ['line user id', 'line userid', 'line id', 'ผู้ใช้ไลน์']) + 1;
  const colRoom   = hdrIdx(headers, ['room id', 'room', 'ห้อง']) + 1;

  if (!colStatus || !colUserId) return null;

  const values = sh.getRange(2,1,lastRow-1,lastCol).getValues();
  const targetUser = String(userId || '').trim().toLowerCase();
  for (let r = values.length - 1; r >= 0; r--) {
    const rowUserId = String(values[r][colUserId - 1] || '').trim().toLowerCase();
    const rowStatus = String(values[r][colStatus - 1] || '').trim().toLowerCase();
    const isAwaitingPayment = (
      rowStatus === 'awaiting payment' ||
      rowStatus === 'รอชำระ' ||
      rowStatus === 'รอยืนยันการชำระ'
    );
    if (rowUserId === targetUser && isAwaitingPayment) {
      const codeKey = String(values[r][colCode-1]).trim().toUpperCase().replace(/^#/, '');
      const roomId  = colRoom ? String(values[r][colRoom-1] || '').trim().toUpperCase() : '';
      return { rowIndex: r + 2, code: codeKey, roomId };
    }
  }
  return null;
}

function updateSheetOnSlipReceived_(rowNum, fileUrl) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => String(h||'').trim());
  const colStatus = headers.findIndex(h => h.toLowerCase().includes('status')) + 1;
  const colSlipAt = headers.findIndex(h => h.toLowerCase().includes('slip received at')) + 1;
  const colLink   = headers.findIndex(h => h.toLowerCase().includes('slip link')) + 1;

  if (colStatus) sh.getRange(rowNum, colStatus).setValue('Slip Received');
  if (colSlipAt) sh.getRange(rowNum, colSlipAt).setValue(new Date());
  if (colLink)   sh.getRange(rowNum, colLink).setValue(fileUrl);
}

function updateSheetOnIdReceived_(rowNum, fileUrl) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => String(h||'').trim());
  const colIdAt = headers.findIndex(h => h.toLowerCase().includes('id received at')) + 1;
  const colIdLn = headers.findIndex(h => h.toLowerCase().includes('id link')) + 1;
  const colKyc  = headers.findIndex(h => h.toLowerCase().includes('kyc status')) + 1;

  if (colIdAt) sh.getRange(rowNum, colIdAt).setValue(new Date());
  if (colIdLn) sh.getRange(rowNum, colIdLn).setValue(fileUrl);
  if (colKyc)  sh.getRange(rowNum, colKyc).setValue('id_provided'); // optional marker
}

function hdrIdx(headers, keys) {
  const lower = headers.map(h => h.toLowerCase());
  for (let i = 0; i < lower.length; i++) {
    for (const k of keys) if (lower[i].indexOf(k.toLowerCase()) !== -1) return i;
  }
  return -1;
}

function colEq_(headers, name) {
  const want = String(name).trim().toLowerCase();
  return headers.findIndex(h => String(h || '').trim().toLowerCase() === want);
}

function toIso_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  const s = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}



/*************** 6) LINE & DRIVE HELPERS ***************/
function fetchLineContentAsBlob_(messageId) {
  const url = `https://api-data.line.me/v2/bot/message/${messageId}/content`;
  const res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + CHANNEL_ACCESS_TOKEN },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) {
    throw new Error('LINE_MEDIA_FETCH ' + res.getResponseCode() + ' ' + res.getContentText());
  }
  return res.getBlob();
}

function saveSlipToSpecificFolder_(codeDisplay, blob, folderId) {
  const ts  = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH-mm-ss");
  const safe= codeDisplay.replace('#', '');
  const ext = blob.getContentType() === 'image/png' ? 'png' : 'jpg';
  blob.setName(`${safe}_SLIP_${ts}.${ext}`);
  const file = DriveApp.getFolderById(folderId).createFile(blob);
  return file.getId();
}

function saveIdToSpecificFolder_(codeDisplay, blob, folderId) {
  const ts  = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH-mm-ss");
  const safe= codeDisplay.replace('#', '');
  const ext = blob.getContentType() === 'image/png' ? 'png' : 'jpg';
  blob.setName(`${safe}_ID_${ts}.${ext}`);
  const file = DriveApp.getFolderById(folderId).createFile(blob);
  return file.getId();
}

function moveFileToFolder_(fileId, srcFolderId, destFolderId) {
  if (!fileId || !destFolderId) throw new Error('moveFileToFolder_: missing ids');
  if (srcFolderId === destFolderId) { Logger.log('move: src==dest, skip'); return; }

  try {
    // Preferred path (Shared Drives safe)
    Drive.Files.update(
      {},                              // metadata not changing
      fileId,
      null,                            // media
      {
        addParents: destFolderId,
        removeParents: srcFolderId || '',
        supportsAllDrives: true
      }
    );
    Logger.log('move: Drive.Files.update OK file=%s to=%s (from=%s)', fileId, destFolderId, srcFolderId || '(none)');
  } catch (e) {
    Logger.log('move: Drive.Files.update failed: ' + e);
    // Fallback for My Drive legacy behavior
    try {
      const file = DriveApp.getFileById(fileId);
      DriveApp.getFolderById(destFolderId).addFile(file);
      if (srcFolderId) {
        try { DriveApp.getFolderById(srcFolderId).removeFile(file); } catch (e2) { Logger.log('move: removeFile warn: ' + e2); }
      }
      Logger.log('move: fallback add/remove OK for file=%s', fileId);
    } catch (e3) {
      Logger.log('move: fallback failed: ' + e3);
      throw e3;
    }
  }
}

function parseKv(q) {
  const out = {};
  (q || '').split('&').forEach(p => {
    if (!p) return;
    const eq = p.indexOf('=');
    if (eq === -1) { out[decodeURIComponent(p)] = ''; return; }
    const k = decodeURIComponent(p.slice(0, eq));
    const v = decodeURIComponent(p.slice(eq + 1));
    out[k] = v;
  });
  return out;
}

function _parsePostbackData_(raw) {
  const input = String(raw || '').trim();
  if (!input) return {};

  if (input.startsWith('{')) {
    try {
      const parsed = JSON.parse(input);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return parsed;
      }
    } catch (err) {
      Logger.log('parsePostbackData json error: ' + err);
    }
  }

  const out = {};
  input.split('&').forEach(fragment => {
    if (!fragment) return;
    const [keyRaw, valRaw = ''] = fragment.split('=');
    const key = decodeURIComponent(String(keyRaw || '')).trim();
    const val = decodeURIComponent(String(valRaw || '')).trim();
    if (!key) return;
    if (Object.prototype.hasOwnProperty.call(out, key)) {
      const prev = out[key];
      out[key] = Array.isArray(prev) ? prev.concat(val) : [prev, val];
    } else {
      out[key] = val;
    }
  });
  return out;
}

function _buildPostbackData_(data) {
  if (!data || typeof data !== 'object') return '';
  return Object.keys(data)
    .filter(key => Object.prototype.hasOwnProperty.call(data, key))
    .map(key => {
      const val = data[key];
      if (val === undefined || val === null || val === '') return null;
      return encodeURIComponent(key) + '=' + encodeURIComponent(String(val));
    })
    .filter(Boolean)
    .join('&');
}

function _lineDatetimeFromParams_(params) {
  if (!params || typeof params !== 'object') return '';
  if (params.datetime) return String(params.datetime);
  if (params.date && params.time) return `${params.date}T${params.time}`;
  return '';
}

function _clockMinutesFromLineDatetime_(raw) {
  const str = String(raw || '').trim();
  if (!str) return NaN;
  const timePart = str.split('T')[1] || str;
  const match = timePart.match(/^(\d{2}):(\d{2})/);
  if (!match) return NaN;
  const hours = Number(match[1]);
  const minutes = Number(match[2]);
  if (!Number.isFinite(hours) || !Number.isFinite(minutes)) return NaN;
  return hours * 60 + minutes;
}

function _parseLineDatetimeValue_(raw) {
  const str = String(raw || '').trim();
  if (!str) return null;
  const hasSeconds = /:\d{2}(?:[+-]|Z)/.test(str);
  const hasOffset = /[+-]\d{2}:?\d{2}$|Z$/i.test(str);
  let iso = str;
  if (!hasSeconds) iso += ':00';
  if (!hasOffset) iso += CHECKIN_PICKER_TZ_OFFSET;
  const parsed = new Date(iso);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function _tokensSheet_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Tokens');
}

function issueToken_(lineId, roomId, minutes, purpose) {
  const sh = _tokensSheet_();
  if (!sh) throw new Error('Tokens sheet not found');
  const tok = Utilities.getUuid().replace(/-/g,'');
  const now = new Date();
  const exp = new Date(now.getTime() + (Number(minutes) || 20)*60*1000);
  sh.appendRow([tok, lineId || '', roomId || '', now, exp, '', purpose || 'moveout']);
  return tok;
}

function findRoomByLineId_(lineId) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Rooms');
  if (!sh) return '';
  const vals = sh.getDataRange().getValues();
  const head = vals.shift().map(h=>String(h||'').trim().toLowerCase());
  const cRoom = head.findIndex(h=>h.includes('room'));
  const cUser = head.findIndex(h=>h.includes('line') && h.includes('id'));
  if (cRoom<0 || cUser<0) return '';
  for (const r of vals) if (String(r[cUser]||'').trim() === lineId) return String(r[cRoom]||'').trim().toUpperCase();
  return '';
}

function _findRoomByUserId_(userId) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Rooms');
  if (!sh) return '';
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(h => String(h || '').trim());
  const lower = headers.map(h => h.toLowerCase());
  const cRoom = lower.findIndex(h => h.includes('room')) + 1;
  const cUser = lower.findIndex(h => h.includes('line id')) + 1;
  if (!cRoom || !cUser) return '';

  const rows = sh.getLastRow() - 1;
  if (rows < 1) return '';

  const values = sh.getRange(2, 1, rows, sh.getLastColumn()).getValues();
  const target = String(userId || '').trim().toLowerCase();
  for (let i = 0; i < values.length; i++) {
    const id = String(values[i][cUser - 1] || '').trim().toLowerCase();
    if (id && id === target) {
      return String(values[i][cRoom - 1] || '').trim();
    }
  }
  return '';
}

function _roomsHeaders_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Rooms');
  const H  = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
  return { sh, H, Hl: H.map(h => h.toLowerCase()) };
}


/*************** 7) OCR (Vision API) + THAI PARSERS ***************/
function ocrSlipFromFileId_(fileId) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GCV_API_KEY');
  if (!apiKey) throw new Error('Missing GCV_API_KEY');

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const b64  = Utilities.base64Encode(blob.getBytes());

  const url = 'https://vision.googleapis.com/v1/images:annotate?key=' + encodeURIComponent(apiKey);
  const payload = {
    requests: [{
      image: { content: b64 },
      features: [{ type: 'DOCUMENT_TEXT_DETECTION' }],
      imageContext: {
        // OCR ไทย + อังกฤษ
        languageHints: ['th', 'en']
      }
    }]
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code >= 300) throw new Error('Vision error ' + code + ' ' + res.getContentText());

  const data = JSON.parse(res.getContentText());
  const text = data.responses?.[0]?.fullTextAnnotation?.text || '';
  return text;
}

function thaiYearToCE_(y) {
  y = Number(y);
  if (y > 2400) return y - 543;
  return y;
}

function parseThaiSlip_(rawText) {
  const text = String(rawText || '').replace(/\u200B/g,'').replace(/\s+/g,' ').trim();

  // 1) Amount (THB)
  let amount = null;
  const amtPatterns = [
    /(?:ยอด(?:เงิน)?|จำนวนเงิน|amount)\s*[:\-]?\s*([0-9,.]+)\s*(?:บาท|thb)?/i,
    /(?:thb|บาท)\s*([0-9,.]+)/i,
    /\b([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)\s*(?:บาท|thb)\b/i
  ];
  for (const re of amtPatterns) {
    const m = text.match(re);
    if (m) { amount = Number(String(m[1]).replace(/,/g,'')); break; }
  }

  // 2) Date & Time
  let txDate = null, txTime = null;

  // dd/mm/yyyy (ไทย/สากล)
  let m = text.match(/\b([0-3]?\d)[\/\-]([01]?\d)[\/\-](\d{4})\b/);
  if (m) {
    const d = Number(m[1]), mo = Number(m[2]), y = thaiYearToCE_(m[3]);
    try { txDate = new Date(y, mo-1, d); } catch(e){}
  }

  // 1 ก.ย. 2568 / 1 กันยายน 2568
  if (!txDate) {
    const m2 = text.match(/\b([0-3]?\d)\s*(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม)\s*(\d{4})\b/);
    if (m2) {
      const d = Number(m2[1]); const monthName = m2[2]; const y = thaiYearToCE_(m2[3]);
      const mo = TH_MONTHS[monthName] || null;
      if (mo) { try { txDate = new Date(y, mo-1, d); } catch(e){} }
    }
  }

  // Time hh:mm
  const t = text.match(/\b([01]?\d|2[0-3])[:\.]([0-5]\d)\b/);
  if (t) {
    txTime = `${t[1].padStart(2,'0')}:${t[2]}`;
  }

  // 3) Reference / Txn ID
  let txId = null;
  const refPatterns = [
    /(หมายเลขอ้างอิง|เลขที่อ้างอิง|reference|ref\.?|transaction id|trace id)\s*[:\-]?\s*([A-Za-z0-9\-]{6,})/i,
    /\bFT[A-Z0-9\-]{6,}\b/i
  ];
  for (const re of refPatterns) {
    const mm = text.match(re);
    if (mm) { txId = (mm[2] || mm[0]).replace(/^(หมายเลขอ้างอิง|เลขที่อ้างอิง|reference|ref\.?|transaction id|trace id)\s*[:\-]?\s*/i,'').trim(); break; }
  }

  // 4) Bank detection (หยาบ ๆ)
  let bank = null;
  if (/ไทยพาณิชย์|SCB/i.test(text)) bank = 'SCB';
  else if (/กสิกร|KBank/i.test(text)) bank = 'KBank';
  else if (/กรุงไทย|Krungthai|KTB/i.test(text)) bank = 'KTB';
  else if (/กรุงเทพ|Bangkok Bank|BBL/i.test(text)) bank = 'BBL';
  else if (/กรุงศรี|Krungsri|BAY/i.test(text)) bank = 'BAY';
  else if (/พร้อมเพย์|PromptPay/i.test(text)) bank = 'PromptPay';

  return {
    rawText: text,
    amount: (amount != null && !isNaN(amount)) ? amount : null,
    txDate: txDate || null,
    txTime: txTime || null,
    txId: txId || null,
    bank: bank || null
  };
}


/*************** 8) RECONCILIATION (Payments/Bills/Review) ***************/
function monthKey_(dateObj) {
  const d = dateObj || new Date();
  return Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM');
}

function openSheetByName_(name) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet not found: ' + name);
  return sh;
}
function getHeaders_(sh) {
  const lastCol = sh.getLastColumn();
  if (lastCol < 1) return [];
  return sh.getRange(1,1,1,lastCol).getValues()[0].map(h => String(h||'').trim());
}
function idxOf_(headers, keyLike) {
  const lower = headers.map(h => h.toLowerCase());
  const key   = keyLike.toLowerCase();
  for (let i = 0; i < lower.length; i++) if (lower[i].indexOf(key) !== -1) return i;
  return -1;
}
function genSlipId_() {
  const ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyyMMdd-HHmmss");
  const rnd = Math.floor(Math.random()*9000)+1000;
  return `SLIP-${ts}-${rnd}`;
}

function recordSlipToInbox_({lineUserId, room, slipUrl, declaredAmount, note}) {
  const sh  = openRevenueSheetByName_('Payments_Inbox');  // << เปลี่ยนตรงนี้
  const hdr = getHeaders_(sh);

  const cSlipID   = idxOf_(hdr, 'slipid');
  const cRecvAt   = idxOf_(hdr, 'received');
  const cUser     = idxOf_(hdr, 'lineuserid');
  const cRoom     = idxOf_(hdr, 'room');
  const cAmtDecl  = idxOf_(hdr, 'amountdecl');
  const cUrl      = idxOf_(hdr, 'slipurl');
  const cMatchSt  = idxOf_(hdr, 'matchstatus');
  const cNotes    = idxOf_(hdr, 'notes');

  const slipId = genSlipId_();
  const row    = new Array(hdr.length).fill('');

  if (cSlipID  > -1) row[cSlipID]  = slipId;
  if (cRecvAt  > -1) row[cRecvAt]  = new Date();
  if (cUser    > -1) row[cUser]    = lineUserId || '';
  if (cRoom    > -1) row[cRoom]    = (room || '').toUpperCase();
  if (cAmtDecl > -1) row[cAmtDecl] = (declaredAmount != null ? Number(declaredAmount) : '');
  if (cUrl     > -1) row[cUrl]     = slipUrl || '';
  if (cMatchSt > -1) row[cMatchSt] = 'pending';
  if (cNotes   > -1) row[cNotes]   = note || '';

  const nextRow = sh.getLastRow() + 1;
  sh.getRange(nextRow, 1, 1, hdr.length).setValues([row]);
  return { slipId, rowIndex: nextRow };
}

function findCandidateBill_({ room, declaredAmount }) {
  if (!room) return null;
  const sh  = openRevenueSheetByName_('Horga_Bills');     // << เปลี่ยนตรงนี้
  const hdr = getHeaders_(sh);
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return null;

  const cBill   = idxOf_(hdr, 'billid');
  const cRoom   = idxOf_(hdr, 'room');
  const cMonth  = idxOf_(hdr, 'month');       // คาดว่าเป็น yyyy-MM
  const cAmtDue = idxOf_(hdr, 'amountdue');
  const cStatus = idxOf_(hdr, 'status');
  const cSlipID = idxOf_(hdr, 'slipid');

  const values = sh.getRange(2,1,lastRow-1,lastCol).getValues();
  const nowKey = monthKey_(new Date());
  const wantRoom = String(room||'').trim().toUpperCase();

  const candidates = [];
  for (let i=0;i<values.length;i++) {
    const row = values[i];
    const rRoom   = String(row[cRoom] || '').trim().toUpperCase();
    const rStatus = String(row[cStatus] || '').trim().toLowerCase();
    const rMonth  = String(row[cMonth] || '').trim();
    const rSlip   = String(row[cSlipID] || '').trim();
    if (rRoom !== wantRoom) continue;

    // unpaid = ไม่มี slip และ status ไม่ใช่ 'paid'
    const unpaid = !(rStatus === 'paid' || rStatus === 'จ่ายแล้ว' || rSlip);
    if (!unpaid) continue;

    const amtDue = Number(row[cAmtDue] || 0);
    let score = (rMonth === nowKey ? 2 : 1);
    if (declaredAmount != null && !isNaN(declaredAmount)) {
      if (Math.abs(amtDue - Number(declaredAmount)) < 0.5) score += 2; // bonus เมื่อยอดตรง
    }
    candidates.push({ rowIndex: i+2, billId: String(row[cBill]||'').trim(), month: rMonth, amountDue: amtDue, score });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a,b) => b.score - a.score);
  const topScore = candidates[0].score;
  const topGroup = candidates.filter(x => x.score === topScore);
  if (topGroup.length > 1) return { ambiguous: true, candidates: topGroup };
  return { candidate: candidates[0] };
}

function updateBillWithSlip_({ rowIndex, slipId, markStatus }) {
  const sh  = openRevenueSheetByName_('Horga_Bills');     // << เปลี่ยนตรงนี้
  const hdr = getHeaders_(sh);
  const cStatus = idxOf_(hdr, 'status');
  const cPaidAt = idxOf_(hdr, 'paidat');
  const cSlipID = idxOf_(hdr, 'slipid');

  if (cSlipID > -1) sh.getRange(rowIndex, cSlipID+1).setValue(slipId);
  if (cPaidAt > -1) sh.getRange(rowIndex, cPaidAt+1).setValue(new Date());
  if (cStatus > -1) sh.getRange(rowIndex, cStatus+1).setValue(markStatus || 'Slip Received');
}

function updateInboxMatchResult_({ rowIndex, status, matchedBillId, confidence, note }) {
  const sh  = openRevenueSheetByName_('Payments_Inbox');  // << เปลี่ยนตรงนี้
  const hdr = getHeaders_(sh);
  const cMatchSt = idxOf_(hdr, 'matchstatus');
  const cMatchId = idxOf_(hdr, 'matchedbillid');
  const cConf    = idxOf_(hdr, 'confidence');
  const cNotes   = idxOf_(hdr, 'notes');

  if (cMatchSt > -1) sh.getRange(rowIndex, cMatchSt+1).setValue(status || '');
  if (cMatchId > -1) sh.getRange(rowIndex, cMatchId+1).setValue(matchedBillId || '');
  if (cConf    > -1) sh.getRange(rowIndex, cConf+1).setValue(confidence != null ? Number(confidence) : '');
  if (cNotes   > -1 && note) sh.getRange(rowIndex, cNotes+1).setValue(note);
}

function enqueueReview_({ room, billId, declaredAmount, amountDue, reason, slipId, note, lineUserId }) {
  const sh  = openRevenueSheetByName_('Review_Queue');
  const hdr = getHeaders_(sh);
  const row = new Array(hdr.length).fill('');

  const cCreated = idxOf_(hdr, 'createdat');
  const cRoom    = idxOf_(hdr, 'room');
  const cBill    = idxOf_(hdr, 'billid');
  const cAmtDec  = idxOf_(hdr, 'amountdecl');
  const cAmtDue  = idxOf_(hdr, 'amountdue');
  const cReason  = idxOf_(hdr, 'reason');
  const cSlipID  = idxOf_(hdr, 'slipid');
  const cNotes   = idxOf_(hdr, 'notes');
  const cUser    = idxOf_(hdr, 'lineuserid'); // NEW

  if (cCreated > -1) row[cCreated] = new Date();
  if (cRoom    > -1) row[cRoom]    = (room || '').toUpperCase();
  if (cBill    > -1) row[cBill]    = billId || '';
  if (cAmtDec  > -1) row[cAmtDec]  = (declaredAmount != null ? Number(declaredAmount) : '');
  if (cAmtDue  > -1) row[cAmtDue]  = (amountDue != null ? Number(amountDue) : '');
  if (cReason  > -1) row[cReason]  = reason || '';
  if (cSlipID  > -1) row[cSlipID]  = slipId || '';
  if (cNotes   > -1 && note) row[cNotes] = note;
  if (cUser    > -1) row[cUser]    = lineUserId || '';

  const nextRow = sh.getLastRow() + 1;
  sh.getRange(nextRow, 1, 1, hdr.length).setValues([row]);
}

function tryMatchAndConfirm_(args) {
  const room       = (args.room || '').toUpperCase().trim();
  const slipUrl    = args.slipUrl || '';
  const lineUserId = args.lineUserId || '';
  const fileId     = args.fileId || '';   // สำคัญสำหรับ OCR

  // 1) เขียนเข้ากล่องรับเสมอ
  const inbox = recordSlipToInbox_({
    lineUserId, room, slipUrl, declaredAmount: null,
    note: 'auto-created by LINE bot'
  });

  // 2) OCR จากไฟล์ (ถ้ามี fileId)
  let ocr = null;
  let ocrOk = false;
  if (fileId) {
    try {
      const text = ocrSlipFromFileId_(fileId);
      ocr = parseThaiSlip_(text);
      ocrOk = !!(ocr && (ocr.amount != null || ocr.txDate || ocr.txId || ocr.bank));
      updateInboxMatchResult_({
        rowIndex: inbox.rowIndex,
        status: 'pending_ocr',
        matchedBillId: '',
        confidence: '',
        note: `OCR: amount=${ocr?.amount ?? ''}, date=${ocr?.txDate ? Utilities.formatDate(ocr.txDate,'Asia/Bangkok','yyyy-MM-dd') : ''}, bank=${ocr?.bank ?? ''}, ref=${ocr?.txId ?? ''}`
      });
      Logger.log('OCR_OK for inbox row %s', inbox.rowIndex);
    } catch (e) {
      Logger.log('OCR_FAIL: ' + e);
      updateInboxMatchResult_({
        rowIndex: inbox.rowIndex,
        status: 'ocr_error',
        matchedBillId: '',
        confidence: '',
        note: 'OCR_FAIL: ' + e
      });
    }
  } else {
    // ไม่มี fileId → ไม่มีทาง OCR ได้
    updateInboxMatchResult_({
      rowIndex: inbox.rowIndex,
      status: 'no_ocr_source',
      matchedBillId: '',
      confidence: '',
      note: 'No fileId → skip OCR'
    });
  }

  // 3) หา Bill ผู้ท้าชิง (ถ้า OCR ได้ amount จะช่วยเพิ่มความแม่นยำ)
  const declaredAmount = (ocr && ocr.amount != null) ? Number(ocr.amount) : null;
  const found = findCandidateBill_({ room, declaredAmount });

  if (!found) {
    updateInboxMatchResult_({
      rowIndex: inbox.rowIndex,
      status: 'no_open_bill',
      matchedBillId: '',
      confidence: 0.0,
      note: (ocrOk ? 'no_open_bill (have OCR)' : 'no_open_bill (no/failed OCR)')
    });
    enqueueReview_({ room, declaredAmount, reason: 'no_open_bill', slipId: inbox.slipId, note: 'auto-queued',
    lineUserId });
    return { ok:false, reason:'no_open_bill', slipId: inbox.slipId };
  }

  if (found.ambiguous) {
    updateInboxMatchResult_({
      rowIndex: inbox.rowIndex,
      status: 'ambiguous',
      matchedBillId: '',
      confidence: 0.3,
      note: 'multiple candidates' + (ocrOk ? ' (have OCR)' : ' (no/failed OCR)')
    });
    enqueueReview_({ room, declaredAmount, reason: 'ambiguous_candidates', slipId: inbox.slipId,
    lineUserId });
    return { ok:false, reason:'ambiguous' };
  }

  // 4) จับคู่ได้ → ตรวจ amount ก่อน จากนั้นค่อยอัปเดตบิล + ให้คะแนน
  const cand = found.candidate;

  const billAmt  = Number(cand.amountDue);
  let   conf     = 0.70;   // baseline
  let   amtDelta = null;

  if (ocrOk && ocr.amount != null) {
    amtDelta = Math.abs(Number(ocr.amount) - billAmt);

    // STRICT rule (tune the 3 THB threshold as you like)
    if (amtDelta > 3) {
      updateInboxMatchResult_({
        rowIndex: inbox.rowIndex,
        status: 'amount_mismatch',
        matchedBillId: cand.billId,
        confidence: 0.4,
        note: `OCR amount=${ocr.amount}; bill=${billAmt}; Δ=${amtDelta}`
      });

      enqueueReview_({
        room, billId: cand.billId,
        declaredAmount: ocr.amount,
        amountDue: billAmt,
        reason: 'amount_mismatch',
        slipId: inbox.slipId,
        note: 'blocked auto-match due to amount mismatch',
        lineUserId // 👈 if you want to notify tenant later
      });

      // notify tenant + admin here (optional)
      notifyTenantMismatch_(lineUserId, {
        room,
        billId: cand.billId,
        amountDue: billAmt,
        ocrAmount: ocr.amount,
        delta: amtDelta,
        slipId: inbox.slipId
      });

      // 👇 NEW: notify admin LINE group
      adminNotify_(
        '⚠️ ค่าเช่าไม่ตรงกับบิล\n' +
        `🏠 ห้อง: ${room}\n` +
        `🧾 บิล: ${cand.billId}\n` +
        `💵 ยอดบิล: ${billAmt.toLocaleString()} บาท\n` +
        `📑 จากสลิป: ${ocr.amount.toLocaleString()} บาท\n` +
        `➖ ส่วนต่าง: ${amtDelta.toLocaleString()} บาท\n` +
        `🆔 SlipID: ${inbox.slipId}`
      );


      sendLineNotify_(
        `MM: Amount mismatch\nRoom: ${room}\nBill: ${cand.billId}\nBillAmt: ${billAmt}\nOCR: ${ocr.amount}\nΔ: ${amtDelta}\nSlip: ${inbox.slipId}`
      );

      return { ok:false, reason:'amount_mismatch' };
    }

    // amounts align → high confidence
    conf = amtDelta < 0.5 ? 0.98 : 0.90;
  }

  if (ocrOk && ocr.txDate) {
    const billMonth = String(cand.month || '');
    const txMonth   = Utilities.formatDate(ocr.txDate, 'Asia/Bangkok', 'yyyy-MM');
    if (billMonth === txMonth) conf = Math.min(0.99, conf + 0.02);
  }

  // ✅ Only AFTER passing checks, update the bill:
  updateBillWithSlip_({
    rowIndex: cand.rowIndex,
    slipId: inbox.slipId,
    markStatus: 'Slip Received'
  });

  updateInboxMatchResult_({
    rowIndex: inbox.rowIndex,
    status: 'matched',
    matchedBillId: cand.billId,
    confidence: conf,
    note: (ocrOk ? `OCR OK; bank=${ocr.bank||''}; ref=${ocr.txId||''}` : 'matched (no/failed OCR)')
  });

  // 🔔 NEW: notify admin group with Approve/Reject buttons
  notifyGroupPaymentMatched_({
    room,
    amountDue: cand.amountDue,
    billId: cand.billId,
    ocrAmount: (ocr && ocr.amount != null) ? Number(ocr.amount) : null,
    slipId: inbox.slipId,
    confidence: conf
  });

  return { ok:true, slipId: inbox.slipId, matchedBillId: cand.billId, amountDue: cand.amountDue };
}

function openRevenueSheetByName_(name) {
  const ss = SpreadsheetApp.openById(REVENUE_SHEET_ID);
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet not found in Revenue file: ' + name);
  return sh;
}

function normalizeLedgerYm_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return Utilities.formatDate(value, 'Asia/Bangkok', 'yyyy-MM');
  }
  const s = String(value || '').trim();
  if (!s) return '';
  let m = s.match(/^(\d{4})[\/\-]?([01]?\d)$/);
  if (m) return `${m[1]}-${String(m[2]).padStart(2,'0')}`;
  m = s.match(/^(\d{4})[\/\-]([01]?\d)[\/\-]\d{1,2}$/);
  if (m) return `${m[1]}-${String(m[2]).padStart(2,'0')}`;
  return s;
}

function toNumberOrNull_(value) {
  if (value === '' || value === null || value === undefined) return null;
  const num = Number(value);
  return isFinite(num) ? num : null;
}

function firstNonNull_(...values) {
  for (let i = 0; i < values.length; i++) {
    if (values[i] !== null && values[i] !== undefined) return values[i];
  }
  return null;
}

function appendReceiptLedger_(entry) {
  try {
    const sh = openRevenueSheetByName_('Receipts_Ledger');
    const hdr = getHeaders_(sh);
    const writes = [];
    const setValue = (key, value) => {
      if (!key || key === 'ReceiptID' || key === 'SlipID') return;
      const idx = idxOf_(hdr, key);
      if (idx > -1) writes.push({ col: idx + 1, value: value ?? '' });
    };
    const setNumber = (key, value) => {
      if (value == null) return setValue(key, '');
      const num = Number(value);
      setValue(key, isFinite(num) ? num : '');
    };

    setValue('Date', entry.date || new Date());
    setValue('YM', normalizeLedgerYm_(entry.ym) || '');
    setValue('TxnType', entry.txnType || '');
    setValue('Category', entry.category || '');
    setNumber('Amount', entry.amount);
    setValue('BankAccountCode', entry.bankAccountCode || '');
    setValue('BillID', entry.billId || '');
    setValue('SlipLink', entry.slipLink || '');
    setValue('BankTxnID', entry.bankTxnId || '');
    setValue('LineUserId', entry.lineUserId || '');
    setValue('Source', entry.source || '');
    setValue('Note', entry.note || '');

    const startRow = 2;
    const maxRows = Math.max(sh.getMaxRows(), startRow);
    const checkCols = Math.min(Math.max(hdr.length - 1, 1), 13);
    const rowsToCheck = Math.max(maxRows - startRow + 1, 1);
    const dataCheck = sh.getRange(startRow, 2, rowsToCheck, checkCols).getValues();
    let lastDataRow = startRow - 1;
    for (let i = dataCheck.length - 1; i >= 0; i--) {
      const rowValues = dataCheck[i];
      if (rowValues.some(cell => cell !== '' && cell != null)) {
        lastDataRow = startRow + i;
        break;
      }
    }
    const targetRow = Math.max(lastDataRow + 1, startRow);
    if (targetRow > sh.getMaxRows()) {
      sh.insertRowsAfter(sh.getMaxRows(), targetRow - sh.getMaxRows());
    }

    writes.forEach(({ col, value }) => {
      sh.getRange(targetRow, col).setValue(value);
    });

    Logger.log('appendReceiptLedger_: appended row %s bill=%s amount=%s', targetRow, entry.billId, entry.amount);
    return targetRow;
  } catch (err) {
    Logger.log('appendReceiptLedger_ failed: ' + err);
    return '';
  }
}


/*************** 9) ADMIN / DIAGNOSTICS / TRIGGERS / NOTIFY ***************/
function initAuth() {
  const notes = [];

  // Sheets access
  SpreadsheetApp.openById(SHEET_ID).getSheets();
  notes.push('Sheets OK');

  // Slip folders (use the resolved IDs from your config)
  DriveApp.getFolderById(TEMP_SLIP_FOLDER_ID).getName();
  notes.push('TempSlip OK: ' + TEMP_SLIP_FOLDER_ID);

  DriveApp.getFolderById(SLIP_FOLDER_ID).getName();
  notes.push('FinalSlip OK: ' + SLIP_FOLDER_ID);

  // Optional: ID folders if configured
  if (ID_FOLDER_ID) {
    try { DriveApp.getFolderById(ID_FOLDER_ID).getName(); notes.push('ID OK'); } catch (e) { notes.push('ID ERR'); throw e; }
  }
  if (TEMP_ID_FOLDER_ID) {
    try { DriveApp.getFolderById(TEMP_ID_FOLDER_ID).getName(); notes.push('TempID OK'); } catch (e) { notes.push('TempID ERR'); throw e; }
  }

  Logger.log('initAuth success: ' + notes.join(', '));
  return 'ok: ' + notes.join(', ');
}

function driveDiagnostics() {
  Logger.log('SLIP_FOLDER_ID=' + SLIP_FOLDER_ID);
  SpreadsheetApp.openById(SHEET_ID).getSheets();
  Logger.log('Drive root OK: ' + DriveApp.getRootFolder().getName());
  Logger.log('Slip folder OK: ' + DriveApp.getFolderById(SLIP_FOLDER_ID).getName());
  // 🔸 NEW
  try { Logger.log('ID folder OK: ' + DriveApp.getFolderById(ID_FOLDER_ID).getName()); } catch(e) {}
  try { Logger.log('Temp ID folder OK: ' + DriveApp.getFolderById(TEMP_ID_FOLDER_ID).getName()); } catch(e) {}
}

function testOCRSlip() {
  const testFileId = '1M4d4AVVB4EJ8JVxhXz5QPia6XYmYN3iC';  // <— ใส่ fileId จากข้อ 1
  try {
    const text = ocrSlipFromFileId_(testFileId);
    Logger.log("=== OCR RESULT START ===");
    Logger.log(text);
    Logger.log("=== OCR RESULT END ===");
  } catch (e) {
    Logger.log("OCR ERROR: " + e);
  }
}

/** Tell tenant their slip mismatched. */
function notifyTenantMismatch_(userId, { room, billId, amountDue, ocrAmount, delta, slipId }) {
  if (!userId) return;
  const lines = [
    '⚠️ ระบบตรวจพบว่ายอดสลิปไม่ตรงกับบิล',
    room ? `ห้อง: ${room}` : '',
    billId ? `บิล: ${billId}` : '',
    amountDue != null ? `ยอดบิล: ${amountDue.toLocaleString('en-US',{minimumFractionDigits:2})} บาท` : '',
    ocrAmount != null ? `ยอดจากสลิป: ${Number(ocrAmount).toLocaleString('en-US',{minimumFractionDigits:2})} บาท` : '',
    delta != null ? `ต่างกัน: ${delta.toFixed(2)} บาท` : '',
    slipId ? `รหัสสลิป: ${slipId}` : '',
    '',
    'กรุณาตรวจสอบหรือส่งสลิปใหม่อีกครั้งค่ะ'
  ].filter(Boolean).join('\n');

  pushMessage(userId, [{ type:'text', text: lines.slice(0,1200) }]);
}

/** Find Payments_Inbox row by SlipID. */
function findInboxRowBySlipId_(slipId) {
  const sh = openRevenueSheetByName_('Payments_Inbox');
  const hdr = getHeaders_(sh);
  const cSlipID = idxOf_(hdr, 'slipid');
  if (cSlipID < 0) return null;
  const vals = sh.getRange(2,1,Math.max(0, sh.getLastRow()-1), sh.getLastColumn()).getValues();
  for (let i=0;i<vals.length;i++) {
    if (String(vals[i][cSlipID]).trim() === String(slipId).trim()) return { rowIndex: i+2, headers: hdr };
  }
  return null;
}

function normalizeBankFromCodeOrBank_(val){
  const v = String(val || '').trim().toUpperCase();
  if (!v) return '';
  if (v.indexOf('GSB') !== -1) return 'GSB';
  if (v.indexOf('KKK') !== -1 || v.indexOf('KKB') !== -1) return 'KBANK';
  if (v.indexOf('TMK') !== -1 || v.indexOf('MAK') !== -1) return 'KBANK';
  if (v.indexOf('BAY') !== -1 || v.indexOf('KGSI') !== -1) return 'BAY';
  if (v.indexOf('KBIZ') !== -1) return 'KBIZ';
  return v;
}

function deriveBankMatchStatus_(billAccountCode, ocrAccountCode, ocrBank){
  const billBank = normalizeBankFromCodeOrBank_(billAccountCode);
  const ocrNorm  = normalizeBankFromCodeOrBank_(ocrAccountCode || ocrBank);
  if (!billBank) return '';
  if (!ocrNorm || ocrNorm === 'NON_MATCH') return 'receiver_non_match';
  if (billBank === ocrNorm) return 'receiver_matched';
  return 'receiver_mismatch';
}

function getBillAccountById_(billId){
  const sh  = openRevenueSheetByName_('Horga_Bills');
  const hdr = getHeaders_(sh);
  const cBill   = idxOf_(hdr, 'billid');
  const cAcc    = idxOf_(hdr, 'account');
  const cAmt    = idxOf_(hdr, 'amountdue');
  const cMonth  = idxOf_(hdr, 'month');
  const cRoom   = idxOf_(hdr, 'room');
  if (cBill < 0) throw new Error('Horga_Bills missing BillID col');
  const vals = sh.getRange(2,1,Math.max(0,sh.getLastRow()-1), sh.getLastColumn()).getValues();
  for (let i=0;i<vals.length;i++) {
    if (String(vals[i][cBill]).trim() === String(billId).trim()) {
      const account = cAcc > -1 ? String(vals[i][cAcc]||'').trim().toUpperCase() : '';
      const amountDue = cAmt > -1 ? toNumberOrNull_(vals[i][cAmt]) : null;
      const monthVal  = cMonth > -1 ? vals[i][cMonth] : '';
      const roomVal   = cRoom > -1 ? String(vals[i][cRoom] || '').trim().toUpperCase() : '';
      return {
        account,
        rowIndex: i+2,
        amountDue: (amountDue != null ? amountDue : null),
        month: monthVal,
        room: roomVal
      };
    }
  }
  throw new Error('Bill not found: ' + billId);
}

/** Update a bill row to mark slip received (idempotent). */
function setBillSlipReceived_(billId, slipId, statusText, bankMatchStatus) {
  const sh  = openRevenueSheetByName_('Horga_Bills');
  const hdr = getHeaders_(sh);
  const cBill   = idxOf_(hdr, 'billid');
  const cStatus = idxOf_(hdr, 'status');
  const cPaidAt = idxOf_(hdr, 'paidat');
  const cSlipID = idxOf_(hdr, 'slipid');
  const cBank   = idxOf_(hdr, 'bankmatchstatus');
  if (cBill < 0) throw new Error('Horga_Bills missing BillID col');
  const vals = sh.getRange(2,1,Math.max(0,sh.getLastRow()-1), sh.getLastColumn()).getValues();
  for (let i=0;i<vals.length;i++) {
    if (String(vals[i][cBill]).trim() === String(billId).trim()) {
      if (cSlipID > -1) sh.getRange(i+2, cSlipID+1).setValue(slipId || '');
      if (cPaidAt > -1) sh.getRange(i+2, cPaidAt+1).setValue(new Date());
      if (cStatus > -1) sh.getRange(i+2, cStatus+1).setValue(statusText || 'Slip Received');
      if (cBank > -1 && bankMatchStatus) sh.getRange(i+2, cBank+1).setValue(bankMatchStatus);
      return i+2;
    }
  }
  throw new Error('Bill not found: ' + billId);
}

/** Run once to install the onEdit trigger for the REVENUE_SHEET_ID file. */
function setupReviewTriggers() {
  // Remove old
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onReviewQueueEdit_') ScriptApp.deleteTrigger(t);
  });
  // Create new
  ScriptApp.newTrigger('onReviewQueueEdit_')
    .forSpreadsheet(REVENUE_SHEET_ID)   // <-- same file where Review_Queue lives
    .onEdit()
    .create();
}

/** Trigger target: handles edits in Review_Queue. */
function onReviewQueueEdit_(e) {
  try {
    const sheet = e.range.getSheet();
    if (sheet.getParent().getId() !== REVENUE_SHEET_ID) return;
    if (sheet.getName() !== 'Review_Queue') return;

    const row = e.range.getRow();
    if (row === 1) return; // header

    const hdr = getHeaders_(sheet);
    const get = (key) => {
      const c = idxOf_(hdr, key);
      return c > -1 ? sheet.getRange(row, c+1).getValue() : '';
    };
    const set = (key, val) => {
      const c = idxOf_(hdr, key);
      if (c > -1) sheet.getRange(row, c+1).setValue(val);
    };

    const decision   = String(get('Decision') || '').toUpperCase().trim();
    if (!decision) return; // ignore other edits


    const slipId     = String(get('SlipID') || '').trim();
    const billId     = String(get('ApplyBillID') || get('BillID') || '').trim();
    const adjAmt     = get('AdjustedAmount'); // optional
    const adjAmtNumber = toNumberOrNull_(adjAmt);
    const userId     = String(get('LineUserID') || '').trim();
    const amountDueFromRow = toNumberOrNull_(get('AmountDue'));
    const declaredAmtFromRow = toNumberOrNull_(get('AmountDecl'));
    const monthFromRow = get('Month');
    const resolvedAt = get('ResolvedAt');
    const alreadyResolved = !!resolvedAt;
    let roomLabel    = '';

    if (decision === 'APPROVE') {
      let bankMatchStatus = '';
      let inboxMeta = { slipUrl: '', lineUserId: '', ocrAmount: null, declaredAmount: null };
      const inbox = findInboxRowBySlipId_(slipId);
      const billMeta = getBillAccountById_(billId);
      roomLabel = roomLabel || billMeta.room || '';
      if (inbox) {
        const shIn = openRevenueSheetByName_('Payments_Inbox');
        const hIn  = inbox.headers;
        const rowVals = shIn.getRange(inbox.rowIndex, 1, 1, hIn.length).getValues()[0] || [];
        const valOf = (key) => {
          const idx = idxOf_(hIn, key);
          return idx > -1 ? rowVals[idx] : '';
        };
        const ocrAccCode = String(valOf('ocr_accountcode') || '').trim().toUpperCase();
        const ocrBank    = String(valOf('ocr_bank') || '').trim().toUpperCase();
        roomLabel = String(valOf('room') || '').trim().toUpperCase() || roomLabel;
        inboxMeta = {
          slipUrl: valOf('slipurl') || '',
          lineUserId: String(valOf('lineuserid') || '').trim(),
          ocrAmount: toNumberOrNull_(valOf('ocr_amount')) ?? toNumberOrNull_(valOf('ocramount')),
          declaredAmount: toNumberOrNull_(valOf('amountdecl'))
        };
        bankMatchStatus = deriveBankMatchStatus_(billMeta.account, ocrAccCode, ocrBank);

        const cSt  = idxOf_(hIn, 'matchstatus');
        const cId  = idxOf_(hIn, 'matchedbillid');
        const cCf  = idxOf_(hIn, 'confidence');
        const cNt  = idxOf_(hIn, 'notes');
        if (cSt > -1) shIn.getRange(inbox.rowIndex, cSt+1).setValue('approved_manual');
        if (cId > -1) shIn.getRange(inbox.rowIndex, cId+1).setValue(billId);
        if (cCf > -1) shIn.getRange(inbox.rowIndex, cCf+1).setValue(1.0);
        if (cNt > -1) shIn.getRange(inbox.rowIndex, cNt+1).setValue(
          `approved by admin${adjAmtNumber != null ? '; adjAmt=' + adjAmtNumber : ''}`
        );
      }

      if (!alreadyResolved) {
        const ledgerAmount = firstNonNull_(
          inboxMeta.ocrAmount,
          inboxMeta.declaredAmount,
          declaredAmtFromRow,
          adjAmtNumber,
          billMeta.amountDue,
          amountDueFromRow
        );
        const ledgerYm = normalizeLedgerYm_(billMeta.month || monthFromRow || '');
        const ledgerNoteParts = [
          'Manual approve via Review_Queue',
          roomLabel ? `Room ${roomLabel}` : '',
          adjAmtNumber != null ? `AdjAmt=${adjAmtNumber}` : ''
        ].filter(Boolean);
        const ledgerRow = appendReceiptLedger_({
          ym: ledgerYm,
          txnType: 'RentPayment',
          category: 'RENT_PAYMENT',
          amount: ledgerAmount,
          bankAccountCode: billMeta.account,
          billId: '',
          slipId,
          slipLink: inboxMeta.slipUrl,
          bankTxnId: '',
          lineUserId: userId || inboxMeta.lineUserId || '',
          source: 'MM_REVIEW_MANUAL',
          note: ledgerNoteParts.join(' | ')
        });
        if (!ledgerRow) {
          Logger.log('appendReceiptLedger_ failed for manual approval slip=%s bill=%s', slipId, billId);
        }
      }

      // 1) Mark bill as Slip Received
      setBillSlipReceived_(billId, slipId, 'Slip Received (Manual)', bankMatchStatus);

      // 3) Close the review row
      set('ResolvedAt', new Date());
      set('Reason', 'approved_manual');
      adminNotify_([
        '✅ ยืนยันสลิป (manual)',
        roomLabel ? `ห้อง: ${roomLabel}` : '',
        billId ? `บิล: ${billId}` : '',
        slipId ? `SlipID: ${slipId}` : '',
        bankMatchStatus ? `สถานะบัญชี: ${bankMatchStatus}` : '',
        adjAmtNumber != null ? `ยอดปรับ: ${adjAmtNumber}` : ''
      ].filter(Boolean).join('\n'));
      if (userId) pushMessage(userId, [{ type:'text', text:'✅ ยืนยันยอดเรียบร้อย ขอบคุณค่ะ' }]);
    }

    if (decision === 'REJECT') {
      // 1) Update Payments_Inbox only
      const inbox = findInboxRowBySlipId_(slipId);
      if (inbox) {
        const shIn = openRevenueSheetByName_('Payments_Inbox');
        const hIn  = inbox.headers;
        const cRoom= idxOf_(hIn, 'room');
        roomLabel = cRoom > -1 ? String(shIn.getRange(inbox.rowIndex, cRoom+1).getValue() || '').trim().toUpperCase() : roomLabel;
        const cSt  = idxOf_(hIn, 'matchstatus');
        const cCf  = idxOf_(hIn, 'confidence');
        const cNt  = idxOf_(hIn, 'notes');
        if (cSt > -1) shIn.getRange(inbox.rowIndex, cSt+1).setValue('rejected');
        if (cCf > -1) shIn.getRange(inbox.rowIndex, cCf+1).setValue(0.0);
        if (cNt > -1) shIn.getRange(inbox.rowIndex, cNt+1).setValue('rejected by admin');
      }
      // 2) Keep bill unpaid, close review
      set('ResolvedAt', new Date());
      set('Reason', 'rejected');
      adminNotify_([
        '❌ ปฏิเสธสลิป (manual)',
        roomLabel ? `ห้อง: ${roomLabel}` : '',
        billId ? `บิล: ${billId}` : '',
        slipId ? `SlipID: ${slipId}` : ''
      ].filter(Boolean).join('\n'));
      if (userId) pushMessage(userId, [{ type:'text', text:'❌ สลิปไม่ถูกต้อง กรุณาส่งสลิปใหม่ค่ะ' }]);
    }
  } catch (err) {
    Logger.log('onReviewQueueEdit_ error: ' + err);
    try { sendLineNotify_('MM error in onReviewQueueEdit_: ' + err); } catch(e){}
  }
}

/** ส่งข้อความเข้า LINE Notify กลุ่ม */
function sendLineNotify_(message) {
  if (!LINE_NOTIFY_TOKEN) { Logger.log('NO LINE_NOTIFY_TOKEN'); return; }
  const url = 'https://notify-api.line.me/api/notify';
  UrlFetchApp.fetch(url, {
    method: 'post',
    headers: { Authorization: 'Bearer ' + LINE_NOTIFY_TOKEN },
    payload: { message: String(message || '') },
    muteHttpExceptions: true
  });
}

/** ทดสอบแจ้งเตือน (กด Run ครั้งเดียวเพื่อเทสต์) */
function testNotify() {
  sendLineNotify_('✅ ทดสอบแจ้งเตือนจาก MM_LineWebhook สำเร็จ');
}

function pingGoogle() {
  const r = UrlFetchApp.fetch('https://www.google.com', {muteHttpExceptions:true});
  Logger.log('google.com %s', r.getResponseCode());
}
function pingLineHost() {
  const r = UrlFetchApp.fetch('https://notify-api.line.me/api/notify', {muteHttpExceptions:true});
  Logger.log('notify-api.line.me %s %s', r.getResponseCode(), r.getContentText().slice(0,60));
}

function alertAdminGroup_(text) {
  if (!ADMIN_GROUP_ID) { Logger.log('NO ADMIN_GROUP_ID'); return; }
  // ใช้ pushMessage() เดิมของโปรเจกต์ (มันเรียก /v2/bot/message/push อยู่แล้ว)
  pushMessage(ADMIN_GROUP_ID, [{ type: 'text', text }]);
}

/** Send an admin alert to the OA group (preferred), fallback to LINE Notify if configured. */
function adminNotify_(text) {
  var msg = String(text || '').slice(0, 1200); // keep short
  if (typeof ADMIN_GROUP_ID === 'string' && ADMIN_GROUP_ID) {
    try {
      pushMessage(ADMIN_GROUP_ID, [{ type: 'text', text: msg }]);
      return;
    } catch (e) {
      Logger.log('adminNotify_ push error: ' + e);
    }
  }
  // optional fallback if you also configured LINE_NOTIFY_TOKEN
  try { sendLineNotify_(msg); } catch (e) { Logger.log('adminNotify_ notify error: ' + e); }
}

function testAdminNotify() { adminNotify_('✅ Test from Apps Script'); }

/** Push a Flex card to the admin LINE group with Approve/Reject buttons. */
function notifyGroupPaymentMatched_({ room, amountDue, billId, ocrAmount, slipId, confidence }) {
  if (!ADMIN_GROUP_ID) { Logger.log('NO ADMIN_GROUP_ID'); return; }

  const title = '💵 Payment Received';
  const lines = [
    `Room: ${room || '-'}`,
    `Bill: ${billId || '-'}`,
    `Amount (Bill): ${amountDue != null ? Number(amountDue).toLocaleString() : '-'}`,
    `OCR Amount: ${ocrAmount != null ? Number(ocrAmount).toLocaleString() : '-'}`,
    `Confidence: ${confidence != null ? (Math.round(confidence*100) + '%') : '-'}`,
    slipId ? `SlipID: ${slipId}` : ''
  ].filter(Boolean);

  const approveData = `act=mgr_approve&bill=${encodeURIComponent(billId||'')}&slip=${encodeURIComponent(slipId||'')}&room=${encodeURIComponent(room||'')}`;
  const rejectData  = `act=mgr_reject&bill=${encodeURIComponent(billId||'')}&slip=${encodeURIComponent(slipId||'')}&room=${encodeURIComponent(room||'')}`;

  const flex = {
    type: 'flex',
    altText: `${title} • ${room || ''} • ${billId || ''}`,
    contents: {
      type: 'bubble',
      header: {
        type: 'box',
        layout: 'vertical',
        contents: [{ type: 'text', text: title, weight: 'bold', size: 'lg' }]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        contents: lines.map(t => ({ type: 'text', text: t, wrap: true, size: 'sm' }))
      },
      footer: {
        type: 'box',
        layout: 'horizontal',
        spacing: 'md',
        contents: [
          { type: 'button', style: 'primary', color: '#22c55e',
            action: { type: 'postback', label: '✅ Approve', data: approveData } },
          { type: 'button', style: 'secondary',
            action: { type: 'postback', label: '❌ Reject', data: rejectData } }
        ]
      }
    }
  };

  pushMessage(ADMIN_GROUP_ID, [flex]);
}

function testGroupApproveCard() {
  notifyGroupPaymentMatched_({
    room: 'A101',
    amountDue: 3800,
    billId: '2025-09-A101',
    ocrAmount: 3800,
    slipId: 'SLIP-TEST-1234',
    confidence: 0.98
  });
}

function sendCheckinPickerToUser(userId, roomId) {
  if (!userId) throw new Error('sendCheckinPickerToUser: missing userId');
  const pickerData = _buildPostbackData_({ act: 'checkin_pick', room: roomId || '' }) || 'act=checkin_pick';
  const dateAction = {
    type: 'datetimepicker',
    label: 'เลือกวัน–เวลา',
    data: pickerData,
    mode: 'datetime'
  };
  const payload = {
    to: userId,
    messages: [{
      type: 'template',
      altText: 'เลือกวัน–เวลาเช็คอิน',
      template: {
        type: 'confirm',
        text: `ห้อง ${roomId || '-'}\nโปรดเลือกวัน–เวลาเช็คอิน (${CHECKIN_PICKER_EARLIEST_TIME_LABEL}-${CHECKIN_PICKER_LATEST_TIME_LABEL} น. เท่านั้น)`,
        actions: [
          dateAction,
          { type: 'postback', label: 'ยกเลิก', data: 'act=rent_cancel' }
        ]
      }
    }]
  };

  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    headers: {
      'Content-Type': 'application/json; charset=UTF-8',
      'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  Logger.log('CHECKIN_PICKER_PUSH code=%s body=%s', res.getResponseCode(), res.getContentText());
  if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) _mirrorPushToChatLog_(userId, payload.messages, 'push');
}

/** === TEST: push to *your* LINE ID once === */
function testSendCheckinPickerToMe() {
  const MY_LINE_USER_ID = 'Ue90558b73d62863e2287ac32e69541a3'; // <- yours
  const roomId = _findRoomByUserId_(MY_LINE_USER_ID);          // optional, just for nicer text
  sendCheckinPickerToUser(MY_LINE_USER_ID, roomId);
}

function handleMoveoutFromWorker_(data) {
  try {
    const roomId  = String(data.roomId || '').toUpperCase().trim();
    const dateISO = String(data.dateISO || '').trim(); // YYYY-MM-DD
    const userId  = String(data.lineUserId || '').trim();

    console.log('MOVEOUT_START', JSON.stringify({ roomId, dateISO, userId }));

    if (!roomId || !dateISO) throw new Error('missing room/date');

    const ss = SpreadsheetApp.openById(SHEET_ID);

    // 1) Append to Moveouts log
    let sh = ss.getSheetByName('Moveouts');
    if (!sh) sh = ss.insertSheet('Moveouts');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Timestamp','Room','MoveoutDate','LineUserId','Status','Note']);
    }
    sh.appendRow([new Date(), roomId, dateISO, userId, 'PENDING', 'via Edge']);
    console.log('MOVEOUT_LOGGED');

    // 2) Update Rooms
    const rooms = ss.getSheetByName('Rooms');
    if (!rooms) throw new Error('Rooms sheet not found');

    const values  = rooms.getDataRange().getValues();
    const headers = values[0].map(h => String(h || '').trim());

    // exact-name indices (your sheet matches these)
    const idxRoom    = colEq_(headers, 'RoomId');
    const idxStatus  = colEq_(headers, 'Status');
    const idxMoveout = colEq_(headers, 'Move-out Date');
    const idxNext    = colEq_(headers, 'Next Available');

    console.log('ROOMS_COLIDX', JSON.stringify({ idxRoom, idxStatus, idxMoveout, idxNext, headerCount: headers.length }));

    if (idxRoom === -1 || idxStatus === -1) {
      throw new Error('Missing columns RoomId/Status in Rooms');
    }

    let updated = false;
    for (let r = 1; r < values.length; r++) {
      const id = String(values[r][idxRoom] || '').toUpperCase().trim();
      if (id === roomId) {
        if (idxStatus  > -1) rooms.getRange(r + 1, idxStatus  + 1).setValue('soon');
        if (idxMoveout > -1) rooms.getRange(r + 1, idxMoveout + 1).setValue(dateISO);
        if (idxNext    > -1) {
          const dt = new Date(dateISO);
          dt.setDate(dt.getDate() + 1);
          rooms.getRange(r + 1, idxNext + 1).setValue(dt);
        }
        console.log('ROOMS_UPDATED_EXISTING_ROW', r + 1);
        updated = true;
        break;
      }
    }

    if (!updated) {
      const newRow = new Array(headers.length).fill('');
      if (idxRoom   > -1) newRow[idxRoom]   = roomId;
      if (idxStatus > -1) newRow[idxStatus] = 'soon';
      if (idxMoveout> -1) newRow[idxMoveout]= dateISO;
      if (idxNext   > -1) {
        const dt = new Date(dateISO);
        dt.setDate(dt.getDate() + 1);
        newRow[idxNext] = dt;
      }
      rooms.appendRow(newRow);
      console.log('ROOMS_APPENDED_NEW_ROW');
      updated = true;
    }

    // 3) Optional tenant notify (push)
    if (userId) {
      try {
        pushMessage(userId, [{
          type: 'text',
          text: `✅ รับคำขอแจ้งออกแล้ว\nห้อง ${roomId}\nวันย้ายออก: ${dateISO}`
        }]);
      } catch (e) {
        console.log('TENANT_PUSH_SKIP', e);
      }
    }

    console.log('MOVEOUT_DONE', updated);
    return updated;
  } catch (err) {
    console.error('MOVEOUT_ERR', err);
    return false;
  }
}

function handleTextPush_(event) {
  const userId   = event.source?.userId || '';
  const userText = (event.message?.text || '').trim();
  if (!userId || !userText) return;

  if (handleCheckinPickerTextCommand_(event)) return;

  // (0) Move-out magic link (with loading + button)
  if (/^\s*แจ้งออก\s*$/i.test(userText)) {
    // show the chat loading spinner immediately (7s max per API)
    // pushWithLoading() starts the spinner then sends the message
    const room = findRoomByLineId_(userId);
    const tok  = issueToken_(userId, room, 20, 'moveout');

    // ensure trailing slash before adding ?t=
    const base = /\/$/.test(FRONTEND_BASE) ? FRONTEND_BASE : (FRONTEND_BASE + '/');
    const url  = base + '?t=' + encodeURIComponent(tok);

    return pushWithLoading(userId, [{
      type: 'template',
      altText: 'ฟอร์มแจ้งย้ายออก',
      template: {
        type: 'buttons',
        text: 'กดปุ่มเพื่อเปิดฟอร์มแจ้งย้ายออก\n(ลิงก์ใช้ครั้งเดียว ภายใน 20 นาที)',
        actions: [
          { type: 'uri', label: 'เปิดฟอร์มแจ้งย้ายออก', uri: url }
        ]
      }
    }], 7); // spinner duration (seconds)
  }


  // (A) Pay-rent keywords
  if (/^(ชำระค่าเช่า|จ่ายค่าเช่า|pay\s*rent|ค่าเช่า)$/i.test(userText)) {
    const cache = CacheService.getUserCache();
    cache.put(userId + ':rent_flow', JSON.stringify({ step: 'await_room' }), 2 * 60 * 60);
    return pushWithLoading(userId, [{ type:'text', text:'พิมพ์เบอร์ห้องของคุณ (เช่น A101)' }], 5);
  }

  // (B) Booking code
  const m = userText.match(/^#?\s*MM\d{3,}$/i);
  if (!m) return;

  const codeDisplay = m[0].toUpperCase().replace(/\s/g, '');
  const codeKey     = codeDisplay.replace(/^#/, '');

  // 🔒 Debounce: avoid duplicate “กำลังตรวจสอบ…” for the same user+code within 15s
  const cache = CacheService.getUserCache();
  const debKey = `${userId}:checking:${codeKey}`;
  if (!cache.get(debKey)) {
    pushMessage(userId, [{ type:'text', text:'⏳ กำลังตรวจสอบรหัสจอง…' }]);
    safeStartLoading(userId, 6);
    cache.put(debKey, '1', 15); // 15 seconds TTL
  }

  const row = findBookingRow(codeKey);
  if (!row) {
    return pushMessage(userId, [{ type:'text', text:'ไม่พบข้อมูลรหัสนี้' }]);
  }

  return pushMessage(userId, [{
    type:'template',
    altText:'ยืนยันการจอง',
    template:{
      type:'buttons',
      text:([
        `รหัส: ${codeDisplay}`,
        `ห้อง: ${row.roomId || '-'}`,
        `ชื่อ: ${row.name}`
      ].join('\n')).slice(0,160),
      actions:[ { type:'postback', label:'ยืนยัน', data:'act=confirm&code='+codeKey } ]
    }
  }]);
}

function send_(event, messages, withLoadingSecs) {
  const userId     = event.source?.userId || '';
  const replyToken = event.replyToken;
  const secs       = withLoadingSecs || 5;

  // Try REPLY first (works for native LINE webhooks)
  if (replyToken) {
    try {
      const url = 'https://api.line.me/v2/bot/message/reply';
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
        },
        payload: JSON.stringify({ replyToken, messages }),
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      Logger.log('REPLY_TRY code=%s body=%s', code, res.getContentText());
      if (code >= 200 && code < 300) { _mirrorPushToChatLog_(userId, messages, 'reply'); return; } // success → we're done
    } catch (e) {
      Logger.log('REPLY_TRY error: ' + e);
      // fall through to push
    }
  }

  // Fallback PUSH (works for Worker-forwarded events)
  if (userId) return pushWithLoading(userId, messages, secs);
}
