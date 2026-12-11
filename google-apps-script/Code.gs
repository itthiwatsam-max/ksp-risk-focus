/**
 * ============================================================================
 * GOOGLE APPS SCRIPT (Code.gs) — KSP Safety Focus (Google Sheets + Drive DB)
 * ============================================================================
 * ระบบเก็บข้อมูลจริงแบบสมบูรณ์สำหรับเว็บแอป https://ksp-risk-focus-app.vercel.app/
 *
 * โครงสร้างการจัดเก็บใน Google Sheet:
 * 1. แท็บ "All_Inspections" (ตารางรวมทุกอุปกรณ์ — เหมาะเชื่อม Looker Studio / Power BI)
 * 2. แท็บแยกตามชื่อประเภทอุปกรณ์อัตโนมัติ (เช่น "สลิงลวด", "สลิงผ้า", "สเก็น", ...)
 *    พร้อมคอลัมน์คำถามเช็คลิสต์ครบทุกข้อ และลิงก์รูปภาพบน Google Drive
 * 3. โฟลเดอร์ Google Drive "KSP_RiskFocus_Photos/<ชื่ออุปกรณ์>/<ปี-เดือน>/" สำหรับเก็บรูปถ่ายจริง
 *
 * วิธีติดตั้ง (ใช้เวลา 1 นาที):
 * 1. สร้างหรือเปิดไฟล์ Google Sheet ที่ต้องการใช้เป็นฐานข้อมูล
 * 2. เมนู "ส่วนขยาย" (Extensions) -> "Apps Script"
 * 3. ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดนี้ลงไป กด Save (Ctrl+S)
 * 4. กด "การทำให้ใช้งานได้" (Deploy) -> "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 * 5. เลือกประเภทเป็น "เว็บแอป" (Web app)
 *    - ดำเนินการในฐานะ (Execute as): "ฉัน" (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): "ทุกคน" (Anyone)
 * 6. กด Deploy -> อนุญาตสิทธิ์ (Authorize access) -> คัดลอก "Web app URL" (.../exec)
 * 7. นำ URL มาวางในปุ่ม "เชื่อมต่อฐานข้อมูล" ของเว็บแอป หรือตั้งค่าใน Vercel Env:
 *    GOOGLE_SHEETS_WEBAPP_URL = https://script.google.com/macros/s/.../exec
 * ============================================================================
 */

const MASTER_SHEET_NAME = 'All_Inspections';
const AI_KB_SHEET_NAME = 'AI_Knowledge_Base';
const DRIVE_ROOT_FOLDER_NAME = 'KSP_RiskFocus_Photos';

const AI_KB_HEADERS = [
  'FeedbackID',
  'Timestamp',
  'ListId',
  'EquipmentName',
  'QuestionKey',
  'QuestionTitle',
  'AI_Answer',
  'Human_Answer',
  'WasCorrected',
  'ReasonOrRule',
  'InspectorName',
  'RecordID'
];

const MASTER_HEADERS = [
  'RecordID',
  'ListId',
  'ListName',
  'EquipmentShortName',
  'Title',
  'Department',
  'Contractor',
  'InspectionDate',
  'InspectorName',
  'OverallResult',
  'IsUnsafe',
  'UnsafeCount',
  'TotalQuestions',
  'Remark',
  'CompletedDate',
  'AnswersSummary',
  'PhotoLinks',
  'AnswersJSON',
  'PhotosJSON',
  'RawPayloadJSON',
  'CreatedAt',
  'UpdatedAt'
];

/**
 * สร้างแท็บหลัก All_Inspections หากยังไม่มี
 */
function ensureMasterSheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(MASTER_SHEET_NAME);
    sh.appendRow(MASTER_HEADERS);
    styleHeaderRow(sh, MASTER_HEADERS.length, '#d9ead3');
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(MASTER_HEADERS);
    styleHeaderRow(sh, MASTER_HEADERS.length, '#d9ead3');
  }
  return sh;
}

/**
 * สร้างแท็บ AI_Knowledge_Base สำหรับเก็บเคสที่เจ้าหน้าที่สอน/แก้ไข AI เพื่อนำไปอ้างอิงในครั้งถัดไป
 */
function ensureAiKnowledgeSheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(AI_KB_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(AI_KB_SHEET_NAME);
    sh.appendRow(AI_KB_HEADERS);
    styleHeaderRow(sh, AI_KB_HEADERS.length, '#e1d5f7');
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(AI_KB_HEADERS);
    styleHeaderRow(sh, AI_KB_HEADERS.length, '#e1d5f7');
  }
  return sh;
}

function readAiKnowledgeBase(ss, listId) {
  const sh = ensureAiKnowledgeSheet(ss);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const rows = sh.getRange(2, 1, lastRow - 1, AI_KB_HEADERS.length).getValues();
  const out = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (listId && String(r[2]) !== String(listId)) continue;
    out.push({
      feedbackId: String(r[0] || ''),
      timestamp: String(r[1] || ''),
      listId: String(r[2] || ''),
      equipmentName: String(r[3] || ''),
      questionKey: String(r[4] || ''),
      questionTitle: String(r[5] || ''),
      aiAnswer: String(r[6] || ''),
      humanAnswer: String(r[7] || ''),
      wasCorrected: String(r[8]) === 'YES',
      reason: String(r[9] || ''),
      inspectorName: String(r[10] || ''),
      recordId: String(r[11] || '')
    });
    if (out.length >= 25) break;
  }
  return out;
}

function saveAiKnowledgeFeedback(ss, body) {
  const sh = ensureAiKnowledgeSheet(ss);
  const nowThai = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const entries = Array.isArray(body.entries) ? body.entries : [body];
  let savedCount = 0;

  entries.forEach(function (entry) {
    if (!entry || !entry.humanAnswer) return;
    const fbId = 'KB-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    const wasCorrected = entry.aiAnswer && String(entry.aiAnswer) !== String(entry.humanAnswer);
    sh.appendRow([
      fbId,
      nowThai,
      String(entry.listId || ''),
      String(entry.equipmentName || ''),
      String(entry.questionKey || ''),
      String(entry.questionTitle || ''),
      String(entry.aiAnswer || ''),
      String(entry.humanAnswer || ''),
      wasCorrected ? 'YES' : 'NO',
      String(entry.reason || ''),
      String(entry.inspectorName || ''),
      String(entry.recordId || '')
    ]);
    savedCount++;
  });

  return {
    ok: true,
    savedCount: savedCount,
    totalKnowledge: Math.max(0, sh.getLastRow() - 1),
    message: 'บันทึกความรู้ให้ AI (' + savedCount + ' รายการ) ลงแท็บ AI_Knowledge_Base สำเร็จ!'
  };
}

/**
 * สร้างชื่อแท็บย่อยที่ปลอดภัยสำหรับ Google Sheets (ไม่เกิน 100 ตัวอักษร ไม่มีอักขระต้องห้าม)
 */
function sanitizeSheetName(name) {
  const cleaned = String(name || 'Equipment')
    .replace(/[\[\]\*\?\/\\:]/g, '_')
    .trim();
  return cleaned.substring(0, 95) || 'Equipment';
}

/**
 * สร้างหรืออัปเดตหัวตารางของแท็บแยกตามอุปกรณ์ (เช่น "สลิงลวด", "สเก็น")
 */
function ensureEquipmentSheet(ss, equipmentTabName, questionMeta) {
  const safeName = sanitizeSheetName(equipmentTabName);
  let sh = ss.getSheetByName(safeName);

  const baseHeaders = [
    'RecordID',
    'รหัสอุปกรณ์ (Title)',
    'วันที่ตรวจ',
    'แผนก (Department)',
    'บริษัทผู้รับเหมา',
    'ผู้ตรวจสอบ (Inspector)',
    'สรุปผลตรวจ',
    'สถานะความเสี่ยง',
    'ข้อเสนอแนะแก้ไข',
    'วันที่แก้ไขเสร็จ'
  ];

  const qHeaders = (questionMeta || []).map(function (q, idx) {
    return 'ข้อ ' + (idx + 1) + ': ' + String(q.title || q.internalName || '').substring(0, 120);
  });

  const tailHeaders = ['ลิงก์รูปภาพประกอบ (Drive)', 'อัปเดตล่าสุด'];
  const fullHeaders = baseHeaders.concat(qHeaders).concat(tailHeaders);

  if (!sh) {
    sh = ss.insertSheet(safeName);
    sh.appendRow(fullHeaders);
    styleHeaderRow(sh, fullHeaders.length, '#cfe2f3');
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(fullHeaders);
    styleHeaderRow(sh, fullHeaders.length, '#cfe2f3');
  } else {
    // ตรวจสอบว่ามีหัวข้อครบหรือยัง (ถ้าไม่มี RecordID ในคอลัมน์แรกไม่ทับหัวตารางเดิม)
    const existingCols = sh.getLastColumn();
    if (existingCols < fullHeaders.length) {
      for (let c = existingCols + 1; c <= fullHeaders.length; c++) {
        sh.getRange(1, c).setValue(fullHeaders[c - 1]).setFontWeight('bold').setBackground('#cfe2f3');
      }
    }
  }
  return sh;
}

function styleHeaderRow(sheet, colCount, bgColor) {
  const range = sheet.getRange(1, 1, 1, colCount);
  range.setFontWeight('bold');
  range.setBackground(bgColor || '#d9ead3');
  range.setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
}

/**
 * HTTP GET: ทดสอบการเชื่อมต่อ (PING) หรือดึงข้อมูลทั้งหมด / เฉพาะ List
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureMasterSheet(ss);

    const params = (e && e.parameter) || {};
    const action = params.action || 'LOAD_ALL';

    if (action === 'PING' || action === 'status') {
      return jsonResponse({
        ok: true,
        mode: 'GOOGLE_SHEETS',
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        masterTab: MASTER_SHEET_NAME,
        totalRecords: Math.max(0, ss.getSheetByName(MASTER_SHEET_NAME).getLastRow() - 1),
        message: 'เชื่อมต่อ Google Sheets (' + ss.getName() + ') สำเร็จ พร้อมใช้งาน!'
      });
    }

    if (action === 'getItems' && params.listId) {
      const items = readRecordsFromMaster(ss, params.listId);
      return jsonResponse({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        value: items
      });
    }

    if (action === 'GET_AI_KB') {
      const kb = readAiKnowledgeBase(ss, params.listId || '');
      return jsonResponse({
        ok: true,
        knowledge: kb,
        count: kb.length
      });
    }

    // Default: LOAD_ALL (ดึงข้อมูลทั้งหมดทุกหมวดอุปกรณ์ในครั้งเดียวเพื่อความเร็ว)
    const allGrouped = readAllRecordsGrouped(ss);
    return jsonResponse({
      ok: true,
      sheetName: ss.getName(),
      sheetUrl: ss.getUrl(),
      totalRecords: allGrouped.totalRecords,
      byListId: allGrouped.byListId,
      allRecords: allGrouped.allRecords
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/**
 * HTTP POST: บันทึก (createItem), แก้ไข (updateItem), ลบ (deleteItem), ดึงข้อมูล (getItems / LOAD_ALL), ทดสอบ (PING)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureMasterSheet(ss);

    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = body.action || '';

    if (action === 'PING' || action === 'status') {
      return jsonResponse({
        ok: true,
        mode: 'GOOGLE_SHEETS',
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        totalRecords: Math.max(0, ss.getSheetByName(MASTER_SHEET_NAME).getLastRow() - 1),
        message: 'เชื่อมต่อ Google Sheets (' + ss.getName() + ') สำเร็จ!'
      });
    }

    if (action === 'LOAD_ALL') {
      const allGrouped = readAllRecordsGrouped(ss);
      return jsonResponse({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        totalRecords: allGrouped.totalRecords,
        byListId: allGrouped.byListId,
        allRecords: allGrouped.allRecords
      });
    }

    if (action === 'getItems') {
      const items = readRecordsFromMaster(ss, body.listId || '');
      return jsonResponse({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        value: items
      });
    }

    if (action === 'createItem' || action === 'updateItem' || action === 'SAVE_INSPECTION') {
      const result = upsertInspectionRecord(ss, body);
      return jsonResponse(result);
    }

    if (action === 'deleteItem' || action === 'DELETE_INSPECTION') {
      const result = deleteInspectionRecord(ss, body.recordId || body.itemId, body.equipmentShortName || body.listName);
      return jsonResponse(result);
    }

    if (action === 'GET_AI_KB') {
      const kb = readAiKnowledgeBase(ss, body.listId || '');
      return jsonResponse({ ok: true, knowledge: kb, count: kb.length });
    }

    if (action === 'SAVE_AI_FEEDBACK') {
      return jsonResponse(saveAiKnowledgeFeedback(ss, body));
    }

    return jsonResponse({ ok: false, error: 'ไม่รู้จักคำสั่ง action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกรูปภาพ Base64 ลง Google Drive และคืน URL สำหรับเปิดดู/แสดงผลในเว็บแอป
 */
function uploadBase64PhotoToDrive(base64Data, fileName, equipmentSubFolder) {
  if (!base64Data || typeof base64Data !== 'string') return '';
  // หากเป็นลิงก์ URL อยู่แล้ว ไม่ต้องอัปโหลดซ้ำ
  if (base64Data.indexOf('http://') === 0 || base64Data.indexOf('https://') === 0) {
    return base64Data;
  }

  try {
    let mimeType = 'image/jpeg';
    let cleanBase64 = base64Data;
    const match = base64Data.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (match) {
      mimeType = match[1];
      cleanBase64 = match[2];
    } else if (base64Data.indexOf(',') !== -1) {
      cleanBase64 = base64Data.split(',')[1];
    }

    const rootIter = DriveApp.getFoldersByName(DRIVE_ROOT_FOLDER_NAME);
    const rootFolder = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(DRIVE_ROOT_FOLDER_NAME);

    let targetFolder = rootFolder;
    if (equipmentSubFolder) {
      const safeSub = sanitizeSheetName(equipmentSubFolder);
      const subIter = rootFolder.getFoldersByName(safeSub);
      targetFolder = subIter.hasNext() ? subIter.next() : rootFolder.createFolder(safeSub);
    }

    const ym = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
    const ymIter = targetFolder.getFoldersByName(ym);
    const finalFolder = ymIter.hasNext() ? ymIter.next() : targetFolder.createFolder(ym);

    const ext = mimeType.indexOf('png') !== -1 ? '.png' : '.jpg';
    const finalFileName = (fileName || ('inspect_' + Date.now())) + ext;
    const bytes = Utilities.base64Decode(cleanBase64);
    const blob = Utilities.newBlob(bytes, mimeType, finalFileName);
    const file = finalFolder.createFile(blob);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      // กรณีองค์กรปิดการแชร์สาธารณะ ผู้ใช้ในองค์กรจะยังดูรูปได้
    }

    // ใช้ลิงก์ thumbnail ความละเอียดสูงของ Google Drive เพื่อให้แสดงใน <img> บนเว็บแอปได้ทันที
    const fileId = file.getId();
    return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200';
  } catch (err) {
    return '';
  }
}

/**
 * บันทึกหรืออัปเดตรายการตรวจทั้งในแท็บหลัก (All_Inspections) และแท็บแยกตามอุปกรณ์
 */
function upsertInspectionRecord(ss, body) {
  const shMaster = ensureMasterSheet(ss);
  const nowIso = new Date().toISOString();
  const nowThai = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  const listId = String(body.listId || '');
  const listName = String(body.listName || '');
  const shortName = String(body.equipmentShortName || listName || 'Equipment');
  const payload = body.payload || {};
  const meta = body.meta || {};
  const questionMeta = Array.isArray(body.questions) ? body.questions : [];
  const rawPhotos = body.photos || {};

  const isUpdate = (body.action === 'updateItem') && Boolean(body.recordId || body.itemId);
  const recordId = isUpdate
    ? String(body.recordId || body.itemId)
    : ('RF-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900));

  const title = String(meta.title || payload.Title || '');
  const department = String(meta.department || '');
  const contractor = String(meta.contractor || '');
  const inspectionDate = String(meta.inspectionDate || nowIso);
  const inspectorName = String(meta.inspectorName || '');
  const overallResult = String(meta.overallResult || 'ผ่าน');
  const remark = String(meta.remark || '');
  const completedDate = String(meta.completedDate || '');

  // 1. อัปโหลดรูปภาพใหม่ทั้งหมดขึ้น Google Drive (และคงลิงก์เดิมไว้ถ้าแก้ไข)
  const uploadedPhotos = {};
  const photoUrlsList = [];
  Object.keys(rawPhotos).forEach(function (fieldKey) {
    const val = rawPhotos[fieldKey];
    if (!val) return;
    const safeTitle = (title || recordId).replace(/[^a-zA-Z0-9ก-ฮ_-]/g, '_');
    const url = uploadBase64PhotoToDrive(val, safeTitle + '_' + fieldKey + '_' + Date.now(), shortName);
    if (url) {
      uploadedPhotos[fieldKey] = url;
      photoUrlsList.push(fieldKey + ': ' + url);
      // ใส่ลิงก์รูปจริงกลับเข้าไปใน payload ด้วยเพื่อให้หน้า Detail แสดงรูปได้ทันที
      const odataKey = fieldKey.indexOf('_') === 0 ? ('OData_' + fieldKey) : fieldKey;
      payload[odataKey] = url;
    }
  });

  // 2. สรุปคำตอบเช็คลิสต์
  const answersMap = body.answers || {};
  let unsafeCount = 0;
  const summaryParts = [];
  const questionAnswerCells = [];

  questionMeta.forEach(function (q, idx) {
    const ans = answersMap[q.internalName] || payload[q.internalName] || payload['OData_' + q.internalName] || 'Safe';
    if (ans === 'Unsafe' || ans === 'ไม่ผ่าน' || ans === 'ผิดปกติ') {
      unsafeCount++;
    }
    summaryParts.push((idx + 1) + '.' + ans);
    questionAnswerCells.push(ans);
  });

  const isUnsafe = (unsafeCount > 0) || (overallResult === 'ไม่ผ่าน') || (overallResult === 'Unsafe');

  // เก็บ ID และ Timestamp ไว้ใน RawPayloadJSON เพื่อให้หน้าเว็บแอปอ่านกลับได้เหมือน SharePoint เป๊ะ
  payload.ID = recordId;
  payload.Id = recordId;
  payload.RecordID = recordId;
  payload.Created = payload.Created || nowIso;
  payload.Modified = nowIso;
  payload._source = 'GOOGLE_SHEETS';

  const masterRow = [
    recordId,
    listId,
    listName,
    shortName,
    title,
    department,
    contractor,
    inspectionDate,
    inspectorName,
    overallResult,
    isUnsafe ? 'UNSAFE' : 'SAFE',
    unsafeCount,
    questionMeta.length,
    remark,
    completedDate,
    summaryParts.join(' | '),
    photoUrlsList.join('\n'),
    JSON.stringify(answersMap),
    JSON.stringify(uploadedPhotos),
    JSON.stringify(payload),
    payload.Created,
    nowThai
  ];

  // เขียนหรืออัปเดตลงแท็บหลัก All_Inspections
  const masterRowIdx = findRowByRecordId(shMaster, recordId);
  if (masterRowIdx > 0) {
    shMaster.getRange(masterRowIdx, 1, 1, masterRow.length).setValues([masterRow]);
  } else {
    shMaster.appendRow(masterRow);
  }

  // 3. เขียนหรืออัปเดตลงแท็บแยกตามอุปกรณ์ (เพื่อให้ทีม Safety เปิดอ่านใน Google Sheet ได้ง่ายเหมือนตารางแยก)
  const shEquip = ensureEquipmentSheet(ss, shortName, questionMeta);
  const equipRow = [
    recordId,
    title,
    inspectionDate ? inspectionDate.split('T')[0] : '',
    department,
    contractor,
    inspectorName,
    overallResult,
    isUnsafe ? 'พบความเสี่ยง (Unsafe)' : 'ปกติ (Safe)',
    remark,
    completedDate ? completedDate.split('T')[0] : ''
  ].concat(questionAnswerCells).concat([
    photoUrlsList.join('\n'),
    nowThai
  ]);

  const equipRowIdx = findRowByRecordId(shEquip, recordId);
  if (equipRowIdx > 0) {
    shEquip.getRange(equipRowIdx, 1, 1, equipRow.length).setValues([equipRow]);
  } else {
    shEquip.appendRow(equipRow);
  }

  return {
    ok: true,
    recordId: recordId,
    item: payload,
    photos: uploadedPhotos,
    sheetUrl: ss.getUrl(),
    message: isUpdate ? 'อัปเดตข้อมูลบน Google Sheet สำเร็จ!' : 'บันทึกข้อมูลลง Google Sheet สำเร็จ!'
  };
}

/**
 * ลบรายการตรวจออกจากทั้งแท็บ All_Inspections และแท็บแยกตามอุปกรณ์
 */
function deleteInspectionRecord(ss, recordId, equipmentTabName) {
  if (!recordId) return { ok: false, error: 'ไม่พบ RecordID ที่ต้องการลบ' };
  const targetId = String(recordId);
  let deletedMaster = false;

  const shMaster = ensureMasterSheet(ss);
  const masterRowIdx = findRowByRecordId(shMaster, targetId);
  let tabHint = equipmentTabName || '';

  if (masterRowIdx > 0) {
    if (!tabHint) {
      tabHint = String(shMaster.getRange(masterRowIdx, 4).getValue() || '');
    }
    shMaster.deleteRow(masterRowIdx);
    deletedMaster = true;
  }

  if (tabHint) {
    const shEquip = ss.getSheetByName(sanitizeSheetName(tabHint));
    if (shEquip) {
      const eqRowIdx = findRowByRecordId(shEquip, targetId);
      if (eqRowIdx > 0) {
        shEquip.deleteRow(eqRowIdx);
      }
    }
  }

  return {
    ok: true,
    deleted: deletedMaster,
    recordId: targetId,
    message: deletedMaster ? 'ลบรายการออกจาก Google Sheet เรียบร้อยแล้ว' : 'ไม่พบรายการนี้ใน Google Sheet'
  };
}

function findRowByRecordId(sheet, recordId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(recordId)) {
      return i + 2;
    }
  }
  return -1;
}

/**
 * อ่านข้อมูลทั้งหมดจาก All_Inspections แล้วจัดกลุ่มตาม listId
 */
function readAllRecordsGrouped(ss) {
  const sh = ensureMasterSheet(ss);
  const lastRow = sh.getLastRow();
  const byListId = {};
  const allRecords = [];

  if (lastRow < 2) {
    return { totalRecords: 0, byListId: byListId, allRecords: allRecords };
  }

  const values = sh.getRange(2, 1, lastRow - 1, MASTER_HEADERS.length).getValues();
  // วนจากแถวล่างขึ้นบนเพื่อให้รายการล่าสุดอยู่ด้านบน
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    const recordId = String(row[0] || '');
    const listId = String(row[1] || '');
    if (!recordId || !listId) continue;

    let itemObj = null;
    try {
      itemObj = JSON.parse(String(row[19] || '{}'));
    } catch (e) {
      itemObj = {};
    }

    // ผสานค่าล่าสุดจากคอลัมน์ Google Sheet เผื่อผู้ใช้แก้ไขใน Sheet โดยตรง
    itemObj.ID = recordId;
    itemObj.Id = recordId;
    itemObj.RecordID = recordId;
    itemObj.Title = String(row[4] || itemObj.Title || '');
    if (row[5]) {
      itemObj.Department = String(row[5]);
      itemObj.Deparment = String(row[5]);
    }
    if (row[7]) itemObj.InspectionDate = String(row[7]);
    if (row[8]) itemObj.InspectorName = String(row[8]);
    if (row[9]) itemObj._sheetOverallResult = String(row[9]);
    itemObj._sheetIsUnsafe = String(row[10]) === 'UNSAFE';
    itemObj._source = 'GOOGLE_SHEETS';
    itemObj._listId = listId;
    itemObj.Created = String(row[20] || itemObj.Created || '');

    // ผสานลิงก์รูปจาก PhotosJSON
    try {
      const photosObj = JSON.parse(String(row[18] || '{}'));
      Object.keys(photosObj).forEach(function (k) {
        if (photosObj[k]) {
          itemObj[k] = photosObj[k];
          if (k.indexOf('_') === 0) itemObj['OData_' + k] = photosObj[k];
        }
      });
    } catch (e) {}

    if (!byListId[listId]) byListId[listId] = [];
    byListId[listId].push(itemObj);
    allRecords.push(itemObj);
  }

  return {
    totalRecords: allRecords.length,
    byListId: byListId,
    allRecords: allRecords
  };
}

function readRecordsFromMaster(ss, listId) {
  const grouped = readAllRecordsGrouped(ss);
  if (!listId) return grouped.allRecords;
  return grouped.byListId[String(listId)] || [];
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
