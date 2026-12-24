const SHEET_ID = '1-pU1pKT7-J1I38nOQj-xi1ySqi_UUzTGXwKMKXSGggc';
const GEMINI_MODEL = 'gemini-3.5-flash';
const CACHE_EMPLOYEES_KEY = 'SAOVIET_EMPLOYEES_V1';

function getSheetId_() {
  const propsId = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return (propsId && String(propsId).trim()) || SHEET_ID;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('INDEX')
    .setTitle('AI Performance Feedback Assistant')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getGeminiApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Chưa cấu hình GEMINI_API_KEY trong Script Properties.');
  return key;
}

function getSessionEmail_() {
  try {
    return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

function normalizeDept_(val) {
  return String(val || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function mapRole_(rowRoleRaw) {
  const r = String(rowRoleRaw || '').trim();
  return r.toUpperCase() === 'HR' ? 'HR' : 'Quản lý trực tiếp';
}

function getUsersSheet_() {
  const ss = SpreadsheetApp.openById(getSheetId_());
  return ss.getSheetByName('Users');
}

function findUserRecord_(email, pin) {
  const sh = getUsersSheet_();
  if (!sh) return null;

  const targetEmail = String(email || '').trim().toLowerCase();
  const targetPin = String(pin || '').trim();
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return null;

  for (let i = 1; i < rows.length; i++) {
    const rowEmail = String(rows[i][0] || '').trim().toLowerCase();
    const rowName = String(rows[i][1] || '').trim();
    const rowRoleRaw = String(rows[i][2] || '').trim();
    const rowDept = String(rows[i][3] || '').trim();
    const rowPin = String(rows[i][4] || '').trim();

    if (!rowRoleRaw) continue;
    const role = mapRole_(rowRoleRaw);
    const emailMatch = targetEmail && rowEmail === targetEmail;
    const pinMatch = targetPin && rowPin && rowPin === targetPin;

    if ((emailMatch && (!rowPin || !targetPin || pinMatch)) || (!targetEmail && pinMatch)) {
      return {
        email: rowEmail || targetEmail,
        name: rowName || role,
        role,
        department: role === 'HR' ? '*' : rowDept
      };
    }
  }
  return null;
}

function loginUser(credentials) {
  const creds = credentials || {};
  const email = String(creds.email || '').trim().toLowerCase();
  const pin = String(creds.pin || '').trim();
  const sessionEmail = getSessionEmail_();

  const sh = getUsersSheet_();
  if (!sh) {
    return {
      ok: true,
      fallback: true,
      user: {
        email: email || sessionEmail || 'guest@saoviet.vn',
        name: 'Chế độ tạm (chưa có tab Users)',
        role: 'Quản lý trực tiếp',
        department: '*'
      }
    };
  }

  let user = findUserRecord_(email || sessionEmail, pin);

  if (!user && (email || sessionEmail)) {
    const checkEmail = email || sessionEmail;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const rowEmail = String(rows[i][0] || '').trim().toLowerCase();
      const rowRoleRaw = String(rows[i][2] || '').trim();
      const rowPin = String(rows[i][4] || '').trim();
      if (rowEmail === checkEmail && !rowPin && rowRoleRaw) {
        const role = mapRole_(rowRoleRaw);
        user = {
          email: rowEmail,
          name: String(rows[i][1] || rowEmail).trim(),
          role,
          department: role === 'HR' ? '*' : String(rows[i][3] || '').trim()
        };
        break;
      }
    }
  }

  if (!user) {
    return { ok: false, error: 'Sai email hoặc mã PIN, hoặc tài khoản chưa có trong tab Users.' };
  }
  return { ok: true, user };
}

function evaluateAndDraft(payload) {
  const p = payload || {};
  const missing = [];
  if (p.kpiTarget == null || p.kpiTarget === '' || p.kpiActual == null || p.kpiActual === '') {
    missing.push('KPI');
  }
  if (p.quality === '' || p.quality == null) missing.push('Chất lượng công việc');
  if (p.timeliness === '' || p.timeliness == null) missing.push('Tiến độ công việc');
  if (p.teamwork === '' || p.teamwork == null) missing.push('Làm việc nhóm');

  if (missing.length > 0) {
    return {
      ok: false,
      status: 'Chưa xếp loại',
      error: `Thiếu dữ liệu bắt buộc: ${missing.join(', ')}. Hệ thống không tính điểm và không gọi AI.`
    };
  }

  const target = Number(p.kpiTarget);
  const actual = Number(p.kpiActual);
  if (Number.isNaN(target) || target <= 0 || Number.isNaN(actual)) {
    return {
      ok: false,
      status: 'Chưa xếp loại',
      error: 'Chỉ tiêu KPI phải lớn hơn 0 và Thực tế KPI phải là số hợp lệ.'
    };
  }

  const kpiRaw = (actual / target) * 100;
  const kpiScore = Number(Math.min(120, Math.max(0, kpiRaw)).toFixed(2));
  const quality = Number(p.quality);
  const timeliness = Number(p.timeliness);
  const teamwork = Number(p.teamwork);

  const totalScore = Number((
    kpiScore * 0.40 +
    quality * 0.25 +
    timeliness * 0.20 +
    teamwork * 0.15
  ).toFixed(2));

  const rating = getRating(totalScore);
  const tone = String(p.tone || 'constructive').trim();
  const department = String(p.department || '').trim();

  const aiResult = generateFeedbackWithAI({
    ...p,
    department,
    tone,
    kpiScore,
    totalScore,
    rating
  });

  const recordId = saveEvaluation({
    ...p,
    department,
    tone,
    kpiTarget: target,
    kpiActual: actual,
    kpiScore,
    quality,
    timeliness,
    teamwork,
    totalScore,
    rating,
    aiFeedback: aiResult.sbiDraft,
    status: 'Chờ duyệt'
  });

  return {
    ok: true,
    recordId,
    status: 'Chờ duyệt',
    kpiScore,
    totalScore,
    rating,
    tone,
    aiFeedback: aiResult.sbiDraft,
    sbiDraft: aiResult.sbiDraft,
    biasCheck: aiResult.biasCheck,
    actionPlan: aiResult.actionPlan,
    okrs: aiResult.okrs,
    idp: aiResult.idp
  };
}

function getRating(score) {
  if (score >= 90) return 'Xuất sắc';
  if (score >= 80) return 'Tốt';
  if (score >= 65) return 'Đạt';
  return 'Cần cải thiện';
}

function rewriteFeedbackTone(input) {
  const data = input || {};
  const tone = String(data.tone || 'constructive').trim();
  const currentDraft = String(data.currentDraft || '').trim();
  const notes = String(data.managerNotes || '').trim();

  if (!currentDraft && !notes) {
    return { ok: false, error: 'Chưa có nội dung phản hồi hoặc ghi chú để viết lại.' };
  }

  const aiResult = callGeminiStructured_({
    mode: 'rewrite_tone',
    employeeName: String(data.employeeName || '').trim(),
    department: String(data.department || '').trim(),
    role: String(data.role || '').trim(),
    tone,
    currentDraft,
    managerNotes: notes
  });

  return {
    ok: true,
    tone,
    sbiDraft: aiResult.sbiDraft,
    biasCheck: aiResult.biasCheck
  };
}

function checkBiasOnly(text) {
  const content = String(text || '').trim();
  if (!content) return { ok: false, error: 'Nội dung trống.' };
  const aiResult = callGeminiStructured_({ mode: 'bias_only', text: content });
  return { ok: true, biasCheck: aiResult.biasCheck };
}

function generateFeedbackWithAI(data) {
  return callGeminiStructured_({
    mode: 'full_review',
    ...data
  });
}

function callGeminiStructured_(contextObj) {
  const apiKey = getGeminiApiKey_();
  const toneGuide = {
    encouraging: 'Khích lệ / Ghi nhận: tích cực, tôn vinh đóng góp, phù hợp khen thưởng hoặc thăng chức.',
    constructive: 'Xây dựng / Khéo léo: giảm gay gắt, tập trung vào giải pháp và hành vi có thể cải thiện.',
    direct_pip: 'Thẳng thắn / Rõ ràng: nhấn mạnh mức độ khẩn cấp, tiêu chuẩn bắt buộc và hệ quả nếu không cải thiện (PIP).'
  };

  const prompt = [
    'Bạn là trợ lý HR nội bộ cho Sao Việt Digital. Chỉ dùng dữ liệu được cung cấp, không suy đoán cá nhân, không tự sửa điểm.',
    'Giữ ngắn gọn, súc tích. Yêu cầu giọng văn: ' + (toneGuide[contextObj.tone] || toneGuide.constructive),
    'Trả về DUY NHẤT JSON hợp lệ (không markdown) theo schema:',
    '{',
    '  "sbiDraft": "Bản phản hồi theo mô hình SBI (Tình huống - Hành vi - Tác động) cho điểm mạnh và điểm cần cải thiện, kèm lộ trình 30-60-90 ngày",',
    '  "biasCheck": {',
    '    "hasRisk": true/false,',
    '    "summary": "Nhận xét ngắn về thiên kiến hoặc cảm xúc tiêu cực quá mức",',
    '    "flaggedPhrases": ["cụm từ nhạy cảm nếu có"],',
    '    "neutralRewrite": "Câu diễn đạt khách quan hơn"',
    '  },',
    '  "actionPlan": ["3 đến 5 hành động cụ thể trong quý tới"],',
    '  "okrs": ["2 đến 3 chỉ số đo lường KPI/OKR"],',
    '  "idp": ["Gợi ý khóa học hoặc kỹ năng cần bổ sung"]',
    '}',
    'Dữ liệu: ' + JSON.stringify(contextObj)
  ].join('\n');

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        temperature: 0.25,
        responseMimeType: 'application/json'
      }
    })
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`Lỗi gọi AI API (HTTP ${code}): ${bodyText}`);
  }

  const json = JSON.parse(bodyText);
  const rawText = json.candidates?.[0]?.content?.parts?.[0]?.text || '';
  const cleaned = rawText.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();

  try {
    const parsed = JSON.parse(cleaned);
    return {
      sbiDraft: String(parsed.sbiDraft || rawText || 'Không nhận được phản hồi từ AI.'),
      biasCheck: {
        hasRisk: Boolean(parsed.biasCheck && parsed.biasCheck.hasRisk),
        summary: String((parsed.biasCheck && parsed.biasCheck.summary) || 'Không phát hiện thiên kiến rõ rệt.'),
        flaggedPhrases: Array.isArray(parsed.biasCheck && parsed.biasCheck.flaggedPhrases) ? parsed.biasCheck.flaggedPhrases : [],
        neutralRewrite: String((parsed.biasCheck && parsed.biasCheck.neutralRewrite) || '')
      },
      actionPlan: Array.isArray(parsed.actionPlan) ? parsed.actionPlan : [],
      okrs: Array.isArray(parsed.okrs) ? parsed.okrs : [],
      idp: Array.isArray(parsed.idp) ? parsed.idp : []
    };
  } catch (e) {
    return {
      sbiDraft: rawText || 'Không nhận được phản hồi từ AI.',
      biasCheck: { hasRisk: false, summary: 'Chưa phân tích được cấu trúc thiên kiến.', flaggedPhrases: [], neutralRewrite: '' },
      actionPlan: [],
      okrs: [],
      idp: []
    };
  }
}

function saveEvaluation(row) {
  const ss = SpreadsheetApp.openById(getSheetId_());
  const sh = ss.getSheetByName('Evaluations');
  if (!sh) throw new Error('Không tìm thấy sheet Evaluations.');

  const id = 'EV-' + Utilities.getUuid().slice(0, 8);
  const createdBy = String(row.userEmail || row.userRole || getSessionEmail_() || 'unknown');
  const toneLabelMap = {
    encouraging: 'Khích lệ / Ghi nhận',
    constructive: 'Xây dựng / Khéo léo',
    direct_pip: 'Thẳng thắn / Rõ ràng'
  };

  sh.appendRow([
    id,
    new Date(),
    row.employeeName,
    row.role,
    row.kpiTarget,
    row.kpiActual,
    row.kpiScore,
    row.quality,
    row.timeliness,
    row.teamwork,
    row.totalScore,
    row.rating,
    row.managerNotes || '',
    row.aiFeedback,
    row.status || 'Chờ duyệt',
    createdBy,
    row.department || '',
    toneLabelMap[row.tone] || row.tone || 'Xây dựng / Khéo léo'
  ]);
  return id;
}

function submitForHrReview(params) {
  const p = params || {};
  const recordId = String(p.recordId || '').trim();
  if (!recordId) return { ok: false, error: 'Thiếu mã đánh giá.' };

  const ss = SpreadsheetApp.openById(getSheetId_());
  const sh = ss.getSheetByName('Evaluations');
  if (!sh) return { ok: false, error: 'Không tìm thấy sheet Evaluations.' };

  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === recordId) {
      if (p.draftFeedback != null) {
        sh.getRange(i + 1, 14).setValue(String(p.draftFeedback));
      }
      sh.getRange(i + 1, 15).setValue('Chờ duyệt');
      return { ok: true, recordId, status: 'Chờ duyệt' };
    }
  }
  return { ok: false, error: 'Không tìm thấy mã ' + recordId };
}

function updateEvaluationApproval(params) {
  const p = params || {};
  const recordId = String(p.recordId || '').trim();
  const actorRole = String(p.actorRole || '').trim();

  if (actorRole !== 'HR') {
    return { ok: false, error: 'Chỉ vai trò HR mới có quyền phê duyệt cuối và mở khóa báo cáo.' };
  }
  if (!recordId) return { ok: false, error: 'Thiếu mã đánh giá.' };

  if (getUsersSheet_() && (p.authEmail || p.authPin)) {
    const authUser = findUserRecord_(p.authEmail, p.authPin);
    if (!authUser || authUser.role !== 'HR') {
      return { ok: false, error: 'Xác thực HR không hợp lệ.' };
    }
  }

  const ss = SpreadsheetApp.openById(getSheetId_());
  const sh = ss.getSheetByName('Evaluations');
  if (!sh) return { ok: false, error: 'Không tìm thấy sheet Evaluations.' };

  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === recordId) {
      if (p.finalFeedback != null && String(p.finalFeedback).trim() !== '') {
        sh.getRange(i + 1, 14).setValue(String(p.finalFeedback));
      }
      sh.getRange(i + 1, 15).setValue('Đã duyệt');
      return { ok: true, recordId, status: 'Đã duyệt', reportUnlocked: true };
    }
  }
  return { ok: false, error: 'Không tìm thấy mã ' + recordId };
}

function getEvaluationsForHr() {
  const ss = SpreadsheetApp.openById(getSheetId_());
  const sh = ss.getSheetByName('Evaluations');
  if (!sh) return [];

  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return [];

  return rows.slice(1)
    .filter(r => r[0])
    .map(r => ({
      recordId: String(r[0] || ''),
      timestamp: r[1] ? new Date(r[1]).toISOString() : '',
      employeeName: String(r[2] || ''),
      role: String(r[3] || ''),
      kpiTarget: r[4],
      kpiActual: r[5],
      kpiScore: Number(r[6] || 0),
      quality: Number(r[7] || 0),
      timeliness: Number(r[8] || 0),
      teamwork: Number(r[9] || 0),
      totalScore: Number(r[10] || 0),
      rating: String(r[11] || ''),
      managerNotes: String(r[12] || ''),
      aiFeedback: String(r[13] || ''),
      status: String(r[14] || 'Chờ duyệt'),
      createdBy: String(r[15] || ''),
      department: String(r[16] || ''),
      tone: String(r[17] || '')
    }))
    .reverse();
}

function getEvaluationsForHrAuth(auth) {
  const u = auth || {};
  if (u.role !== 'HR') {
    return { ok: false, error: 'Chỉ HR mới được xem toàn bộ bảng theo dõi Evaluations.', rows: [] };
  }
  return { ok: true, rows: getEvaluationsForHr() };
}

function getEvaluationById(recordId) {
  const id = String(recordId || '').trim();
  if (!id) return { ok: false, error: 'Thiếu mã đánh giá.' };
  const record = getEvaluationsForHr().find(r => r.recordId === id);
  if (!record) return { ok: false, error: 'Không tìm thấy mã ' + id };
  return { ok: true, record };
}

function clearEmployeesCache() {
  CacheService.getScriptCache().remove(CACHE_EMPLOYEES_KEY);
  return { ok: true };
}

function getEmployees() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_EMPLOYEES_KEY);
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    } catch (e) {}
  }

  const ss = SpreadsheetApp.openById(getSheetId_());
  const sh = ss.getSheetByName('Employees');
  if (!sh) return [];

  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const list = rows.slice(1)
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0] || '').trim(),
      name: String(r[1] || '').trim(),
      department: String(r[2] || '').trim(),
      role: String(r[3] || '').trim(),
      kpiTarget: r[4] !== '' && r[4] != null ? Number(r[4]) : ''
    }));

  if (list.length > 0) {
    try {
      cache.put(CACHE_EMPLOYEES_KEY, JSON.stringify(list), 21600);
    } catch (e) {}
  }
  return list;
}

function getEmployeesForUser(auth) {
  const all = getEmployees();
  const u = auth || {};
  const role = String(u.role || '').trim();
  const deptNorm = normalizeDept_(u.department);

  if (role === 'HR' || !deptNorm || deptNorm === '*') {
    return all;
  }
  return all.filter(e => normalizeDept_(e.department) === deptNorm);
}
