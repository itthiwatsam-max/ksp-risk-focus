/**
 * Vercel Serverless Function: /api/ai-inspect
 * AI Vision Equipment Safety Inspector powered by Google Gemini Vision API
 *
 * Features:
 * 1. Analyzes 1 or more equipment photos against the exact checklist questions for any of the 28 equipment types.
 * 2. Injects factory-specific learning cases (from Google Sheet tab "AI_Knowledge_Base") so accuracy improves over time.
 * 3. Returns structured JSON: detected equipment code (OCR), per-question Safe/Unsafe/N/A with confidence & visual reason,
 *    manual-check flags for non-visual items (e.g., sound, vibration, brake feel), and Thai safety recommendations.
 *
 * Environment Variable on Vercel:
 * - GEMINI_API_KEY : Your Google AI Studio API Key (or pass clientApiKey in request body / x-gemini-api-key header)
 * - GEMINI_MODEL   : Optional model override (default: gemini-2.5-flash)
 */

const DEFAULT_MODEL = process.env.GEMINI_MODEL || 'gemini-3.5-flash-lite';
const FALLBACK_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.5-flash', 'gemini-2.5-flash'];

function extractBase64Parts(dataUrl) {
    if (!dataUrl || typeof dataUrl !== 'string') return null;
    const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (match) {
        return { mimeType: match[1], data: match[2] };
    }
    if (dataUrl.length > 100 && !dataUrl.startsWith('http')) {
        return { mimeType: 'image/jpeg', data: dataUrl };
    }
    return null;
}

module.exports = async function handler(req, res) {
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type, x-gemini-api-key');

    if (req.method === 'OPTIONS') {
        return res.status(200).end();
    }

    // GET /api/ai-inspect?action=status -> Check if server GEMINI_API_KEY is configured
    if (req.method === 'GET') {
        return res.status(200).json({
            ok: true,
            serverConfigured: Boolean(process.env.GEMINI_API_KEY),
            model: DEFAULT_MODEL
        });
    }

    if (req.method !== 'POST') {
        return res.status(405).json({ ok: false, error: 'Method Not Allowed' });
    }

    try {
        const body = req.body || {};
        const apiKey = process.env.GEMINI_API_KEY || req.headers['x-gemini-api-key'] || body.apiKey || '';

        if (!apiKey) {
            return res.status(401).json({
                ok: false,
                error: 'NO_GEMINI_API_KEY',
                message: 'ยังไม่ได้ตั้งค่า Gemini API Key (กรุณาใส่ในหน้าตั้งค่า AI หรือตั้งค่า GEMINI_API_KEY บน Vercel)'
            });
        }

        const equipmentName = String(body.equipmentName || 'อุปกรณ์ความปลอดภัย');
        const questions = Array.isArray(body.questions) ? body.questions : [];
        const images = Array.isArray(body.images) ? body.images : (body.image ? [body.image] : []);
        const knowledgeCases = Array.isArray(body.knowledgeCases) ? body.knowledgeCases : [];

        if (images.length === 0) {
            return res.status(400).json({ ok: false, error: 'NO_IMAGE', message: 'กรุณาถ่ายหรืออัปโหลดรูปภาพอุปกรณ์อย่างน้อย 1 รูป' });
        }

        const imageParts = images
            .slice(0, 4)
            .map(extractBase64Parts)
            .filter(Boolean)
            .map(img => ({
                inlineData: {
                    mimeType: img.mimeType,
                    data: img.data
                }
            }));

        if (imageParts.length === 0) {
            return res.status(400).json({ ok: false, error: 'INVALID_IMAGE', message: 'รูปแบบรูปภาพไม่ถูกต้อง' });
        }

        const checklistText = questions.map((q, idx) =>
            `${idx + 1}. [key="${q.internalName}"] ${q.title}`
        ).join('\n');

        let knowledgePrompt = '';
        if (knowledgeCases.length > 0) {
            const rulesList = knowledgeCases.slice(0, 12).map((k, idx) =>
                `- เคส #${idx + 1} (${k.equipmentName || equipmentName} | ข้อ: ${k.questionTitle || k.questionKey || 'ทั่วไป'}): AI เคยประเมิน "${k.aiAnswer || '-'}" -> เจ้าหน้าที่ Safety ยืนยันคำตอบที่ถูกต้องคือ "${k.humanAnswer}" เหตุผล/เกณฑ์โรงงาน: ${k.reason || '-'}`
            ).join('\n');
            knowledgePrompt = `\n\n[คลังความรู้และเกณฑ์การตัดสินจริงของทีม Safety โรงงานน้ำตาลเกษตรผล (KSP) — ให้ยึดถือเป็นเกณฑ์อ้างอิงสำคัญ]\n${rulesList}\n`;
        }

        const systemPrompt = `คุณคือผู้เชี่ยวชาญด้านความปลอดภัยอุตสาหกรรม (Safety Officer AI) ของบริษัท น้ำตาลเกษตรผล จำกัด (KSP)
หน้าที่ของคุณคือวิเคราะห์ภาพถ่ายอุปกรณ์ "${equipmentName}" เพื่อช่วยประเมินเช็คลิสต์ความปลอดภัยก่อนใช้งาน (Pre-Use Inspection)

รายการหัวข้อเช็คลิสต์ที่ต้องประเมิน:
${checklistText}
${knowledgePrompt}
หลักเกณฑ์การประเมินสำคัญ:
1. ตรวจสอบจากภาพถ่ายจริงอย่างละเอียด ซื่อสัตย์ และเข้มงวดด้านความปลอดภัย
2. หากเห็นความชำรุด รอยแตก สนิมผุกร่อน สายไฟเปลือย ขาดการ์ดป้องกัน ไม่มี Safety Latch ยางฉีกขาด น้ำมันรั่ว หรือผิดมาตรฐาน -> ตอบ "Unsafe" และระบุจุดที่พบชัดเจนเป็นภาษาไทย
3. หากเห็นชิ้นส่วนในภาพชัดเจนและอยู่ในสภาพสมบูรณ์ปลอดภัย -> ตอบ "Safe"
4. หากข้อใดไม่สามารถตรวจสอบได้จากภาพนิ่ง (เช่น เสียงและการสั่นสะเทือน, ประสิทธิภาพเบรก/คลัตช์, การดึงโซ่ติดขัด, หรือมุมกล้องไม่เห็นจุดนั้น) -> ให้ตั้งค่า "needsManualCheck": true, ตอบ "Safe" ชั่วคราว (หรือ "N/A" ถ้าไม่เกี่ยวข้อง) และเขียนเหตุผลว่า "ตรวจจากภาพนิ่งไม่ได้/ไม่เห็นมุมนี้ กรุณาตรวจสอบหน้างานด้วยตนเอง"
5. หากมองเห็นรหัสอุปกรณ์ ป้าย Tag หรือเลขทะเบียนบนตัวอุปกรณ์ (เช่น ML3-001, CS-011, 70-1234) ให้ดึงใส่ในฟิลด์ "detectedCode" (ถ้าไม่เห็นให้ใส่ค่าว่าง "")
6. ตอบกลับเป็น JSON เท่านั้นตามโครงสร้างด้านล่าง (ห้ามมีข้อความอื่นนอก JSON):

{
  "detectedEquipment": "ชื่ออุปกรณ์ที่มองเห็นในภาพ (ภาษาไทย)",
  "matchesSelectedEquipment": true,
  "detectedCode": "",
  "overallResult": "ผ่าน หรือ ไม่ผ่าน",
  "riskLevel": "LOW หรือ MEDIUM หรือ HIGH",
  "summary": "สรุปผลการตรวจจากภาพแบบกระชับ 1-2 ประโยค (ภาษาไทย)",
  "recommendedAction": "ข้อเสนอแนะแก้ไขปรับปรุง (ถ้าผ่านหมดให้ระบุคำแนะนำดูแลรักษาสั้นๆ หรือเว้นว่าง)",
  "items": [
    {
      "internalName": "key ของข้อคำถามให้ตรงกับที่ส่งไปทุกตัวอักษร",
      "answer": "Safe หรือ Unsafe หรือ N/A",
      "confidence": 85,
      "needsManualCheck": false,
      "reason": "อธิบายสิ่งที่เห็นในภาพสั้นๆ กระชับ (ภาษาไทย)"
    }
  ]
}`;

        const modelsToTry = [DEFAULT_MODEL, ...FALLBACK_MODELS.filter(m => m !== DEFAULT_MODEL)];
        let geminiRes = null;
        let rawResp = null;
        let usedModel = DEFAULT_MODEL;

        for (const modelName of modelsToTry) {
            usedModel = modelName;
            const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${encodeURIComponent(apiKey)}`;

            geminiRes = await fetch(endpoint, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    contents: [
                        {
                            role: 'user',
                            parts: [
                                { text: systemPrompt },
                                ...imageParts
                            ]
                        }
                    ],
                    generationConfig: {
                        temperature: 0.2,
                        responseMimeType: 'application/json'
                    }
                })
            });

            rawResp = await geminiRes.json().catch(() => ({}));
            if (geminiRes.ok) {
                break;
            }
            const errMsgLower = String(rawResp?.error?.message || '').toLowerCase();
            // Retry next fallback model only if the model is unavailable/not found
            if (geminiRes.status !== 404 && !errMsgLower.includes('no longer available') && !errMsgLower.includes('not found')) {
                break;
            }
        }

        if (!geminiRes || !geminiRes.ok) {
            const errMsg = rawResp?.error?.message || `Gemini API Error (${geminiRes ? geminiRes.status : 500})`;
            return res.status(geminiRes ? geminiRes.status : 500).json({
                ok: false,
                error: 'GEMINI_API_ERROR',
                message: errMsg
            });
        }

        const candidateText = rawResp?.candidates?.[0]?.content?.parts?.[0]?.text || '';
        let parsed = null;
        try {
            const cleaned = candidateText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
            parsed = JSON.parse(cleaned);
        } catch (parseErr) {
            return res.status(502).json({
                ok: false,
                error: 'INVALID_AI_JSON',
                message: 'AI ตอบกลับไม่เป็นรูปแบบ JSON',
                raw: candidateText.slice(0, 500)
            });
        }

        return res.status(200).json({
            ok: true,
            model: usedModel,
            usedKnowledgeCount: knowledgeCases.length,
            analysis: parsed
        });
    } catch (err) {
        return res.status(500).json({
            ok: false,
            error: 'INTERNAL_ERROR',
            message: err.message
        });
    }
};
