<!DOCTYPE html>
<html lang="th">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>KSP Risk Focus — SharePoint Data Importer</title>
    <link href="https://fonts.googleapis.com/css2?family=Prompt:wght@400;600;700&display=swap" rel="stylesheet">
    <style>
        * { box-sizing: border-box; font-family: 'Prompt', sans-serif; }
        body {
            margin: 0;
            padding: 24px;
            background: linear-gradient(135deg, #e6f9f2 0%, #f5f7fb 60%, #eaf5fc 100%);
            min-height: 100vh;
            color: #1e293b;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .card {
            background: #ffffff;
            border-radius: 28px;
            max-width: 720px;
            width: 100%;
            padding: 28px;
            box-shadow: 0 20px 50px -15px rgba(15, 23, 42, 0.14);
            border: 1px solid #e2e8f0;
        }
        h1 { margin: 0 0 6px; font-size: 22px; color: #0f172a; }
        .sub { margin: 0 0 20px; font-size: 13px; color: #64748b; }
        .btn-row { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 18px; }
        @media (max-width: 600px) { .btn-row { grid-template-columns: 1fr; } }
        button {
            border: none;
            border-radius: 16px;
            padding: 14px 18px;
            font-size: 14px;
            font-weight: 700;
            cursor: pointer;
            transition: transform 0.12s ease, opacity 0.15s ease;
        }
        button:active { transform: scale(0.98); }
        button:disabled { opacity: 0.5; cursor: not-allowed; }
        .btn-primary {
            background: linear-gradient(135deg, #38c998 0%, #1fa97c 100%);
            color: #ffffff;
            box-shadow: 0 10px 24px -6px rgba(31, 169, 124, 0.45);
        }
        .btn-secondary {
            background: linear-gradient(135deg, #ffaa6b 0%, #f78839 100%);
            color: #ffffff;
            box-shadow: 0 10px 24px -6px rgba(247, 136, 57, 0.4);
        }
        .stats {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 10px;
            margin-bottom: 16px;
        }
        .stat-box {
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 16px;
            padding: 12px;
            text-align: center;
        }
        .stat-val { font-size: 22px; font-weight: 700; color: #1fa97c; }
        .stat-lbl { font-size: 11px; color: #64748b; }
        .log {
            background: #0f172a;
            color: #e2e8f0;
            border-radius: 16px;
            padding: 14px;
            height: 290px;
            overflow-y: auto;
            font-family: Consolas, monospace;
            font-size: 12px;
            line-height: 1.55;
            white-space: pre-wrap;
        }
        .progress-bar {
            height: 10px;
            background: #e2e8f0;
            border-radius: 999px;
            overflow: hidden;
            margin-bottom: 14px;
        }
        .progress-fill {
            height: 100%;
            width: 0%;
            background: linear-gradient(90deg, #38c998, #1fa97c);
            transition: width 0.25s ease;
        }
    </style>
</head>
<body>
    <div class="card">
        <h1>🔄 ตัวดึงข้อมูล SharePoint Risk Focus -> Web App</h1>
        <p class="sub">ดึงรายการตรวจอุปกรณ์ทั้งหมดจาก <strong>kpsugar.sharepoint.com/sites/SafetySection</strong> โดยไม่ต้องใช้ Console หรือ Client ID</p>

        <div class="stats">
            <div class="stat-box">
                <div class="stat-val" id="statLists">0</div>
                <div class="stat-lbl">ตารางอุปกรณ์ที่พบ</div>
            </div>
            <div class="stat-box">
                <div class="stat-val" id="statItems">0</div>
                <div class="stat-lbl">รายการตรวจทั้งหมด</div>
            </div>
            <div class="stat-box">
                <div class="stat-val" id="statSynced">0</div>
                <div class="stat-lbl">อัปเดตเข้า Google Sheet</div>
            </div>
        </div>

        <div class="progress-bar"><div class="progress-fill" id="progressFill"></div></div>

        <div class="btn-row">
            <button id="btnExportJson" class="btn-primary" onclick="runExportJson()">
                📥 1. ดาวน์โหลดข้อมูลทั้งหมดเป็น JSON
            </button>
            <button id="btnSyncSheets" class="btn-secondary" onclick="runSyncToGoogleSheets()">
                🚀 2. ดึงและอัปเดตขึ้น Google Sheet ทันที
            </button>
        </div>

        <div class="log" id="logBox">พร้อมทำงาน! แนะนำกดปุ่มสีเขียว "1. ดาวน์โหลดข้อมูลทั้งหมดเป็น JSON" หรือปุ่มสีส้ม "2. ดึงและอัปเดตขึ้น Google Sheet ทันที" ได้เลยครับ</div>
    </div>

    <script>
        const SITE_URL = "https://kpsugar.sharepoint.com/sites/SafetySection";
        const GOOGLE_SHEETS_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbz8_USD8_WKBK5vEYE5o2Q-3ScHDqCgxBqcnuTLYnTMfAm7z6Y3NP7sw64ZQDPCAsNw/exec";

        const SHORT_NAME_MAP = {
            "รายการตรวจสลิง": "สลิงลวด",
            "รายการตรวจสลิงลวด": "สลิงลวด",
            "Webbing Sling": "สลิงผ้า",
            "รายการตรวจสลิงผ้า": "สลิงผ้า",
            "รายการตรวจสเก็น": "สเก็น",
            "รายการตรวจรอกโยก": "รอกโยก",
            "รายการตรวจรอกสาว": "รอกสาว",
            "รายการตรวจแคลมป์ยกแผ่นเหล็ก": "แคลมป์ยก",
            "รายการตรวจแคลมป์ยก": "แคลมป์ยก",
            "รายการตรวจตู้เชื่อม": "ตู้เชื่อม",
            "รายการตรวจสว่าน": "สว่าน",
            "รายการตรวจหินเจียร": "หินเจียร",
            "รายการตรวจไฟเบอร์": "ไฟเบอร์",
            "รายการตรวจเครื่องแยงจุ๊บ": "เครื่องแยงจุ๊บ",
            "รายการตรวจชุดตัดแก๊ส": "ชุดตัดแก๊ส",
            "รายการตรวจเข็มขัดนิรภัย": "เข็มขัดนิรภัย",
            "รายการตรวจเครนเหนือศีรษะ": "เครนเหนือศีรษะ",
            "รายการตรวจเครื่องกว้าน": "เครื่องกว้าน",
            "รายการตรวจเลื่อยไฟฟ้า": "เลื่อยไฟฟ้า",
            "รายการตรวจเครื่องเป่าลม": "เครื่องเป่าลม",
            "รายการตรวจปลั๊กไฟ สายไฟ": "ปลั๊กไฟ สายไฟ",
            "รายการตรวจพัดลม": "พัดลม",
            "รายการตรวจนั่งร้าน": "นั่งร้าน",
            "รายการตรวจบันได": "บันได",
            "รายการตรวจรถลากพาเลท": "รถลากพาเลท",
            "รายการตรวจรถโฟล์คลิฟท์": "รถโฟล์คลิฟท์",
            "รายการตรวจจุดหมุน ป้ายเตือน": "จุดหมุน ป้ายเตือน",
            "รายการตรวจชุดดับเพลิง": "ชุดดับเพลิง"
        };

        function log(msg) {
            const box = document.getElementById("logBox");
            box.textContent += "\n" + msg;
            box.scrollTop = box.scrollHeight;
        }

        function setProgress(pct) {
            document.getElementById("progressFill").style.width = Math.min(100, Math.max(0, pct)) + "%";
        }

        function setButtonsDisabled(flag) {
            document.getElementById("btnExportJson").disabled = flag;
            document.getElementById("btnSyncSheets").disabled = flag;
        }

        async function fetchAllSharePointData() {
            const headers = { "Accept": "application/json;odata=nometadata" };
            log("🔍 กำลังดึงรายชื่อตารางทั้งหมดจาก " + SITE_URL + " ...");

            const listsRes = await fetch(SITE_URL + "/_api/web/lists?$filter=Hidden eq false and BaseTemplate eq 100", {
                headers,
                credentials: "include"
            });
            if (!listsRes.ok) {
                throw new Error("ไม่สามารถอ่าน SharePoint ได้ (HTTP " + listsRes.status + ") — กรุณาเปิดไฟล์นี้จากหน้า SharePoint SiteAssets ที่ล็อกอินแล้ว");
            }

            const allLists = (await listsRes.json()).value || [];
            const targetLists = allLists.filter(l =>
                l.Title.includes("รายการตรวจ") || l.Title.toLowerCase().includes("sling")
            );

            document.getElementById("statLists").textContent = targetLists.length;
            log("📋 พบตารางตรวจอุปกรณ์ทั้งหมด " + targetLists.length + " ตาราง");

            const result = {
                siteUrl: SITE_URL,
                exportedAt: new Date().toISOString(),
                totalLists: targetLists.length,
                totalItems: 0,
                lists: []
            };

            for (let i = 0; i < targetLists.length; i++) {
                const list = targetLists[i];
                setProgress(Math.round(((i + 1) / targetLists.length) * 50));

                // Fetch field metadata to know question titles
                const fRes = await fetch(`${SITE_URL}/_api/web/lists(guid'${list.Id}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`, {
                    headers,
                    credentials: "include"
                });
                const fields = fRes.ok ? ((await fRes.json()).value || []) : [];

                let items = [];
                let nextUrl = `${SITE_URL}/_api/web/lists(guid'${list.Id}')/items?$top=500&$expand=AttachmentFiles`;
                while (nextUrl) {
                    const iRes = await fetch(nextUrl, { headers, credentials: "include" });
                    const iData = await iRes.json();
                    if (Array.isArray(iData.value)) items = items.concat(iData.value);
                    nextUrl = iData["odata.nextLink"] || null;
                }

                result.totalItems += items.length;
                document.getElementById("statItems").textContent = result.totalItems;
                log(`  ✅ ${list.Title}: ${items.length} รายการ`);

                result.lists.push({
                    listName: list.Title,
                    shortName: SHORT_NAME_MAP[list.Title] || list.Title.replace(/^รายการตรวจ/, "").trim(),
                    listId: list.Id,
                    itemCount: items.length,
                    fields: fields.map(f => ({ title: f.Title, internalName: f.InternalName, type: f.TypeAsString })),
                    items
                });
            }

            return result;
        }

        async function runExportJson() {
            setButtonsDisabled(true);
            document.getElementById("logBox").textContent = "⏳ เริ่มดึงข้อมูลจาก SharePoint...";
            setProgress(5);
            try {
                const data = await fetchAllSharePointData();
                setProgress(100);
                const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
                const a = document.createElement("a");
                a.href = URL.createObjectURL(blob);
                a.download = "SharePoint_RiskFocus_AllItems.json";
                a.click();
                log(`\n🎉 สำเร็จ! ดาวน์โหลดไฟล์ SharePoint_RiskFocus_AllItems.json เรียบร้อย (${data.totalLists} ตาราง, ${data.totalItems} รายการ)`);
            } catch (err) {
                log("❌ เกิดข้อผิดพลาด: " + err.message);
            } finally {
                setButtonsDisabled(false);
            }
        }

        function readOData(item, internalName) {
            if (!item || !internalName) return null;
            if (item[internalName] !== undefined) return item[internalName];
            const oKey = internalName.startsWith("_") ? ("OData_" + internalName) : internalName;
            return item[oKey] !== undefined ? item[oKey] : null;
        }

        async function runSyncToGoogleSheets() {
            setButtonsDisabled(true);
            document.getElementById("logBox").textContent = "⏳ เริ่มดึงข้อมูลจาก SharePoint เพื่อซิงค์เข้า Google Sheet...";
            setProgress(5);
            try {
                const data = await fetchAllSharePointData();
                log("\n☁️ กำลังตรวจสอบรายการเดิมใน Google Sheet เพื่อป้องกันข้อมูลซ้ำ...");

                const existingRes = await fetch(GOOGLE_SHEETS_WEBAPP_URL + "?action=LOAD_ALL", { redirect: "follow" });
                const existingData = JSON.parse(await existingRes.text());
                const existingIds = new Set((existingData.allRecords || []).map(r => String(r.RecordID || r.ID || "")));
                log(`ℹ️ พบรายการที่มีอยู่แล้วใน Google Sheet: ${existingIds.size} รายการ`);

                let synced = 0;
                let skipped = 0;
                let processed = 0;
                const totalToProcess = Math.max(1, data.totalItems);

                for (const list of data.lists) {
                    const qFields = list.fields.filter(f =>
                        f.type === "Choice" &&
                        !["Department", "Deparment", "InspectorName"].includes(f.internalName) &&
                        !f.title.includes("สรุปผล")
                    );
                    const resultField = list.fields.find(f => f.title.includes("สรุปผล"));
                    const remarkField = list.fields.find(f => f.title.includes("ข้อเสนอแนะ"));
                    const contractorField = list.fields.find(f => f.title.includes("ชื่อบริษัท"));
                    const completedField = list.fields.find(f => f.title.includes("วันที่ดำเนินการเสร็จ"));

                    for (const item of list.items) {
                        processed++;
                        setProgress(50 + Math.round((processed / totalToProcess) * 50));

                        const spRecordId = `SP-${list.listId.slice(0, 8)}-${item.ID || item.Id}`;
                        if (existingIds.has(spRecordId)) {
                            skipped++;
                            continue;
                        }

                        const answers = {};
                        let hasUnsafe = false;
                        qFields.forEach(qf => {
                            const val = readOData(item, qf.internalName) || "Safe";
                            answers[qf.internalName] = val;
                            if (val === "Unsafe" || val === "ไม่ผ่าน" || val === "ผิดปกติ") hasUnsafe = true;
                        });

                        const rawRes = resultField ? readOData(item, resultField.internalName) : "";
                        const overallResult = rawRes || (hasUnsafe ? "ไม่ผ่าน" : "ผ่าน");

                        const reqBody = {
                            action: "updateItem",
                            recordId: spRecordId,
                            itemId: spRecordId,
                            listId: list.listId,
                            listName: list.listName,
                            equipmentShortName: list.shortName,
                            meta: {
                                title: item.Title || "",
                                department: item.Department || item.Deparment || "",
                                contractor: contractorField ? (readOData(item, contractorField.internalName) || "") : "",
                                inspectionDate: item.InspectionDate || item.Created || new Date().toISOString(),
                                inspectorName: item.InspectorName || "",
                                overallResult: overallResult,
                                remark: remarkField ? (readOData(item, remarkField.internalName) || "") : "",
                                completedDate: completedField ? (readOData(item, completedField.internalName) || "") : ""
                            },
                            questions: qFields.map(q => ({ internalName: q.internalName, title: q.title })),
                            answers,
                            photos: {},
                            payload: item
                        };

                        const postRes = await fetch(GOOGLE_SHEETS_WEBAPP_URL, {
                            method: "POST",
                            headers: { "Content-Type": "text/plain;charset=utf-8" },
                            redirect: "follow",
                            body: JSON.stringify(reqBody)
                        });
                        const postJson = JSON.parse(await postRes.text());
                        if (postJson && postJson.ok) {
                            synced++;
                            document.getElementById("statSynced").textContent = synced;
                        }
                    }
                    log(`  ☁️ ซิงค์หมวด ${list.shortName} เสร็จสิ้น (รวมส่งแล้ว ${synced}, ข้ามซ้ำ ${skipped})`);
                }

                setProgress(100);
                log(`\n🎉 ซิงค์ข้อมูลจาก SharePoint -> Google Sheet เสร็จสมบูรณ์! เพิ่มใหม่ ${synced} รายการ (ข้ามรายการซ้ำ ${skipped} รายการ)`);
                log("👉 ตอนนี้เปิดหน้าเว็บ https://ksp-risk-focus-app.vercel.app/ แล้วกดรีเฟรช ข้อมูลทั้งหมดจะขึ้นทันที!");
            } catch (err) {
                log("❌ เกิดข้อผิดพลาด: " + err.message);
            } finally {
                setButtonsDisabled(false);
            }
        }
    </script>
</body>
</html>
