<!DOCTYPE html>
<html lang="th">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
    <title>App_Risk Focus | KSP Safety Section</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <script src="https://cdn.tailwindcss.com"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css" />
    <!-- MSAL.js for Microsoft 365 / SharePoint Login on Vercel -->
    <script src="https://alcdn.msauth.net/browser/2.38.0/js/msal-browser.min.js"></script>
    <style>
        :root {
            --pa-navy: #002575;
            --pa-amber: #FFBF00;
            --pa-green: #36B04B;
            --pa-green-border: #2D953F;
            --pa-orange: #F65810;
            --pa-orange-border: #D14A0D;
            --pa-purple: #742774;
            --pa-blue-label: #1c3d72;
        }
        body {
            font-family: 'Prompt', sans-serif;
            background-color: #2c2c2c;
            margin: 0;
            padding: 0;
            color: #1e293b;
        }
        /* Power Apps Phone Canvas Container */
        .pa-canvas-wrapper {
            min-height: 100vh;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: flex-start;
        }
        .pa-phone-frame {
            width: 100%;
            max-width: 480px;
            min-height: calc(100vh - 48px);
            background-color: var(--pa-navy);
            box-shadow: 0 20px 50px rgba(0, 0, 0, 0.5);
            display: flex;
            flex-direction: column;
            position: relative;
            overflow-x: hidden;
        }
        .pa-wide-mode .pa-phone-frame {
            max-width: 1120px;
        }
        .pa-btn-green {
            background-color: var(--pa-green);
            border: 2px solid var(--pa-green-border);
            border-radius: 10px;
            color: #ffffff;
            font-weight: 600;
            transition: all 0.15s ease;
        }
        .pa-btn-green:hover {
            filter: brightness(1.07);
            transform: translateY(-1px);
        }
        .pa-btn-orange {
            background-color: var(--pa-orange);
            border: 2px solid var(--pa-orange-border);
            border-radius: 10px;
            color: #ffffff;
            font-weight: 600;
            transition: all 0.15s ease;
        }
        .pa-btn-orange:hover {
            filter: brightness(1.08);
            transform: translateY(-1px);
        }
        .pa-btn-home {
            background-color: var(--pa-amber);
            color: #ffffff;
            font-weight: 700;
            border-radius: 10px;
            padding: 8px 28px;
            letter-spacing: 0.5px;
            box-shadow: 0 4px 12px rgba(255, 191, 0, 0.35);
            transition: all 0.15s ease;
        }
        .pa-btn-home:hover {
            filter: brightness(1.05);
            transform: scale(1.03);
        }
        .pa-input {
            width: 100%;
            border: 1.5px solid #2b579a;
            padding: 9px 12px;
            font-size: 14px;
            color: #0f172a;
            background-color: #ffffff;
            outline: none;
        }
        .pa-input:focus {
            border-color: #004e8c;
            box-shadow: 0 0 0 2px rgba(43, 87, 154, 0.2);
        }
        .pa-label {
            color: var(--pa-blue-label);
            font-weight: 600;
            font-size: 13.5px;
            margin-bottom: 4px;
            display: block;
        }
        .pa-select-wrapper {
            position: relative;
            display: flex;
        }
        .pa-select-icon {
            background-color: #2b579a;
            color: white;
            width: 38px;
            display: flex;
            align-items: center;
            justify-content: center;
            pointer-events: none;
            position: absolute;
            right: 0;
            top: 0;
            bottom: 0;
        }
    </style>
</head>
<body>

    <!-- Top Power Apps Player Bar -->
    <div class="w-full h-12 bg-[#1b1a19] text-white px-4 flex items-center justify-between text-xs border-b border-white/10 sticky top-0 z-50">
        <div class="flex items-center gap-3">
            <button onclick="app.navigate('home')" class="flex items-center gap-2 hover:text-amber-400 transition">
                <i class="fa-solid fa-grip text-base text-slate-300"></i>
                <span class="font-semibold text-sm">Power Apps | App_Risk Focus</span>
            </button>
            <span id="connStatusPill" class="px-2.5 py-0.5 rounded-full text-[11px] bg-emerald-500/20 text-emerald-300 border border-emerald-400/30">
                SafetySection DB
            </span>
        </div>

        <div class="flex items-center gap-2">
            <button onclick="app.toggleWideMode()" title="สลับมุมมอง มือถือ / เต็มจอ" class="px-2.5 py-1 rounded bg-white/10 hover:bg-white/20 text-slate-200 transition flex items-center gap-1.5">
                <i class="fa-solid fa-mobile-screen-button" id="layoutToggleIcon"></i>
                <span class="hidden sm:inline" id="layoutToggleText">มุมมองมือถือ</span>
            </button>
            <button onclick="app.openAuthModal()" class="px-2.5 py-1 rounded bg-sky-600 hover:bg-sky-500 text-white font-medium transition flex items-center gap-1.5">
                <i class="fa-solid fa-link"></i>
                <span id="authBtnLabel">ตั้งค่าเชื่อมต่อ SharePoint</span>
            </button>
        </div>
    </div>

    <!-- Main Canvas Wrapper -->
    <div class="pa-canvas-wrapper" id="canvasWrapper">
        <div class="pa-phone-frame" id="phoneFrame">

            <!-- ==================== SCREEN 1: HOME (เมนูหน้าหลัก) ==================== -->
            <div id="screen-home" class="flex-1 flex flex-col justify-between bg-[#002575] text-white">
                <div>
                    <!-- Amber Header Bar (#FFBF00) -->
                    <div class="bg-[#FFBF00] px-4 py-3 flex items-center justify-between shadow-md">
                        <div class="w-8"></div>
                        <div class="flex items-center gap-2.5">
                            <i class="fa-solid fa-house-chimney text-2xl text-white drop-shadow-sm"></i>
                            <h1 class="text-xl font-bold text-white tracking-wide drop-shadow-sm">เมนูหน้าหลัก</h1>
                        </div>
                        <button onclick="app.toggleExtraEquipment()" title="ดูอุปกรณ์ทั้งหมด 25 รายการ" class="w-8 h-8 rounded-full border-2 border-white flex items-center justify-center text-white hover:bg-white/20 transition">
                            <i class="fa-solid fa-chevron-right text-sm"></i>
                        </button>
                    </div>

                    <!-- Sub-header Links -->
                    <div class="px-4 pt-3 pb-2 space-y-2 text-sm">
                        <div class="flex items-center gap-2.5">
                            <i class="fa-solid fa-file-export text-lg text-white"></i>
                            <span class="font-medium">: คู่มือการตรวจสอบอุปกรณ์</span>
                            <button onclick="app.navigate('manuals')" class="pa-btn-orange px-3.5 py-1 text-xs shadow">
                                คลิกที่นี่
                            </button>
                        </div>
                        <div class="flex items-center justify-between">
                            <div class="flex items-center gap-2.5">
                                <i class="fa-solid fa-thumbtack text-base text-white -rotate-45"></i>
                                <span class="font-medium">: รายการตรวจอุปกรณ์ก่อนเริ่มงาน คลิกด้านล่าง</span>
                            </div>
                        </div>
                    </div>

                    <!-- Filter Tabs: 12 Primary vs All 25 Lists -->
                    <div class="px-4 pb-2 flex items-center gap-2">
                        <button onclick="app.setHomeMode('PRIMARY12')" id="homeTab12" class="px-3 py-1 rounded-full text-xs font-bold bg-[#FFBF00] text-[#002575] shadow">
                            12 อุปกรณ์หลัก
                        </button>
                        <button onclick="app.setHomeMode('ALL25')" id="homeTab25" class="px-3 py-1 rounded-full text-xs font-semibold bg-white/15 text-white hover:bg-white/25">
                            ทั้งหมด 25 รายการในไซต์
                        </button>
                    </div>

                    <!-- 3x4 Equipment Grid (White Card with Illustration + Green Pill Button) -->
                    <div id="homeEquipmentGrid" class="px-3.5 py-2 grid grid-cols-3 gap-3">
                        <!-- Populated by JS -->
                    </div>
                </div>

                <!-- Footer -->
                <div class="py-3 px-4 text-center text-xs font-semibold text-white/95 border-t border-white/10 flex items-center justify-center gap-1.5">
                    <span>ความปลอดภัยทุกคนสร้างได้... safety section</span>
                    <i class="fa-regular fa-face-smile text-sm text-amber-300"></i>
                </div>
            </div>

            <!-- ==================== SCREEN 2: MANUALS (คู่มือการตรวจสอบอุปกรณ์) ==================== -->
            <div id="screen-manuals" class="hidden flex-1 flex flex-col justify-between bg-[#002575] text-white">
                <div>
                    <!-- Amber Header -->
                    <div class="bg-[#FFBF00] px-4 py-3 flex items-center justify-center gap-2.5 shadow-md">
                        <i class="fa-regular fa-file-lines text-xl text-white"></i>
                        <h1 class="text-lg font-bold text-white">คู่มือการตรวจสอบอุปกรณ์</h1>
                    </div>

                    <!-- 2-Column Grid of 18 Orange PDF Buttons -->
                    <div class="p-3.5 grid grid-cols-2 gap-x-3 gap-y-2.5" id="manualsTwoColGrid">
                        <!-- Populated by JS -->
                    </div>
                </div>

                <!-- Bottom HOME Button -->
                <div class="py-4 flex justify-center bg-[#002575]">
                    <button onclick="app.navigate('home')" class="pa-btn-home text-sm">HOME</button>
                </div>
            </div>

            <!-- ==================== SCREEN 3: BROWSE LIST (รายการตรวจ...) ==================== -->
            <div id="screen-browse" class="hidden flex-1 flex flex-col justify-between bg-white text-slate-900">
                <div class="flex-1 flex flex-col">
                    <!-- Dynamic Green/Purple Header -->
                    <div id="browseHeaderBar" class="px-4 py-3 text-white flex items-center justify-between shadow-sm" style="background-color: #36B04B;">
                        <h1 id="browseHeaderTitle" class="text-base sm:text-lg font-bold truncate pr-2">รายการตรวจ...</h1>
                        <div class="flex items-center gap-4 text-lg shrink-0">
                            <button onclick="app.refreshCurrentList()" title="รีเฟรชรายการ" class="hover:opacity-80">
                                <i id="browseRefreshIcon" class="fa-solid fa-rotate-right"></i>
                            </button>
                            <button onclick="app.toggleSortOrder()" title="เรียงรายการตามลำดับตัวอักษร" class="hover:opacity-80">
                                <i class="fa-solid fa-arrow-down-a-z"></i>
                            </button>
                            <button onclick="app.openNewForm()" title="สร้างรายการใหม่" class="hover:opacity-80">
                                <i class="fa-solid fa-plus text-xl"></i>
                            </button>
                        </div>
                    </div>

                    <!-- Search Box (รายการค้นหา) -->
                    <div class="border-b-2 border-[#1c3d72] px-3.5 py-2.5 flex items-center gap-2.5 bg-white">
                        <i class="fa-solid fa-magnifying-glass text-slate-400"></i>
                        <input type="text" id="browseSearchInput" oninput="app.renderBrowseGallery()" placeholder="รายการค้นหา" class="w-full text-sm outline-none text-slate-800 placeholder:text-slate-400" />
                    </div>

                    <!-- Gallery List -->
                    <div id="browseGalleryContainer" class="flex-1 divide-y divide-slate-200 overflow-y-auto">
                        <!-- Populated by JS -->
                    </div>
                </div>

                <!-- Bottom HOME Button -->
                <div class="py-3.5 flex justify-center bg-white border-t border-slate-200 sticky bottom-0">
                    <button onclick="app.navigate('home')" class="pa-btn-home text-sm">HOME</button>
                </div>
            </div>

            <!-- ==================== SCREEN 4: DETAIL VIEW (ดูรายละเอียดรายการ) ==================== -->
            <div id="screen-detail" class="hidden flex-1 flex flex-col justify-between bg-white text-slate-900">
                <div class="flex-1 flex flex-col">
                    <!-- Dynamic Header -->
                    <div id="detailHeaderBar" class="px-4 py-3 text-white flex items-center justify-between shadow-sm" style="background-color: #36B04B;">
                        <div class="flex items-center gap-3 min-w-0">
                            <button onclick="app.navigate('browse')" title="ย้อนกลับไปยังรายการ" class="hover:opacity-80 text-lg">
                                <i class="fa-solid fa-chevron-left"></i>
                            </button>
                            <h1 id="detailHeaderTitle" class="text-base sm:text-lg font-bold truncate">รายการตรวจ...</h1>
                        </div>
                        <div class="flex items-center gap-4 text-lg shrink-0">
                            <button onclick="app.deleteCurrentItem()" title="ลบรายการนี้" class="hover:opacity-80">
                                <i class="fa-regular fa-trash-can"></i>
                            </button>
                            <button onclick="app.openEditForm()" title="แก้ไขรายการนี้" class="hover:opacity-80">
                                <i class="fa-solid fa-pen"></i>
                            </button>
                        </div>
                    </div>

                    <!-- Detail Fields Stack -->
                    <div id="detailBodyContainer" class="p-4 space-y-4 flex-1 overflow-y-auto">
                        <!-- Populated by JS -->
                    </div>
                </div>

                <!-- Bottom HOME Button -->
                <div class="py-3.5 flex justify-center bg-white border-t border-slate-200 sticky bottom-0">
                    <button onclick="app.navigate('home')" class="pa-btn-home text-sm">HOME</button>
                </div>
            </div>

            <!-- ==================== SCREEN 5: NEW / EDIT FORM (สร้าง / แก้ไขรายการ) ==================== -->
            <div id="screen-form" class="hidden flex-1 flex flex-col justify-between bg-white text-slate-900">
                <form id="paEditForm" onsubmit="app.submitForm(event)" class="flex-1 flex flex-col">
                    <!-- Dynamic Header with X and Checkmark -->
                    <div id="formHeaderBar" class="px-4 py-3 text-white flex items-center justify-between shadow-sm sticky top-12 z-30" style="background-color: #36B04B;">
                        <button type="button" onclick="app.cancelForm()" title="ยกเลิกรายการ" class="hover:opacity-80 text-xl px-1">
                            <i class="fa-solid fa-xmark"></i>
                        </button>
                        <h1 id="formHeaderTitle" class="text-base sm:text-lg font-bold truncate px-2">รายการตรวจ...</h1>
                        <button type="submit" id="formSubmitBtn" title="ส่งรายการ" class="hover:opacity-80 text-xl px-1">
                            <i class="fa-solid fa-check"></i>
                        </button>
                    </div>

                    <!-- Form Fields Body -->
                    <div id="formFieldsContainer" class="p-4 space-y-5 flex-1">
                        <!-- Populated dynamically matching Power Apps layout -->
                    </div>
                </form>
            </div>

        </div>
    </div>

    <!-- ==================== MODAL: MANUAL CHECKLIST & PDF PREVIEW ==================== -->
    <div id="manualModal" class="fixed inset-0 z-50 hidden bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
        <div class="bg-white rounded-2xl max-w-lg w-full max-h-[88vh] flex flex-col overflow-hidden shadow-2xl">
            <div class="bg-[#FFBF00] px-5 py-3.5 text-white flex items-center justify-between">
                <div class="flex items-center gap-2">
                    <i class="fa-solid fa-file-pdf text-xl"></i>
                    <h3 id="manualModalTitle" class="font-bold text-base">คู่มือการตรวจสอบอุปกรณ์</h3>
                </div>
                <button onclick="app.closeManualModal()" class="w-8 h-8 rounded-full bg-black/15 hover:bg-black/25 flex items-center justify-center text-white">
                    <i class="fa-solid fa-xmark"></i>
                </button>
            </div>
            <div id="manualModalBody" class="p-5 overflow-y-auto space-y-4 text-sm">
                <!-- Populated by JS -->
            </div>
            <div class="px-5 py-3 bg-slate-100 border-t flex items-center justify-between">
                <a id="manualModalSpLink" href="https://kpsugar.sharepoint.com/sites/SafetySection/Risk%20Focus%20Manuals/Forms/AllItems.aspx" target="_blank" class="text-xs text-sky-700 font-semibold hover:underline">
                    <i class="fa-solid fa-up-right-from-square mr-1"></i>เปิดไฟล์ PDF ต้นฉบับใน SharePoint
                </a>
                <button id="manualModalInspectBtn" class="pa-btn-green px-4 py-1.5 text-xs">
                    ไปที่หน้าตรวจอุปกรณ์นี้
                </button>
            </div>
        </div>
    </div>

    <!-- ==================== MODAL: SHAREPOINT CONNECTION & VERCEL SETTINGS ==================== -->
    <div id="authModal" class="fixed inset-0 z-50 hidden bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
        <div class="bg-white rounded-2xl max-w-lg w-full overflow-hidden shadow-2xl">
            <div class="bg-[#002575] px-5 py-4 text-white flex items-center justify-between">
                <div class="flex items-center gap-2.5">
                    <i class="fa-solid fa-database text-amber-400 text-lg"></i>
                    <div>
                        <h3 class="font-bold text-sm sm:text-base">การเชื่อมต่อฐานข้อมูล SharePoint Online</h3>
                        <p class="text-[11px] text-sky-200">https://kpsugar.sharepoint.com/sites/SafetySection</p>
                    </div>
                </div>
                <button onclick="app.closeAuthModal()" class="w-8 h-8 rounded-full bg-white/10 hover:bg-white/20 flex items-center justify-center text-white">
                    <i class="fa-solid fa-xmark"></i>
                </button>
            </div>

            <div class="p-5 space-y-4 text-xs sm:text-sm text-slate-700">
                <div class="p-3.5 rounded-xl bg-sky-50 border border-sky-200 space-y-1">
                    <p class="font-bold text-sky-900">สถานะการเชื่อมต่อปัจจุบัน: <span id="modalConnModeText" class="text-emerald-700">พร้อมใช้งาน</span></p>
                    <p class="text-xs text-sky-800">Tenant ID: <code>347ca76b-9b40-4ac0-a875-96431e138901</code></p>
                </div>

                <!-- Option 1: Microsoft 365 Popup Login (MSAL) -->
                <div class="p-3.5 rounded-xl border border-slate-200 space-y-2.5">
                    <h4 class="font-bold text-slate-900 flex items-center gap-1.5">
                        <i class="fa-brands fa-microsoft text-sky-600"></i>
                        <span>วิธีที่ 1: ล็อกอิน Microsoft 365 ผ่านเบราว์เซอร์ (MSAL)</span>
                    </h4>
                    <div>
                        <label class="block text-xs font-semibold text-slate-600 mb-1">Azure AD Application (Client) ID:</label>
                        <input type="text" id="msalClientIdInput" placeholder="วาง Client ID (เช่น xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)" class="w-full px-3 py-2 rounded-lg border border-slate-300 text-xs font-mono" />
                    </div>
                    <button onclick="app.signInWithMSAL()" class="w-full py-2 rounded-lg bg-[#002575] hover:bg-blue-900 text-white font-semibold text-xs transition">
                        <i class="fa-solid fa-right-to-bracket mr-1.5"></i>บันทึก Client ID และล็อกอิน Microsoft 365
                    </button>
                </div>

                <!-- Option 2: Power Automate Webhook URL -->
                <div class="p-3.5 rounded-xl border border-slate-200 space-y-2">
                    <h4 class="font-bold text-slate-900 flex items-center gap-1.5">
                        <i class="fa-solid fa-bolt text-amber-500"></i>
                        <span>วิธีที่ 2: เชื่อมต่อผ่าน Power Automate HTTP Webhook (ไม่ต้องใช้ Client ID)</span>
                    </h4>
                    <input type="text" id="flowWebhookInput" placeholder="วาง HTTP POST URL จาก Power Automate (ถ้ามี)..." class="w-full px-3 py-2 rounded-lg border border-slate-300 text-xs font-mono" />
                    <button onclick="app.saveWebhookUrl()" class="w-full py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs transition">
                        บันทึก Webhook URL
                    </button>
                </div>
            </div>
        </div>
    </div>

    <!-- Toast Container -->
    <div id="toastContainer" class="fixed bottom-5 right-5 z-50 space-y-2 pointer-events-none"></div>

    <script>
        const APP_CONFIG = {"siteUrl":"https://kpsugar.sharepoint.com/sites/SafetySection","tenantId":"347ca76b-9b40-4ac0-a875-96431e138901","powerAppId":"fecc5d47-d652-41d3-9930-7de166904b53","manualListId":"fe525c6f-4b9a-4bc7-bca4-c9b810a900c2","manualListName":"Risk Focus Manual","manualLibraryUrl":"https://kpsugar.sharepoint.com/sites/SafetySection/Risk%20Focus%20Manuals/Forms/AllItems.aspx","userListId":"f2e0a419-56b9-4443-9f67-64a626d207e0","defaultDepartments":["Milling 2","Milling 3","Evaporator 2","Evaporator 3","Crystallization-Centrifugal 2","Crystallization-Centrifugal 3","Refinery_Liquor End","Refinery_Sugar End","Refinery_Packing","Turbine Generator 2","Turbine Generator 3","Maintenance KPPP","Elec.Maintenance","Vehicle-Civil","Instrument","Lathe","QC","Warehouse","Weighing","GS_รถตัด","GS_รถบรรทุก","GS_รถไถ","Environment","Safety","Boiler 2","Boiler 3","Water Treatment","ผู้รับเหมา","Maintenance"],"defaultInspectors":["นาย อัศวภาคย์ อ่อนพิมพ์","นาย กษิดิ์ดิศ พลหล้า","นาย ดุสิต สังสุทธิ","นาย สมคิด วงษ์สามารถ","นาย อาทิตย์ สมบัติ","นาย บุญจันทร์ เหล่าเจริญ","นาย เดียว สาระขันธ์","นาย นรินทร์ ไชยโสดา","นาย ประกรณ์ ไชยพรม","นาย วิจิตร ศรีกงพาน","นาย ฐานิตย์ คำลาภ","นาย ชูชาติ สงเสส","นาย ศักดิ์ดา สืบมา","นาย ยงค์ยุทธ กมลลคร","นาย อาวุธ สุจันทร์","นาย ชาญณรงค์ โคตรวงศ์","นาย วันชัย กุลสุวรรณ์","นาย วีระพงษ์ กันหาลา","น.ส. ประภาพร แก้วสะเทียน","นาย วีระวัฒน์ อดุลรัมย์","นาย กุญช์ชาญ มหาวัน","นาย สุระวุฒิ ใจสามารถ","นาย ปัญญา พิสวง","นาย อภิชัย เย็นรัตน์","นาย ณรงค์ยุทธ คำทวี","นาย เอกพงษ์ จุลศรี","นาย สะท้านไกล ถุงวิชา","นาย สมศักดิ์ ทบหลง","นาย วัฒนา ไกรเพ็ชร","นาย สิรวิชญ์ ไชยสิทธิ์","นาย สุนทร พละแสน","นาย มงคล สงค์ประดิษฐ์","นาย ฐิติศักดิ์ กะตะศิลา","นาย สุรัตน์ นามพิไสย","นาย สนทยา เพิ่มนาม","นาย วัลลพ สอนเมือง","นาย ปรีดา จิตธรรมมา","นาย ชิต สังข์ทอง","นาย วิชัย สุวรรณวงษ์","นาย ธเนตร ดวงพิมพ์","นาย สมจิตร ข้อจักร","นาย สายันต์ เหล่าเจริญ","นาย ธีระศักดิ์ สุภาพ","นาย เมธา พรหมสาขา ณ สกลนคร","นาย สุพัฒน์ อะนุศรี","นาย ธวัช ศรีบุญเรือง","นาย อาทิตย์ จันทะสงเคราะห์","นาย เชาวลิต สุริยะก้านตง","นาย อำพล ศรีทะวงษ์","นาย ทวี คำบุบผา","นาย พิเชษฐ์ ประเสริฐสังข์","นาย สิทธิชัย โกสุมภ์","นาย พรเจต นาร่อง","นาย สมภาร บุญทับ","นาย ธัญวิชญ์ คุ้มภัยเพื่อน","นาย เถียรภาพ คำสิมมา","นาย สงกรานต์ ดรดีเลิศ","นาย พรชัย แก้วใส","นาย เก่งชัย วรรณล้อม","นาย สกล โคตรปะโค","นาย ไพโรจน์ ศรีวิพันธ์","นาย อักษร วุฒา","นาย รุ่งโรจน์ ธรรมเจริญ","นาย สมโชค อุทัยเรือง","นาย อัศวิน มัจฉา","นาย ธีรยุทธ กาลวิบูลย์","นาย ทศพล กีฬารัตน์","นาย กนกศักดิ์ ภูพานหงษ์","นาย สุริยา เชื้อศิริ","นาย ธราพงษ์ เฉิดเจือ","นาย นิตนรา อัดโดดดร","นาย ธนาวัฒน์ การุญ","นาย อภิเดช ปั้นจาด","นาย พนม นิจพิทักษ์","นาย ธะนิส ทายัง","นาย ปิติวัฒน์ หอมแก่นจันทร์","นาย นนทวัฒน์ บรรหาร","นาย ยงยุทธ ดุงแก้ว","นาย อาทิตย์ อรน้อม","นาย วิทวัส ชูวาท์","นาย เกียรติศักดิ์ ศรีจักรโคตร","นาย อนวัทย์ ศรีภิรมย์","นาย วัชราวุฒิ ศิลากัน","นาย วิทูรย์ ศรีฐาน","นาย วานิชพัฒน์ ศิลากัน","นาย ณัฐวุฒิ สิงห์คำป้อง","นาย นันตพร เรืองยศ","น.ส. ประกายฟ้า แก้วมาลา","นาย ยุคล ใคร่นุ่นน้อย","นาย พิทักษ์ อินทรวิเศษ","น.ส. พัชรินทร์ เมฆสุวรรณ","นาย จินดา สิทธิ","นาย ราชันย์ ชาลีสมบัติ","น.ส. ประภาพร อนุมาตย์","น.ส. พูนศรี แก้วสะเทียน","น.ส. มณีรัตน์ วงษ์อัยรา","น.ส. พินิจ ประทุมศาลา","นาย เจษฎา ชาญเขว้า","นาย วันเฉลิม แก้วเกิด","น.ส. สุนารี พรมพิลา","นาย ภานุวัฒน์ ธรรมเจริญ","นาย สุขสมมาตร พุกวัฒนะ","น.ส. พรรณนา วิจิตรปัญญา","นาย จตุรงค์ ยันทุย","นาย จรัญ จันทา","นาย วัชรพงษ์ ลอยลม","นาย ชูศักดิ์ เวียงนนท์","น.ส. ชุลีพร ศักดิ์โคตรวัน","น.ส. รุ่งนภา สรวงศิริ","นาย สมคิด ใจดี","นาย ณัฎพล บุปผาลุน","นาย สุชาติ ภูสมดี","นาย ธีระศักดิ์ ธนะสีลังกูล","นาย วิษณุกร พจนิตย์","นาย สงกรานต์ ข้อจักร","นาย นันทวัฒน์ ฐานสินเพิ่ม","นาย กานต์เทพ อุ่ยเจริญ","นาย อดิศักดิ์ ไชยสาส์น","นายสมยศ  แก้วนนเฮ้า","นาย กิตติพร อไภราช","นายบัววร  เรียงดี","นาย พิทักษ์ อุ้ยปะโค","นาย อิทธิวัฒน์ สามแท่น","น.ส. สตรีรัตน์ ไชยโวหาร","นาย อภิสิทธิ์ เลิศศิริ","น.ส.คีตภัทร รีวงษา","น.ส. อารดา กัญชะนะกาญ","นาย จตุพล นามพุทธา","นาย อธิสิทธิ์ เลิศศิริ","กานต์เทพ","อิทธิวัฒน์","อภิสิทธิ์"],"powerAppsManuals":[{"title":"คู่มือการตรวจสลิงลวด","col":1,"listName":"รายการตรวจสลิง"},{"title":"คู่มือการตรวจสลิงผ้า","col":1,"listName":"Webbing Sling"},{"title":"คู่มือการตรวจรอกโยก","col":1,"listName":"รายการตรวจรอกโยก"},{"title":"คู่มือการตรวจรอกสาว","col":1,"listName":"รายการตรวจรอกสาว"},{"title":"คู่มือการตรวจหินเจียร","col":1,"listName":"รายการตรวจหินเจียร"},{"title":"คู่มือการตรวจเครื่องแยงจุ๊บ","col":1,"listName":"รายการตรวจเครื่องแยงจุ๊บ"},{"title":"คู่มือการตรวจชุดตัดแก๊ส","col":1,"listName":"รายการตรวจชุดตัดแก๊ส"},{"title":"คู่มือการตรวจเลื่อยไฟฟ้า","col":1,"listName":"รายการตรวจเลื่อยไฟฟ้า"},{"title":"คู่มือการตรวจเครื่องเป่าลม","col":1,"listName":"รายการตรวจเครื่องเป่าลม"},{"title":"คู่มือการตรวจบันได","col":1,"listName":"รายการตรวจบันได"},{"title":"คู่มือการตรวจรถลากพาเลท","col":1,"listName":"รายการตรวจรถลากพาเลท"},{"title":"คู่มือการตรวจ สเก็น","col":2,"listName":"รายการตรวจสเก็น"},{"title":"คู่มือการตรวจไฟเบอร์","col":2,"listName":"รายการตรวจไฟเบอร์"},{"title":"คู่มือการตรวจสว่าน","col":2,"listName":"รายการตรวจสว่าน"},{"title":"คู่มือการตรวจ ตู้เชื่อม","col":2,"listName":"รายการตรวจตู้เชื่อม"},{"title":"คู่มือการตรวจ แคลมป์ยก","col":2,"listName":"รายการตรวจแคลมป์ยกแผ่นเหล็ก"},{"title":"คู่มือการตรวจ นั่งร้าน","col":2,"listName":"รายการตรวจนั่งร้าน"},{"title":"คู่มือการตรวจ ปลั๊กไฟ สายไฟ","col":2,"listName":"รายการตรวจปลั๊กไฟ สายไฟ"}],"equipmentLists":[{"listName":"รายการตรวจสลิง","listId":"8d26c491-d143-4596-a3c9-1b0d571836ba","defaultViewUrl":"/sites/SafetySection/Lists/List1/AllItems.aspx","itemCount":2,"btnLabel":"ตรวจสลิงลวด","browseTitle":"รายการตรวจสลิงลวด","shortName":"สลิงลวด","enName":"Wire Rope Sling","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-link","order":1,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e25__x0e27__x0e14__x0e43__x0e","title":"ลวดในหนึ่งช่วงเกลียวขาดตั้งแต่ 3 เส้นขึ้นไปในเกลียวเดียวกัน หรือขาดตั้งแต่ 6 เส้นขึ้นไปในหลายเกลียวรวมกัน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e25__x0e27__x0e14__x0e2a__x0e","title":"ลวดสลิงเส้นนอกสึกไปตั้งแต่หนึ่งในสามของเส้นผ่านศูนย์กลางเส้นลวด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e34__x0e14__x0e15__x0e","title":"ติดตั้งกิ๊บรัดสลิงทั้ง 3 จุด หรือมีการอัดปลอกที่แข็งแรง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องไม่มีรอยถูกกระแทกแตกเกลียว หรือภายในเส้นเกลียวมีเศษวัสดุฝังอยู่ภายใน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e0","title":"ต้องไม่หงิกงอ ขมวดเป็นปม ไม่โป่งออก ของกลุ่มเส้นลวด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e1","title":"ต้องไม่เป็นสนิมผุกร่อน หรือถูกสะเก็ดลวดเชื่อมไฟฟ้า","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e0","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1. รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e0","title":"5.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01008E79C44CCE931C44898CD48107C550D700343FED39D16E984E875A6B61C1629A0F","Created":"2026-09-28T03:40:44Z","Department":"Milling 3","EditorId":12,"FileSystemObjectType":0,"GUID":"11e08e7c-2917-495b-8162-d45e28c37bc2","ID":8,"InspectionDate":"2026-09-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-28T03:40:52Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ab5d9c019fc74ba78f6db68615ddaf2c][1]_[3].jpeg\",\"originalImageName\":\"b2fddf21-f5d4-439d-b052-11c0251db446\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[e9cc636d4747423a917e4b3fd7139c71][1]_[5].jpeg\",\"originalImageName\":\"1561e2c8-0d41-4405-a088-3f2954cefa43\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[2107042b39844a34a60e0c3a2d938dd5][1]_[7].jpeg\",\"originalImageName\":\"7fdcd333-7f3e-4fc7-9f06-83e4c5c99ced\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[f34ca3a6b485486d9d16770dc80c3936][1]_[9].jpeg\",\"originalImageName\":\"50a3b445-13d7-46b2-af46-07fbd54002a4\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[aa6ed135546a4187a1ac64dbbb156897][2]_[11].jpeg\",\"originalImageName\":\"c72aec2c-4d24-44db-96ac-ed78f93130c9\"}","OData__x0035__x002e__x0e23__x0e39__x0e0":null,"OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e34__x0e14__x0e15__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e0":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e1":"Safe","OData__x0e25__x0e27__x0e14__x0e2a__x0e":"Safe","OData__x0e25__x0e27__x0e14__x0e43__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[7121bf040c2841d4bb12c59fe0f61ca0][1]_[1].jpeg\",\"originalImageName\":\"73a5ece9-7af1-4945-9f6d-60a4689143b4\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML3-001"}},{"listName":"Webbing Sling","listId":"972c8667-1797-4bc9-a775-25f3d944ce4f","defaultViewUrl":"/sites/SafetySection/Lists/Webbing Sling/AllItems.aspx","itemCount":19,"btnLabel":"ตรวจสลิงผ้า","browseTitle":"รายการตรวจสลิงผ้า","shortName":"สลิงผ้า","enName":"Webbing Sling","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-ribbon","order":2,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Deparment"},"questions":[{"internalName":"_x0e21__x0e35__x0e23__x0e2d__x0e","title":"มีรอยถลอกหรือชำรุดเกินกว่า 15% ของความหนาของสลิง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e23__x0e2d__x0e0","title":"มีรอยตะเข็บชำรุดถึง 50% ของความยาวของสลิง หรือ ¼ ของความกว้างสลิง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e34__x0e07__x0e","title":"สลิงต้องระบุขีดความสามารถในการใช้งาน เช่น ป้ายระบุ (Tag)ต้องมีข้อมูลชัดเจน เช่น พิกัดน้ำหนัก (WLL)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องไม่มีส่วนใด ๆ ของสลิงถูกทำลาย มีรอยไหม้เปื่อย หรือได้รับความชำรุดโดยกรดหรือด่าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e40__x0e02__x0e","title":"ตะเข็บที่รอยต่อระหว่างห่วงและเส้นสลิงต้องไม่ชำรุดหรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e0","title":"ต้องไม่มีการมัดเป็นปุ่ม ปม ของสลิง หรือมีรอยตัด รอยปริฉีก หรือเศษโลหะฝังตัวอยู่","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100D24D2FDEB291F54989DD4127E889123D00D5AA4E0A01CD6F4687A611068F13BE6E","Created":"2026-04-30T02:27:16Z","Deparment":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"aad31ffc-738b-4859-8099-a5ebac3eae0f","ID":11,"InspectionDate":"2026-04-29T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-04-30T02:27:24Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[17ab4a83052b4575a292a3ac6d5d8e67][1]_[3].jpeg\",\"originalImageName\":\"c44efb42-7df1-450f-b89f-784e345b7335\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[b67fc2545b74444f86a81429f815c0cc][1]_[5].jpeg\",\"originalImageName\":\"49db2116-7607-4a50-bf55-f805aa6b5019\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[4e49e49705e24644af295c34f4a36534][1]_[7].jpeg\",\"originalImageName\":\"267d17f3-ea04-4144-800e-c969685d7343\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[79b06595650b4479ac27373b4bf3b24b][1]_[9].jpeg\",\"originalImageName\":\"5248fae7-5980-42fa-8b3d-7c37ad010902\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[5da34b86b38d496ea02dbe584c6f48da][2]_[11].jpeg\",\"originalImageName\":\"89ae8231-9616-4eae-b674-142e6007f572\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e30__x0e40__x0e02__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e0":"Safe","OData__x0e21__x0e35__x0e23__x0e2d__x0e":"Safe","OData__x0e21__x0e35__x0e23__x0e2d__x0e0":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e34__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[eab24968702b4421877f1b83372424ab][1]_[1].jpeg\",\"originalImageName\":\"f5d9a3ad-de64-475e-9bdb-e29aa3860e26\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY2-001"}},{"listName":"รายการตรวจสเก็น","listId":"6f6d7d7b-9d97-439b-b0a6-584de4562c31","defaultViewUrl":"/sites/SafetySection/Lists/List6/AllItems.aspx","itemCount":33,"btnLabel":"ตรวจสเก็น","browseTitle":"รายการตรวจสเก็น","shortName":"สเก็น","enName":"Shackle","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-magnet","order":3,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e2a__x0e","title":"ตัวสะเก็นไม่มีรอยร้าว รอยบิ่น หรือมีการบิดเบี้ยว และไม่มีการดัดแปลง เชื่อม พอก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e01__x0e19__x0e2a__x0e","title":"แกนสลักต้องตรง ไม่คดงอ และหมุนเข้าได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการระบุขนาดและพิกัดน้ำหนักยก (WLL) ที่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"3. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100859158BC6D65AF47AA8B0B362E54EF7200DFE717A2AD2FC24B80BA4E86FD88951C","Created":"2026-04-22T02:28:38Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"40204f57-6e15-4b95-b9f0-0ef191e19a4d","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-04-22T02:28:41Z","OData__ColorTag":null,"OData__UIVersionString":"7.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[a120c6b601154aa2975548baf799fc2d][1]_[3].jpeg\",\"originalImageName\":\"17ada855-f67b-4aa5-889d-9e7c92285696\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[4e10a13af6914e85be1cc788efe03055][1]_[5].jpeg\",\"originalImageName\":\"0a429ce3-ee76-43de-aef9-cf2429b3536d\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e31__x0e27__x0e2a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e41__x0e01__x0e19__x0e2a__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[f06b10e0e7a24792be4c1f00e55b105f][1]_[1].jpeg\",\"originalImageName\":\"060042ed-e281-496d-b4c5-5458d1ec5b54\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจรอกโยก","listId":"7962a805-9d81-40bb-acc9-e8cfd855cd93","defaultViewUrl":"/sites/SafetySection/Lists/List3/AllItems.aspx","itemCount":16,"btnLabel":"ตรวจรอกโยก","browseTitle":"รายการตรวจรอกโยก","shortName":"รอกโยก","enName":"Lever Hoist","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-gears","order":4,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e19__x0e4a__x0e","title":"มีน๊อตยึดโครงสร้างครบทุดจุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e08__x0e32__x0e","title":"มีจานโซ่สภาพสมบูรณ์ไม่แตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e02__x0e32__x0e","title":"มีขาล็อค (Safety Latch) ใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e42__x0e04__x0e","title":"มีโครงสร้างของตะขอต้องที่แข็งแรง (ไม่มีรอยแตกร้าวหรือบิดงอเสียรูปทรง)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e14__x0e49__x0e32__x0e21__x0e","title":"ด้ามโยกจะต้องใช้งานได้ดี น็อตยึดแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e25__x0e","title":"ตัวล็อคและแกนปรับแต่งการควบคุมการขึ้น-ลงของโซ่ใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอมีระยะถ่างไม่เกิน 34 mm (ไม่ถ่างออกจนเสียรูปทรง)","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e21__x0e","title":"โซ่มีสภาพสมบูรณ์ไม่บิดเบี้ยว หักงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e08__x0e","title":"โซ่จะต้องไม่เป็นสนิม และผุกร่อน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e15__x0e","title":"โซ่ต้องไม่มีรอยบิ่น หรือเปรอะเปื้อนด้วยลูกไฟจากงานเชื่อมโลหะ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e23__x0e30__x0e01__x0e","title":"ประกับล็อคตะขอจะต้องไม่แตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"11. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010033887D87929F814A910106F12089E46E0006BCDE8F7F01934B85F3484BBA9CFEBE","Created":"2026-04-22T01:53:58Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"d07a00f4-5122-4545-b3aa-2ac9a1ab5dd9","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-09T04:52:24Z","OData__ColorTag":null,"OData__UIVersionString":"25.0","OData__x0031_0_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_0_x002e__x0e23__x0e39__x0][32]_[68bd98f0fb13457986e3239db6cf1484][2]_[21].jpeg\",\"originalImageName\":\"84f0293f-9022-4a6b-8f6b-3eca6695f103\"}","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[6f0f5c337620484cb962bbaadf38e041][1]_[3].jpeg\",\"originalImageName\":\"47715206-e1ed-4946-bc10-7b7fa74d913b\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[d1fbfd888746423b807138488655ef19][1]_[5].jpeg\",\"originalImageName\":\"6a5dd6b1-c5d8-4786-ac1a-6aafdfb54b87\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[99a7f11730e641e0b1c5f2433f89af7d][1]_[7].jpeg\",\"originalImageName\":\"c32a82e7-2f69-4621-97ba-937e470b430b\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[fa83917898f545778845c7c7f38dd202][1]_[9].jpeg\",\"originalImageName\":\"37197148-ec55-435e-840f-7d67eecfe97c\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[8710dcbf998d4397ac96334114e40a10][2]_[11].jpeg\",\"originalImageName\":\"b44ada67-d51e-4d02-ba15-fa00dbe54ad3\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[1bdaea7ad48b43748e76658e0553dbef][2]_[13].jpeg\",\"originalImageName\":\"9bb6b8c3-d1c6-4eb0-ba9e-8799aefff27a\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[d0c6fb96a7dd4ba1be91f2a0137eecac][2]_[15].jpeg\",\"originalImageName\":\"8e79c3b8-b590-45b8-bf7b-f4f7f6dd8e9e\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[1d4182181c9441d69aa284e2471f275e][2]_[17].jpeg\",\"originalImageName\":\"92d0e4b1-8dda-46c3-9e13-578cd017244c\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[2fe5b3288ff04ffa9e59340a3db5a68a][2]_[19].jpeg\",\"originalImageName\":\"f9c75cfc-4712-47a9-aa31-25c84e8a2835\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e14__x0e49__x0e32__x0e21__x0e":"Safe","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e25__x0e":"Safe","OData__x0e1b__x0e23__x0e30__x0e01__x0e":"Safe","OData__x0e21__x0e35__x0e02__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e08__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e19__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e42__x0e04__x0e":"Unsafe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-07-08T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e0b__x0e48__x0e08__x0e":"Safe","OData__x0e42__x0e0b__x0e48__x0e15__x0e":"Safe","OData__x0e42__x0e0b__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[cc9ad8f53b554da3b13e892edab0483e][1]_[1].jpeg\",\"originalImageName\":\"d9959578-9327-40c5-b62b-779978737699\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจรอกสาว","listId":"7bf8ff2d-af5b-445b-9ccf-fc184fc3afce","defaultViewUrl":"/sites/SafetySection/Lists/List2/AllItems.aspx","itemCount":20,"btnLabel":"ตรวจรอกสาว","browseTitle":"รายการตรวจรอกสาว","shortName":"รอกสาว","enName":"Chain Hoist","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#742774","icon":"fa-arrows-up-down","order":5,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e19__x0e4a__x0e","title":"มีน๊อตยึดโครงสร้างครบทุดจุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e39__x0e1b__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e08__x0e32__x0e","title":"มีจานโซ่สภาพสมบูรณ์ไม่แตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e02__x0e32__x0e","title":"มีขาล็อค (Safety Latch) ใช้งานได้ดี","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e42__x0e04__x0e","title":"มีโครงสร้างของตะขอต้องที่แข็งแรง ไม่บิดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอมีระยะถ่างไม่เกิน 34 mm (ไม่ถ่างออกจนเสียรูปทรง)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e21__x0e","title":"โซ่มีสภาพสมบูรณ์ไม่บิดเบี้ยว หักงอ ไม่เป็นสนิม รอยบิ่น หรือเปรอะเปื้อนด้วยลูกไฟจากงานเชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e49__x0e21__x0e37__x0e","title":"ช้มือดึงโซ่กลับ ไป-มา จะต้องไม่มีการติดขัด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e39__x0e1b__x0e","title":"1.ูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01008FC4B964B08AB0479A167291A83065B500CF0EE597AF5F694FAFE66CDDBB0DB122","Created":"2026-04-22T03:25:21Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"c217a631-55ee-4ebf-86b8-cd143ccce234","ID":5,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-02T11:33:59Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e39__x0e1b__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e39__x0e1b__x0e][32]_[ebe461b24ee243c6b7b1fb40ebb7c2b0][1]_[3].jpeg\",\"originalImageName\":\"c39de662-4320-44d8-9a51-975337dbfb73\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[b0161a089ffc4a85a1e9de7c8373f85c][1]_[5].jpeg\",\"originalImageName\":\"21741bd5-f692-4ea8-a098-ed2c0ddfb359\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[22e57cdce7854bfda89e47054e536a63][1]_[7].jpeg\",\"originalImageName\":\"6b228c04-8b7f-4d27-bb5f-9eba7d59fd56\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[143fc88ec3eb431794f5b14c61c0fa2e][1]_[9].jpeg\",\"originalImageName\":\"895c2a96-020d-41ff-97a1-a84f734de142\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[da77d8a826004fb3aa805894156b4d42][2]_[11].jpeg\",\"originalImageName\":\"b24353f4-7a22-4cc6-95cc-c4642e6f02e0\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"-","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e49__x0e21__x0e37__x0e":"Safe","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Unsafe","OData__x0e21__x0e35__x0e02__x0e32__x0e":null,"OData__x0e21__x0e35__x0e08__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e19__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e42__x0e04__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-09-01T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e0b__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[49f4017ae2654169a3d50be0adf9803f][1]_[1].jpeg\",\"originalImageName\":\"2ae86002-9576-4116-9cfa-434eb3476bcf\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-CH-01"}},{"listName":"รายการตรวจแคลมป์ยกแผ่นเหล็ก","listId":"7e998a6f-1289-4d8a-9ded-bce7575869a6","defaultViewUrl":"/sites/SafetySection/Lists/List5/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจแคลมป์ยก","browseTitle":"รายการตรวจแคลมป์ยกแผ่นเหล็ก","shortName":"แคลมป์ยก","enName":"Lifting Clamp","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-paperclip","order":6,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e1b__x0e49__x0e","title":"มีป้ายบอกพิกัด (WLL)  ไม่หลุดหาย หรืออ่านไม่ออก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e48__x0e27__x0e07__x0e","title":"ห่วงยกไม่บิดเบี้ยวผิดรูป หรือสึกหรอไม่เกิน 10% ของขนาดเดิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบล็อค (แบบสปริงหรือแบบสกรู) ทำงานได้สมบูรณ์ ไม่ติดขัดหรือฝืด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1b__x0e49__x0e19__x0e","title":"แป้นจับและเขี้ยวล็อก ไม่มีคราบน้ำมัน สนิม สภาพฟันจับไม่มนหรือแบน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e42__x0e","title":"ตัวโครงสร้างไม่มีรอยร้าว บิดเบี้ยว หรือโค้งงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจตู้เชื่อม","listId":"5cdd4996-dd6c-42e0-bf02-9da343de1724","defaultViewUrl":"/sites/SafetySection/Lists/List4/AllItems.aspx","itemCount":67,"btnLabel":"ตรวจตู้เชื่อม","browseTitle":"รายการตรวจตู้เชื่อม","shortName":"ตู้เชื่อม","enName":"Welding Machine","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-bolt","order":7,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างของตู้เชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพสายไฟต่อเข้าตู้เชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e14__x0e","title":"สายดินที่ตู้เชื่อมไม่หลุด,หลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e15__x0e","title":"จุดต่อกราวด์ ที่ตู้ขันแน่น มีเทปพัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e15__x0e0","title":"จุดต่อสายเชื่อม ที่ตู้ขันแน่นมีเทปพัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e40__x0e","title":"หัวเชื่อมมีสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e17__x0e","title":"สวิทซ์เปิด-ปิด ตู้เชื่อมใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010052C3E6AE2A11C8428D2D0492C08414F300FE66B5BC89347E4486579A5EFABC7334","Created":"2026-04-22T02:01:09Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"2d45cebb-7b55-41f5-9ecc-039bde30bb46","ID":3,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-02T11:35:41Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ebd35c07976b46f88407b3e9be1f0776][1]_[3].jpeg\",\"originalImageName\":\"497024b5-0bea-49bb-b47c-ce05d1eafcaa\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[e77961a04b1f45739c753b9bb83c60c3][1]_[5].jpeg\",\"originalImageName\":\"49aaf77a-fb46-4f41-b248-fb6630f87fd9\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[5156d1d24b864bfeb042e431df83d6c8][1]_[7].jpeg\",\"originalImageName\":\"37f73591-2d51-4c92-b9dc-fa46089a1781\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[48d422169eeb470fb9b0d4aec8eb0991][1]_[9].jpeg\",\"originalImageName\":\"90c62c76-0b43-4a26-aa16-de0074bbc5b1\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[01b1fa0308904379998054ad4a84e307][2]_[11].jpeg\",\"originalImageName\":\"59aafb82-fe46-4a0d-8754-7da67a3e00d1\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[aae70b3469b4474680cf8c2b36e8938c][2]_[13].jpeg\",\"originalImageName\":\"c3a6dff0-b76c-40ec-89e4-7543f40f2c0c\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e08__x0e38__x0e14__x0e15__x0e":"Safe","OData__x0e08__x0e38__x0e14__x0e15__x0e0":"Unsafe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-09-01T17:00:00Z","OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Unsafe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e17__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e14__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[bd3812d63c6d4eeab5925b0563f1a209][1]_[1].jpeg\",\"originalImageName\":\"98ce0edc-5b3e-4c4e-b235-4aae27678432\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML-WD-001"}},{"listName":"รายการตรวจสว่าน","listId":"cdab1600-c9c8-4fd8-8864-6f2ce846d8c5","defaultViewUrl":"/sites/SafetySection/Lists/List7/AllItems.aspx","itemCount":65,"btnLabel":"ตรวจสว่าน","browseTitle":"รายการตรวจสว่าน","shortName":"สว่าน","enName":"Electric Drill","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-screwdriver-wrench","order":8,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e09__x0e19__x0e27__x0e19__x0e","title":"ฉนวนเปลือกหุ้มสว่าน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต่อเข้าเครื่องมีฉนวนหุ้ม ตลอดแนวสายไฟไม่ฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e25__x0e31__x0e4a__x0e","title":"ปลั๊กเสียบมีฉนวนหุ้ม ขาเสียบไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e08__x0e","title":"หัวจับดอกสว่านแน่นไม่หลวม ไม่มีเศษฝุ่นหรือดินอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ควบคุมความเร็ว: กดแล้วต้องคืนตัวทันที ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e23__x0e31__x0e1a__x0e","title":"ปรับการหมุนซ้าย-ขวา: ตัวผลักทำงานได้ปกติ และมีตำแหน่ง ล็อค","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1a__x0e15__x0e44__x0e","title":"แบตไม่บวม สลักล็อคแบตยึดแน่น มั่นคงแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e44__x0e21__x0e48__x0e21__x0e","title":"ไม่มีไฟดูดที่ตัวเครื่องระหว่างเครื่องทำงาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x01003546FA16C48E334A8AD007B715D7362100B53B9119550BD24880F4B21F6CA35ECE","Created":"2026-04-22T01:56:20Z","Department":"Milling 2","EditorId":124,"FileSystemObjectType":0,"GUID":"e4c08cde-db53-4905-a22e-483aa2b2c12a","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-04-22T01:56:33Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[0f3c35476a994fc49314b22b30de4aff][1]_[3].jpeg\",\"originalImageName\":\"83fc5aeb-8967-4ec0-97bf-e9ae7bae673d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[79ab16b9239d49caae59732a4d25de7a][1]_[5].jpeg\",\"originalImageName\":\"9a10e7ab-f70a-4e04-b58e-37628bdfcf6c\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[2763a51ba31448f9a5cf105873bb5731][1]_[7].jpeg\",\"originalImageName\":\"f870ade3-0576-46da-8963-5beab3791560\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[a25a6349b95f4ef5a2878979eb57f185][1]_[9].jpeg\",\"originalImageName\":\"49f0696d-21c9-4a4e-9f9a-20dae7141595\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[52e35305ae1e4757a0199a63f078f514][2]_[11].jpeg\",\"originalImageName\":\"684a496c-7fda-4a6c-a12d-ebad630670ae\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[8cf2ce01477b46b3b20278260b6f2f99][2]_[13].jpeg\",\"originalImageName\":\"f95b0ac3-8a08-41da-832e-a7511e885312\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[e4d2c223c1774b48a41d3eb3dff5286a][2]_[15].jpeg\",\"originalImageName\":\"035ae684-df44-4b5b-8363-2c1db0433fc5\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e09__x0e19__x0e27__x0e19__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e1b__x0e23__x0e31__x0e1a__x0e":"Safe","OData__x0e1b__x0e25__x0e31__x0e4a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e08__x0e":"Safe","OData__x0e41__x0e1a__x0e15__x0e44__x0e":"Safe","OData__x0e44__x0e21__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[812c98092e4b42e0930bda60b4b225e5][1]_[1].jpeg\",\"originalImageName\":\"00fe2ae7-e069-4ae0-a6d3-0b59196caa44\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจหินเจียร","listId":"6aa9ccad-7ec2-4eca-b494-895ff560333e","defaultViewUrl":"/sites/SafetySection/Lists/List8/AllItems.aspx","itemCount":106,"btnLabel":"ตรวจหินเจียร","browseTitle":"รายการตรวจหินเจียร","shortName":"หินเจียร","enName":"Angle Grinder","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-circle-notch","order":9,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e09__x0e19__x0e27__x0e19__x0e","title":"ฉนวนเปลือกหุ้มสว่าน ไม่แตกหักหรือฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการ์ดครอบ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์เปิด-ปิด ทดสอบว่าสวิตช์ดีดตัวกลับเองได้ ทำงานปกติ ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e25__x0e31__x0e4a__x0e","title":"ปลั๊กเสียบมีฉนวนหุ้ม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพใบหินเจียรไม่มีรอยบิ่น รอยร้าว หรือรอยแตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e2a__x0e41__x0e","title":"เคสแบตเตอรี่ต้องไม่มีรอยแตก บวม ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e27__x0e","title":"ขั้วสัมผัสต้องสะอาด ไม่มีเศษเหล็ก ยึดล็อกแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต่อเข้าเครื่องมีฉนวนหุ้ม ตลอดแนวสายไฟไม่ฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x0100414F5DC36D5B2F4B9D6485E115AD5423007A0E8AE8FD04B342965E026D0177649D","Created":"2026-04-22T01:57:49Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"96599d03-39cd-4099-8ad9-f1f992b6241b","ID":2,"InspectionDate":"2026-04-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-01T10:16:18Z","OData__ColorTag":null,"OData__UIVersionString":"19.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[7eb311543e3c464f9c78f8d22b7bd091][1]_[3].jpeg\",\"originalImageName\":\"115a3c3b-674b-4ee8-84b9-e7f2443b70c1\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[5a20b3a86a7d48968033902f31222ed0][1]_[5].jpeg\",\"originalImageName\":\"cb6507ec-e4ce-42ba-bb12-df7a7934ad00\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[b00db9fbc2b5499ba12c58af7aec9628][1]_[7].jpeg\",\"originalImageName\":\"4c3ca103-0874-4c74-8b92-07119c437bbf\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8e9345578ea04dd89cae3ec011b328ea][1]_[9].jpeg\",\"originalImageName\":\"20f5d0b3-5875-4326-8807-b43acf9fd0a3\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[b10164df547f4bc7b3f0faa6616c0081][2]_[11].jpeg\",\"originalImageName\":\"63c2d72a-d2c5-444b-ac22-c0e286591543\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[6d6b9fed50e641ec8775f9734d8765b5][2]_[13].jpeg\",\"originalImageName\":\"698d20a1-4178-48d5-bd06-cb275da55068\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[211cb7a8d7c54a99bf9706980e8f3ee9][2]_[15].jpeg\",\"originalImageName\":\"0073fb90-9507-4a0a-91a6-a5c45fb5d000\"}","OData__x0e02__x0e31__x0e49__x0e27__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"ใบหินเจียรมีรอยบิ่น","OData__x0e09__x0e19__x0e27__x0e19__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e1b__x0e25__x0e31__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Unsafe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e40__x0e04__x0e2a__x0e41__x0e":"N/A","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[af0567e0e5dd46819ba0cdd0c2fcba2b][1]_[1].jpeg\",\"originalImageName\":\"b4715d4b-94f8-47ff-80a9-d37bff97f5c1\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-GD-019"}},{"listName":"รายการตรวจไฟเบอร์","listId":"1087e127-4f6d-408c-a9ae-6afaffe20ddb","defaultViewUrl":"/sites/SafetySection/Lists/List9/AllItems.aspx","itemCount":9,"btnLabel":"ตรวจไฟเบอร์","browseTitle":"รายการตรวจไฟเบอร์","shortName":"ไฟเบอร์","enName":"Fiber Cut-off Saw","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-fan","order":10,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e10__x0e32__x0e19__x0e40__x0e","title":"ฐานเครื่องและปากกาจับชิ้นงาน ต้องแน่นหนา ไม่โยกคลอน เกลียวหมุนล็อกชิ้นงานได้","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e4c__x0e","title":"การ์ดบังใบ ฝาครอบใบตัดต้องเลื่อนเปิด-ปิดได้ ไม่แตกหัก บิดเบี้ยว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ต้องสปริงตัวกลับทันทีเมื่อปล่อยมือ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพใบตัด ไม่มีรอยบิ่น รอยร้าว หรือรอยไหม้เกรียม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟ เปลือกหุ้มไม่ฉีกขาด ปลั๊กไฟ ไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010004D067F7C17A6941A45CDB53C4022F2700DBD32B7305F165488D4537CC7016032C","Created":"2026-04-30T02:05:16Z","Department":"Evaporator 2","EditorId":12,"FileSystemObjectType":0,"GUID":"0af6b16e-0a68-4c9d-b474-fc06f78cc4b6","ID":2,"InspectionDate":"2026-04-29T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-04-30T02:19:26Z","OData__ColorTag":null,"OData__UIVersionString":"14.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[43278424acc745b49e0d468587a9a252][1]_[3].jpeg\",\"originalImageName\":\"4e7a2f8d-0010-4ec1-b17c-07190689cf27\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[96135b8d66934d588b3c760bfb19bdfb][1]_[5].jpeg\",\"originalImageName\":\"1a6e90e1-294f-40b7-8be8-73d62161c682\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[cac5dc28366048419b08089d9a580b92][1]_[7].jpeg\",\"originalImageName\":\"c19dc37d-604e-4aa2-941a-7ebd5ac3f21a\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[1a71f7cdf3c447aca5ed82785e29795b][1]_[9].jpeg\",\"originalImageName\":\"e31badc9-b8e0-48ab-827d-bc8564cbd636\"}","OData__x0e01__x0e32__x0e23__x0e4c__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"เปลี่ยนปลั๊กไฟ","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e10__x0e32__x0e19__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[b2d0e90528104ec59e233b3fb26efa33][2]_[12].jpeg\",\"originalImageName\":\"d6357e50-0e3c-4a44-b48f-bea7cc0a559d\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"EV-001"}},{"listName":"รายการตรวจเครื่องแยงจุ๊บ","listId":"a4b31330-4193-4e49-883c-4c78928fddbe","defaultViewUrl":"/sites/SafetySection/Lists/List10/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจเครื่องแยงจุ๊บ","browseTitle":"รายการตรวจเครื่องแยงจุ๊บ","shortName":"เครื่องแยงจุ๊บ","enName":"Tube Cleaner","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-wand-magic-sparkles","order":11,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e17__x0e48__x0e2d__x0e2b__x0e","title":"ท่อหุ้มแกนหมุนแปลง ไม่มีรอยฉีกขาดจนเห็นลวดสปริงด้านใน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊ก ต้องไม่ฉีกขาด ไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e25__x0e48__x0e2d__x0e","title":"กล่องสวิตช์ต้องปิดสนิท ไม่มีรอยแตก และปุ่มเปิด-ปิด (On/Off) ทำงานปกติ ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงรถเข็นและล้อ ตรวจสอบว่าล้อล็อคได้หรือวางตั้งได้มั่นคง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบตัดไฟ: หากเป็นไปได้ควรทดสอบปุระบบตัดไฟ ตรวจสอบว่ามีการต่อผ่านเบรกเกอร์กันดูด (ELCB/RCD)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e38__x0e14__x0e2a__x0e","title":"ชุดสายอ่อนส่งกำลัง ไม่หักพับ จุดเชื่อมต่อมอเตอร์และปลายที่ต่อแปรงต้องแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e41__x0e","title":"หัวแปรง สภาพขนไม่หลุดลุ่ย ขนาดพอดีกับรูท่อ การยึดติดแปรงกับสายอ่อนล็อคแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100BFAD287099ACD44DB38AFA8F783561CD00E9EB8C16BF07E54AAB85106EA8207FBB","Created":"2026-06-28T04:10:18Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"bed6294b-175c-4892-ab33-3c0ab534ca50","ID":3,"InspectionDate":"2026-06-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-06-28T04:10:27Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[133118571b17433daf8309c49b850767][1]_[3].jpeg\",\"originalImageName\":\"e5c49a30-6e28-454b-9607-8af37c7abb0d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[0c73bb420e4d4a26b47d59c853d712cd][1]_[5].jpeg\",\"originalImageName\":\"2acf401a-6f8b-4ecb-b2df-ea9f4aa66a15\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a57f76e7fb5c47a8b7f4f9c528920a4c][1]_[7].jpeg\",\"originalImageName\":\"7c5cceac-4d69-45c5-ab5b-d5795e878928\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8c78e50b4ab44efeae6f6aea9bcca90d][1]_[9].jpeg\",\"originalImageName\":\"80503b32-c955-4fc0-bc17-f1dc15ce9ce5\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[54973a82cdb74d10b10994071eeaa483][2]_[11].jpeg\",\"originalImageName\":\"3516be4c-e405-4d53-8439-2514f29ee9ce\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[edbd8070893e4600939bc7248e4433c4][2]_[13].jpeg\",\"originalImageName\":\"fc0789ec-8756-4a00-ae3e-21e699200a2d\"}","OData__x0e01__x0e25__x0e48__x0e2d__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"โปรทรีสเมนท์","OData__x0e0a__x0e38__x0e14__x0e2a__x0e":"Safe","OData__x0e17__x0e48__x0e2d__x0e2b__x0e":"Safe","OData__x0e23__x0e30__x0e1a__x0e1a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e41__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[e954faf04dbb43f18331df55a61dc688][1]_[1].jpeg\",\"originalImageName\":\"701699a7-0436-4b81-ae14-9f034734fd30\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"PO-001"}},{"listName":"รายการตรวจชุดตัดแก๊ส","listId":"6d88b76d-058b-4755-b77e-5532d108e4b1","defaultViewUrl":"/sites/SafetySection/Lists/List12/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจชุดตัดแก๊ส","browseTitle":"รายการตรวจชุดตัดแก๊ส","shortName":"ชุดตัดแก๊ส","enName":"Gas Cutting Set","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#742774","icon":"fa-fire-flame-curved","order":12,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e16__x0e31__x0e","title":"มีถังดับเพลิงและพร้อมใช้งาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e16__x0e31__x0e07__x0e2d__x0e","title":"ถังออกซิเจน อยู่ในสภาพไม่ชำรุด บุบรั่ว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e27__x0e32__x0e25__x0e4c__x0e","title":"วาล์วควบคุมการเปิด-ปิด ต้องไม่ชำรุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e27__x0e32__x0e07__x0e16__x0e","title":"วางถังออกซิเจนในแนวตั้งผูกยึดหนาแน่นและมั่นคง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e41__x0e","title":"สายแก๊สและสายออกซิเจน ไม่แตกลาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e40__x0e04__x0e","title":"มีเคลมรัดสายแก๊สและสายออกซิเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e15__x0e","title":"หัวตัดอยู่ในสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e2d__x0e38__x0e","title":"มีอุปกรณ์ป้องกันไฟย้อนกลับครบถ้วน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010040F27DD1AFFD794690DD42EF75020577","Created":"2026-05-17T10:59:05Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"3a992b71-3133-4622-9df2-99c037ebe4e1","ID":2,"InspectionDate":"2026-05-16T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-17T10:59:13Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[9f07b6bcaafe4009bb89743a7d7a3d54][1]_[3].jpeg\",\"originalImageName\":\"ce62b8f7-11e7-43ef-807a-7d33c64aa5df\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[3fd214c0329344fbb31925b15907f67b][1]_[5].jpeg\",\"originalImageName\":\"8554bbae-69d1-4ba9-b26a-1cbc5b1bd0b3\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8a21462edb1b4b81bcb323345e27e0a2][1]_[7].jpeg\",\"originalImageName\":\"d9629cc4-8f18-44fb-9002-3eeded604c52\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[a6640eb4237e4356a224864796413f75][1]_[9].jpeg\",\"originalImageName\":\"6827de81-4bd8-453e-84ee-bdd85ab60f5a\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[70b219cae7a340b1929b51627bcc4ac0][2]_[11].jpeg\",\"originalImageName\":\"b2e87dc2-91cf-4340-9c20-467587f57965\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[6ec11b68e67141ef88d0e503aec2be59][2]_[13].jpeg\",\"originalImageName\":\"eaba733c-6143-487e-b7e4-c4be6238246c\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[64f4ca62bae44a75995925b41089d58b][2]_[15].jpeg\",\"originalImageName\":\"5210eca5-05e7-4e71-a2f0-2a272216c210\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"TPS","OData__x0e16__x0e31__x0e07__x0e2d__x0e":"Safe","OData__x0e21__x0e35__x0e16__x0e31__x0e":"N/A","OData__x0e21__x0e35__x0e2d__x0e38__x0e":"Safe","OData__x0e21__x0e35__x0e40__x0e04__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e27__x0e32__x0e07__x0e16__x0e":"Safe","OData__x0e27__x0e32__x0e25__x0e4c__x0e":"N/A","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e32__x0e22__x0e41__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e15__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[d69066cacb224a878604d97ccdf2c5c0][1]_[1].jpeg\",\"originalImageName\":\"3e1f5e9a-7ea1-418e-8f68-1bf7967b8996\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TPS-001"}},{"listName":"รายการตรวจเข็มขัดนิรภัย","listId":"08cdd40d-553b-48c5-b940-8231dd415f47","defaultViewUrl":"/sites/SafetySection/Lists/List19/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจเข็มขัดนิรภัย","browseTitle":"รายการตรวจเข็มขัดนิรภัย","shortName":"เข็มขัดนิรภัย","enName":"Safety Harness","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-user-shield","order":13,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e40__x0e0a__x0e37__x0e2d__x0e","title":"เชือกช่วยชีวิตเส้นคู่: ต้องไม่มีรอยชำรุด, ไม่มีด้ายหลุดลุ่ย และเชือกทั้ง 2 เส้นต้องยึดติดกับ D-ring","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e48__x0e27__x0e07__x0e","title":"ห่วงรูปตัวดี: ต้องไม่เป็นสนิม, ไม่มีขอบคม, ไม่เบี้ยวผิดรูป และไม่มีรอยดัดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอเกี่ยว: ต้องไม่ผิดรูป, ไม่มีรอยร้าว และไม่เป็นสนิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e16__x0e1a__x0e25__x0e","title":"แถบล็อคหน้าและเอว: ต้องมีตัวสลักล็อคอยู่ครบถ้วน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e40__x0e","title":"หัวเข็มขัดสายรัดอกและขา: ต้องไม่บิดเบี้ยว, ไม่มีขอบคม, ไม่มีเสี้ยนโลหะ, ไม่มีรอยร้าว และไม่เป็นสนิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายข้อมูล: ต้องมีป้ายข้อมูลติดอยู่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e2d__x0e22__x0e40__x0e","title":"รอยเย็บของสายรัด: รอยเย็บต้องไม่หลุดหรือขาด, ไม่มีรอยด้ายหลุดลุ่ย, ไม่มีรอยไหม้หรือจุดแข็งกระด้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100F7F74401BDC9634FB5B6020ADB9140A6","Created":"2026-11-12T06:57:25Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"5bac45a3-c7c8-44cd-b24b-942848b1418f","ID":2,"InspectionDate":"2026-11-10T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-11-12T06:57:42Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[8c6c52e18d7b4b858cbd72964c7c943e][1]_[1].jpeg\",\"originalImageName\":\"c68e4af9-93dc-4a57-b6a2-bf4efa9bdc59\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[55dda662d3144df393b63e543ba02be5][1]_[3].jpeg\",\"originalImageName\":\"84c5d21b-3ead-430b-8e65-52afc7c133fc\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a9cfcfb6e9604a94972f4c4c029d4aa7][1]_[5].jpeg\",\"originalImageName\":\"4c9cad71-6511-47a4-9c80-9c729c8a936d\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[fa58edf7114c45f485b2f7ab7cdb84b2][1]_[7].jpeg\",\"originalImageName\":\"54d06e29-bfe6-47d7-a1c3-90b9ff475a4c\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[095bed135a114f17a14fc790a15b61f2][1]_[9].jpeg\",\"originalImageName\":\"937bd30d-cb7a-4fd2-9988-fcfd33ec44e0\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[803ffc96246e465a9655d106d06672a8][2]_[11].jpeg\",\"originalImageName\":\"dc9ee9b5-4b6c-43a9-a9e5-072091d5c816\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[a8e7fbedcf6b42019790a50a8feda045][2]_[13].jpeg\",\"originalImageName\":\"0daf6b2a-00b8-4d3c-afc2-ffcdf3738d66\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"พาวเวอร์ออน","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Safe","OData__x0e1b__x0e49__x0e32__x0e22__x0e":"N/A","OData__x0e23__x0e2d__x0e22__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2b__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e2b__x0e48__x0e27__x0e07__x0e":"Safe","OData__x0e40__x0e0a__x0e37__x0e2d__x0e":"Safe","OData__x0e41__x0e16__x0e1a__x0e25__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"POW-001"}},{"listName":"รายการตรวจเครนเหนือศีรษะ","listId":"17d1c78a-99a5-49c6-833e-d463c5069cc5","defaultViewUrl":"/sites/SafetySection/Lists/List22/AllItems.aspx","itemCount":25,"btnLabel":"ตรวจเครนเหนือศีรษะ","browseTitle":"รายการตรวจเครนเหนือศีรษะ","shortName":"เครนเหนือศีรษะ","enName":"Overhead Crane","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-building-lock","order":14,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e2a__x0e","title":"ตัวสะเก็นไม่มีรอยร้าว รอยบิ่น หรือมีการบิดเบี้ยว และไม่มีการดัดแปลง เชื่อม พอก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e01__x0e19__x0e2a__x0e","title":"แกนสลักต้องตรง ไม่คดงอ และหมุนเข้าได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการระบุขนาดและพิกัดน้ำหนักยก (WLL) ที่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e31__x0e01__x0e","title":"สลักนิรภัยของตะขอ (Safety Latch) ต้องอยู่ครบถ้วน ใช้งานได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e1b__x0e49__x0e","title":"มีป้ายบอกพิกัดรับน้ำหนักที่ปลอดภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e25__x0e27__x0e14__x0e2a__x0e","title":"ลวดสลิงหรือสลิงยกต้องไม่มีความเสียหาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพรีโมท ปุ่มกด ใช้งานได้ มีระยะหยุดไม่เกิน 50 cm.","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01006C5ACB253D478B49B1C5E716009BB359","Created":"2026-07-13T07:47:39Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"56973e63-7daa-420b-8c67-bc3ff7dbb9d2","ID":4,"InspectionDate":"2026-07-14T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-15T08:52:04Z","OData__ColorTag":null,"OData__UIVersionString":"18.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[df9b17e2e9ab498fb7c43c77ca81da25][1]_[3].jpeg\",\"originalImageName\":\"2a19fe6d-5f36-49ad-8d44-7dcb91181479\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[931c9778dd044ee9846173e4ea7ee2bf][1]_[5].jpeg\",\"originalImageName\":\"8f2349de-4e54-430e-a34e-2785a9944d1f\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[a2e061b25dd24716a50c23cd5082ee51][1]_[7].jpeg\",\"originalImageName\":\"98ed670f-9bcc-447d-88e5-fb85b5a73469\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[bca2aea5265b44e0bc90119ea6c386cf][1]_[9].jpeg\",\"originalImageName\":\"4cc9af51-2215-44a5-9b79-577525ee4088\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[da61de9f3fbb42b5b228f8f66f573c96][2]_[11].jpeg\",\"originalImageName\":\"0f11780d-b0c8-414b-b2cb-6b6f6e435dfc\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[5b0779e7b2ea4371abbb6c0c5399cd04][2]_[13].jpeg\",\"originalImageName\":\"6fd2e848-53d1-4417-be65-0ff06b38d98f\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e31__x0e27__x0e2a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e1b__x0e49__x0e":"Safe","OData__x0e25__x0e27__x0e14__x0e2a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e31__x0e01__x0e":"Safe","OData__x0e41__x0e01__x0e19__x0e2a__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[e2ad41cdcef34e8fab7a5fdf8dc791d9][1]_[1].jpeg\",\"originalImageName\":\"8fb42bb0-6c99-4ac2-99c8-62dd08f95bfd\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจเครื่องกว้าน","listId":"d17fcecc-74e8-40af-a18b-0314e7731503","defaultViewUrl":"/sites/SafetySection/Lists/List20/AllItems.aspx","itemCount":5,"btnLabel":"ตรวจเครื่องกว้าน","browseTitle":"รายการตรวจเครื่องกว้าน","shortName":"เครื่องกว้าน","enName":"Electric Winch","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-compact-disc","order":15,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e","title":"เครื่องกว้านต้องอยู่ในสภาพดี พร้อมใช้งาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e48__x0e27__x0e19__x0e","title":"ส่วนที่หมุนได้ (เช่น เฟือง หรือข้อต่อ) ต้องมีการ์ดป้องกัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e31__x0e19__x0e1a__x0e","title":"คันบังคับการทำงานต้องสมบูรณ์ ไม่ชำรุดหรือผิดปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e14__x0e23__x0e31__x0e21__x0e","title":"ดรัมม้วนสลิงต้องมีพื้นที่เพียงพอสำหรับม้วนสลิงเก็บได้ทั้งหมด (สลิงไม่ล้นดรัม)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e34__x0e07__x0e","title":"สลิงลวดต้องอยู่ในสภาพสมบูรณ์ ไม่แตกหัก ชำรุด หรือบิดเบี้ยว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e22__x0e","title":"การยึดปลายสลิงต้องทำอย่างถูกต้องตามมาตรฐาน (ไม่ผูกปมเองแบบผิดวิธี)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e31__x0e01__x0e","title":"สลักนิรภัย (Safety Latch) ที่ตัวตะขอต้องมีและใช้งานได้ปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องต้องมีการต่อสายดินตามมาตรฐานความปลอดภัยทางไฟฟ้า","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e0","title":"เครื่องกว้านต้องยึดติดกับโครงสร้างที่แข็งแรงอย่างแน่นหนาและเหมาะสม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต้องไม่ชำรุดเสียหาย และต้องเชื่อมต่อผ่านปลั๊กอุตสาหกรรม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องมีการระบุพิกัดน้ำหนักยกปลอดภัย (Safe Working Load: SWL) ไว้ที่ตัวเครื่องชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_1_x002e__x0e23__x0e39__x0","photoLabel":"11. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":true},{"internalName":"_x0031_1_x002e__x0e23__x0e39__x0","title":"11.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":13,"ComplianceAssetId":null,"ContentTypeId":"0x0100B02AF9669A466646B806218F88C49AD6","Created":"2026-07-15T08:23:33Z","Department":"Crystallization-Centrifugal 2","EditorId":13,"FileSystemObjectType":0,"GUID":"300fb2a7-2145-4446-8faa-68ca1f4dfa47","ID":4,"InspectionDate":"2026-07-14T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-07-15T08:24:21Z","OData__ColorTag":null,"OData__UIVersionString":"26.0","OData__x0031_0_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_0_x002e__x0e23__x0e39__x0][32]_[fc727771ff7f491eb3ccb511b9ecb091][2]_[19].jpeg\",\"originalImageName\":\"1d0d36a1-aed4-46a6-a32c-b543bdd940f4\"}","OData__x0031_1_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_1_x002e__x0e23__x0e39__x0][32]_[34c50a5c8aa140359a9a9b711eaa8ad6][2]_[21].jpeg\",\"originalImageName\":\"248f346f-3e4f-4041-8ee1-32949b5a759f\"}","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[eab9f337a7554f5b846bdaf91a1d5d85][1]_[1].jpeg\",\"originalImageName\":\"3cf8ac84-7334-4950-b730-29b4ae1717e1\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[6444ad5e7a664a0092301f325d62b7a8][1]_[3].jpeg\",\"originalImageName\":\"eb9b198c-a6e7-4d02-90b0-40ec25b11c9c\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[cd4d706911674aed91e6954f57229c18][1]_[5].jpeg\",\"originalImageName\":\"41bf0c76-7b99-4de2-917b-5f9289c18440\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[1d9eaa200a8840cc9aaf1e1123e51fe8][1]_[7].jpeg\",\"originalImageName\":\"8b4dcb2a-9d31-4075-b476-828b7ed953fc\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[1696cc0a460647dea6b61d4f30fb0ec1][1]_[9].jpeg\",\"originalImageName\":\"b66f44a8-21de-46c6-aff7-358f8207cf3c\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[fa3d3ae679b6463eb10e17894a97e42e][2]_[11].jpeg\",\"originalImageName\":\"788a10ec-7967-4c07-b756-02be95438217\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[40b3ccd4e8aa4d668dd2546134bb68e3][2]_[13].jpeg\",\"originalImageName\":\"4eec5d7f-a0b5-4ce3-9668-bd9f84e6337f\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[b7f7fa2acac541f9ab9b959d29ef7b40][2]_[15].jpeg\",\"originalImageName\":\"1fbc61c0-7ee7-40ee-939f-e74bc6bf6caa\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[01bfb55c79d14c268e8022a097f9b47b][2]_[17].jpeg\",\"originalImageName\":\"72952999-5473-4b68-a143-e0ba73852293\"}","OData__x0e01__x0e32__x0e23__x0e22__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e31__x0e19__x0e1a__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e14__x0e23__x0e31__x0e21__x0e":"N/A","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-07-30T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e31__x0e01__x0e":"Safe","OData__x0e2a__x0e25__x0e34__x0e07__x0e":"N/A","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2a__x0e48__x0e27__x0e19__x0e":"N/A","OData__x0e40__x0e04__x0e23__x0e37__x0e":"Safe","OData__x0e40__x0e04__x0e23__x0e37__x0e0":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CEN-01"}},{"listName":"รายการตรวจเลื่อยไฟฟ้า","listId":"420de0bf-4841-4ecc-8b34-5269bb3d3fb4","defaultViewUrl":"/sites/SafetySection/Lists/List13/AllItems.aspx","itemCount":6,"btnLabel":"ตรวจเลื่อยไฟฟ้า","browseTitle":"รายการตรวจเลื่อยไฟฟ้า","shortName":"เลื่อยไฟฟ้า","enName":"Electric Saw","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-scissors","order":16,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊ก ไม่แตก ไม่หัก ฉนวนสมบูรณ์","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องภายนอก ไม่มีรอยแตกหัก น็อตครบทุกตัว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ควบคุม กดง่าย คืนตัวทันที ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e43__x0e1a__x0e40__x0e25__x0e","title":"ใบเลื่อย คม ตรง ยึดแน่นกับตัวเครื่อง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e48__x0e2d__x0e07__x0e","title":"ช่องระบายอากาศไม่มีฝุ่นอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100486AAA43F7495D40A2BD108F19C64A4B","Created":"2026-05-01T09:07:40Z","Department":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"abfc8db5-c776-4f9a-8267-924486e0bf92","ID":2,"InspectionDate":"2026-04-30T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-01T09:07:49Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ac03d926822b4602a22a0b3a4e423cf6][1]_[3].jpeg\",\"originalImageName\":\"7ec2ce0b-9555-47e4-8324-bf5c82acdab6\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[40f7dcccc0864e4a851b7b653d13fec6][1]_[5].jpeg\",\"originalImageName\":\"ae89cb14-c849-46af-bf97-b797851bf147\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[49087c3f64ac43989d6dbfac4204de0d][1]_[7].jpeg\",\"originalImageName\":\"4ff78af7-f966-4896-9953-4545f7dcd501\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[e1efe7c9b5f8480f805b1a6af9e1c1fa][1]_[9].jpeg\",\"originalImageName\":\"fd3c4cfd-bcaa-475f-93d9-2d5e1aa965bb\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e48__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e43__x0e1a__x0e40__x0e25__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[5568fb3acf9749f0a5ee58a40492aa52][1]_[1].jpeg\",\"originalImageName\":\"d6edcb16-74bc-460b-9d2f-1c109fa131bb\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY-001"}},{"listName":"รายการตรวจเครื่องเป่าลม","listId":"e74b515f-6933-4da5-ba83-e9a526a713a3","defaultViewUrl":"/sites/SafetySection/Lists/List14/AllItems.aspx","itemCount":2,"btnLabel":"ตรวจเครื่องเป่าลม","browseTitle":"รายการตรวจเครื่องเป่าลม","shortName":"เครื่องเป่าลม","enName":"Air Blower","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-wind","order":17,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องและโครงสร้าง ไม่มีรอยแตกร้าว สกรูยึดแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e48__x0e2d__x0e40__x0e","title":"ท่อเป่าลม สวมล็อกกับตัวเครื่องแน่นหนา ไม่หลวมหลุดง่าย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์และปุ่มควบคุม กดเปิด-ปิดได้ลื่นไหล ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e48__x0e2d__x0e07__x0e","title":"ช่องระบายความร้อนไม่มีฝุ่นหรือเศษวัสดุอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟ ต้องไม่ฉักขาด ปลั๊กไฟ ขาปลั๊กไม่บิดงอหรือไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e49__x0e2d__x0e19__x0e","title":"ก้อนแบตเตอรี่ ไม่มีรอยบวม แตก หน้าสัมผัส จุดเชื่อมต่อระหว่างแบตเตอรี่กับเครื่องต้องสะอาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010085AAF1BEE01AA04A94E0E5E2F37D3EAE","Created":"2026-05-01T09:10:51Z","Department":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"90cd67e9-ae6d-4844-be55-9a79474fc3a9","ID":2,"InspectionDate":"2026-04-30T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-01T09:11:02Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[48fe24a9328747f4a0148cd9640a9322][1]_[3].jpeg\",\"originalImageName\":\"10b5f9ff-a415-4d1f-b78e-74d5eedc5958\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[43656ec75a2048e2bc5d0648ab3eeeb9][1]_[5].jpeg\",\"originalImageName\":\"ba3649e3-71f8-4a5d-be37-62a93faf33e3\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[dfd5ce63c9104cf080eed070eb5226d0][1]_[7].jpeg\",\"originalImageName\":\"07585aa8-d88b-4eac-be99-53c7de581aa1\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[47903180c7d14701b00cce2f18d4a3fa][1]_[9].jpeg\",\"originalImageName\":\"ff9c1f4b-46c8-4d2d-a49a-a1fce4960928\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[c35f064ddee14d03bed8b5f67ae77832][2]_[11].jpeg\",\"originalImageName\":\"359b39bb-9c4e-4889-8106-edfe2e5f08f4\"}","OData__x0e01__x0e49__x0e2d__x0e19__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e48__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e17__x0e48__x0e2d__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[fbc60d187f094ac89de8b36aa774fe77][1]_[1].jpeg\",\"originalImageName\":\"c93c2713-d24f-4bff-a790-48ed14f3ccbf\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY-001"}},{"listName":"รายการตรวจปลั๊กไฟ สายไฟ","listId":"ee3c42ae-8396-47e1-8a19-653b4242d8c2","defaultViewUrl":"/sites/SafetySection/Lists/List17/AllItems.aspx","itemCount":160,"btnLabel":"ตรวจปลั๊กไฟ สายไฟ","browseTitle":"รายการตรวจปลั๊กไฟ สายไฟ","shortName":"ปลั๊กไฟ สายไฟ","enName":"Power Plugs \u0026 Cords","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-plug","order":18,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010064D49169E9BDEA4C85F7BA73E2D0D794","Created":"2026-05-10T07:21:21Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"fb1a43e5-b151-446f-a3b9-264be3825fd2","ID":2,"InspectionDate":"2026-05-09T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-10T07:21:27Z","OData__ColorTag":null,"OData__UIVersionString":"9.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[f5b98cc80ca24cc7b28cb6c38a585a42][1]_[1].jpeg\",\"originalImageName\":\"0cee7fd9-db9c-48b4-b5e4-1f6d2703f93d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[1f6bfb67f6b14a7cb458ec9c34628a42][1]_[3].jpeg\",\"originalImageName\":\"7ab58acf-5298-44ac-a854-52bb35f836fb\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[4c4ecfacc39248d4a2b56d64ec106ea9][1]_[5].jpeg\",\"originalImageName\":\"c145095d-9fea-4f88-a808-0ac738a218a5\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[aa56552eaba94a4e9ee40a57d5e894c2][1]_[7].jpeg\",\"originalImageName\":\"326956f4-af4d-4447-8351-552766484df3\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"TPS","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TPS-001"}},{"listName":"รายการตรวจพัดลม","listId":"f39cdafa-139f-4d17-af4b-77a9189421cb","defaultViewUrl":"/sites/SafetySection/Lists/List21/AllItems.aspx","itemCount":17,"btnLabel":"ตรวจพัดลม","browseTitle":"รายการตรวจพัดลม","shortName":"พัดลม","enName":"Ventilation Fan","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-arrows-spin","order":19,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพภายนอกและโครงสร้าง: ไม่มีรอยบุบหนัก ยึดแน่นกับขาตั้ง ลูกยางรองขาพัดลมอยู่ครบเพื่อลดการสั่นสะเทือน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e41__x0e01__x0e","title":"ตะแกรงหน้า-หลัง: ตะแกรงเหล็กครอบใบพัดต้องอยู่ในสภาพสมบูรณ์ ไม่หัก ไม่บิดเบี้ยว เพื่อป้องกันมือหรือสิ่งแปลกปลอมหลุดเข้าไป","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊กไฟ: สายไฟต้องไม่มีรอยฉีกขาด ฉนวนไม่เปลือย ปลั๊กพ่วงต้องมีระบบสายดิน ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์และระบบควบคุม: สวิตช์เปิด-ปิด (ตรงหูหิ้ว) ต้องมีฝาครอบกันน้ำ/ฝุ่น สภาพแน่นหนา ไม่หลุดหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e34__x0e28__x0e17__x0e","title":"ทิศทางการหมุนและการไหลของลม: ตรวจสอบลูกศรบอกทิศทางลมข้างตัวถัง ลมต้องเป่าออกไปในทิศทางที่ถูกต้อง ไม่ย้อนกลับ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e0","title":"สภาพใบพัดและการทำงาน: เมื่อเปิดสวิตช์ทดสอบ ใบพัดหมุนนิ่ง ไม่แกว่ง ไม่มีเสียงดังโครกครากผิดปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e1","title":"สภาพเนื้อผ้าใบและขดลวด: ท่อผ้าใบต้องไม่มีรอยฉีกขาด ตะเข็บไม่หลุด ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e15__x0e","title":"การต่อเข้ากับตัวพัดลม: สายรัดหรือห่วงล็อกท่อต้องรัดเข้ากับขอบพัดลมได้แน่นหนา ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e2","title":"สภาพภายในท่อ: ไม่มีสิ่งอุดตัน หรือเศษขยะค้างอยู่ข้างในท่อ ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x01000069BDC0855AE24984FB16851B62C83A","Created":"2026-05-25T09:47:38Z","Department":"ผู้รับเหมา","EditorId":124,"FileSystemObjectType":0,"GUID":"375a1204-abdc-4516-ae20-4efa40176ee9","ID":2,"InspectionDate":"2026-05-18T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-25T09:47:57Z","OData__ColorTag":null,"OData__UIVersionString":"19.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[50ea50e4319947c398be6e7038cd3c56][1]_[1].jpeg\",\"originalImageName\":\"1d4b3a99-43d6-4854-9e7b-4ac7bec689b4\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[f4a111f3a6e142dca960a427253c8404][1]_[3].jpeg\",\"originalImageName\":\"1820106f-3f3b-492e-88dc-83a83a7d4d8f\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a15705fded964dec864a3e334a0149bd][1]_[5].jpeg\",\"originalImageName\":\"bd6b1580-2b59-40c8-b6e9-345d2b1c8102\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[de443f8c286f4bf4993dffaf94b98668][1]_[7].jpeg\",\"originalImageName\":\"c7b9acc3-e99b-43bd-a831-77ca3559419e\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[02ff7b1b2c064970a6b5570f7d1dc7d2][1]_[9].jpeg\",\"originalImageName\":\"18c60428-175f-4c1a-9b34-c1cb4473bb4a\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[d81f2fa4baf34d90b5cdc830d5963a07][2]_[11].jpeg\",\"originalImageName\":\"c99e2029-88ed-4dc9-b9f3-073cc0254447\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[01496463f686478fa5a7bf7aa87a1528][2]_[13].jpeg\",\"originalImageName\":\"4a1ca634-3063-49fa-a2b8-57fb4afce911\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[ae75663752ba48c3a136d624faf4af4b][2]_[15].jpeg\",\"originalImageName\":\"edb23084-520c-4caf-a929-5d6dd8cf3784\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[ac90f7ed1a91440384c7a20a85b69410][2]_[17].jpeg\",\"originalImageName\":\"15355255-e4f1-4d16-939b-40091b7257b7\"}","OData__x0e01__x0e32__x0e23__x0e15__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"Thai-A","OData__x0e15__x0e30__x0e41__x0e01__x0e":"Safe","OData__x0e17__x0e34__x0e28__x0e17__x0e":"N/A","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e20__x0e32__x0e1e__x0e0":"N/A","OData__x0e2a__x0e20__x0e32__x0e1e__x0e1":"N/A","OData__x0e2a__x0e20__x0e32__x0e1e__x0e2":"N/A","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"N/A","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TA-001"}},{"listName":"รายการตรวจนั่งร้าน","listId":"289be5f1-4e41-4dd5-831b-99774c76ec9d","defaultViewUrl":"/sites/SafetySection/Lists/List16/AllItems.aspx","itemCount":14,"btnLabel":"ตรวจนั่งร้าน","browseTitle":"รายการตรวจนั่งร้าน","shortName":"นั่งร้าน","enName":"Scaffolding","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-table-cells","order":20,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e25__x0e","title":"ตัวล็อก/ข้อต่อ: ต้องใช้ข้อต่อที่ถูกต้อง และล็อกแน่นทุกจุด ไม่มีการใช้ลวดมัดแทน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1c__x0e48__x0e19__x0e","title":"แผ่นทางเดิน : ต้องปูเต็มพื้นที่ ไม่ห่างกันเกินไป ไม่มีช่องว่างที่คนจะตกลงไปได้ และแผ่นไม้/เหล็กต้องไม่ชำรุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e0","title":"ค้ำยัน : ต้องมีค้ำยันแนวทแยง เพื่อป้องกันนั่งร้านโย้หรือล้มพับ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100B2F331B52E60254D90EFD1F7E7A09590","Created":"2026-05-13T08:13:54Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"a8b14c78-baaf-43b1-ab63-f5637ef5ed5a","ID":2,"InspectionDate":"2026-05-12T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-13T08:14:06Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[76fbf4739ac54b798a430bc234ffbc7d][1]_[1].jpeg\",\"originalImageName\":\"91622c2a-3d70-49ba-bd74-d2644d01a674\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[cae468e25c274b8fb7ac237df11a75a0][1]_[3].jpeg\",\"originalImageName\":\"b9e35641-ba05-4feb-83b5-f177894e6051\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a5d1f4974a05431497f762269eed0438][1]_[5].jpeg\",\"originalImageName\":\"68817db4-3417-48de-ba8b-3606c2d3a26e\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[f09cbae8554c4cf1b60000e6710d208b][1]_[7].jpeg\",\"originalImageName\":\"b93ee4a4-8fbf-47b3-bf78-b8cf2a790cb0\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[3658362898fa48599afef18f5bd1ebe9][1]_[9].jpeg\",\"originalImageName\":\"508ce5d7-2407-4efc-a27c-25f0ed6efb75\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[52769f3a8b3b4932b8625e6a2a51344b][2]_[11].jpeg\",\"originalImageName\":\"65e6d4db-bb7c-44a5-9f73-4d206058c1f1\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[52e051fcdf204f32a50ab3c65732f016][2]_[13].jpeg\",\"originalImageName\":\"edfec942-a7a2-4188-9560-931926da2526\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[574ff5b422f84ad1ad59168f3ef16765][2]_[15].jpeg\",\"originalImageName\":\"ef144c73-baf5-48ba-9aea-05a69e11d239\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"N/A","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"N/A","OData__x0e04__x0e49__x0e33__x0e22__x0e0":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"สแตนดาสคลูลิ่ง","OData__x0e15__x0e31__x0e27__x0e25__x0e":"Safe","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e41__x0e1c__x0e48__x0e19__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"SCS-001"}},{"listName":"รายการตรวจบันได","listId":"b6918bdc-312b-473e-be3f-7bcf90a22699","defaultViewUrl":"/sites/SafetySection/Lists/List11/AllItems.aspx","itemCount":1,"btnLabel":"ตรวจบันได","browseTitle":"รายการตรวจบันได","shortName":"บันได","enName":"Portable Ladder","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-stairs","order":21,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":217,"ComplianceAssetId":null,"ContentTypeId":"0x010086B99F1646459141A2DD3E81048E71D5","Created":"2026-06-08T07:35:14Z","Department":"GS_รถบรรทุก","EditorId":217,"FileSystemObjectType":0,"GUID":"cf1a1019-7971-4cf4-9805-3a58063090b0","ID":2,"InspectionDate":"2026-06-07T17:00:00Z","InspectorName":"นาย สุขสมมาตร พุกวัฒนะ","Modified":"2026-06-08T07:35:20Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[980008b3a0bc4dac82e1cd031544c0f0][1]_[1].jpeg\",\"originalImageName\":\"d01ffd36-8426-47fc-a0a0-4eccdf546056\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[eac6fc9a49cf4751aba58ec75ce9716f][1]_[3].jpeg\",\"originalImageName\":\"199df19a-4876-4658-a059-f53892d8a234\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[069aa15fa69b40d08a6f6be06aa14038][1]_[5].jpeg\",\"originalImageName\":\"49fd1dfd-e841-493e-9cc6-8b02568e4900\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[d4dd2a1bd8cd4b6ebaa785b0079e93ed][1]_[7].jpeg\",\"originalImageName\":\"cd7a604b-d4be-45cc-8a63-047e62dd6e73\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[904513300b7642229e1a5ca40fb3c72f][1]_[9].jpeg\",\"originalImageName\":\"424ae68f-f9da-4815-ac97-e632e76ad827\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"Safe","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"Gs Transport ","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"04"}},{"listName":"รายการตรวจรถลากพาเลท","listId":"17347ba5-b957-49c0-8b90-476fd9490463","defaultViewUrl":"/sites/SafetySection/Lists/List15/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจรถลากพาเลท","browseTitle":"รายการตรวจรถลากพาเลท","shortName":"รถลากพาเลท","enName":"Hand Pallet Truck","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-dolly","order":22,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01006DA22DB90A61D841B3E94BE21147950E","Created":"2026-11-07T10:45:51Z","Department":"Refinery_Packing","EditorId":12,"FileSystemObjectType":0,"GUID":"0c89f9d9-1b29-4f9c-95c1-daa86b99b710","ID":2,"InspectionDate":"2026-11-04T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-11-07T10:46:01Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[0b89bf27915040809df81591ac92f422][1]_[1].jpeg\",\"originalImageName\":\"ab4e08cd-73a6-46ca-9a93-ba97eba2c145\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[c3041d4a19704bc4a1f11e9f4998bb95][1]_[3].jpeg\",\"originalImageName\":\"43d072ba-aa7f-4a21-95d9-ca7625effe0a\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[965b28fa2d8f48cfb93e791393e7698a][1]_[5].jpeg\",\"originalImageName\":\"35b4f9d1-0c67-4464-861e-d926dbe09782\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[03cb41b9cd0e47d0b03c6c66f60726c2][1]_[7].jpeg\",\"originalImageName\":\"124df8f2-6b0f-4135-b0e0-700f05c97f89\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[b11517746a1b456d805141e903cbb4dc][1]_[9].jpeg\",\"originalImageName\":\"5c6f6782-ca1c-4a25-a25c-a0534221713b\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"Safe","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"RF-001"}},{"listName":"รายการตรวจรถโฟล์คลิฟท์","listId":"af1a9d95-4918-4eb1-a1e5-c56dbf163044","defaultViewUrl":"/sites/SafetySection/Lists/List24/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจรถโฟล์คลิฟท์","browseTitle":"รายการตรวจรถโฟล์คลิฟท์","shortName":"รถโฟล์คลิฟท์","enName":"Forklift","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-truck-ramp-box","order":23,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","departmentChoices":["Warehouse","Vehicle"],"inspector":"InspectorName","inspectorChoices":["นาย อิทธิวัฒน์ สามแท่น","นาย อภิสิทธิ์ เลิศศิริ"],"date":"InspectionDate","title":"Title","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพทั่วไป การรั่วซึม ความเสียหายและความสะอาด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e22__x0e32__x0e07__x0e41__x0e","title":"ยางและล้อ สภาพยาง แรงดัน น็อตล้อ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e07__x0e32__x0e23__x0e2d__x0e","title":"งา รอยร้าว บิดเบี้ยว สึกหรอ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบไฮดรอลิก","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e","title":"เครื่องยนต์และแบตเตอรี่ การสตาร์ท ชาร์จ ขั้วแบต","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e0","title":"ระบบเชื้อเพลิง ดีเซล LPG การรั่วไหล สภาพสายส่ง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e1","title":"ระบบบังคับเลี้ยวราบรื้น ระยะฟรีพวงมาลัย 20-60 มม.","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e1a__x0e23__x0e01__x0e","title":"เบรก ใช้งานได้ เหยียบแล้วหยุด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e1a__x0e32__x0e30__x0e","title":"เบาะนั่งและเข็มขัดนิรภัย มีการยึดแน่น","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e44__x0e1f__x0e41__x0e15__x0e","title":"ไฟ แตร และสัญญาณเตือน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e25__x0e31__x0e07__x0e","title":"หลังคา รอยร้าว การยึดติดที่มั่นคง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_1_x002e__x0e23__x0e39__x0","photoLabel":"11. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายเตือนและป้ายบอกพิกัด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_2_x002e__x0e23__x0e39__x0","photoLabel":"12. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e14__x0e2a__x0e2d__x0e","title":"ทดสอบการยก การยกขึ้นลง ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_3_x002e__x0e23__x0e39__x0","photoLabel":"13. รูปภาพประกอบ"},{"internalName":"_x0e16__x0e31__x0e07__x0e14__x0e","title":"ถังดับเพลิง พร้อมใช้งาน แรงดัน และวันหมดอายุ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_4_x002e__x0e23__x0e39__x0","photoLabel":"14. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e0","title":"สภาพโดยรวม ทดสอบฟังก์ชันการทำงาน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_5_x002e__x0e23__x0e39__x0","photoLabel":"15. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":false},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":false},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":false},{"internalName":"_x0031_1_x002e__x0e23__x0e39__x0","title":"11.รูปภาพประกอบ","required":false},{"internalName":"_x0031_2_x002e__x0e23__x0e39__x0","title":"12.รูปภาพประกอบ","required":false},{"internalName":"_x0031_3_x002e__x0e23__x0e39__x0","title":"13.รูปภาพประกอบ","required":false},{"internalName":"_x0031_4_x002e__x0e23__x0e39__x0","title":"14.รูปภาพประกอบ","required":false},{"internalName":"_x0031_5_x002e__x0e23__x0e39__x0","title":"15.รูปภาพประกอบ","required":false}],"afterPhotoFields":[],"sampleItem":null},{"listName":"รายการตรวจจุดหมุน ป้ายเตือน","listId":"ec42d4d8-2ab2-4828-96ba-7fd48f440365","defaultViewUrl":"/sites/SafetySection/Lists/List23/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจจุดหมุน ป้ายเตือน","browseTitle":"รายการตรวจจุดหมุน ป้ายเตือน","shortName":"จุดหมุน ป้ายเตือน","enName":"Machine Guard \u0026 Signs","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-triangle-exclamation","order":24,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e23__x0e32__x0e27__x0e01__x0e","title":"ราวกันตกรอบเครื่องจักร_ทางเดิน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e31__x0e49__x0e27__x0e","title":"รั้วกันเขตห้ามใกล้จุดหมุน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e04__x0e","title":"จุดครอบเฟืองโซ่","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e04__x0e0","title":"จุดครอบเพลา","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายเตือนอันตราย","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องติดเทปกันลื่นที่บันได","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจชุดดับเพลิง","listId":"645eab8e-d090-41e1-9013-6bdeee646d0b","defaultViewUrl":"/sites/SafetySection/Lists/List18/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจชุดดับเพลิง","browseTitle":"รายการตรวจชุดดับเพลิง","shortName":"ชุดดับเพลิง","enName":"Fire Fighting Suit","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-fire-extinguisher","order":25,"metaFields":{"remark":"Remark","mainPhoto":"PhotoEqiupment","inspector":"InspectorName","inspectorChoices":["กานต์เทพ","อิทธิวัฒน์","อภิสิทธิ์"],"date":"InspectDate","gps":"GPS_location","location":"Location","resultChoices":["ปกติ","ผิดปกติ"],"title":"Title","result":"StatusStatus"},"questions":[{"internalName":"Box","title":"ชุดดับเพลิง","type":"Number","required":false,"choices":null,"photoField":"PhotoEqiupment","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"Light","title":"หมวกดับเพลิง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"2. รูปภาพประกอบ"},{"internalName":"Battery","title":"หมวกผ้าคลุม","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"3. รูปภาพประกอบ"},{"internalName":"Cleaning","title":"ถุงมือหนัง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e2d__x0e07__x0e40__x0e","title":"รองเท้าบูทดับเพลิง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[],"afterPhotoFields":[],"sampleItem":null}]};

        // Custom SVG illustrations for each equipment card on the Home screen (matching Power Apps white card thumbnails)
        const EQUIPMENT_SVGS = {
            "รายการตรวจสลิง": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><circle cx="58" cy="45" r="28" fill="none" stroke="#64748b" stroke-width="7" stroke-dasharray="6,2"/><circle cx="62" cy="45" r="22" fill="none" stroke="#94a3b8" stroke-width="5"/><path d="M30 70 L95 20" stroke="#475569" stroke-width="6" stroke-linecap="round"/></svg>`,
            "Webbing Sling": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><path d="M25 65 L80 20" stroke="#eab308" stroke-width="14" stroke-linecap="round"/><path d="M35 72 L90 27" stroke="#facc15" stroke-width="12" stroke-linecap="round"/><circle cx="23" cy="67" r="7" fill="none" stroke="#94a3b8" stroke-width="4"/><circle cx="88" cy="25" r="7" fill="none" stroke="#94a3b8" stroke-width="4"/></svg>`,
            "รายการตรวจสเก็น": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><path d="M38 62 V36 a22 22 0 1 1 44 0 V62" fill="none" stroke="#94a3b8" stroke-width="12" stroke-linecap="round"/><line x1="28" y1="62" x2="92" y2="62" stroke="#dc2626" stroke-width="9" stroke-linecap="round"/><circle cx="28" cy="62" r="7" fill="#dc2626"/></svg>`,
            "รายการตรวจรอกโยก": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><line x1="45" y1="30" x2="45" y2="78" stroke="#475569" stroke-width="4" stroke-dasharray="4,3"/><circle cx="48" cy="30" r="14" fill="#f97316" stroke="#1e293b" stroke-width="3"/><path d="M48 30 L88 65" stroke="#f97316" stroke-width="9" stroke-linecap="round"/><circle cx="48" cy="30" r="5" fill="#1e293b"/></svg>`,
            "รายการตรวจรอกสาว": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><line x1="52" y1="45" x2="52" y2="82" stroke="#475569" stroke-width="4" stroke-dasharray="4,2"/><line x1="68" y1="45" x2="68" y2="82" stroke="#475569" stroke-width="4" stroke-dasharray="4,2"/><rect x="38" y="24" width="44" height="32" rx="12" fill="#f97316" stroke="#c2410c" stroke-width="3"/><path d="M55 12 a7 7 0 1 1 10 8" fill="none" stroke="#f97316" stroke-width="4"/></svg>`,
            "รายการตรวจแคลมป์ยกแผ่นเหล็ก": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><path d="M42 28 H78 L85 68 H65 V48 H55 V68 H35 Z" fill="#f97316"/><circle cx="60" cy="18" r="8" fill="none" stroke="#f97316" stroke-width="5"/><circle cx="60" cy="58" r="5" fill="#1e293b"/></svg>`,
            "รายการตรวจตู้เชื่อม": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="25" y="22" width="70" height="48" rx="4" fill="#dc2626" stroke="#1e293b" stroke-width="3"/><rect x="32" y="30" width="24" height="14" fill="#1e293b"/><circle cx="75" cy="37" r="6" fill="#1e293b"/><circle cx="42" cy="58" r="4" fill="#1e293b"/><circle cx="58" cy="58" r="4" fill="#1e293b"/></svg>`,
            "รายการตรวจสว่าน": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="42" y="24" width="42" height="22" rx="5" fill="#0284c7"/><path d="M68 46 L76 74 H88 L80 46 Z" fill="#1e293b"/><rect x="28" y="31" width="14" height="8" fill="#475569"/><line x1="12" y1="35" x2="28" y2="35" stroke="#64748b" stroke-width="3"/></svg>`,
            "รายการตรวจหินเจียร": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><ellipse cx="34" cy="55" rx="18" ry="12" fill="#475569" stroke="#1e293b" stroke-width="3"/><path d="M40 46 L88 26 L94 38 L46 58 Z" fill="#0d9488"/><line x1="36" y1="45" x2="26" y2="28" stroke="#1e293b" stroke-width="5" stroke-linecap="round"/></svg>`,
            "รายการตรวจไฟเบอร์": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="22" y="64" width="76" height="10" rx="2" fill="#334155"/><circle cx="62" cy="46" r="18" fill="#475569"/><path d="M42 46 A20 20 0 0 1 84 46 Z" fill="#eab308"/><line x1="35" y1="22" x2="62" y2="46" stroke="#eab308" stroke-width="6" stroke-linecap="round"/></svg>`,
            "รายการตรวจเครื่องแยงจุ๊บ": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="26" y="25" width="36" height="26" rx="4" fill="#f97316" stroke="#1e293b" stroke-width="2"/><ellipse cx="64" cy="62" rx="28" ry="12" fill="none" stroke="#1e293b" stroke-width="6"/></svg>`,
            "รายการตรวจชุดตัดแก๊ส": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="64" y="18" width="16" height="56" rx="6" fill="#1e293b"/><rect x="40" y="38" width="20" height="36" rx="5" fill="#0284c7"/><path d="M35 20 H85 V76 H35" fill="none" stroke="#16a34a" stroke-width="3"/></svg>`
        };

        const app = {
            config: APP_CONFIG,
            homeMode: 'PRIMARY12',
            currentScreen: 'home',
            currentList: null,
            currentItems: [],
            selectedItem: null,
            isEditMode: false,
            sortAscending: false,
            formPhotos: {},
            msalInstance: null,
            accessToken: null,
            webhookUrl: localStorage.getItem('ksp_flow_webhook') || '',

            async init() {
                this.currentList = this.config.equipmentLists[0];
                this.renderHomeGrid();
                this.renderManualsScreen();

                // Restore saved MSAL Client ID if present
                const savedClientId = localStorage.getItem('ksp_msal_client_id');
                if (savedClientId) {
                    document.getElementById('msalClientIdInput').value = savedClientId;
                }
                if (this.webhookUrl) {
                    document.getElementById('flowWebhookInput').value = this.webhookUrl;
                }

                // Check URL parameters (?list=...&code=...)
                const params = new URLSearchParams(window.location.search);
                const qList = params.get('list');
                if (qList) {
                    const match = this.config.equipmentLists.find(l => l.listName === qList || l.shortName === qList);
                    if (match) {
                        await this.openEquipmentModule(match.listName);
                    }
                }

                await this.checkConnectionStatus();
            },

            ODataKey(internalName) {
                if (!internalName) return '';
                return internalName.startsWith('_') ? ('OData_' + internalName) : internalName;
            },

            readField(item, internalName) {
                if (!item || !internalName) return null;
                if (item[internalName] !== undefined) return item[internalName];
                const ok = this.ODataKey(internalName);
                if (item[ok] !== undefined) return item[ok];
                return null;
            },

            parseThumbnailUrl(rawVal, item) {
                if (!rawVal) return null;
                if (typeof rawVal === 'string') {
                    if (rawVal.startsWith('data:image') || rawVal.startsWith('http')) return rawVal;
                    try {
                        const parsed = JSON.parse(rawVal);
                        if (parsed && parsed.fileName && this.currentList) {
                            const itemId = item?.ID || item?.Id;
                            if (itemId) {
                                return `${this.config.siteUrl}/Lists/${encodeURIComponent(this.currentList.defaultViewUrl.split('/Lists/')[1]?.split('/')[0] || this.currentList.listName)}/Attachments/${itemId}/${encodeURIComponent(parsed.fileName)}`;
                            }
                        }
                    } catch (e) {}
                }
                return null;
            },

            async checkConnectionStatus() {
                const pill = document.getElementById('connStatusPill');
                const modeText = document.getElementById('modalConnModeText');

                // 1. Check if running directly on SharePoint domain
                if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
                    pill.textContent = 'เชื่อมต่อ SharePoint Online (Direct)';
                    pill.className = 'px-2.5 py-0.5 rounded-full text-[11px] bg-emerald-500/20 text-emerald-300 border border-emerald-400/30';
                    if (modeText) modeText.textContent = 'Direct SharePoint Session';
                    return;
                }

                // 2. Check Vercel Serverless API /api/sharepoint?action=status
                try {
                    const res = await fetch('/api/sharepoint?action=status');
                    if (res.ok) {
                        const data = await res.json();
                        if (data.configuredMode === 'POWER_AUTOMATE_WEBHOOK' || data.configuredMode === 'AZURE_APP_ONLY') {
                            pill.textContent = 'เชื่อมต่อ SharePoint API แล้ว';
                            if (modeText) modeText.textContent = data.configuredMode;
                            return;
                        }
                    }
                } catch (e) {}
            },

            toggleWideMode() {
                const wrapper = document.getElementById('canvasWrapper');
                const icon = document.getElementById('layoutToggleIcon');
                const text = document.getElementById('layoutToggleText');
                const isWide = wrapper.classList.toggle('pa-wide-mode');
                icon.className = isWide ? 'fa-solid fa-desktop' : 'fa-solid fa-mobile-screen-button';
                text.textContent = isWide ? 'มุมมองเต็มจอ' : 'มุมมองมือถือ';
                this.renderHomeGrid();
            },

            setHomeMode(mode) {
                this.homeMode = mode;
                const b12 = document.getElementById('homeTab12');
                const b25 = document.getElementById('homeTab25');
                if (mode === 'PRIMARY12') {
                    b12.className = 'px-3 py-1 rounded-full text-xs font-bold bg-[#FFBF00] text-[#002575] shadow';
                    b25.className = 'px-3 py-1 rounded-full text-xs font-semibold bg-white/15 text-white hover:bg-white/25';
                } else {
                    b25.className = 'px-3 py-1 rounded-full text-xs font-bold bg-[#FFBF00] text-[#002575] shadow';
                    b12.className = 'px-3 py-1 rounded-full text-xs font-semibold bg-white/15 text-white hover:bg-white/25';
                }
                this.renderHomeGrid();
            },

            toggleExtraEquipment() {
                this.setHomeMode(this.homeMode === 'PRIMARY12' ? 'ALL25' : 'PRIMARY12');
            },

            renderHomeGrid() {
                const grid = document.getElementById('homeEquipmentGrid');
                const isWide = document.getElementById('canvasWrapper').classList.contains('pa-wide-mode');
                grid.className = `px-3.5 py-2 grid ${isWide ? 'grid-cols-3 sm:grid-cols-4 md:grid-cols-6' : 'grid-cols-3'} gap-3`;

                const lists = this.homeMode === 'PRIMARY12'
                    ? this.config.equipmentLists.filter(l => l.isPrimary12)
                    : this.config.equipmentLists;

                grid.innerHTML = lists.map(l => {
                    const svg = EQUIPMENT_SVGS[l.listName] || `<div class="w-full h-full bg-white flex items-center justify-center text-[#002575] text-3xl"><i class="fa-solid ${l.icon}"></i></div>`;
                    return `
                    <div onclick="app.openEquipmentModule('${l.listName.replace(/'/g, "\\'")}')" class="cursor-pointer group flex flex-col items-center gap-1.5">
                        <div class="w-full aspect-[4/3] bg-white rounded-xl overflow-hidden shadow-md border-2 border-white group-hover:border-amber-300 transition flex items-center justify-center p-1 relative">
                            ${svg}
                            <span class="absolute top-1 right-1 px-1.5 py-0.2 rounded-full bg-slate-900/75 text-white text-[10px] font-bold">${l.itemCount}</span>
                        </div>
                        <button type="button" class="pa-btn-green w-full py-1.5 px-1 text-[11px] sm:text-xs text-center leading-tight truncate shadow">
                            ${l.btnLabel}
                        </button>
                    </div>`;
                }).join('');
            },

            renderManualsScreen() {
                const grid = document.getElementById('manualsTwoColGrid');
                const col1 = this.config.powerAppsManuals.filter(m => m.col === 1);
                const col2 = this.config.powerAppsManuals.filter(m => m.col === 2);

                const renderBtn = (m) => `
                    <div onclick="app.openManualDetail('${m.listName.replace(/'/g, "\\'")}', '${m.title.replace(/'/g, "\\'")}')" class="flex items-center gap-1.5 cursor-pointer group">
                        <div class="w-8 h-9 rounded border-2 border-white flex flex-col items-center justify-center shrink-0 bg-white/10 group-hover:bg-white/20">
                            <i class="fa-regular fa-file-pdf text-xs text-white"></i>
                            <span class="text-[8px] font-bold tracking-tighter">PDF</span>
                        </div>
                        <button type="button" class="pa-btn-orange flex-1 py-1.5 px-2 text-[11px] leading-tight text-center shadow">
                            ${m.title}
                        </button>
                    </div>
                `;

                grid.innerHTML = `
                    <div class="space-y-2.5">${col1.map(renderBtn).join('')}</div>
                    <div class="space-y-2.5">${col2.map(renderBtn).join('')}</div>
                `;
            },

            openManualDetail(listName, manualTitle) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName);
                document.getElementById('manualModalTitle').textContent = manualTitle;
                const body = document.getElementById('manualModalBody');

                if (listObj) {
                    body.innerHTML = `
                        <div class="p-3.5 rounded-xl bg-amber-50 border border-amber-200 text-amber-950 text-xs">
                            <p class="font-bold">มาตรฐานการตรวจเช็คความปลอดภัย (${listObj.browseTitle})</p>
                            <p class="mt-0.5 text-amber-800">ฐานข้อมูล SharePoint List: <code>${listObj.listName}</code></p>
                        </div>
                        <div class="space-y-2">
                            <h4 class="font-bold text-slate-800 text-xs uppercase">รายการจุดตรวจสำคัญ (${listObj.questions.length} ข้อ):</h4>
                            <ol class="list-decimal list-inside space-y-2 text-xs sm:text-sm text-slate-700">
                                ${listObj.questions.map(q => `<li class="p-2.5 rounded-lg bg-slate-50 border border-slate-200 leading-relaxed">${q.title}</li>`).join('')}
                            </ol>
                        </div>
                    `;
                    const btn = document.getElementById('manualModalInspectBtn');
                    btn.onclick = () => {
                        this.closeManualModal();
                        this.openEquipmentModule(listObj.listName);
                    };
                }
                document.getElementById('manualModal').classList.remove('hidden');
            },

            closeManualModal() {
                document.getElementById('manualModal').classList.add('hidden');
            },

            navigate(screenId) {
                ['home', 'manuals', 'browse', 'detail', 'form'].forEach(s => {
                    const el = document.getElementById(`screen-${s}`);
                    if (s === screenId) el.classList.remove('hidden');
                    else el.classList.add('hidden');
                });
                this.currentScreen = screenId;
                window.scrollTo({ top: 0, behavior: 'smooth' });
            },

            async openEquipmentModule(listName) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName) || this.config.equipmentLists[0];
                this.currentList = listObj;

                // Apply module header color (#36B04B green or #742774 purple)
                ['browseHeaderBar', 'detailHeaderBar', 'formHeaderBar'].forEach(id => {
                    document.getElementById(id).style.backgroundColor = listObj.headerColor || '#36B04B';
                });
                document.getElementById('browseHeaderTitle').textContent = listObj.browseTitle;
                document.getElementById('detailHeaderTitle').textContent = listObj.browseTitle;
                document.getElementById('formHeaderTitle').textContent = listObj.browseTitle;

                this.navigate('browse');
                await this.loadItemsForCurrentList();
            },

            getLocalItemsKey(listId) {
                return `ksp_items_${listId}`;
            },

            async loadItemsForCurrentList() {
                const listObj = this.currentList;
                const icon = document.getElementById('browseRefreshIcon');
                if (icon) icon.classList.add('fa-spin');

                try {
                    // 1. If running on SharePoint domain, call SharePoint REST directly
                    if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
                        const res = await fetch(`${this.config.siteUrl}/_api/web/lists(guid'${listObj.listId}')/items?$top=200&$orderby=Id desc&$expand=AttachmentFiles`, {
                            headers: { 'Accept': 'application/json;odata=nometadata' },
                            credentials: 'include'
                        });
                        if (res.ok) {
                            const data = await res.json();
                            this.currentItems = data.value || [];
                            listObj.itemCount = this.currentItems.length;
                            this.renderBrowseGallery();
                            return;
                        }
                    }

                    // 2. If custom Webhook URL or Vercel API is configured
                    if (this.webhookUrl) {
                        const res = await fetch(this.webhookUrl, {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({ action: 'getItems', siteUrl: this.config.siteUrl, listId: listObj.listId })
                        });
                        if (res.ok) {
                            const data = await res.json();
                            this.currentItems = data.value || data || [];
                            this.renderBrowseGallery();
                            return;
                        }
                    }

                    const headers = {};
                    if (this.accessToken) headers['Authorization'] = `Bearer ${this.accessToken}`;
                    const apiRes = await fetch(`/api/sharepoint?action=getItems&listId=${listObj.listId}`, { headers });
                    if (apiRes.ok) {
                        const data = await apiRes.json();
                        if (data && Array.isArray(data.value)) {
                            this.currentItems = data.value;
                            this.renderBrowseGallery();
                            return;
                        }
                    }
                } catch (e) {} finally {
                    if (icon) icon.classList.remove('fa-spin');
                }

                // 3. Fallback: Combine real extracted SharePoint SampleItem + locally created items
                const savedLocal = JSON.parse(localStorage.getItem(this.getLocalItemsKey(listObj.listId)) || '[]');
                const seedItems = [];
                if (listObj.sampleItem) {
                    seedItems.push(listObj.sampleItem);
                }
                this.currentItems = [...savedLocal, ...seedItems];
                this.renderBrowseGallery();
            },

            async refreshCurrentList() {
                await this.loadItemsForCurrentList();
                this.toast('รีเฟรชรายการเรียบร้อยแล้ว', 'success');
            },

            toggleSortOrder() {
                this.sortAscending = !this.sortAscending;
                this.renderBrowseGallery();
            },

            renderBrowseGallery() {
                const container = document.getElementById('browseGalleryContainer');
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const q = (document.getElementById('browseSearchInput')?.value || '').trim().toLowerCase();

                let items = [...this.currentItems].filter(item => {
                    if (!q) return true;
                    const title = String(item.Title || '').toLowerCase();
                    const dept = String(this.readField(item, mf.department) || '').toLowerCase();
                    const inspector = String(this.readField(item, mf.inspector) || '').toLowerCase();
                    return title.includes(q) || dept.includes(q) || inspector.includes(q);
                });

                items.sort((a, b) => {
                    const tA = String(a.Title || '');
                    const tB = String(b.Title || '');
                    return this.sortAscending ? tA.localeCompare(tB) : tB.localeCompare(tA);
                });

                if (items.length === 0) {
                    container.innerHTML = `
                        <div class="py-16 text-center text-slate-400 space-y-2">
                            <p class="text-sm">ยังไม่มีรายการตรวจในหมวดนี้</p>
                            <button onclick="app.openNewForm()" class="pa-btn-green px-4 py-1.5 text-xs">
                                + สร้างรายการใหม่
                            </button>
                        </div>`;
                    return;
                }

                container.innerHTML = items.map((item, idx) => {
                    const itemId = item.ID || item.Id || (idx + 1);
                    const rawDate = this.readField(item, mf.date) || item.Created;
                    const dateStr = rawDate ? new Date(rawDate).toLocaleDateString('en-US') : '';
                    const dept = this.readField(item, mf.department) || '';
                    const result = this.readField(item, mf.result) || '';

                    // Check if any photo exists in local or sample data
                    let thumbUrl = null;
                    for (const qItem of (listObj.questions || [])) {
                        if (qItem.photoField) {
                            const pVal = this.readField(item, qItem.photoField);
                            if (pVal && typeof pVal === 'string' && pVal.startsWith('data:image')) {
                                thumbUrl = pVal;
                                break;
                            }
                        }
                    }

                    return `
                    <div onclick="app.openDetailView(${itemId})" class="px-4 py-3.5 hover:bg-slate-50 cursor-pointer flex items-center justify-between gap-3 transition border-l-4 ${idx === 0 ? 'border-l-[#1c3d72]' : 'border-l-transparent'}">
                        <div class="flex items-center gap-3.5 min-w-0">
                            ${thumbUrl ? `<img src="${thumbUrl}" class="w-14 h-14 rounded object-cover border border-slate-200 shrink-0" />` : ''}
                            <div class="min-w-0">
                                <h3 class="text-sm font-bold text-slate-900 truncate">${item.Title || '-'}</h3>
                                <p class="text-xs text-slate-600 mt-0.5">${dateStr}</p>
                                <p class="text-xs font-medium text-slate-700">${dept}</p>
                                ${result ? `<span class="inline-block mt-1 text-[11px] font-bold ${result === 'ผ่าน' || result === 'ปกติ' ? 'text-emerald-700' : 'text-rose-600'}">${result}</span>` : ''}
                            </div>
                        </div>
                        <i class="fa-solid fa-chevron-right text-slate-400 text-sm"></i>
                    </div>`;
                }).join('');
            },

            openDetailView(itemId) {
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const item = this.currentItems.find(x => (x.ID || x.Id) == itemId) || this.currentItems[0];
                if (!item) return;
                this.selectedItem = item;

                const rawDate = this.readField(item, mf.date) || item.Created;
                const dateStr = rawDate ? new Date(rawDate).toLocaleDateString('en-US') : '';
                const dept = this.readField(item, mf.department) || '';
                const contractor = this.readField(item, mf.contractor) || '';
                const remark = this.readField(item, mf.remark) || '';
                const result = this.readField(item, mf.result) || '';
                const inspector = this.readField(item, mf.inspector) || '';
                const completedDate = this.readField(item, mf.completedDate);
                const completedStr = completedDate ? new Date(completedDate).toLocaleDateString('en-US') : '';

                const renderPhotoBlock = (fieldInternalName) => {
                    const rawVal = this.readField(item, fieldInternalName);
                    if (!rawVal) return `<div class="text-xs text-slate-400">-</div>`;
                    if (typeof rawVal === 'string' && rawVal.startsWith('data:image')) {
                        return `<img src="${rawVal}" class="w-48 h-36 object-cover rounded border border-slate-300 mx-auto my-1" />`;
                    }
                    const spImgUrl = this.parseThumbnailUrl(rawVal, item);
                    if (spImgUrl) {
                        return `<img src="${spImgUrl}" onerror="this.outerHTML='<div class=\\'p-3 rounded bg-slate-100 text-xs text-slate-500 text-center\\'><i class=\\'fa-regular fa-image mr-1\\'></i>รูปภาพแนบใน SharePoint</div>'" class="w-48 h-36 object-cover rounded border border-slate-300 mx-auto my-1" />`;
                    }
                    return `<div class="p-2.5 rounded bg-slate-100 text-xs text-slate-600"><i class="fa-regular fa-image mr-1"></i>มีรูปภาพประกอบใน SharePoint</div>`;
                };

                let html = `
                    <div>
                        <span class="pa-label">${listObj.listName === 'รายการตรวจชุดตัดแก๊ส' ? 'Title' : 'ชื่อเรื่อง'}</span>
                        <p class="text-sm text-slate-900">${item.Title || '-'}</p>
                    </div>
                    <div>
                        <span class="pa-label">InspectionDate</span>
                        <p class="text-sm text-slate-900">${dateStr || '-'}</p>
                    </div>
                    <div>
                        <span class="pa-label">${mf.department || 'Department'}</span>
                        <p class="text-sm text-slate-900">${dept || '-'}</p>
                    </div>
                    <div>
                        <span class="pa-label">ชื่อบริษัท (กรณีเลือกผู้รับเหมา)</span>
                        <p class="text-sm text-slate-900">${contractor || ''}</p>
                    </div>
                `;

                (listObj.questions || []).forEach((q, idx) => {
                    const ans = this.readField(item, q.internalName) || '-';
                    html += `
                        <div>
                            <span class="pa-label">${q.title}</span>
                            <p class="text-sm font-medium ${ans === 'Unsafe' ? 'text-rose-600 font-bold' : 'text-slate-900'}">${ans}</p>
                        </div>
                    `;
                    if (q.photoField) {
                        html += `
                            <div>
                                <span class="pa-label">${q.photoLabel || (idx + 1) + '.รูปภาพประกอบ'}</span>
                                ${renderPhotoBlock(q.photoField)}
                            </div>
                        `;
                    }
                });

                html += `
                    <div>
                        <span class="pa-label">ข้อเสนอแนะแก้ไขปรับปรุง</span>
                        <p class="text-sm text-slate-900">${remark}</p>
                    </div>
                    <div>
                        <span class="pa-label">สรุปผลตรวจ</span>
                        <p class="text-sm font-bold ${result === 'ผ่าน' ? 'text-emerald-700' : 'text-rose-600'}">${result}</p>
                    </div>
                    <div>
                        <span class="pa-label">InspectorName</span>
                        <p class="text-sm text-slate-900">${inspector}</p>
                    </div>
                    <div>
                        <span class="pa-label">Photo_After1</span>
                        ${renderPhotoBlock('Photo_After1')}
                    </div>
                    <div>
                        <span class="pa-label">Photo_After2</span>
                        ${renderPhotoBlock('Photo_After2')}
                    </div>
                    <div>
                        <span class="pa-label">วันที่ดำเนินการเสร็จสิ้น</span>
                        <p class="text-sm text-slate-900">${completedStr}</p>
                    </div>
                `;

                document.getElementById('detailBodyContainer').innerHTML = html;
                this.navigate('detail');
            },

            openNewForm() {
                this.isEditMode = false;
                this.selectedItem = null;
                this.formPhotos = {};
                this.renderFormScreen(null);
                this.navigate('form');
            },

            openEditForm() {
                this.isEditMode = true;
                this.formPhotos = {};
                this.renderFormScreen(this.selectedItem);
                this.navigate('form');
            },

            cancelForm() {
                this.navigate(this.isEditMode ? 'detail' : 'browse');
            },

            renderFormScreen(item) {
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const depts = mf.departmentChoices || this.config.defaultDepartments || [];
                const inspectors = mf.inspectorChoices || this.config.defaultInspectors || [];

                const titleVal = item ? (item.Title || '') : '';
                const deptVal = item ? (this.readField(item, mf.department) || '') : '';
                const contractorVal = item ? (this.readField(item, mf.contractor) || '') : '';
                const rawDate = item ? (this.readField(item, mf.date)) : new Date().toISOString();
                const dateVal = rawDate ? new Date(rawDate).toISOString().split('T')[0] : new Date().toISOString().split('T')[0];
                const remarkVal = item ? (this.readField(item, mf.remark) || '') : '';
                const resultVal = item ? (this.readField(item, mf.result) || 'ผ่าน') : 'ผ่าน';
                const inspectorVal = item ? (this.readField(item, mf.inspector) || '') : '';
                const completedRaw = item ? this.readField(item, mf.completedDate) : null;
                const completedVal = completedRaw ? new Date(completedRaw).toISOString().split('T')[0] : '';

                const renderPhotoInput = (fieldKey, label) => `
                    <div>
                        <label class="pa-label">${label}</label>
                        <label class="block w-44 h-32 mx-auto border border-dashed border-slate-300 bg-slate-100 hover:bg-slate-200/70 rounded cursor-pointer relative overflow-hidden flex items-center justify-center">
                            <input type="file" accept="image/*" class="hidden" onchange="app.handlePhotoUpload('${fieldKey}', this)" />
                            <img id="preview_${fieldKey}" class="hidden w-full h-full object-cover" />
                            <span class="px-2 py-1 bg-white/90 text-slate-800 text-[11px] font-medium rounded shadow-sm">แตะหรือคลิกเพื่อเพิ่มรูปภาพ</span>
                        </label>
                    </div>
                `;

                let html = `
                    <div>
                        <label class="pa-label">${listObj.listName === 'รายการตรวจชุดตัดแก๊ส' ? 'Title' : 'ชื่อเรื่อง'}</label>
                        <input type="text" id="pa_Title" required value="${titleVal.replace(/"/g, '&quot;')}" placeholder="เช่น ML3-001" class="pa-input" />
                    </div>

                    <div>
                        <label class="pa-label">${mf.department || 'Department'}</label>
                        <div class="pa-select-wrapper">
                            <select id="pa_Department" required class="pa-input appearance-none pr-10">
                                <option value="">ค้นหารายการ</option>
                                ${depts.map(d => `<option value="${d}" ${d === deptVal ? 'selected' : ''}>${d}</option>`).join('')}
                            </select>
                            <div class="pa-select-icon"><i class="fa-solid fa-chevron-down text-xs"></i></div>
                        </div>
                    </div>

                    <div>
                        <label class="pa-label">ชื่อบริษัท (กรณีเลือกผู้รับเหมา)</label>
                        <input type="text" id="pa_Contractor" value="${contractorVal.replace(/"/g, '&quot;')}" class="pa-input" />
                    </div>

                    <div>
                        <label class="pa-label">InspectionDate</label>
                        <input type="date" id="pa_InspectionDate" value="${dateVal}" required class="pa-input" />
                    </div>
                `;

                (listObj.questions || []).forEach((q, idx) => {
                    const curAns = item ? (this.readField(item, q.internalName) || 'Safe') : 'Safe';
                    const choices = (q.choices && q.choices.length > 0) ? q.choices : ['Safe', 'Unsafe', 'N/A'];

                    html += `
                        <div>
                            <label class="pa-label">${q.title}</label>
                            <div class="pa-select-wrapper">
                                <select id="pa_q_${q.internalName}" onchange="app.autoUpdateOverallResult()" class="pa-input appearance-none pr-10">
                                    ${choices.map(c => `<option value="${c}" ${c === curAns ? 'selected' : ''}>${c}</option>`).join('')}
                                </select>
                                <div class="pa-select-icon"><i class="fa-solid fa-chevron-down text-xs"></i></div>
                            </div>
                        </div>
                    `;

                    if (q.photoField) {
                        html += renderPhotoInput(q.photoField, q.photoLabel || `${idx + 1}.รูปภาพประกอบ`);
                    }
                });

                const resChoices = mf.resultChoices || ['ผ่าน', 'ไม่ผ่าน'];
                html += `
                    <div>
                        <label class="pa-label">ข้อเสนอแนะแก้ไขปรับปรุง</label>
                        <input type="text" id="pa_Remark" value="${remarkVal.replace(/"/g, '&quot;')}" class="pa-input" />
                    </div>

                    <div>
                        <label class="pa-label">สรุปผลตรวจ</label>
                        <div class="pa-select-wrapper">
                            <select id="pa_Result" class="pa-input appearance-none pr-10">
                                ${resChoices.map(rc => `<option value="${rc}" ${rc === resultVal ? 'selected' : ''}>${rc}</option>`).join('')}
                            </select>
                            <div class="pa-select-icon"><i class="fa-solid fa-chevron-down text-xs"></i></div>
                        </div>
                    </div>

                    <div>
                        <label class="pa-label">InspectorName</label>
                        <div class="pa-select-wrapper">
                            <select id="pa_InspectorName" required class="pa-input appearance-none pr-10">
                                <option value="">ค้นหารายการ</option>
                                ${inspectors.map(ins => `<option value="${ins}" ${ins === inspectorVal ? 'selected' : ''}>${ins}</option>`).join('')}
                            </select>
                            <div class="pa-select-icon"><i class="fa-solid fa-chevron-down text-xs"></i></div>
                        </div>
                    </div>

                    ${renderPhotoInput('Photo_After1', 'Photo_After1')}
                    ${renderPhotoInput('Photo_After2', 'Photo_After2')}

                    <div>
                        <label class="pa-label">วันที่ดำเนินการเสร็จสิ้น</label>
                        <input type="date" id="pa_CompletedDate" value="${completedVal}" class="pa-input" />
                    </div>
                `;

                document.getElementById('formFieldsContainer').innerHTML = html;
            },

            handlePhotoUpload(fieldKey, inputEl) {
                const file = inputEl.files?.[0];
                if (!file) return;
                const reader = new FileReader();
                reader.onload = e => {
                    this.formPhotos[fieldKey] = e.target.result;
                    const img = document.getElementById(`preview_${fieldKey}`);
                    if (img) {
                        img.src = e.target.result;
                        img.classList.remove('hidden');
                    }
                };
                reader.readAsDataURL(file);
            },

            autoUpdateOverallResult() {
                const listObj = this.currentList;
                let hasUnsafe = false;
                (listObj.questions || []).forEach(q => {
                    const val = document.getElementById(`pa_q_${q.internalName}`)?.value;
                    if (val === 'Unsafe' || val === 'ไม่ผ่าน' || val === 'ผิดปกติ') hasUnsafe = true;
                });
                const resSel = document.getElementById('pa_Result');
                if (resSel) {
                    resSel.value = hasUnsafe ? 'ไม่ผ่าน' : 'ผ่าน';
                }
            },

            async submitForm(event) {
                event.preventDefault();
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};

                const payload = {
                    Title: document.getElementById('pa_Title')?.value.trim() || ''
                };

                if (mf.department) payload[this.ODataKey(mf.department)] = document.getElementById('pa_Department')?.value || null;
                if (mf.contractor) payload[this.ODataKey(mf.contractor)] = document.getElementById('pa_Contractor')?.value.trim() || null;
                if (mf.date) {
                    const d = document.getElementById('pa_InspectionDate')?.value;
                    if (d) payload[this.ODataKey(mf.date)] = new Date(d).toISOString();
                }
                if (mf.remark) payload[this.ODataKey(mf.remark)] = document.getElementById('pa_Remark')?.value.trim() || null;
                if (mf.result) payload[this.ODataKey(mf.result)] = document.getElementById('pa_Result')?.value || null;
                if (mf.inspector) payload[this.ODataKey(mf.inspector)] = document.getElementById('pa_InspectorName')?.value || null;
                if (mf.completedDate) {
                    const cd = document.getElementById('pa_CompletedDate')?.value;
                    payload[this.ODataKey(mf.completedDate)] = cd ? new Date(cd).toISOString() : null;
                }

                (listObj.questions || []).forEach(q => {
                    const val = document.getElementById(`pa_q_${q.internalName}`)?.value;
                    if (val) payload[this.ODataKey(q.internalName)] = val;
                });

                // Try saving to SharePoint via Direct REST, Webhook, or Vercel API
                let savedRemotely = false;
                try {
                    if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
                        const digRes = await fetch(`${this.config.siteUrl}/_api/contextinfo`, {
                            method: 'POST',
                            headers: { 'Accept': 'application/json;odata=nometadata' },
                            credentials: 'include'
                        });
                        if (digRes.ok) {
                            const dig = (await digRes.json()).FormDigestValue;
                            const url = this.isEditMode && this.selectedItem
                                ? `${this.config.siteUrl}/_api/web/lists(guid'${listObj.listId}')/items(${this.selectedItem.ID || this.selectedItem.Id})`
                                : `${this.config.siteUrl}/_api/web/lists(guid'${listObj.listId}')/items`;
                            const headers = {
                                'Accept': 'application/json;odata=nometadata',
                                'Content-Type': 'application/json;odata=nometadata',
                                'X-RequestDigest': dig
                            };
                            if (this.isEditMode) {
                                headers['IF-MATCH'] = '*';
                                headers['X-HTTP-Method'] = 'MERGE';
                            }
                            const spRes = await fetch(url, { method: 'POST', headers, credentials: 'include', body: JSON.stringify(payload) });
                            if (spRes.ok) savedRemotely = true;
                        }
                    } else if (this.webhookUrl) {
                        const res = await fetch(this.webhookUrl, {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                action: this.isEditMode ? 'updateItem' : 'createItem',
                                siteUrl: this.config.siteUrl,
                                listId: listObj.listId,
                                itemId: this.selectedItem ? (this.selectedItem.ID || this.selectedItem.Id) : null,
                                payload
                            })
                        });
                        if (res.ok) savedRemotely = true;
                    } else {
                        const headers = { 'Content-Type': 'application/json' };
                        if (this.accessToken) headers['Authorization'] = `Bearer ${this.accessToken}`;
                        const apiRes = await fetch('/api/sharepoint', {
                            method: 'POST',
                            headers,
                            body: JSON.stringify({
                                action: this.isEditMode ? 'updateItem' : 'createItem',
                                listId: listObj.listId,
                                itemId: this.selectedItem ? (this.selectedItem.ID || this.selectedItem.Id) : null,
                                payload
                            })
                        });
                        if (apiRes.ok) savedRemotely = true;
                    }
                } catch (e) {}

                // Always store/update in local storage cache as well so UI updates immediately
                const localKey = this.getLocalItemsKey(listObj.listId);
                const localItems = JSON.parse(localStorage.getItem(localKey) || '[]');
                const newRecord = {
                    ID: this.isEditMode && this.selectedItem ? (this.selectedItem.ID || this.selectedItem.Id) : Date.now(),
                    Created: new Date().toISOString(),
                    ...payload
                };
                Object.keys(this.formPhotos).forEach(pk => {
                    newRecord[this.ODataKey(pk)] = this.formPhotos[pk];
                });

                if (this.isEditMode && this.selectedItem) {
                    const idx = localItems.findIndex(x => (x.ID || x.Id) == newRecord.ID);
                    if (idx >= 0) localItems[idx] = newRecord;
                    else localItems.unshift(newRecord);
                } else {
                    localItems.unshift(newRecord);
                    listObj.itemCount = (Number(listObj.itemCount) || 0) + 1;
                }
                localStorage.setItem(localKey, JSON.stringify(localItems));

                this.toast(savedRemotely ? 'บันทึกข้อมูลลง SharePoint Online สำเร็จ!' : 'บันทึกรายการตรวจเรียบร้อยแล้ว', 'success');
                this.renderHomeGrid();
                await this.loadItemsForCurrentList();
                this.navigate('browse');
            },

            async deleteCurrentItem() {
                if (!this.selectedItem) return;
                if (!confirm(`ต้องการลบรายการ "${this.selectedItem.Title || ''}" ใช่หรือไม่?`)) return;

                const itemId = this.selectedItem.ID || this.selectedItem.Id;
                const localKey = this.getLocalItemsKey(this.currentList.listId);
                const localItems = JSON.parse(localStorage.getItem(localKey) || '[]').filter(x => (x.ID || x.Id) != itemId);
                localStorage.setItem(localKey, JSON.stringify(localItems));

                this.currentItems = this.currentItems.filter(x => (x.ID || x.Id) != itemId);
                this.toast('ลบรายการเรียบร้อยแล้ว', 'info');
                this.renderBrowseGallery();
                this.navigate('browse');
            },

            openAuthModal() {
                document.getElementById('authModal').classList.remove('hidden');
            },

            closeAuthModal() {
                document.getElementById('authModal').classList.add('hidden');
            },

            async signInWithMSAL() {
                const clientId = document.getElementById('msalClientIdInput')?.value.trim();
                if (!clientId) {
                    this.toast('กรุณาระบุ Azure AD Client ID', 'warning');
                    return;
                }
                localStorage.setItem('ksp_msal_client_id', clientId);
                try {
                    this.msalInstance = new msal.PublicClientApplication({
                        auth: {
                            clientId,
                            authority: `https://login.microsoftonline.com/${this.config.tenantId}`,
                            redirectUri: window.location.origin
                        }
                    });
                    const loginRes = await this.msalInstance.loginPopup({
                        scopes: ['https://kpsugar.sharepoint.com/AllSites.Write']
                    });
                    this.accessToken = loginRes.accessToken;
                    document.getElementById('authBtnLabel').textContent = loginRes.account?.name || 'ล็อกอินแล้ว';
                    document.getElementById('connStatusPill').textContent = 'เชื่อมต่อ SharePoint (MSAL)';
                    this.toast(`ล็อกอินสำเร็จ: ${loginRes.account?.username}`, 'success');
                    this.closeAuthModal();
                } catch (err) {
                    this.toast(`MSAL Error: ${err.message}`, 'error');
                }
            },

            saveWebhookUrl() {
                const url = document.getElementById('flowWebhookInput')?.value.trim() || '';
                this.webhookUrl = url;
                localStorage.setItem('ksp_flow_webhook', url);
                this.toast('บันทึก Power Automate Webhook URL เรียบร้อยแล้ว', 'success');
                this.closeAuthModal();
            },

            toast(msg, type = 'success') {
                const container = document.getElementById('toastContainer');
                const bg = type === 'success' ? 'bg-emerald-600' : (type === 'warning' ? 'bg-amber-500' : (type === 'error' ? 'bg-rose-600' : 'bg-slate-800'));
                const el = document.createElement('div');
                el.className = `pointer-events-auto px-4 py-2.5 rounded-xl shadow-lg text-white text-xs sm:text-sm font-medium flex items-center gap-2 ${bg}`;
                el.innerHTML = `<i class="fa-solid fa-circle-check"></i><span>${msg}</span>`;
                container.appendChild(el);
                setTimeout(() => el.remove(), 3500);
            }
        };

        window.addEventListener('DOMContentLoaded', () => app.init());
    </script>
</body>
</html>
