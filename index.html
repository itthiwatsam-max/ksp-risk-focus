<!DOCTYPE html>
<html lang="th">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
    <title>KSP Risk Focus | ระบบตรวจอุปกรณ์และประเมินความเสี่ยง</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <script src="https://cdn.tailwindcss.com"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css" />
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
    <!-- MSAL.js for Microsoft 365 / SharePoint Login -->
    <script src="https://alcdn.msauth.net/browser/2.38.0/js/msal-browser.min.js"></script>
    <style>
        :root {
            --mint-primary: #38c998;
            --mint-dark: #1fa97c;
            --mint-soft: #e6f9f2;
            --peach-primary: #ff9f59;
            --peach-soft: #fff2e6;
            --sky-primary: #4ea8de;
            --sky-soft: #eaf5fc;
            --lavender-primary: #9b7ede;
            --lavender-soft: #f3effc;
            --rose-primary: #f2738c;
            --rose-soft: #fdeef1;
            --butter-primary: #f4b942;
            --butter-soft: #fef8e7;
            --surface-bg: #f4f7f8;
        }
        * {
            -webkit-tap-highlight-color: transparent;
        }
        body {
            font-family: 'Prompt', sans-serif;
            background: linear-gradient(135deg, #e9f2f1 0%, #f5f7fb 50%, #eef4f8 100%);
            margin: 0;
            padding: 0;
            color: #1e293b;
            min-height: 100vh;
        }
        /* Custom Scrollbar */
        ::-webkit-scrollbar {
            width: 6px;
            height: 6px;
        }
        ::-webkit-scrollbar-track {
            background: transparent;
        }
        ::-webkit-scrollbar-thumb {
            background: #cbd5e1;
            border-radius: 999px;
        }

        /* Soft UI Card Shadows */
        .soft-card {
            background: #ffffff;
            border-radius: 24px;
            box-shadow: 0 10px 30px -8px rgba(30, 41, 59, 0.06), 0 2px 6px -1px rgba(30, 41, 59, 0.03);
            border: 1px solid rgba(255, 255, 255, 0.9);
        }
        .soft-card-sm {
            background: #ffffff;
            border-radius: 18px;
            box-shadow: 0 6px 18px -6px rgba(30, 41, 59, 0.06);
            border: 1px solid #f1f5f9;
        }
        .soft-pill-mint {
            background: linear-gradient(135deg, #43d3a2 0%, #2cb687 100%);
            color: #ffffff;
            box-shadow: 0 8px 20px -4px rgba(56, 201, 152, 0.45);
        }
        .soft-pill-peach {
            background: linear-gradient(135deg, #ffaa6b 0%, #f78839 100%);
            color: #ffffff;
            box-shadow: 0 8px 20px -4px rgba(255, 159, 89, 0.45);
        }

        /* Mobile Frame vs Responsive Desktop WebApp */
        .app-shell {
            display: flex;
            min-height: 100dvh;
            width: 100%;
        }

        /* Phone Preview Frame Mode (Desktop Only) */
        body.mode-phone-preview {
            background: linear-gradient(135deg, #d7ebe8 0%, #e7ecf2 50%, #dceefb 100%);
        }
        body.mode-phone-preview .app-shell {
            justify-content: center;
            align-items: flex-start;
            padding: 20px 12px 36px;
        }
        body.mode-phone-preview .desktop-sidebar {
            display: none !important;
        }
        body.mode-phone-preview .main-viewport {
            width: 100%;
            max-width: 430px;
            background: #f9fbfc;
            border-radius: 46px;
            box-shadow: 0 25px 60px -15px rgba(15, 23, 42, 0.22), 0 0 0 11px #ffffff, 0 0 0 13px #e2e8f0;
            overflow: hidden;
            min-height: 860px;
            display: flex;
            flex-direction: column;
            position: relative;
            padding-bottom: 0 !important;
        }
        body.mode-phone-preview .bottom-nav-bar {
            display: flex !important;
            position: sticky !important;
            bottom: 0;
            left: auto;
            right: auto;
        }
        body.mode-phone-preview .phone-status-bar {
            display: flex !important;
        }

        /* Full Responsive WebApp Mode (Default on Desktop & Native Full-Height on Real Mobile) */
        body.mode-webapp .main-viewport {
            flex: 1;
            display: flex;
            flex-direction: column;
            min-width: 0;
            min-height: 100dvh;
            background: #f6f9fb;
            padding-bottom: calc(88px + env(safe-area-inset-bottom, 0px));
        }
        body.mode-webapp .bottom-nav-bar {
            position: fixed;
            bottom: 0;
            left: 0;
            right: 0;
            padding-bottom: calc(8px + env(safe-area-inset-bottom, 0px));
        }
        @media (min-width: 1024px) {
            body.mode-webapp .main-viewport {
                padding-bottom: 32px;
            }
            body.mode-webapp .bottom-nav-bar {
                display: none !important;
            }
        }
        @media (max-width: 1023px) {
            /* บนหน้าจอมือถือจริง บังคับแสดงแบบเต็มจอเสมอ ไม่ให้เกิดช่องขาวด้านล่างหรือกรอบจำลองซ้อน */
            body.mode-phone-preview .app-shell {
                padding: 0 !important;
            }
            body.mode-phone-preview .main-viewport {
                max-width: 100% !important;
                border-radius: 0 !important;
                box-shadow: none !important;
                min-height: 100dvh !important;
                padding-bottom: calc(88px + env(safe-area-inset-bottom, 0px)) !important;
            }
            body.mode-phone-preview .phone-status-bar {
                display: none !important;
            }
            body.mode-phone-preview .bottom-nav-bar {
                position: fixed !important;
                bottom: 0 !important;
                left: 0 !important;
                right: 0 !important;
                padding-bottom: calc(8px + env(safe-area-inset-bottom, 0px)) !important;
            }
        }
        body.mode-webapp .phone-status-bar {
            display: none;
        }

        /* Active Nav States */
        .bnav-item {
            color: #94a3b8;
            transition: all 0.2s ease;
        }
        .bnav-item.active {
            color: #2cb687;
            font-weight: 600;
        }
        .snav-item {
            color: #64748b;
            transition: all 0.2s ease;
        }
        .snav-item:hover {
            background: #f1f5f9;
            color: #0f172a;
        }
        .snav-item.active {
            background: #e6f9f2;
            color: #1fa97c;
            font-weight: 600;
        }

        /* Form Answer Pill Buttons */
        .ans-pill {
            border: 1.5px solid #e2e8f0;
            background: #f8fafc;
            color: #64748b;
            transition: all 0.18s ease;
        }
        .ans-pill.selected-Safe {
            background: #e6f9f2;
            border-color: #38c998;
            color: #0f766e;
            font-weight: 700;
            box-shadow: 0 4px 12px -2px rgba(56, 201, 152, 0.25);
        }
        .ans-pill.selected-Unsafe {
            background: #fdeef1;
            border-color: #f2738c;
            color: #be123c;
            font-weight: 700;
            box-shadow: 0 4px 12px -2px rgba(242, 115, 140, 0.25);
        }
        .ans-pill.selected-NA {
            background: #f1f5f9;
            border-color: #94a3b8;
            color: #334155;
            font-weight: 700;
        }
    </style>
</head>
<body class="mode-webapp">

    <!-- ==================== FLOATING TOP BAR FOR VIEW SWITCHER & CONNECTION ==================== -->
    <div class="w-full bg-white/90 backdrop-blur-md border-b border-slate-200/70 px-3 sm:px-4 py-2 flex items-center justify-between gap-2 text-xs sticky top-0 z-50">
        <div class="flex items-center gap-2 min-w-0">
            <div onclick="app.switchTab('dashboard')" class="flex items-center gap-1.5 cursor-pointer shrink-0">
                <div class="w-7 h-7 rounded-xl soft-pill-mint flex items-center justify-center text-white text-xs shadow-sm">
                    <i class="fa-solid fa-leaf"></i>
                </div>
                <span class="font-bold text-slate-800 text-sm tracking-tight whitespace-nowrap">Risk <span class="text-[#2cb687]">Focus</span></span>
            </div>
            <span id="connStatusPill" onclick="app.openAuthModal()" class="cursor-pointer px-2.5 py-1 rounded-full text-[11px] font-medium bg-[#e6f9f2] text-[#1fa97c] border border-[#38c998]/30 flex items-center gap-1.5 min-w-0 max-w-[165px] sm:max-w-xs">
                <span class="w-1.5 h-1.5 rounded-full bg-[#2cb687] animate-pulse shrink-0"></span>
                <span id="connStatusText" class="truncate">Google Sheets</span>
            </span>
        </div>

        <div class="flex items-center gap-1.5 sm:gap-2 shrink-0">
            <!-- View Mode Switcher: Desktop Only (Hidden on Real Mobile) -->
            <div class="hidden lg:flex bg-slate-100 p-0.5 rounded-xl items-center text-[11px] font-semibold">
                <button id="btnViewWebapp" onclick="app.setViewportMode('webapp')" class="px-2.5 py-1 rounded-lg bg-white text-slate-800 shadow-sm transition flex items-center gap-1.5">
                    <i class="fa-solid fa-desktop text-[#2cb687]"></i>
                    <span>WebApp เต็มจอ</span>
                </button>
                <button id="btnViewPhone" onclick="app.setViewportMode('phone')" class="px-2.5 py-1 rounded-lg text-slate-500 hover:text-slate-800 transition flex items-center gap-1.5">
                    <i class="fa-solid fa-mobile-screen-button text-[#ff9f59]"></i>
                    <span>มือถือ (Mobile UI)</span>
                </button>
            </div>

            <button onclick="app.syncOfflineQueueNow()" id="offlineQueueBtn" class="hidden px-2.5 py-1.5 rounded-xl bg-amber-100 hover:bg-amber-200 text-amber-800 font-bold transition flex items-center gap-1.5 shadow-sm">
                <i class="fa-solid fa-rotate"></i>
                <span id="offlineQueueText">รอซิงค์ 0</span>
            </button>

            <button onclick="app.openAuthModal()" class="px-2.5 sm:px-3 py-1.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-white font-medium transition flex items-center gap-1.5 shadow-sm">
                <i class="fa-solid fa-table text-emerald-400"></i>
                <span id="authBtnLabel" class="hidden sm:inline">เชื่อมต่อฐานข้อมูล</span>
            </button>
        </div>
    </div>

    <!-- ==================== MAIN APP SHELL ==================== -->
    <div class="app-shell">

        <!-- LEFT SIDEBAR (Visible on Desktop WebApp Mode) -->
        <aside class="desktop-sidebar hidden lg:flex flex-col w-72 bg-white border-r border-slate-200/80 p-5 shrink-0 justify-between sticky top-[45px] h-[calc(100vh-45px)]">
            <div class="space-y-6">
                <!-- Brand Card -->
                <div class="p-4 rounded-3xl bg-gradient-to-br from-[#e6f9f2] via-[#f0fbf7] to-[#eaf5fc] border border-[#38c998]/20 flex items-center gap-3.5">
                    <div class="w-12 h-12 rounded-2xl soft-pill-mint flex items-center justify-center text-white text-xl shrink-0">
                        <i class="fa-solid fa-shield-heart"></i>
                    </div>
                    <div class="min-w-0">
                        <div class="flex items-center gap-1.5">
                            <h2 class="font-bold text-slate-800 text-base leading-tight">Risk Focus</h2>
                            <i class="fa-solid fa-leaf text-[#38c998] text-xs"></i>
                        </div>
                        <p class="text-[11px] text-slate-500 truncate mt-0.5">Kaset Phol Sugar • Safety Section</p>
                    </div>
                </div>

                <!-- Quick CTA Button -->
                <button onclick="app.startQuickInspect()" class="w-full py-3.5 px-4 rounded-2xl soft-pill-mint font-bold text-sm flex items-center justify-center gap-2 hover:opacity-95 transition transform active:scale-98">
                    <i class="fa-solid fa-circle-plus text-base"></i>
                    <span>บันทึกตรวจอุปกรณ์ใหม่</span>
                </button>

                <!-- Navigation Menu -->
                <div class="space-y-1.5">
                    <p class="px-3 text-[11px] font-bold uppercase tracking-wider text-slate-400 mb-2">เมนูหลัก (Main Menu)</p>
                    <button onclick="app.switchTab('dashboard')" id="snav-dashboard" class="snav-item active w-full px-4 py-3 rounded-2xl flex items-center justify-between text-sm">
                        <div class="flex items-center gap-3">
                            <span class="w-8 h-8 rounded-xl bg-[#e6f9f2] text-[#1fa97c] flex items-center justify-center"><i class="fa-solid fa-chart-pie"></i></span>
                            <span class="whitespace-nowrap">หน้าหลัก</span>
                        </div>
                        <span class="text-[11px] px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700 font-bold" id="sideTotalBadge">0</span>
                    </button>

                    <button onclick="app.switchTab('categories')" id="snav-categories" class="snav-item w-full px-4 py-3 rounded-2xl flex items-center justify-between text-sm">
                        <div class="flex items-center gap-3">
                            <span class="w-8 h-8 rounded-xl bg-[#fff2e6] text-[#ff9f59] flex items-center justify-center"><i class="fa-solid fa-layer-group"></i></span>
                            <span class="whitespace-nowrap">หมวดอุปกรณ์</span>
                        </div>
                        <span class="text-[11px] px-2 py-0.5 rounded-full bg-orange-100 text-orange-700 font-bold">28</span>
                    </button>

                    <button onclick="app.switchTab('reports')" id="snav-reports" class="snav-item w-full px-4 py-3 rounded-2xl flex items-center justify-between text-sm">
                        <div class="flex items-center gap-3">
                            <span class="w-8 h-8 rounded-xl bg-[#eaf5fc] text-[#4ea8de] flex items-center justify-center"><i class="fa-solid fa-chart-column"></i></span>
                            <span class="whitespace-nowrap">รายงาน</span>
                        </div>
                    </button>

                    <button onclick="app.switchTab('manuals')" id="snav-manuals" class="snav-item w-full px-4 py-3 rounded-2xl flex items-center justify-between text-sm">
                        <div class="flex items-center gap-3">
                            <span class="w-8 h-8 rounded-xl bg-[#f3effc] text-[#9b7ede] flex items-center justify-center"><i class="fa-solid fa-book-open"></i></span>
                            <span class="whitespace-nowrap">คู่มือมาตรฐาน (PDF)</span>
                        </div>
                        <span class="text-[11px] px-2 py-0.5 rounded-full bg-purple-100 text-purple-700 font-bold">21</span>
                    </button>
                </div>
            </div>

            <!-- Bottom Site Info Card -->
            <div class="p-4 rounded-2xl bg-slate-50 border border-slate-200/70 space-y-2 text-xs">
                <div class="flex items-center justify-between">
                    <span class="font-semibold text-slate-700">ฐานข้อมูลออนไลน์</span>
                    <span id="sideDbBadge" class="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700 text-[10px] font-bold">Google Sheets</span>
                </div>
                <p id="sideDbUrlText" class="text-[11px] text-slate-500 truncate">ยังไม่ได้ระบุ Web App URL</p>
                <div class="grid grid-cols-2 gap-1.5">
                    <button onclick="app.openAuthModal()" class="py-1.5 rounded-xl bg-white border border-slate-200 text-slate-700 font-semibold hover:bg-slate-100 transition text-[11px]">
                        <i class="fa-solid fa-gear mr-1 text-[#2cb687]"></i>ตั้งค่า DB
                    </button>
                    <button onclick="app.syncAllFromGoogleSheets(true)" class="py-1.5 rounded-xl bg-[#e6f9f2] text-[#1fa97c] font-bold hover:bg-emerald-100 transition text-[11px]">
                        <i class="fa-solid fa-rotate mr-1"></i>ซิงค์ชีต
                    </button>
                </div>
            </div>
        </aside>

        <!-- ==================== MAIN VIEWPORT (Responsive WebApp + Mobile Frame) ==================== -->
        <main class="main-viewport">

            <!-- Simulated iOS Status Bar (Only shown in Mobile Frame Preview Mode) -->
            <div class="phone-status-bar hidden items-center justify-between px-7 pt-3 pb-1 text-[11px] font-bold text-slate-800 bg-[#f9fbfc]">
                <span>9:41</span>
                <div class="w-24 h-4 bg-slate-900 rounded-full"></div>
                <div class="flex items-center gap-1.5 text-xs">
                    <i class="fa-solid fa-signal text-[10px]"></i>
                    <i class="fa-solid fa-wifi text-[10px]"></i>
                    <i class="fa-solid fa-battery-full text-xs"></i>
                </div>
            </div>

            <!-- Content Container -->
            <div class="flex-1 px-3.5 sm:px-6 lg:px-8 pt-4 pb-6 max-w-7xl w-full mx-auto space-y-5">

                <!-- ======================================================================= -->
                <!-- TAB 1: DASHBOARD (Inspired by Screen 1 "Family Budget" Soft Pastel UI) -->
                <!-- ======================================================================= -->
                <section id="tab-dashboard" class="space-y-6">

                    <!-- Top Greeting Header & Month Selector Pill + Equipment Group Avatar Bubbles -->
                    <div class="soft-card p-5 sm:p-6">
                        <div class="flex flex-wrap items-start justify-between gap-4">
                            <div>
                                <div class="flex items-center gap-2">
                                    <h1 class="text-2xl sm:text-3xl font-extrabold text-[#2cb687] tracking-tight leading-none">
                                        Risk<br class="sm:hidden" /> <span class="text-slate-800">Focus</span>
                                    </h1>
                                    <span class="w-8 h-8 rounded-2xl bg-[#e6f9f2] text-[#2cb687] flex items-center justify-center text-base shadow-sm">
                                        <i class="fa-solid fa-leaf"></i>
                                    </span>
                                </div>
                                <p class="text-xs text-slate-400 mt-1.5 font-medium">ระบบตรวจอุปกรณ์ก่อนใช้งาน & ประเมินความเสี่ยง (KSP)</p>
                            </div>

                            <!-- Period / Department Filter Pill (like "January 2026 v") -->
                            <div class="flex items-center gap-2">
                                <div class="relative">
                                    <select id="dashDeptFilter" onchange="app.renderDashboard()" class="appearance-none bg-slate-100 hover:bg-slate-200/70 text-slate-700 font-semibold text-xs rounded-full pl-3.5 pr-8 py-2 outline-none cursor-pointer border border-slate-200/80 transition">
                                        <option value="ALL">ทุกแผนก (All Dept)</option>
                                    </select>
                                    <i class="fa-solid fa-chevron-down text-[10px] text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none"></i>
                                </div>
                            </div>
                        </div>

                        <!-- Horizontal Scrollable Equipment Bubbles (All + 28 Equipment Items) -->
                        <div class="mt-5 pt-4 border-t border-slate-100 space-y-2">
                            <div class="flex items-center justify-between gap-2">
                                <span class="text-xs font-bold text-slate-400">เลือกดูตามอุปกรณ์ (เลื่อนแนวนอนได้ครบ 28 หมวด):</span>
                                <div class="flex items-center gap-1.5 shrink-0">
                                    <button type="button" onclick="app.scrollDashBubbles(-260)" title="เลื่อนซ้าย" class="w-7 h-7 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 flex items-center justify-center text-xs transition">
                                        <i class="fa-solid fa-chevron-left"></i>
                                    </button>
                                    <button type="button" onclick="app.scrollDashBubbles(260)" title="เลื่อนขวา" class="w-7 h-7 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 flex items-center justify-center text-xs transition">
                                        <i class="fa-solid fa-chevron-right"></i>
                                    </button>
                                </div>
                            </div>
                            <div id="dashGroupBubbles" class="flex items-start gap-3 overflow-x-auto pb-2 pt-1 scroll-smooth">
                                <!-- Populated by JS -->
                            </div>
                        </div>
                    </div>

                    <!-- Responsive 2-Column Grid on Desktop, Single Stack on Mobile -->
                    <div class="grid grid-cols-1 lg:grid-cols-12 gap-6">

                        <!-- LEFT COLUMN (7 cols on Desktop): Summary Cards + Equipment Breakdown -->
                        <div class="lg:col-span-7 space-y-6">

                            <!-- Summary Cards Section (Matches "Total Family Balance" + Income/Expenses Cards) -->
                            <div class="space-y-3">
                                <div class="flex items-center justify-between px-1">
                                    <h2 class="text-sm font-bold text-slate-800">สรุปภาพรวมความปลอดภัย (Summary Cards)</h2>
                                    <span class="text-[11px] text-slate-400 font-medium">ข้อมูลจริงจาก SharePoint</span>
                                </div>

                                <!-- Hero Balance Card -->
                                <div class="soft-card p-6 text-center relative overflow-hidden bg-gradient-to-b from-white to-[#f4fcf9] border-2 border-[#38c998]/20">
                                    <div class="text-xs font-semibold text-slate-400 uppercase tracking-wider">รายการตรวจอุปกรณ์สะสมทั้งหมด</div>
                                    <div class="mt-1.5 flex items-baseline justify-center gap-2">
                                        <span id="dashHeroTotal" class="text-4xl sm:text-5xl font-extrabold text-[#2cb687] tracking-tight">375</span>
                                        <span class="text-sm font-bold text-slate-400">รายการ</span>
                                    </div>
                                    <div class="mt-2 inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-[#e6f9f2] text-[#1fa97c] text-xs font-bold">
                                        <i class="fa-solid fa-circle-check"></i>
                                        <span id="dashHeroRateText">อัตราความพร้อมใช้งาน 96.5%</span>
                                    </div>
                                </div>

                                <!-- 2 Side-by-Side Sub Cards: Safe (Income style) & Unsafe/Risk (Expense style) -->
                                <div class="grid grid-cols-2 gap-3.5">
                                    <!-- Safe Card -->
                                    <div onclick="app.openReportsWithFilter('SAFE')" class="soft-card-sm p-4 flex items-center justify-between cursor-pointer hover:border-[#38c998] transition">
                                        <div>
                                            <span class="text-xs text-slate-400 font-medium block">ปกติ / ผ่าน (Safe)</span>
                                            <span id="dashSafeCount" class="text-xl sm:text-2xl font-extrabold text-[#2cb687] mt-0.5 block">362</span>
                                            <span class="text-[10px] text-emerald-600 font-semibold">พร้อมใช้งาน</span>
                                        </div>
                                        <div class="w-10 h-10 rounded-full bg-[#e6f9f2] text-[#2cb687] flex items-center justify-center text-base shadow-sm shrink-0">
                                            <i class="fa-solid fa-arrow-up"></i>
                                        </div>
                                    </div>

                                    <!-- Risk / Unsafe Card -->
                                    <div onclick="app.openReportsWithFilter('UNSAFE')" class="soft-card-sm p-4 flex items-center justify-between cursor-pointer hover:border-[#f2738c] transition">
                                        <div>
                                            <span class="text-xs text-slate-400 font-medium block">พบความเสี่ยง (Risk)</span>
                                            <span id="dashUnsafeCount" class="text-xl sm:text-2xl font-extrabold text-[#f2738c] mt-0.5 block">13</span>
                                            <span class="text-[10px] text-rose-500 font-semibold">ติดตามแก้ไข</span>
                                        </div>
                                        <div class="w-10 h-10 rounded-full bg-[#fdeef1] text-[#f2738c] flex items-center justify-center text-base shadow-sm shrink-0">
                                            <i class="fa-solid fa-exclamation"></i>
                                        </div>
                                    </div>
                                </div>
                            </div>

                            <!-- Equipment Breakdown Section (Matches "Family Members Breakdown" pastel progress cards) -->
                            <div class="soft-card p-5 sm:p-6 space-y-4">
                                <div class="flex items-center justify-between">
                                    <div>
                                        <h3 class="text-sm font-bold text-slate-800">สัดส่วนการตรวจแยกตามหมวดอุปกรณ์</h3>
                                        <p class="text-[11px] text-slate-400">รวมทั้งหมด • <span class="text-emerald-600 font-bold">ผ่าน (เขียว)</span> / <span class="text-rose-600 font-bold">ไม่ผ่าน (แดง)</span></p>
                                    </div>
                                    <button onclick="app.switchTab('categories')" class="text-xs font-bold text-[#2cb687] hover:underline">
                                        ดูทั้งหมด 28 หมวด <i class="fa-solid fa-chevron-right text-[10px]"></i>
                                    </button>
                                </div>

                                <div id="dashBreakdownList" class="space-y-3">
                                    <!-- Populated by JS with Pastel Blue, Pink, Yellow, Mint, Lavender cards -->
                                </div>
                            </div>

                        </div>

                        <!-- RIGHT COLUMN (5 cols on Desktop): Safety Gauge + Safe-Only Equipment Chart + Quick Grid -->
                        <div class="lg:col-span-5 space-y-6">

                            <!-- 1. Safety Equipment Percentage Gauge Card -->
                            <div class="soft-card p-5 sm:p-6 space-y-3 bg-gradient-to-b from-white to-[#f2fcf8] border border-[#38c998]/25">
                                <div class="flex items-center justify-between">
                                    <div>
                                        <h3 class="text-sm font-bold text-slate-800">เกจเปอร์เซ็นต์อุปกรณ์ปลอดภัย</h3>
                                        <p class="text-[11px] text-slate-400">สัดส่วนอุปกรณ์ที่ตรวจแล้วไม่พบความเสี่ยง</p>
                                    </div>
                                    <span class="px-2.5 py-0.5 rounded-full text-[10px] font-bold bg-[#e6f9f2] text-[#1fa97c]">Safe Rate</span>
                                </div>

                                <!-- Semi-Circle SVG Gauge -->
                                <div class="relative w-full max-w-[260px] mx-auto pt-2 pb-1">
                                    <svg viewBox="0 0 220 128" class="w-full h-auto overflow-visible">
                                        <defs>
                                            <linearGradient id="safeGaugeGrad" x1="0%" y1="0%" x2="100%" y2="0%">
                                                <stop offset="0%" stop-color="#38c998" />
                                                <stop offset="100%" stop-color="#10b981" />
                                            </linearGradient>
                                        </defs>
                                        <!-- Background track arc (semicircle radius 86, length ~270.18) -->
                                        <path d="M 24 110 A 86 86 0 0 1 196 110" fill="none" stroke="#e2e8f0" stroke-width="18" stroke-linecap="round" />
                                        <!-- Safe progress arc -->
                                        <path id="dashSafeGaugeArc" d="M 24 110 A 86 86 0 0 1 196 110" fill="none" stroke="url(#safeGaugeGrad)" stroke-width="18" stroke-linecap="round" stroke-dasharray="270.18" stroke-dashoffset="270.18" style="transition: stroke-dashoffset 0.7s ease;" />
                                    </svg>
                                    <div class="absolute inset-x-0 bottom-2 flex flex-col items-center justify-end pointer-events-none">
                                        <span id="dashSafeGaugePct" class="text-3xl sm:text-4xl font-extrabold text-emerald-600 leading-none">0%</span>
                                        <span class="text-[11px] font-bold text-slate-500 mt-1">อุปกรณ์ปลอดภัย (Safe)</span>
                                    </div>
                                </div>

                                <!-- Gauge Footer Stats -->
                                <div class="grid grid-cols-2 gap-2.5 pt-1 text-center">
                                    <div class="p-2.5 rounded-2xl bg-[#e6f9f2] border border-[#38c998]/30">
                                        <span class="text-[10px] font-semibold text-emerald-700 block">ไม่พบความเสี่ยง (Safe)</span>
                                        <span id="dashGaugeSafeSub" class="text-sm font-extrabold text-emerald-700">0 รายการ</span>
                                    </div>
                                    <div class="p-2.5 rounded-2xl bg-[#fdeef1] border border-rose-200/80">
                                        <span class="text-[10px] font-semibold text-rose-600 block">พบความเสี่ยง (Risk)</span>
                                        <span id="dashGaugeRiskSub" class="text-sm font-extrabold text-rose-600">0 รายการ (0%)</span>
                                    </div>
                                </div>
                            </div>

                            <!-- 2. Risk-Only Equipment Chart: Shows Equipment Name, Risk Count & Areas/Departments -->
                            <div class="soft-card p-5 sm:p-6 space-y-4">
                                <div class="flex items-center justify-between gap-2">
                                    <div>
                                        <h3 class="text-sm font-bold text-slate-800">กราฟอุปกรณ์ที่พบความเสี่ยง (Risk)</h3>
                                        <p id="safeOnlyChartSub" class="text-[11px] text-slate-400">แสดงชื่ออุปกรณ์ • จำนวนที่พบความเสี่ยง • พื้นที่/แผนก</p>
                                    </div>
                                    <span id="safeOnlyTotalBadge" class="px-2.5 py-1 rounded-full text-[11px] font-extrabold bg-[#fdeef1] text-[#d14764] shrink-0">พบความเสี่ยง 0 รายการ</span>
                                </div>

                                <div id="safeOnlyEquipmentChart" class="space-y-3 max-h-[420px] overflow-y-auto pr-1">
                                    <!-- Populated by JS -->
                                </div>
                            </div>

                            <!-- Quick Access All 26 Equipment Pills -->
                            <div class="soft-card p-5 sm:p-6 space-y-3.5">
                                <div class="flex items-center justify-between">
                                    <h3 class="text-sm font-bold text-slate-800">ตรวจด่วนอุปกรณ์ทั้งหมด</h3>
                                    <span class="px-2.5 py-1 rounded-full text-[11px] font-bold bg-[#e6f9f2] text-[#1fa97c]">ครบ 28</span>
                                </div>
                                <div id="homeEquipmentGrid" class="grid grid-cols-3 sm:grid-cols-4 lg:grid-cols-3 gap-2.5">
                                    <!-- Populated by JS -->
                                </div>
                            </div>

                        </div>

                    </div>

                    <!-- FULL-WIDTH SECTION: Department/Area × Equipment Pass/Fail Chart -->
                    <div class="soft-card p-5 sm:p-6 space-y-4">
                        <div class="flex flex-col md:flex-row md:items-center justify-between gap-3">
                            <div>
                                <div class="flex flex-wrap items-center gap-2">
                                    <h3 class="text-sm sm:text-base font-extrabold text-slate-800">
                                        <i class="fa-solid fa-chart-column text-[#2cb687] mr-1.5"></i>กราฟสรุปการตรวจตามพื้นที่/แผนก และอุปกรณ์ที่ตรวจ
                                    </h3>
                                    <span id="deptEquipTotalBadge" class="px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-[#e6f9f2] text-[#1fa97c]">0 พื้นที่</span>
                                </div>
                                <p class="text-[11px] text-slate-400 mt-0.5">
                                    แสดงพื้นที่หรือแผนก • อุปกรณ์ที่ตรวจ • <span class="text-emerald-600 font-bold">จำนวนผ่าน (เขียว)</span> และ <span class="text-rose-600 font-bold">จำนวนไม่ผ่าน (แดง)</span>
                                </p>
                            </div>

                            <!-- Interactive Controls: Filter Mode + Sort + Search -->
                            <div class="flex flex-wrap items-center gap-2">
                                <div class="bg-slate-100 p-1 rounded-xl flex items-center text-[11px] font-bold">
                                    <button type="button" id="btnDeptEqMode_ALL" onclick="app.setDeptEquipFilterMode('ALL')" class="px-2.5 py-1 rounded-lg bg-white text-[#1fa97c] shadow-sm transition">ทั้งหมด</button>
                                    <button type="button" id="btnDeptEqMode_UNSAFE" onclick="app.setDeptEquipFilterMode('UNSAFE')" class="px-2.5 py-1 rounded-lg text-slate-500 hover:text-rose-600 transition">เฉพาะมีไม่ผ่าน</button>
                                </div>

                                <select id="deptEquipSortSelect" onchange="app.setDeptEquipSortMode(this.value)" class="bg-slate-100 hover:bg-slate-200/70 text-slate-700 font-semibold text-[11px] rounded-xl px-2.5 py-1.5 outline-none cursor-pointer border border-slate-200/80">
                                    <option value="TOTAL">เรียง: ตรวจมากสุด</option>
                                    <option value="UNSAFE">เรียง: ไม่ผ่านมากสุด</option>
                                    <option value="SAFE">เรียง: ผ่านมากสุด</option>
                                </select>

                                <div class="relative">
                                    <i class="fa-solid fa-magnifying-glass text-slate-400 text-[10px] absolute left-2.5 top-1/2 -translate-y-1/2"></i>
                                    <input type="text" id="deptEquipSearchInput" oninput="app.onDeptEquipSearch(this.value)" placeholder="ค้นหาพื้นที่/อุปกรณ์..."
                                        class="w-40 sm:w-48 pl-7 pr-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200/80 text-[11px] text-slate-700 outline-none focus:border-[#38c998]" />
                                </div>
                            </div>
                        </div>

                        <!-- Legend Row -->
                        <div class="flex flex-wrap items-center justify-between gap-2 px-1 text-[11px]">
                            <div class="flex items-center gap-4 font-bold">
                                <span class="flex items-center gap-1.5 text-emerald-600">
                                    <span class="w-3 h-3 rounded bg-emerald-500 inline-block"></span>จำนวนผ่าน (Safe)
                                </span>
                                <span class="flex items-center gap-1.5 text-rose-600">
                                    <span class="w-3 h-3 rounded bg-rose-500 inline-block"></span>จำนวนไม่ผ่าน (Risk)
                                </span>
                            </div>
                            <span id="deptEquipSubSummary" class="text-slate-400 font-medium">แตะที่แท่งกราฟหรือชื่ออุปกรณ์เพื่อดูรายละเอียด</span>
                        </div>

                        <!-- 2-Panel Responsive Layout: Left = Chart.js Stacked Bar Chart | Right = Area × Equipment Detail Bars -->
                        <div class="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
                            <!-- Left: Chart.js Stacked Horizontal Bar Chart by Department/Area -->
                            <div class="xl:col-span-6 bg-slate-50/70 border border-slate-200/70 rounded-2xl p-3.5 sm:p-4">
                                <div class="flex items-center justify-between mb-2">
                                    <span class="text-xs font-bold text-slate-700">กราฟแท่งเปรียบเทียบ ผ่าน / ไม่ผ่าน รายพื้นที่ (แผนก)</span>
                                    <span class="text-[10px] text-slate-400">ชี้ที่แท่งเพื่อดูรายการอุปกรณ์</span>
                                </div>
                                <div id="dashDeptEquipChartWrap" class="w-full overflow-y-auto max-h-[460px] pr-1">
                                    <div id="dashDeptEquipChartInner" style="position: relative; height: 320px;">
                                        <canvas id="dashDeptEquipChart"></canvas>
                                    </div>
                                </div>
                            </div>

                            <!-- Right: Detailed Breakdown Cards (Area/Dept -> Inspected Equipment -> Pass / Fail counts & bars) -->
                            <div class="xl:col-span-6 space-y-2.5">
                                <div class="flex items-center justify-between px-1">
                                    <span class="text-xs font-bold text-slate-700">รายละเอียดอุปกรณ์ที่ตรวจในแต่ละพื้นที่/แผนก</span>
                                    <span id="deptEquipListCount" class="text-[10px] font-bold text-slate-400">0 พื้นที่</span>
                                </div>
                                <div id="dashDeptEquipBreakdown" class="space-y-2.5 max-h-[460px] overflow-y-auto pr-1">
                                    <!-- Populated by JS -->
                                </div>
                            </div>
                        </div>
                    </div>
                </section>

                <!-- ======================================================================= -->
                <!-- TAB 2: ADD INSPECTION FORM (Inspired by Screen 2 "Add Transaction")     -->
                <!-- ======================================================================= -->
                <section id="tab-inspect" class="hidden max-w-3xl mx-auto space-y-5">

                    <!-- Top Bar: Back + Title + Equipment vs Risk Focus Toggle Pill -->
                    <div class="soft-card p-4 sm:p-5 flex flex-wrap items-center justify-between gap-3">
                        <div class="flex items-center gap-3">
                            <button type="button" onclick="app.cancelForm()" class="w-9 h-9 rounded-full bg-slate-100 hover:bg-slate-200 flex items-center justify-center text-slate-600 transition">
                                <i class="fa-solid fa-arrow-left text-sm"></i>
                            </button>
                            <div>
                                <h2 id="formHeaderTitle" class="text-base sm:text-lg font-extrabold text-slate-800">บันทึกการตรวจอุปกรณ์</h2>
                                <p id="formHeaderSubtitle" class="text-xs text-slate-400">กรอกข้อมูลและผลตรวจเช็คความปลอดภัย</p>
                            </div>
                        </div>

                        <!-- Mode Pill Toggle (Like Income / Expense switch at top right of Screen 2) -->
                        <div class="bg-slate-100 p-1 rounded-full flex items-center text-xs font-bold">
                            <span class="px-3 py-1 rounded-full bg-[#e6f9f2] text-[#1fa97c] flex items-center gap-1">
                                <i class="fa-solid fa-clipboard-check"></i> Pre-Use
                            </span>
                            <button type="button" onclick="app.openManualForCurrentList()" class="px-3 py-1 rounded-full text-slate-500 hover:text-slate-800 flex items-center gap-1">
                                <i class="fa-regular fa-file-pdf text-rose-500"></i> คู่มือตรวจ
                            </button>
                        </div>
                    </div>

                    <form id="paEditForm" onsubmit="app.submitForm(event)" class="space-y-5">

                        <!-- 1. Equipment Selection Avatars (Matches "Member Selection - Who made the transaction?") -->
                        <div class="soft-card p-5 space-y-3.5">
                            <div class="flex items-center justify-between">
                                <div>
                                    <h3 class="text-sm font-bold text-slate-800">1. เลือกประเภทอุปกรณ์ (Equipment Selection)</h3>
                                    <p class="text-[11px] text-slate-400">แตะเลือกไอคอนอุปกรณ์ที่ต้องการบันทึกผลตรวจ</p>
                                </div>
                                <span id="formListBadge" class="px-2.5 py-1 rounded-full bg-[#fff2e6] text-[#ff9f59] text-xs font-bold">สลิงลวด</span>
                            </div>

                            <!-- Horizontal Avatar Circles Selector -->
                            <div id="formEquipmentAvatars" class="flex items-center gap-3 overflow-x-auto pb-2 pt-1">
                                <!-- Populated by JS -->
                            </div>
                        </div>

                        <!-- 1.5 AI VISION SAFETY ASSISTANT CARD (Camera / Upload -> Auto-Evaluate Checklist & Learn) -->
                        <div class="soft-card p-5 space-y-3.5 bg-gradient-to-br from-[#f5f3ff] via-white to-[#ecfdf5] border-2 border-[#9b7ede]/30">
                            <div class="flex flex-wrap items-center justify-between gap-2">
                                <div class="flex items-center gap-2.5">
                                    <div class="w-10 h-10 rounded-2xl bg-gradient-to-br from-[#8b5cf6] to-[#38c998] text-white flex items-center justify-center text-base shadow-md shrink-0">
                                        <i class="fa-solid fa-wand-magic-sparkles"></i>
                                    </div>
                                    <div>
                                        <h3 class="text-sm font-extrabold text-slate-800 flex items-center gap-1.5">
                                            <span>AI ช่วยตรวจอุปกรณ์จากรูปถ่าย</span>
                                            <span id="aiKbBadge" class="px-2 py-0.5 rounded-full bg-purple-100 text-purple-700 text-[10px] font-bold">เรียนรู้แล้ว 0 เคส</span>
                                        </h3>
                                        <p class="text-[11px] text-slate-500">ถ่ายรูปหรืออัปโหลดภาพอุปกรณ์ (สูงสุด 4 รูป) เพื่อให้ AI ช่วยประเมิน Safe/Unsafe อัตโนมัติ</p>
                                    </div>
                                </div>
                                <button type="button" onclick="app.openAuthModal()" class="text-[11px] font-bold text-purple-600 hover:underline flex items-center gap-1">
                                    <i class="fa-solid fa-key"></i> ตั้งค่า AI Key
                                </button>
                            </div>

                            <!-- Camera & Gallery Capture Buttons -->
                            <div class="grid grid-cols-2 gap-2.5">
                                <label class="py-2.5 px-3 rounded-2xl bg-white hover:bg-purple-50 border border-purple-200 text-purple-700 font-bold text-xs flex items-center justify-center gap-2 cursor-pointer shadow-sm transition">
                                    <input type="file" accept="image/*" capture="environment" class="hidden" onchange="app.handleAiPhotosSelected(this)" />
                                    <i class="fa-solid fa-camera text-sm"></i>
                                    <span>ถ่ายรูปด้วยกล้องสด</span>
                                </label>
                                <label class="py-2.5 px-3 rounded-2xl bg-white hover:bg-emerald-50 border border-emerald-200 text-emerald-700 font-bold text-xs flex items-center justify-center gap-2 cursor-pointer shadow-sm transition">
                                    <input type="file" accept="image/*" multiple class="hidden" onchange="app.handleAiPhotosSelected(this)" />
                                    <i class="fa-solid fa-images text-sm"></i>
                                    <span>อัปโหลดรูปภาพ (สูงสุด 4)</span>
                                </label>
                            </div>

                            <!-- Selected Photos Preview Strip -->
                            <div id="aiPhotoPreviewList" class="hidden flex items-center gap-2.5 overflow-x-auto py-1">
                                <!-- Populated dynamically -->
                            </div>

                            <!-- Analyze Button -->
                            <button type="button" id="btnRunAiInspect" onclick="app.runAiInspection()" disabled
                                class="w-full py-3 rounded-2xl bg-gradient-to-r from-[#7c3aed] to-[#2cb687] disabled:opacity-45 text-white font-bold text-xs sm:text-sm flex items-center justify-center gap-2 shadow-md hover:opacity-95 transition">
                                <i class="fa-solid fa-robot"></i>
                                <span id="btnRunAiInspectText">เริ่มให้ AI วิเคราะห์ภาพและประเมินเช็คลิสต์</span>
                            </button>

                            <!-- AI Analysis Summary Banner -->
                            <div id="aiResultBanner" class="hidden p-3.5 rounded-2xl bg-white border border-purple-200 space-y-2 text-xs shadow-sm">
                                <!-- Populated after AI responds -->
                            </div>
                        </div>

                        <!-- 2. Equipment Code Display & Quick Keypad / Chips (Matches "Amount Input ฿1,250" card) -->
                        <div class="soft-card p-5 space-y-3.5">
                            <div class="flex items-center justify-between">
                                <label class="text-sm font-bold text-slate-800">2. รหัสอุปกรณ์ / ชื่อเรื่อง (Equipment Code)</label>
                                <span class="text-[11px] text-[#2cb687] font-semibold">แตะปุ่มลัดเพื่อเติมรหัสแผนก</span>
                            </div>

                            <!-- Big Centered Input Box like Amount Display -->
                            <div class="relative">
                                <input type="text" id="pa_Title" required placeholder="เช่น ML3-001"
                                    class="w-full text-center text-xl sm:text-2xl font-extrabold text-slate-800 bg-[#f8fafb] border-2 border-[#38c998]/40 focus:border-[#2cb687] rounded-2xl py-3.5 px-4 outline-none tracking-wide transition shadow-inner" />
                            </div>

                            <!-- Quick Prefix Pads (Soft rounded keypad buttons like numeric pad in Screen 2) -->
                            <div class="grid grid-cols-4 sm:grid-cols-6 gap-2 pt-1">
                                <button type="button" onclick="app.appendCodePrefix('ML2-')" class="py-2 rounded-xl bg-slate-100 hover:bg-[#e6f9f2] hover:text-[#1fa97c] text-slate-700 font-bold text-xs transition">ML2-</button>
                                <button type="button" onclick="app.appendCodePrefix('ML3-')" class="py-2 rounded-xl bg-slate-100 hover:bg-[#e6f9f2] hover:text-[#1fa97c] text-slate-700 font-bold text-xs transition">ML3-</button>
                                <button type="button" onclick="app.appendCodePrefix('BL2-')" class="py-2 rounded-xl bg-slate-100 hover:bg-[#e6f9f2] hover:text-[#1fa97c] text-slate-700 font-bold text-xs transition">BL2-</button>
                                <button type="button" onclick="app.appendCodePrefix('BL3-')" class="py-2 rounded-xl bg-slate-100 hover:bg-[#e6f9f2] hover:text-[#1fa97c] text-slate-700 font-bold text-xs transition">BL3-</button>
                                <button type="button" onclick="app.appendCodePrefix('CY2-')" class="py-2 rounded-xl bg-slate-100 hover:bg-[#e6f9f2] hover:text-[#1fa97c] text-slate-700 font-bold text-xs transition">CY2-</button>
                                <button type="button" onclick="app.appendCodePrefix('001')" class="py-2 rounded-xl bg-[#fff2e6] hover:bg-orange-200 text-[#ff9f59] font-bold text-xs transition">+001</button>
                            </div>
                        </div>

                        <!-- 3. Category & Department Selection (Matches "Category Selection" + Quick Chips) -->
                        <div class="soft-card p-5 space-y-4">
                            <h3 class="text-sm font-bold text-slate-800">3. แผนกและผู้ตรวจ (Department & Inspector)</h3>
                            <div id="formMetaFieldsContainer" class="space-y-4">
                                <!-- Populated dynamically by renderFormScreen -->
                            </div>
                        </div>

                        <!-- 4. Checklist Questions & Photo Cards (Matches "Details Section" with camera icon button) -->
                        <div class="soft-card p-5 space-y-4">
                            <div class="flex items-center justify-between">
                                <div>
                                    <h3 class="text-sm font-bold text-slate-800">4. รายการเช็คลิสต์ความปลอดภัย (Safety Checklist)</h3>
                                    <p class="text-[11px] text-slate-400">แตะเลือก Safe (ปกติ) หรือ Unsafe (พบความเสี่ยง) พร้อมแนบรูปถ่าย</p>
                                </div>
                                <button type="button" onclick="app.markAllQuestionsSafe()" class="px-3 py-1 rounded-full bg-[#e6f9f2] text-[#1fa97c] text-xs font-bold hover:bg-emerald-100 transition">
                                    <i class="fa-solid fa-check-double mr-1"></i>Safe ทุกข้อ
                                </button>
                            </div>

                            <div id="formFieldsContainer" class="space-y-4">
                                <!-- Populated dynamically with questions + camera upload -->
                            </div>
                        </div>

                        <!-- 5. Action Buttons (Matches Mint Pill Button "Save Transaction" + "Save & Add Another") -->
                        <div class="soft-card p-5 space-y-2.5">
                            <button type="submit" id="formSubmitBtn" class="w-full py-4 rounded-2xl soft-pill-mint font-bold text-base flex items-center justify-center gap-2 hover:opacity-95 transition">
                                <i class="fa-solid fa-floppy-disk"></i>
                                <span>บันทึกผลการตรวจ (Save Inspection)</span>
                            </button>
                            <button type="button" onclick="app.submitAndAddAnother()" class="w-full py-2.5 text-xs font-bold text-slate-400 hover:text-slate-600 transition text-center block">
                                บันทึกและตรวจรายการถัดไป (Save & Add Another)
                            </button>
                        </div>

                    </form>
                </section>

                <!-- ======================================================================= -->
                <!-- TAB 3: MANAGE CATEGORIES (Inspired by Screen 3 Accordion Pastel Cards)  -->
                <!-- ======================================================================= -->
                <section id="tab-categories" class="hidden space-y-5">

                    <!-- Header Bar -->
                    <div class="soft-card p-5 flex items-center justify-between">
                        <div class="flex items-center gap-3">
                            <button onclick="app.switchTab('dashboard')" class="w-9 h-9 rounded-full bg-slate-100 hover:bg-slate-200 flex items-center justify-center text-slate-600">
                                <i class="fa-solid fa-arrow-left text-sm"></i>
                            </button>
                            <div>
                                <h2 class="text-lg font-extrabold text-slate-800">หมวดหมู่อุปกรณ์ & เกณฑ์เช็คลิสต์</h2>
                                <p class="text-xs text-slate-400">คลิกเพื่อดูหัวข้อคำถามมาตรฐานทั้ง 28 หมวดอุปกรณ์</p>
                            </div>
                        </div>
                        <button onclick="app.startQuickInspect()" class="w-10 h-10 rounded-2xl soft-pill-peach flex items-center justify-center text-white text-base shadow">
                            <i class="fa-solid fa-plus"></i>
                        </button>
                    </div>

                    <!-- Header Badge: Showing All 26 Categories -->
                    <div class="bg-white p-1.5 rounded-2xl shadow-sm border border-slate-100 flex items-center max-w-md mx-auto">
                        <div class="flex-1 py-2.5 rounded-xl text-xs font-bold soft-pill-peach text-center">
                            ครบทั้งหมด 28 หมวดอุปกรณ์ในระบบ
                        </div>
                    </div>

                    <!-- Accordion Cards List (Matches Screen 3: Peach Food & Dining, Sky Transportation, Lavender Education, Butter Utilities, Rose Entertainment) -->
                    <div id="categoriesAccordionList" class="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <!-- Populated by JS -->
                    </div>
                </section>

                <!-- ======================================================================= -->
                <!-- TAB 4: REPORTS & HISTORY (Inspired by Screen 4 "Mom's Expenses")        -->
                <!-- ======================================================================= -->
                <section id="tab-reports" class="hidden space-y-5">

                    <!-- Top Title & Equipment Avatar Badge -->
                    <div class="soft-card p-5 flex flex-wrap items-center justify-between gap-4">
                        <div class="flex items-center gap-3">
                            <button onclick="app.switchTab('dashboard')" class="w-9 h-9 rounded-full bg-slate-100 hover:bg-slate-200 flex items-center justify-center text-slate-600">
                                <i class="fa-solid fa-arrow-left text-sm"></i>
                            </button>
                            <div>
                                <h2 id="reportHeaderTitle" class="text-lg sm:text-xl font-extrabold text-slate-800">รายงานและประวัติการตรวจ</h2>
                                <p id="reportHeaderSub" class="text-xs text-slate-400">เลือกประเภทอุปกรณ์เพื่อดูรายการตรวจและสถานะความเสี่ยง</p>
                            </div>
                        </div>

                        <!-- Equipment Filter Dropdown + Pink/Mint Avatar Circle -->
                        <div class="flex items-center gap-2.5">
                            <select id="reportEquipmentSelect" onchange="app.onReportEquipmentChange(this.value)" class="bg-slate-100 text-slate-800 font-bold text-xs rounded-2xl px-3.5 py-2.5 outline-none border border-slate-200 cursor-pointer">
                                <!-- Populated by JS -->
                            </select>
                            <button onclick="app.openNewForm()" title="เพิ่มรายการตรวจใหม่" class="w-11 h-11 rounded-full bg-[#fdeef1] text-[#f2738c] hover:bg-rose-200 flex items-center justify-center text-lg shadow-sm transition">
                                <i class="fa-solid fa-plus"></i>
                            </button>
                        </div>
                    </div>

                    <!-- Summary Card with Circular Ring Gauge (Matches Screen 4 "Monthly budget / 92.5% used") -->
                    <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">
                        <div class="lg:col-span-5 space-y-5">
                            <!-- Ring Progress Card (Green = Pass, Red = Fail) -->
                            <div class="soft-card p-5 sm:p-6 flex items-center justify-between gap-4">
                                <div class="space-y-1.5 min-w-0">
                                    <span class="text-xs text-slate-400 font-semibold block">รายการตรวจในหมวดนี้</span>
                                    <div class="text-2xl font-extrabold text-slate-800" id="repTotalText">ทั้งหมด: 0 รายการ</div>
                                    <div class="flex flex-col gap-1 pt-0.5">
                                        <div class="text-xs font-bold text-emerald-600 flex items-center gap-1.5" id="repSafeText">
                                            <span class="w-2.5 h-2.5 rounded-full bg-emerald-500 inline-block shrink-0"></span>
                                            <span>ผ่าน (Safe): 0 รายการ (0%)</span>
                                        </div>
                                        <div class="text-xs font-bold text-rose-600 flex items-center gap-1.5" id="repUnsafeText">
                                            <span class="w-2.5 h-2.5 rounded-full bg-rose-500 inline-block shrink-0"></span>
                                            <span>ไม่ผ่าน (พบเสี่ยง): 0 รายการ (0%)</span>
                                        </div>
                                    </div>
                                </div>
                                <!-- Dual-Color Circular SVG Ring Gauge (Green = Pass, Red = Fail) -->
                                <div class="relative w-28 h-28 shrink-0 flex items-center justify-center">
                                    <svg class="w-full h-full -rotate-90" viewBox="0 0 100 100">
                                        <!-- Base track (light gray when empty) -->
                                        <circle cx="50" cy="50" r="40" fill="none" stroke="#f1f5f9" stroke-width="11" />
                                        <!-- Red ring segment for Fail (background behind green arc when total > 0) -->
                                        <circle id="repGaugeFailCircle" cx="50" cy="50" r="40" fill="none" stroke="#ef4444" stroke-width="11" stroke-dasharray="251.2" stroke-dashoffset="251.2" />
                                        <!-- Green ring segment for Pass -->
                                        <circle id="repGaugeCircle" cx="50" cy="50" r="40" fill="none" stroke="#22c55e" stroke-width="11" stroke-linecap="butt" stroke-dasharray="251.2" stroke-dashoffset="251.2" />
                                    </svg>
                                    <div class="absolute inset-0 flex flex-col items-center justify-center text-center leading-tight">
                                        <span id="repGaugePercent" class="text-sm font-extrabold text-emerald-600">0%</span>
                                        <span class="text-[9px] text-emerald-600 font-bold">ผ่าน</span>
                                        <span id="repGaugeFailPercent" class="text-[9px] text-rose-500 font-bold mt-0.5">ไม่ผ่าน 0%</span>
                                    </div>
                                </div>
                            </div>

                            <!-- Time / Status Filter Pills -->
                            <div class="bg-white p-1.5 rounded-2xl shadow-sm border border-slate-100 grid grid-cols-4 gap-1 text-center text-xs font-bold">
                                <button onclick="app.setReportFilter('ALL')" id="repFilter_ALL" class="py-2 rounded-xl bg-[#e6f9f2] text-[#1fa97c] transition">ทั้งหมด</button>
                                <button onclick="app.setReportFilter('SAFE')" id="repFilter_SAFE" class="py-2 rounded-xl text-slate-500 hover:text-slate-800 transition">ผ่าน (Safe)</button>
                                <button onclick="app.setReportFilter('UNSAFE')" id="repFilter_UNSAFE" class="py-2 rounded-xl text-slate-500 hover:text-slate-800 transition">ไม่ผ่าน</button>
                                <button onclick="app.openManualForCurrentList()" class="py-2 rounded-xl text-[#9b7ede] hover:bg-purple-50 transition">คู่มือ</button>
                            </div>

                            <!-- Stacked Pass/Fail Horizontal Bar Chart By Department -->
                            <div class="soft-card p-5 space-y-3.5">
                                <div class="flex flex-wrap items-center justify-between gap-2">
                                    <div>
                                        <h3 class="text-sm font-bold text-slate-800">สัดส่วนการตรวจแยกตามแผนก</h3>
                                        <p id="repDeptSummarySub" class="text-[11px] text-slate-400">แสดงจำนวนทั้งหมด • แยกสีผ่าน / ไม่ผ่าน</p>
                                    </div>
                                    <div class="flex items-center gap-2.5 text-[11px] font-bold">
                                        <span class="flex items-center gap-1 text-emerald-600">
                                            <span class="w-2.5 h-2.5 rounded-full bg-emerald-500 inline-block"></span>ผ่าน
                                        </span>
                                        <span class="flex items-center gap-1 text-rose-600">
                                            <span class="w-2.5 h-2.5 rounded-full bg-rose-500 inline-block"></span>ไม่ผ่าน
                                        </span>
                                    </div>
                                </div>
                                <div id="repDeptBars" class="space-y-3">
                                    <!-- Populated by JS -->
                                </div>
                            </div>
                        </div>

                        <!-- Right 7 cols: Search + Recent Transactions List (Matches "Recent Transactions List") -->
                        <div class="lg:col-span-7 space-y-4">
                            <div class="soft-card p-5 space-y-4">
                                <div class="flex flex-wrap items-center justify-between gap-2">
                                    <h3 class="text-sm font-bold text-slate-800">รายการตรวจล่าสุด (Recent Inspections List)</h3>
                                    <div class="flex items-center gap-2">
                                        <button onclick="app.refreshCurrentList()" class="px-2.5 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-600 text-xs font-semibold flex items-center gap-1">
                                            <i id="browseRefreshIcon" class="fa-solid fa-rotate-right"></i> รีเฟรช
                                        </button>
                                        <button onclick="app.toggleSortOrder()" class="px-2.5 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-600 text-xs font-semibold">
                                            <i class="fa-solid fa-arrow-down-a-z"></i> เรียง
                                        </button>
                                    </div>
                                </div>

                                <!-- Search Input -->
                                <div class="relative">
                                    <i class="fa-solid fa-magnifying-glass text-slate-400 text-xs absolute left-3.5 top-1/2 -translate-y-1/2"></i>
                                    <input type="text" id="browseSearchInput" oninput="app.renderBrowseGallery()" placeholder="ค้นหารหัสอุปกรณ์ เช่น ML3-001, แผนก หรือชื่อผู้ตรวจ..."
                                        class="w-full pl-9 pr-4 py-2.5 rounded-2xl bg-slate-50 border border-slate-200/80 text-xs text-slate-800 outline-none focus:border-[#38c998]" />
                                </div>

                                <!-- Recent Inspection Cards Container -->
                                <div id="browseGalleryContainer" class="space-y-2.5 lg:max-h-[540px] lg:overflow-y-auto pr-0.5">
                                    <!-- Populated by JS -->
                                </div>
                            </div>
                        </div>
                    </div>
                </section>

                <!-- ======================================================================= -->
                <!-- TAB 5: DETAIL VIEW (View Single Inspection Record & Photos)             -->
                <!-- ======================================================================= -->
                <section id="tab-detail" class="hidden max-w-3xl mx-auto space-y-5">
                    <div class="soft-card p-5 flex items-center justify-between">
                        <div class="flex items-center gap-3 min-w-0">
                            <button onclick="app.switchTab('reports')" class="w-9 h-9 rounded-full bg-slate-100 hover:bg-slate-200 flex items-center justify-center text-slate-600">
                                <i class="fa-solid fa-arrow-left text-sm"></i>
                            </button>
                            <div class="min-w-0">
                                <h2 id="detailHeaderTitle" class="text-base sm:text-lg font-extrabold text-slate-800 truncate">รายละเอียดผลการตรวจ</h2>
                                <p class="text-xs text-slate-400">ข้อมูลจากฐานข้อมูล SharePoint Online</p>
                            </div>
                        </div>
                        <div class="flex items-center gap-2 shrink-0">
                            <button onclick="app.openEditForm()" class="px-3.5 py-2 rounded-xl bg-[#e6f9f2] text-[#1fa97c] font-bold text-xs flex items-center gap-1.5 hover:bg-emerald-100">
                                <i class="fa-solid fa-pen"></i> แก้ไข
                            </button>
                            <button onclick="app.deleteCurrentItem()" class="w-9 h-9 rounded-xl bg-[#fdeef1] text-[#f2738c] flex items-center justify-center hover:bg-rose-200">
                                <i class="fa-regular fa-trash-can"></i>
                            </button>
                        </div>
                    </div>

                    <div id="detailBodyContainer" class="space-y-4">
                        <!-- Populated by JS -->
                    </div>
                </section>

                <!-- ======================================================================= -->
                <!-- TAB 6: MANUALS (18 Safety Inspection PDF Manuals in Pastel Cards)       -->
                <!-- ======================================================================= -->
                <section id="tab-manuals" class="hidden space-y-5">
                    <div class="soft-card p-5 flex items-center justify-between">
                        <div class="flex items-center gap-3">
                            <button onclick="app.switchTab('dashboard')" class="w-9 h-9 rounded-full bg-slate-100 hover:bg-slate-200 flex items-center justify-center text-slate-600">
                                <i class="fa-solid fa-arrow-left text-sm"></i>
                            </button>
                            <div>
                                <h2 class="text-lg font-extrabold text-slate-800">คู่มือการตรวจสอบอุปกรณ์ (21 มาตรฐาน)</h2>
                                <p class="text-xs text-slate-400">คลิกที่คู่มือเพื่อดูเกณฑ์ความปลอดภัยและเปิดไฟล์ PDF ต้นฉบับใน SharePoint</p>
                            </div>
                        </div>
                    </div>

                    <div id="manualsTwoColGrid" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3.5">
                        <!-- Populated by JS -->
                    </div>
                </section>

            </div>

            <!-- ==================== BOTTOM NAVIGATION BAR (Mobile & Phone Frame Mode) ==================== -->
            <nav class="bottom-nav-bar fixed bottom-0 left-0 right-0 bg-white/95 backdrop-blur-md border-t border-slate-200/80 px-2 pt-2 pb-2 flex items-center justify-around z-40 shadow-[0_-8px_25px_-6px_rgba(15,23,42,0.08)]">
                <button onclick="app.switchTab('dashboard')" id="bnav-dashboard" class="bnav-item active flex flex-col items-center gap-0.5 py-1 px-2.5">
                    <i class="fa-solid fa-house-chimney text-base"></i>
                    <span class="text-[10px]">หน้าหลัก</span>
                </button>

                <button onclick="app.switchTab('categories')" id="bnav-categories" class="bnav-item flex flex-col items-center gap-0.5 py-1 px-2.5">
                    <i class="fa-solid fa-layer-group text-base"></i>
                    <span class="text-[10px]">หมวดอุปกรณ์</span>
                </button>

                <!-- Center Floating Mint Plus Button -->
                <div class="-mt-7">
                    <button onclick="app.startQuickInspect()" class="w-14 h-14 rounded-full soft-pill-mint flex items-center justify-center text-white text-xl shadow-lg border-4 border-white transform active:scale-95 transition">
                        <i class="fa-solid fa-plus"></i>
                    </button>
                </div>

                <button onclick="app.switchTab('reports')" id="bnav-reports" class="bnav-item flex flex-col items-center gap-0.5 py-1 px-2.5">
                    <i class="fa-solid fa-chart-simple text-base"></i>
                    <span class="text-[10px]">รายงาน</span>
                </button>

                <button onclick="app.switchTab('manuals')" id="bnav-manuals" class="bnav-item flex flex-col items-center gap-0.5 py-1 px-2.5">
                    <i class="fa-solid fa-book-open text-base"></i>
                    <span class="text-[10px]">คู่มือ</span>
                </button>
            </nav>

        </main>
    </div>

    <!-- ==================== MODAL: MANUAL CHECKLIST & PDF PREVIEW ==================== -->
    <div id="manualModal" class="fixed inset-0 z-50 hidden bg-slate-900/50 backdrop-blur-sm flex items-center justify-center p-4">
        <div class="bg-white rounded-3xl max-w-lg w-full max-h-[88vh] flex flex-col overflow-hidden shadow-2xl border border-white">
            <div class="bg-gradient-to-r from-[#ffaa6b] to-[#f78839] px-5 py-4 text-white flex items-center justify-between">
                <div class="flex items-center gap-2.5">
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
            <div class="px-5 py-3.5 bg-slate-50 border-t flex items-center justify-between">
                <a id="manualModalSpLink" href="https://kpsugar.sharepoint.com/sites/SafetySection/Risk%20Focus%20Manuals/Forms/AllItems.aspx" target="_blank" class="text-xs text-[#2cb687] font-bold hover:underline">
                    <i class="fa-solid fa-up-right-from-square mr-1"></i>เปิด PDF ใน SharePoint
                </a>
                <button id="manualModalInspectBtn" class="soft-pill-mint px-4 py-2 rounded-xl text-xs font-bold">
                    ไปที่หน้าตรวจอุปกรณ์นี้
                </button>
            </div>
        </div>
    </div>

    <!-- ==================== MODAL: DATABASE CONNECTION (GOOGLE SHEETS + SHAREPOINT) ==================== -->
    <div id="authModal" class="fixed inset-0 z-50 hidden bg-slate-900/50 backdrop-blur-sm flex items-center justify-center p-4">
        <div class="bg-white rounded-3xl max-w-lg w-full max-h-[90vh] flex flex-col overflow-hidden shadow-2xl">
            <div class="bg-gradient-to-r from-[#38c998] to-[#1fa97c] px-5 py-4 text-white flex items-center justify-between shrink-0">
                <div class="flex items-center gap-2.5">
                    <i class="fa-solid fa-table text-white text-lg"></i>
                    <div>
                        <h3 class="font-bold text-sm sm:text-base">ตั้งค่าฐานข้อมูล Google Sheets & SharePoint</h3>
                        <p class="text-[11px] text-emerald-100">บันทึกจริงครบทุกอุปกรณ์ + อัปโหลดรูปลง Google Drive อัตโนมัติ</p>
                    </div>
                </div>
                <button onclick="app.closeAuthModal()" class="w-8 h-8 rounded-full bg-white/15 hover:bg-white/25 flex items-center justify-center text-white">
                    <i class="fa-solid fa-xmark"></i>
                </button>
            </div>

            <div class="p-5 space-y-4 overflow-y-auto text-xs sm:text-sm text-slate-700">
                <div class="p-3.5 rounded-2xl bg-[#e6f9f2] border border-[#38c998]/30 space-y-1.5">
                    <p class="font-bold text-slate-800">สถานะปัจจุบัน: <span id="modalConnModeText" class="text-[#1fa97c]">กำลังตรวจสอบ...</span></p>
                    <div id="sheetQuickLinkWrap" class="hidden flex items-center justify-between pt-1">
                        <a id="openGoogleSheetBtn" href="#" target="_blank" class="text-xs font-bold text-[#1fa97c] hover:underline flex items-center gap-1">
                            <i class="fa-solid fa-arrow-up-right-from-square"></i> เปิดไฟล์ Google Sheet โดยตรง
                        </a>
                        <button onclick="app.syncAllFromGoogleSheets(true)" class="px-2.5 py-1 rounded-lg bg-white text-[#1fa97c] border border-[#38c998]/40 text-[11px] font-bold hover:bg-emerald-50">
                            <i class="fa-solid fa-rotate mr-1"></i>ดึงข้อมูลล่าสุด
                        </button>
                    </div>
                </div>

                <!-- PRIMARY OPTION: Google Sheets (Apps Script Web App URL) -->
                <div class="p-4 rounded-2xl border-2 border-[#38c998]/50 bg-[#f7fdfb] space-y-2.5">
                    <div class="flex items-center justify-between">
                        <h4 class="font-bold text-slate-900 flex items-center gap-1.5">
                            <i class="fa-solid fa-file-excel text-[#1fa97c]"></i>
                            <span>แนะนำ: เชื่อมต่อ Google Sheets + Google Drive</span>
                        </h4>
                        <span class="px-2 py-0.5 rounded-full bg-[#e6f9f2] text-[#1fa97c] text-[10px] font-extrabold">ฟรี / ไม่ต้องล็อกอิน</span>
                    </div>
                    <p class="text-[11px] text-slate-500 leading-relaxed">
                        นำไฟล์ <code>google-apps-script/Code.gs</code> ไปวางใน Apps Script ของ Google Sheet แล้ว Deploy เป็น Web App (Anyone) จากนั้นวาง URL ที่ลงท้ายด้วย <code>/exec</code> ด้านล่างนี้:
                    </p>
                    <input type="text" id="googleSheetUrlInput" placeholder="https://script.google.com/macros/s/AKfycb.../exec" class="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-xs font-mono bg-white focus:border-[#38c998] outline-none" />
                    <div class="grid grid-cols-2 gap-2">
                        <button onclick="app.testGoogleSheetsConnection()" class="py-2.5 rounded-xl bg-white border border-[#38c998] text-[#1fa97c] hover:bg-emerald-50 font-bold text-xs transition">
                            <i class="fa-solid fa-plug-circle-check mr-1"></i>ทดสอบเชื่อมต่อ
                        </button>
                        <button onclick="app.saveGoogleSheetsUrl()" class="py-2.5 rounded-xl soft-pill-mint font-bold text-xs transition">
                            <i class="fa-solid fa-floppy-disk mr-1"></i>บันทึกและซิงค์เลย
                        </button>
                    </div>
                </div>

                <!-- AI VISION SETTINGS (Gemini API Key) -->
                <div class="p-4 rounded-2xl border-2 border-purple-200 bg-[#f9f7ff] space-y-2.5">
                    <div class="flex items-center justify-between">
                        <h4 class="font-bold text-slate-900 flex items-center gap-1.5">
                            <i class="fa-solid fa-wand-magic-sparkles text-purple-600"></i>
                            <span>ตั้งค่า AI ช่วยตรวจจากรูปภาพ (Gemini Vision)</span>
                        </h4>
                        <span id="modalAiStatusBadge" class="px-2 py-0.5 rounded-full bg-purple-100 text-purple-700 text-[10px] font-extrabold">ตรวจสอบ...</span>
                    </div>
                    <p class="text-[11px] text-slate-500 leading-relaxed">
                        ขอ API Key ฟรีได้ที่ <a href="https://aistudio.google.com/apikey" target="_blank" class="text-purple-600 font-bold underline">Google AI Studio</a> แล้วนำมาวางด้านล่าง (หรือตั้งค่า <code>GEMINI_API_KEY</code> บน Vercel เพื่อให้ใช้ได้ทุกเครื่องทันที)
                    </p>
                    <input type="password" id="geminiApiKeyInput" placeholder="AIzaSy... (Gemini API Key)" class="w-full px-3.5 py-2.5 rounded-xl border border-purple-200 text-xs font-mono bg-white focus:border-purple-500 outline-none" />
                    <button onclick="app.saveGeminiApiKey()" class="w-full py-2.5 rounded-xl bg-gradient-to-r from-[#7c3aed] to-[#2cb687] text-white font-bold text-xs transition shadow-sm">
                        <i class="fa-solid fa-key mr-1"></i>บันทึก Gemini API Key
                    </button>
                </div>

                <!-- Offline Queue Box -->
                <div class="p-3.5 rounded-2xl bg-slate-50 border border-slate-200 flex items-center justify-between gap-2">
                    <div>
                        <p class="font-bold text-slate-800 text-xs">คิวรอส่งข้อมูล (Offline Sync Queue)</p>
                        <p class="text-[11px] text-slate-500" id="modalQueueStatusText">ไม่มีรายการค้างส่ง</p>
                    </div>
                    <button onclick="app.syncOfflineQueueNow()" class="px-3 py-1.5 rounded-xl bg-amber-100 hover:bg-amber-200 text-amber-800 font-bold text-xs shrink-0">
                        <i class="fa-solid fa-cloud-arrow-up mr-1"></i>ซิงค์คิวตอนนี้
                    </button>
                </div>

                <!-- Collapsible SharePoint Advanced Options -->
                <details class="rounded-2xl border border-slate-200 p-3.5">
                    <summary class="font-bold text-slate-700 cursor-pointer text-xs flex items-center justify-between">
                        <span><i class="fa-brands fa-microsoft text-sky-500 mr-1.5"></i>ตัวเลือกเพิ่มเติม: เชื่อมต่อ SharePoint Online (MSAL / Webhook)</span>
                    </summary>
                    <div class="mt-3 space-y-3 pt-3 border-t border-slate-100">
                        <div class="space-y-2">
                            <label class="block text-[11px] font-semibold text-slate-500">Azure AD Application (Client) ID:</label>
                            <input type="text" id="msalClientIdInput" placeholder="วาง Client ID (ถ้าใช้งาน SharePoint)" class="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs font-mono bg-slate-50" />
                            <button onclick="app.signInWithMSAL()" class="w-full py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-white font-bold text-xs transition">
                                ล็อกอิน Microsoft 365 (MSAL)
                            </button>
                        </div>
                        <div class="space-y-2">
                            <label class="block text-[11px] font-semibold text-slate-500">Power Automate HTTP Webhook URL:</label>
                            <input type="text" id="flowWebhookInput" placeholder="วาง HTTP POST URL (ถ้ามี)" class="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs font-mono bg-slate-50" />
                            <button onclick="app.saveWebhookUrl()" class="w-full py-2 rounded-xl soft-pill-peach font-bold text-xs transition">
                                บันทึก Webhook URL
                            </button>
                        </div>
                    </div>
                </details>
            </div>
        </div>
    </div>

    <!-- Toast Container -->
    <div id="toastContainer" class="fixed bottom-20 lg:bottom-6 right-5 z-50 space-y-2 pointer-events-none"></div>

    <script>
        const APP_CONFIG = {"siteUrl":"https://kpsugar.sharepoint.com/sites/SafetySection","tenantId":"347ca76b-9b40-4ac0-a875-96431e138901","powerAppId":"fecc5d47-d652-41d3-9930-7de166904b53","manualListId":"fe525c6f-4b9a-4bc7-bca4-c9b810a900c2","manualListName":"Risk Focus Manual","manualLibraryUrl":"https://kpsugar.sharepoint.com/sites/SafetySection/Risk%20Focus%20Manuals/Forms/AllItems.aspx","userListId":"f2e0a419-56b9-4443-9f67-64a626d207e0","defaultDepartments":["Milling 2","Milling 3","Evaporator 2","Evaporator 3","Crystallization-Centrifugal 2","Crystallization-Centrifugal 3","Refinery_Liquor End","Refinery_Sugar End","Refinery_Packing","Turbine Generator 2","Turbine Generator 3","Maintenance KPPP","Elec.Maintenance","Vehicle-Civil","Instrument","Lathe","QC","Warehouse","Weighing","GS_รถตัด","GS_รถบรรทุก","GS_รถไถ","Environment","Safety","Boiler 2","Boiler 3","Water Treatment","ผู้รับเหมา","Maintenance"],"defaultInspectors":["นาย อัศวภาคย์ อ่อนพิมพ์","นาย กษิดิ์ดิศ พลหล้า","นาย ดุสิต สังสุทธิ","นาย สมคิด วงษ์สามารถ","นาย อาทิตย์ สมบัติ","นาย บุญจันทร์ เหล่าเจริญ","นาย เดียว สาระขันธ์","นาย นรินทร์ ไชยโสดา","นาย ประกรณ์ ไชยพรม","นาย วิจิตร ศรีกงพาน","นาย ฐานิตย์ คำลาภ","นาย ชูชาติ สงเสส","นาย ศักดิ์ดา สืบมา","นาย ยงค์ยุทธ กมลลคร","นาย อาวุธ สุจันทร์","นาย ชาญณรงค์ โคตรวงศ์","นาย วันชัย กุลสุวรรณ์","นาย วีระพงษ์ กันหาลา","น.ส. ประภาพร แก้วสะเทียน","นาย วีระวัฒน์ อดุลรัมย์","นาย กุญช์ชาญ มหาวัน","นาย สุระวุฒิ ใจสามารถ","นาย ปัญญา พิสวง","นาย อภิชัย เย็นรัตน์","นาย ณรงค์ยุทธ คำทวี","นาย เอกพงษ์ จุลศรี","นาย สะท้านไกล ถุงวิชา","นาย สมศักดิ์ ทบหลง","นาย วัฒนา ไกรเพ็ชร","นาย สิรวิชญ์ ไชยสิทธิ์","นาย สุนทร พละแสน","นาย มงคล สงค์ประดิษฐ์","นาย ฐิติศักดิ์ กะตะศิลา","นาย สุรัตน์ นามพิไสย","นาย สนทยา เพิ่มนาม","นาย วัลลพ สอนเมือง","นาย ปรีดา จิตธรรมมา","นาย ชิต สังข์ทอง","นาย วิชัย สุวรรณวงษ์","นาย ธเนตร ดวงพิมพ์","นาย สมจิตร ข้อจักร","นาย สายันต์ เหล่าเจริญ","นาย ธีระศักดิ์ สุภาพ","นาย เมธา พรหมสาขา ณ สกลนคร","นาย สุพัฒน์ อะนุศรี","นาย ธวัช ศรีบุญเรือง","นาย อาทิตย์ จันทะสงเคราะห์","นาย เชาวลิต สุริยะก้านตง","นาย อำพล ศรีทะวงษ์","นาย ทวี คำบุบผา","นาย พิเชษฐ์ ประเสริฐสังข์","นาย สิทธิชัย โกสุมภ์","นาย พรเจต นาร่อง","นาย สมภาร บุญทับ","นาย ธัญวิชญ์ คุ้มภัยเพื่อน","นาย เถียรภาพ คำสิมมา","นาย สงกรานต์ ดรดีเลิศ","นาย พรชัย แก้วใส","นาย เก่งชัย วรรณล้อม","นาย สกล โคตรปะโค","นาย ไพโรจน์ ศรีวิพันธ์","นาย อักษร วุฒา","นาย รุ่งโรจน์ ธรรมเจริญ","นาย สมโชค อุทัยเรือง","นาย อัศวิน มัจฉา","นาย ธีรยุทธ กาลวิบูลย์","นาย ทศพล กีฬารัตน์","นาย กนกศักดิ์ ภูพานหงษ์","นาย สุริยา เชื้อศิริ","นาย ธราพงษ์ เฉิดเจือ","นาย นิตนรา อัดโดดดร","นาย ธนาวัฒน์ การุญ","นาย อภิเดช ปั้นจาด","นาย พนม นิจพิทักษ์","นาย ธะนิส ทายัง","นาย ปิติวัฒน์ หอมแก่นจันทร์","นาย นนทวัฒน์ บรรหาร","นาย ยงยุทธ ดุงแก้ว","นาย อาทิตย์ อรน้อม","นาย วิทวัส ชูวาท์","นาย เกียรติศักดิ์ ศรีจักรโคตร","นาย อนวัทย์ ศรีภิรมย์","นาย วัชราวุฒิ ศิลากัน","นาย วิทูรย์ ศรีฐาน","นาย วานิชพัฒน์ ศิลากัน","นาย ณัฐวุฒิ สิงห์คำป้อง","นาย นันตพร เรืองยศ","น.ส. ประกายฟ้า แก้วมาลา","นาย ยุคล ใคร่นุ่นน้อย","นาย พิทักษ์ อินทรวิเศษ","น.ส. พัชรินทร์ เมฆสุวรรณ","นาย จินดา สิทธิ","นาย ราชันย์ ชาลีสมบัติ","น.ส. ประภาพร อนุมาตย์","น.ส. พูนศรี แก้วสะเทียน","น.ส. มณีรัตน์ วงษ์อัยรา","น.ส. พินิจ ประทุมศาลา","นาย เจษฎา ชาญเขว้า","นาย วันเฉลิม แก้วเกิด","น.ส. สุนารี พรมพิลา","นาย ภานุวัฒน์ ธรรมเจริญ","นาย สุขสมมาตร พุกวัฒนะ","น.ส. พรรณนา วิจิตรปัญญา","นาย จตุรงค์ ยันทุย","นาย จรัญ จันทา","นาย วัชรพงษ์ ลอยลม","นาย ชูศักดิ์ เวียงนนท์","น.ส. ชุลีพร ศักดิ์โคตรวัน","น.ส. รุ่งนภา สรวงศิริ","นาย สมคิด ใจดี","นาย ณัฎพล บุปผาลุน","นาย สุชาติ ภูสมดี","นาย ธีระศักดิ์ ธนะสีลังกูล","นาย วิษณุกร พจนิตย์","นาย สงกรานต์ ข้อจักร","นาย นันทวัฒน์ ฐานสินเพิ่ม","นาย กานต์เทพ อุ่ยเจริญ","นาย อดิศักดิ์ ไชยสาส์น","นายสมยศ  แก้วนนเฮ้า","นาย กิตติพร อไภราช","นายบัววร  เรียงดี","นาย พิทักษ์ อุ้ยปะโค","นาย อิทธิวัฒน์ สามแท่น","น.ส. สตรีรัตน์ ไชยโวหาร","นาย อภิสิทธิ์ เลิศศิริ","น.ส.คีตภัทร รีวงษา","น.ส. อารดา กัญชะนะกาญ","นาย จตุพล นามพุทธา","นาย อธิสิทธิ์ เลิศศิริ","กานต์เทพ","อิทธิวัฒน์","อภิสิทธิ์"],"powerAppsManuals":[{"title":"คู่มือการตรวจสลิงลวด","col":1,"listName":"รายการตรวจสลิง"},{"title":"คู่มือการตรวจสลิงผ้า","col":1,"listName":"Webbing Sling"},{"title":"คู่มือการตรวจรอกโยก","col":1,"listName":"รายการตรวจรอกโยก"},{"title":"คู่มือการตรวจรอกสาว","col":1,"listName":"รายการตรวจรอกสาว"},{"title":"คู่มือการตรวจหินเจียร","col":1,"listName":"รายการตรวจหินเจียร"},{"title":"คู่มือการตรวจเครื่องแยงจุ๊บ","col":1,"listName":"รายการตรวจเครื่องแยงจุ๊บ"},{"title":"คู่มือการตรวจชุดตัดแก๊ส","col":1,"listName":"รายการตรวจชุดตัดแก๊ส"},{"title":"คู่มือการตรวจเลื่อยไฟฟ้า","col":1,"listName":"รายการตรวจเลื่อยไฟฟ้า"},{"title":"คู่มือการตรวจเครื่องเป่าลม","col":1,"listName":"รายการตรวจเครื่องเป่าลม"},{"title":"คู่มือการตรวจบันได","col":1,"listName":"รายการตรวจบันได"},{"title":"คู่มือการตรวจรถลากพาเลท","col":1,"listName":"รายการตรวจรถลากพาเลท"},{"title":"คู่มือการตรวจ สเก็น","col":2,"listName":"รายการตรวจสเก็น"},{"title":"คู่มือการตรวจไฟเบอร์","col":2,"listName":"รายการตรวจไฟเบอร์"},{"title":"คู่มือการตรวจสว่าน","col":2,"listName":"รายการตรวจสว่าน"},{"title":"คู่มือการตรวจ ตู้เชื่อม","col":2,"listName":"รายการตรวจตู้เชื่อม"},{"title":"คู่มือการตรวจ แคลมป์ยก","col":2,"listName":"รายการตรวจแคลมป์ยกแผ่นเหล็ก"},{"title":"คู่มือการตรวจ นั่งร้าน","col":2,"listName":"รายการตรวจนั่งร้าน"},{"title":"คู่มือการตรวจ ปลั๊กไฟ สายไฟ","col":2,"listName":"รายการตรวจปลั๊กไฟ สายไฟ"},{"title":"คู่มือการตรวจรถไถลาก","col":2,"listName":"รายการตรวจรถไถลาก"},{"title":"คู่มือการตรวจรถตัก","col":1,"listName":"รายการตรวจรถตัก"},{"title":"คู่มือการตรวจรถแม็คโคร","col":2,"listName":"รายการตรวจรถแม็คโคร"}],"equipmentLists":[{"listName":"รายการตรวจสลิง","listId":"8d26c491-d143-4596-a3c9-1b0d571836ba","defaultViewUrl":"/sites/SafetySection/Lists/List1/AllItems.aspx","itemCount":2,"btnLabel":"ตรวจสลิงลวด","browseTitle":"รายการตรวจสลิงลวด","shortName":"สลิงลวด","enName":"Wire Rope Sling","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-link","order":1,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e25__x0e27__x0e14__x0e43__x0e","title":"ลวดในหนึ่งช่วงเกลียวขาดตั้งแต่ 3 เส้นขึ้นไปในเกลียวเดียวกัน หรือขาดตั้งแต่ 6 เส้นขึ้นไปในหลายเกลียวรวมกัน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e25__x0e27__x0e14__x0e2a__x0e","title":"ลวดสลิงเส้นนอกสึกไปตั้งแต่หนึ่งในสามของเส้นผ่านศูนย์กลางเส้นลวด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e34__x0e14__x0e15__x0e","title":"ติดตั้งกิ๊บรัดสลิงทั้ง 3 จุด หรือมีการอัดปลอกที่แข็งแรง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องไม่มีรอยถูกกระแทกแตกเกลียว หรือภายในเส้นเกลียวมีเศษวัสดุฝังอยู่ภายใน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e0","title":"ต้องไม่หงิกงอ ขมวดเป็นปม ไม่โป่งออก ของกลุ่มเส้นลวด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e1","title":"ต้องไม่เป็นสนิมผุกร่อน หรือถูกสะเก็ดลวดเชื่อมไฟฟ้า","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e0","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1. รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e0","title":"5.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01008E79C44CCE931C44898CD48107C550D700343FED39D16E984E875A6B61C1629A0F","Created":"2026-09-28T03:40:44Z","Department":"Milling 3","EditorId":12,"FileSystemObjectType":0,"GUID":"11e08e7c-2917-495b-8162-d45e28c37bc2","ID":8,"InspectionDate":"2026-09-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-28T03:40:52Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ab5d9c019fc74ba78f6db68615ddaf2c][1]_[3].jpeg\",\"originalImageName\":\"b2fddf21-f5d4-439d-b052-11c0251db446\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[e9cc636d4747423a917e4b3fd7139c71][1]_[5].jpeg\",\"originalImageName\":\"1561e2c8-0d41-4405-a088-3f2954cefa43\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[2107042b39844a34a60e0c3a2d938dd5][1]_[7].jpeg\",\"originalImageName\":\"7fdcd333-7f3e-4fc7-9f06-83e4c5c99ced\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[f34ca3a6b485486d9d16770dc80c3936][1]_[9].jpeg\",\"originalImageName\":\"50a3b445-13d7-46b2-af46-07fbd54002a4\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[aa6ed135546a4187a1ac64dbbb156897][2]_[11].jpeg\",\"originalImageName\":\"c72aec2c-4d24-44db-96ac-ed78f93130c9\"}","OData__x0035__x002e__x0e23__x0e39__x0e0":null,"OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e34__x0e14__x0e15__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e0":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e1":"Safe","OData__x0e25__x0e27__x0e14__x0e2a__x0e":"Safe","OData__x0e25__x0e27__x0e14__x0e43__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[7121bf040c2841d4bb12c59fe0f61ca0][1]_[1].jpeg\",\"originalImageName\":\"73a5ece9-7af1-4945-9f6d-60a4689143b4\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML3-001"}},{"listName":"Webbing Sling","listId":"972c8667-1797-4bc9-a775-25f3d944ce4f","defaultViewUrl":"/sites/SafetySection/Lists/Webbing Sling/AllItems.aspx","itemCount":19,"btnLabel":"ตรวจสลิงผ้า","browseTitle":"รายการตรวจสลิงผ้า","shortName":"สลิงผ้า","enName":"Webbing Sling","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-ribbon","order":2,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Deparment"},"questions":[{"internalName":"_x0e21__x0e35__x0e23__x0e2d__x0e","title":"มีรอยถลอกหรือชำรุดเกินกว่า 15% ของความหนาของสลิง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e23__x0e2d__x0e0","title":"มีรอยตะเข็บชำรุดถึง 50% ของความยาวของสลิง หรือ ¼ ของความกว้างสลิง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e34__x0e07__x0e","title":"สลิงต้องระบุขีดความสามารถในการใช้งาน เช่น ป้ายระบุ (Tag)ต้องมีข้อมูลชัดเจน เช่น พิกัดน้ำหนัก (WLL)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องไม่มีส่วนใด ๆ ของสลิงถูกทำลาย มีรอยไหม้เปื่อย หรือได้รับความชำรุดโดยกรดหรือด่าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e40__x0e02__x0e","title":"ตะเข็บที่รอยต่อระหว่างห่วงและเส้นสลิงต้องไม่ชำรุดหรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e0","title":"ต้องไม่มีการมัดเป็นปุ่ม ปม ของสลิง หรือมีรอยตัด รอยปริฉีก หรือเศษโลหะฝังตัวอยู่","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100D24D2FDEB291F54989DD4127E889123D00D5AA4E0A01CD6F4687A611068F13BE6E","Created":"2026-04-30T02:27:16Z","Deparment":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"aad31ffc-738b-4859-8099-a5ebac3eae0f","ID":11,"InspectionDate":"2026-04-29T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-04-30T02:27:24Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[17ab4a83052b4575a292a3ac6d5d8e67][1]_[3].jpeg\",\"originalImageName\":\"c44efb42-7df1-450f-b89f-784e345b7335\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[b67fc2545b74444f86a81429f815c0cc][1]_[5].jpeg\",\"originalImageName\":\"49db2116-7607-4a50-bf55-f805aa6b5019\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[4e49e49705e24644af295c34f4a36534][1]_[7].jpeg\",\"originalImageName\":\"267d17f3-ea04-4144-800e-c969685d7343\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[79b06595650b4479ac27373b4bf3b24b][1]_[9].jpeg\",\"originalImageName\":\"5248fae7-5980-42fa-8b3d-7c37ad010902\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[5da34b86b38d496ea02dbe584c6f48da][2]_[11].jpeg\",\"originalImageName\":\"89ae8231-9616-4eae-b674-142e6007f572\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e30__x0e40__x0e02__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e0":"Safe","OData__x0e21__x0e35__x0e23__x0e2d__x0e":"Safe","OData__x0e21__x0e35__x0e23__x0e2d__x0e0":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e34__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[eab24968702b4421877f1b83372424ab][1]_[1].jpeg\",\"originalImageName\":\"f5d9a3ad-de64-475e-9bdb-e29aa3860e26\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY2-001"}},{"listName":"รายการตรวจสเก็น","listId":"6f6d7d7b-9d97-439b-b0a6-584de4562c31","defaultViewUrl":"/sites/SafetySection/Lists/List6/AllItems.aspx","itemCount":33,"btnLabel":"ตรวจสเก็น","browseTitle":"รายการตรวจสเก็น","shortName":"สเก็น","enName":"Shackle","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-magnet","order":3,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e2a__x0e","title":"ตัวสะเก็นไม่มีรอยร้าว รอยบิ่น หรือมีการบิดเบี้ยว และไม่มีการดัดแปลง เชื่อม พอก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e01__x0e19__x0e2a__x0e","title":"แกนสลักต้องตรง ไม่คดงอ และหมุนเข้าได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการระบุขนาดและพิกัดน้ำหนักยก (WLL) ที่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"3. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100859158BC6D65AF47AA8B0B362E54EF7200DFE717A2AD2FC24B80BA4E86FD88951C","Created":"2026-04-22T02:28:38Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"40204f57-6e15-4b95-b9f0-0ef191e19a4d","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-04-22T02:28:41Z","OData__ColorTag":null,"OData__UIVersionString":"7.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[a120c6b601154aa2975548baf799fc2d][1]_[3].jpeg\",\"originalImageName\":\"17ada855-f67b-4aa5-889d-9e7c92285696\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[4e10a13af6914e85be1cc788efe03055][1]_[5].jpeg\",\"originalImageName\":\"0a429ce3-ee76-43de-aef9-cf2429b3536d\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e31__x0e27__x0e2a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e41__x0e01__x0e19__x0e2a__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[f06b10e0e7a24792be4c1f00e55b105f][1]_[1].jpeg\",\"originalImageName\":\"060042ed-e281-496d-b4c5-5458d1ec5b54\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจรอกโยก","listId":"7962a805-9d81-40bb-acc9-e8cfd855cd93","defaultViewUrl":"/sites/SafetySection/Lists/List3/AllItems.aspx","itemCount":16,"btnLabel":"ตรวจรอกโยก","browseTitle":"รายการตรวจรอกโยก","shortName":"รอกโยก","enName":"Lever Hoist","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-gears","order":4,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e19__x0e4a__x0e","title":"มีน๊อตยึดโครงสร้างครบทุดจุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e08__x0e32__x0e","title":"มีจานโซ่สภาพสมบูรณ์ไม่แตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e02__x0e32__x0e","title":"มีขาล็อค (Safety Latch) ใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e42__x0e04__x0e","title":"มีโครงสร้างของตะขอต้องที่แข็งแรง (ไม่มีรอยแตกร้าวหรือบิดงอเสียรูปทรง)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e14__x0e49__x0e32__x0e21__x0e","title":"ด้ามโยกจะต้องใช้งานได้ดี น็อตยึดแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e25__x0e","title":"ตัวล็อคและแกนปรับแต่งการควบคุมการขึ้น-ลงของโซ่ใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอมีระยะถ่างไม่เกิน 34 mm (ไม่ถ่างออกจนเสียรูปทรง)","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e21__x0e","title":"โซ่มีสภาพสมบูรณ์ไม่บิดเบี้ยว หักงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e08__x0e","title":"โซ่จะต้องไม่เป็นสนิม และผุกร่อน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e15__x0e","title":"โซ่ต้องไม่มีรอยบิ่น หรือเปรอะเปื้อนด้วยลูกไฟจากงานเชื่อมโลหะ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e23__x0e30__x0e01__x0e","title":"ประกับล็อคตะขอจะต้องไม่แตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"11. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010033887D87929F814A910106F12089E46E0006BCDE8F7F01934B85F3484BBA9CFEBE","Created":"2026-04-22T01:53:58Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"d07a00f4-5122-4545-b3aa-2ac9a1ab5dd9","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-09T04:52:24Z","OData__ColorTag":null,"OData__UIVersionString":"25.0","OData__x0031_0_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_0_x002e__x0e23__x0e39__x0][32]_[68bd98f0fb13457986e3239db6cf1484][2]_[21].jpeg\",\"originalImageName\":\"84f0293f-9022-4a6b-8f6b-3eca6695f103\"}","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[6f0f5c337620484cb962bbaadf38e041][1]_[3].jpeg\",\"originalImageName\":\"47715206-e1ed-4946-bc10-7b7fa74d913b\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[d1fbfd888746423b807138488655ef19][1]_[5].jpeg\",\"originalImageName\":\"6a5dd6b1-c5d8-4786-ac1a-6aafdfb54b87\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[99a7f11730e641e0b1c5f2433f89af7d][1]_[7].jpeg\",\"originalImageName\":\"c32a82e7-2f69-4621-97ba-937e470b430b\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[fa83917898f545778845c7c7f38dd202][1]_[9].jpeg\",\"originalImageName\":\"37197148-ec55-435e-840f-7d67eecfe97c\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[8710dcbf998d4397ac96334114e40a10][2]_[11].jpeg\",\"originalImageName\":\"b44ada67-d51e-4d02-ba15-fa00dbe54ad3\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[1bdaea7ad48b43748e76658e0553dbef][2]_[13].jpeg\",\"originalImageName\":\"9bb6b8c3-d1c6-4eb0-ba9e-8799aefff27a\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[d0c6fb96a7dd4ba1be91f2a0137eecac][2]_[15].jpeg\",\"originalImageName\":\"8e79c3b8-b590-45b8-bf7b-f4f7f6dd8e9e\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[1d4182181c9441d69aa284e2471f275e][2]_[17].jpeg\",\"originalImageName\":\"92d0e4b1-8dda-46c3-9e13-578cd017244c\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[2fe5b3288ff04ffa9e59340a3db5a68a][2]_[19].jpeg\",\"originalImageName\":\"f9c75cfc-4712-47a9-aa31-25c84e8a2835\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e14__x0e49__x0e32__x0e21__x0e":"Safe","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e25__x0e":"Safe","OData__x0e1b__x0e23__x0e30__x0e01__x0e":"Safe","OData__x0e21__x0e35__x0e02__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e08__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e19__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e42__x0e04__x0e":"Unsafe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-07-08T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e0b__x0e48__x0e08__x0e":"Safe","OData__x0e42__x0e0b__x0e48__x0e15__x0e":"Safe","OData__x0e42__x0e0b__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[cc9ad8f53b554da3b13e892edab0483e][1]_[1].jpeg\",\"originalImageName\":\"d9959578-9327-40c5-b62b-779978737699\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจรอกสาว","listId":"7bf8ff2d-af5b-445b-9ccf-fc184fc3afce","defaultViewUrl":"/sites/SafetySection/Lists/List2/AllItems.aspx","itemCount":20,"btnLabel":"ตรวจรอกสาว","browseTitle":"รายการตรวจรอกสาว","shortName":"รอกสาว","enName":"Chain Hoist","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#742774","icon":"fa-arrows-up-down","order":5,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e19__x0e4a__x0e","title":"มีน๊อตยึดโครงสร้างครบทุดจุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e39__x0e1b__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e08__x0e32__x0e","title":"มีจานโซ่สภาพสมบูรณ์ไม่แตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e02__x0e32__x0e","title":"มีขาล็อค (Safety Latch) ใช้งานได้ดี","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e42__x0e04__x0e","title":"มีโครงสร้างของตะขอต้องที่แข็งแรง ไม่บิดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอมีระยะถ่างไม่เกิน 34 mm (ไม่ถ่างออกจนเสียรูปทรง)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e0b__x0e48__x0e21__x0e","title":"โซ่มีสภาพสมบูรณ์ไม่บิดเบี้ยว หักงอ ไม่เป็นสนิม รอยบิ่น หรือเปรอะเปื้อนด้วยลูกไฟจากงานเชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e49__x0e21__x0e37__x0e","title":"ช้มือดึงโซ่กลับ ไป-มา จะต้องไม่มีการติดขัด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e39__x0e1b__x0e","title":"1.ูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01008FC4B964B08AB0479A167291A83065B500CF0EE597AF5F694FAFE66CDDBB0DB122","Created":"2026-04-22T03:25:21Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"c217a631-55ee-4ebf-86b8-cd143ccce234","ID":5,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-02T11:33:59Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e39__x0e1b__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e39__x0e1b__x0e][32]_[ebe461b24ee243c6b7b1fb40ebb7c2b0][1]_[3].jpeg\",\"originalImageName\":\"c39de662-4320-44d8-9a51-975337dbfb73\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[b0161a089ffc4a85a1e9de7c8373f85c][1]_[5].jpeg\",\"originalImageName\":\"21741bd5-f692-4ea8-a098-ed2c0ddfb359\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[22e57cdce7854bfda89e47054e536a63][1]_[7].jpeg\",\"originalImageName\":\"6b228c04-8b7f-4d27-bb5f-9eba7d59fd56\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[143fc88ec3eb431794f5b14c61c0fa2e][1]_[9].jpeg\",\"originalImageName\":\"895c2a96-020d-41ff-97a1-a84f734de142\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[da77d8a826004fb3aa805894156b4d42][2]_[11].jpeg\",\"originalImageName\":\"b24353f4-7a22-4cc6-95cc-c4642e6f02e0\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"-","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e49__x0e21__x0e37__x0e":"Safe","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Unsafe","OData__x0e21__x0e35__x0e02__x0e32__x0e":null,"OData__x0e21__x0e35__x0e08__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e19__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e42__x0e04__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-09-01T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e0b__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[49f4017ae2654169a3d50be0adf9803f][1]_[1].jpeg\",\"originalImageName\":\"2ae86002-9576-4116-9cfa-434eb3476bcf\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-CH-01"}},{"listName":"รายการตรวจแคลมป์ยกแผ่นเหล็ก","listId":"7e998a6f-1289-4d8a-9ded-bce7575869a6","defaultViewUrl":"/sites/SafetySection/Lists/List5/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจแคลมป์ยก","browseTitle":"รายการตรวจแคลมป์ยกแผ่นเหล็ก","shortName":"แคลมป์ยก","enName":"Lifting Clamp","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-paperclip","order":6,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e1b__x0e49__x0e","title":"มีป้ายบอกพิกัด (WLL)  ไม่หลุดหาย หรืออ่านไม่ออก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e48__x0e27__x0e07__x0e","title":"ห่วงยกไม่บิดเบี้ยวผิดรูป หรือสึกหรอไม่เกิน 10% ของขนาดเดิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบล็อค (แบบสปริงหรือแบบสกรู) ทำงานได้สมบูรณ์ ไม่ติดขัดหรือฝืด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1b__x0e49__x0e19__x0e","title":"แป้นจับและเขี้ยวล็อก ไม่มีคราบน้ำมัน สนิม สภาพฟันจับไม่มนหรือแบน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e42__x0e","title":"ตัวโครงสร้างไม่มีรอยร้าว บิดเบี้ยว หรือโค้งงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจตู้เชื่อม","listId":"5cdd4996-dd6c-42e0-bf02-9da343de1724","defaultViewUrl":"/sites/SafetySection/Lists/List4/AllItems.aspx","itemCount":67,"btnLabel":"ตรวจตู้เชื่อม","browseTitle":"รายการตรวจตู้เชื่อม","shortName":"ตู้เชื่อม","enName":"Welding Machine","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-bolt","order":7,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างของตู้เชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพสายไฟต่อเข้าตู้เชื่อม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e14__x0e","title":"สายดินที่ตู้เชื่อมไม่หลุด,หลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e15__x0e","title":"จุดต่อกราวด์ ที่ตู้ขันแน่น มีเทปพัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e15__x0e0","title":"จุดต่อสายเชื่อม ที่ตู้ขันแน่นมีเทปพัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e40__x0e","title":"หัวเชื่อมมีสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e17__x0e","title":"สวิทซ์เปิด-ปิด ตู้เชื่อมใช้งานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010052C3E6AE2A11C8428D2D0492C08414F300FE66B5BC89347E4486579A5EFABC7334","Created":"2026-04-22T02:01:09Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"2d45cebb-7b55-41f5-9ecc-039bde30bb46","ID":3,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-09-02T11:35:41Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ebd35c07976b46f88407b3e9be1f0776][1]_[3].jpeg\",\"originalImageName\":\"497024b5-0bea-49bb-b47c-ce05d1eafcaa\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[e77961a04b1f45739c753b9bb83c60c3][1]_[5].jpeg\",\"originalImageName\":\"49aaf77a-fb46-4f41-b248-fb6630f87fd9\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[5156d1d24b864bfeb042e431df83d6c8][1]_[7].jpeg\",\"originalImageName\":\"37f73591-2d51-4c92-b9dc-fa46089a1781\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[48d422169eeb470fb9b0d4aec8eb0991][1]_[9].jpeg\",\"originalImageName\":\"90c62c76-0b43-4a26-aa16-de0074bbc5b1\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[01b1fa0308904379998054ad4a84e307][2]_[11].jpeg\",\"originalImageName\":\"59aafb82-fe46-4a0d-8754-7da67a3e00d1\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[aae70b3469b4474680cf8c2b36e8938c][2]_[13].jpeg\",\"originalImageName\":\"c3a6dff0-b76c-40ec-89e4-7543f40f2c0c\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e08__x0e38__x0e14__x0e15__x0e":"Safe","OData__x0e08__x0e38__x0e14__x0e15__x0e0":"Unsafe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-09-01T17:00:00Z","OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Unsafe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e17__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e14__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[bd3812d63c6d4eeab5925b0563f1a209][1]_[1].jpeg\",\"originalImageName\":\"98ce0edc-5b3e-4c4e-b235-4aae27678432\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML-WD-001"}},{"listName":"รายการตรวจสว่าน","listId":"cdab1600-c9c8-4fd8-8864-6f2ce846d8c5","defaultViewUrl":"/sites/SafetySection/Lists/List7/AllItems.aspx","itemCount":65,"btnLabel":"ตรวจสว่าน","browseTitle":"รายการตรวจสว่าน","shortName":"สว่าน","enName":"Electric Drill","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-screwdriver-wrench","order":8,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e09__x0e19__x0e27__x0e19__x0e","title":"ฉนวนเปลือกหุ้มสว่าน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต่อเข้าเครื่องมีฉนวนหุ้ม ตลอดแนวสายไฟไม่ฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e25__x0e31__x0e4a__x0e","title":"ปลั๊กเสียบมีฉนวนหุ้ม ขาเสียบไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e08__x0e","title":"หัวจับดอกสว่านแน่นไม่หลวม ไม่มีเศษฝุ่นหรือดินอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ควบคุมความเร็ว: กดแล้วต้องคืนตัวทันที ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e23__x0e31__x0e1a__x0e","title":"ปรับการหมุนซ้าย-ขวา: ตัวผลักทำงานได้ปกติ และมีตำแหน่ง ล็อค","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1a__x0e15__x0e44__x0e","title":"แบตไม่บวม สลักล็อคแบตยึดแน่น มั่นคงแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e44__x0e21__x0e48__x0e21__x0e","title":"ไม่มีไฟดูดที่ตัวเครื่องระหว่างเครื่องทำงาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x01003546FA16C48E334A8AD007B715D7362100B53B9119550BD24880F4B21F6CA35ECE","Created":"2026-04-22T01:56:20Z","Department":"Milling 2","EditorId":124,"FileSystemObjectType":0,"GUID":"e4c08cde-db53-4905-a22e-483aa2b2c12a","ID":2,"InspectionDate":"2026-04-21T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-04-22T01:56:33Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[0f3c35476a994fc49314b22b30de4aff][1]_[3].jpeg\",\"originalImageName\":\"83fc5aeb-8967-4ec0-97bf-e9ae7bae673d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[79ab16b9239d49caae59732a4d25de7a][1]_[5].jpeg\",\"originalImageName\":\"9a10e7ab-f70a-4e04-b58e-37628bdfcf6c\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[2763a51ba31448f9a5cf105873bb5731][1]_[7].jpeg\",\"originalImageName\":\"f870ade3-0576-46da-8963-5beab3791560\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[a25a6349b95f4ef5a2878979eb57f185][1]_[9].jpeg\",\"originalImageName\":\"49f0696d-21c9-4a4e-9f9a-20dae7141595\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[52e35305ae1e4757a0199a63f078f514][2]_[11].jpeg\",\"originalImageName\":\"684a496c-7fda-4a6c-a12d-ebad630670ae\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[8cf2ce01477b46b3b20278260b6f2f99][2]_[13].jpeg\",\"originalImageName\":\"f95b0ac3-8a08-41da-832e-a7511e885312\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[e4d2c223c1774b48a41d3eb3dff5286a][2]_[15].jpeg\",\"originalImageName\":\"035ae684-df44-4b5b-8363-2c1db0433fc5\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e09__x0e19__x0e27__x0e19__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e1b__x0e23__x0e31__x0e1a__x0e":"Safe","OData__x0e1b__x0e25__x0e31__x0e4a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e08__x0e":"Safe","OData__x0e41__x0e1a__x0e15__x0e44__x0e":"Safe","OData__x0e44__x0e21__x0e48__x0e21__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[812c98092e4b42e0930bda60b4b225e5][1]_[1].jpeg\",\"originalImageName\":\"00fe2ae7-e069-4ae0-a6d3-0b59196caa44\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจหินเจียร","listId":"6aa9ccad-7ec2-4eca-b494-895ff560333e","defaultViewUrl":"/sites/SafetySection/Lists/List8/AllItems.aspx","itemCount":106,"btnLabel":"ตรวจหินเจียร","browseTitle":"รายการตรวจหินเจียร","shortName":"หินเจียร","enName":"Angle Grinder","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-circle-notch","order":9,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e09__x0e19__x0e27__x0e19__x0e","title":"ฉนวนเปลือกหุ้มสว่าน ไม่แตกหักหรือฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการ์ดครอบ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์เปิด-ปิด ทดสอบว่าสวิตช์ดีดตัวกลับเองได้ ทำงานปกติ ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e25__x0e31__x0e4a__x0e","title":"ปลั๊กเสียบมีฉนวนหุ้ม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพใบหินเจียรไม่มีรอยบิ่น รอยร้าว หรือรอยแตก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e2a__x0e41__x0e","title":"เคสแบตเตอรี่ต้องไม่มีรอยแตก บวม ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e27__x0e","title":"ขั้วสัมผัสต้องสะอาด ไม่มีเศษเหล็ก ยึดล็อกแข็งแรง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต่อเข้าเครื่องมีฉนวนหุ้ม ตลอดแนวสายไฟไม่ฉีกขาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x0100414F5DC36D5B2F4B9D6485E115AD5423007A0E8AE8FD04B342965E026D0177649D","Created":"2026-04-22T01:57:49Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"96599d03-39cd-4099-8ad9-f1f992b6241b","ID":2,"InspectionDate":"2026-04-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-01T10:16:18Z","OData__ColorTag":null,"OData__UIVersionString":"19.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[7eb311543e3c464f9c78f8d22b7bd091][1]_[3].jpeg\",\"originalImageName\":\"115a3c3b-674b-4ee8-84b9-e7f2443b70c1\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[5a20b3a86a7d48968033902f31222ed0][1]_[5].jpeg\",\"originalImageName\":\"cb6507ec-e4ce-42ba-bb12-df7a7934ad00\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[b00db9fbc2b5499ba12c58af7aec9628][1]_[7].jpeg\",\"originalImageName\":\"4c3ca103-0874-4c74-8b92-07119c437bbf\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8e9345578ea04dd89cae3ec011b328ea][1]_[9].jpeg\",\"originalImageName\":\"20f5d0b3-5875-4326-8807-b43acf9fd0a3\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[b10164df547f4bc7b3f0faa6616c0081][2]_[11].jpeg\",\"originalImageName\":\"63c2d72a-d2c5-444b-ac22-c0e286591543\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[6d6b9fed50e641ec8775f9734d8765b5][2]_[13].jpeg\",\"originalImageName\":\"698d20a1-4178-48d5-bd06-cb275da55068\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[211cb7a8d7c54a99bf9706980e8f3ee9][2]_[15].jpeg\",\"originalImageName\":\"0073fb90-9507-4a0a-91a6-a5c45fb5d000\"}","OData__x0e02__x0e31__x0e49__x0e27__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"ใบหินเจียรมีรอยบิ่น","OData__x0e09__x0e19__x0e27__x0e19__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e1b__x0e25__x0e31__x0e4a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Unsafe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e40__x0e04__x0e2a__x0e41__x0e":"N/A","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[af0567e0e5dd46819ba0cdd0c2fcba2b][1]_[1].jpeg\",\"originalImageName\":\"b4715d4b-94f8-47ff-80a9-d37bff97f5c1\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-GD-019"}},{"listName":"รายการตรวจไฟเบอร์","listId":"1087e127-4f6d-408c-a9ae-6afaffe20ddb","defaultViewUrl":"/sites/SafetySection/Lists/List9/AllItems.aspx","itemCount":9,"btnLabel":"ตรวจไฟเบอร์","browseTitle":"รายการตรวจไฟเบอร์","shortName":"ไฟเบอร์","enName":"Fiber Cut-off Saw","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-fan","order":10,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e10__x0e32__x0e19__x0e40__x0e","title":"ฐานเครื่องและปากกาจับชิ้นงาน ต้องแน่นหนา ไม่โยกคลอน เกลียวหมุนล็อกชิ้นงานได้","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e4c__x0e","title":"การ์ดบังใบ ฝาครอบใบตัดต้องเลื่อนเปิด-ปิดได้ ไม่แตกหัก บิดเบี้ยว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ต้องสปริงตัวกลับทันทีเมื่อปล่อยมือ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพใบตัด ไม่มีรอยบิ่น รอยร้าว หรือรอยไหม้เกรียม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟ เปลือกหุ้มไม่ฉีกขาด ปลั๊กไฟ ไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010004D067F7C17A6941A45CDB53C4022F2700DBD32B7305F165488D4537CC7016032C","Created":"2026-04-30T02:05:16Z","Department":"Evaporator 2","EditorId":12,"FileSystemObjectType":0,"GUID":"0af6b16e-0a68-4c9d-b474-fc06f78cc4b6","ID":2,"InspectionDate":"2026-04-29T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-04-30T02:19:26Z","OData__ColorTag":null,"OData__UIVersionString":"14.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[43278424acc745b49e0d468587a9a252][1]_[3].jpeg\",\"originalImageName\":\"4e7a2f8d-0010-4ec1-b17c-07190689cf27\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[96135b8d66934d588b3c760bfb19bdfb][1]_[5].jpeg\",\"originalImageName\":\"1a6e90e1-294f-40b7-8be8-73d62161c682\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[cac5dc28366048419b08089d9a580b92][1]_[7].jpeg\",\"originalImageName\":\"c19dc37d-604e-4aa2-941a-7ebd5ac3f21a\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[1a71f7cdf3c447aca5ed82785e29795b][1]_[9].jpeg\",\"originalImageName\":\"e31badc9-b8e0-48ab-827d-bc8564cbd636\"}","OData__x0e01__x0e32__x0e23__x0e4c__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":"เปลี่ยนปลั๊กไฟ","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e10__x0e32__x0e19__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[b2d0e90528104ec59e233b3fb26efa33][2]_[12].jpeg\",\"originalImageName\":\"d6357e50-0e3c-4a44-b48f-bea7cc0a559d\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"EV-001"}},{"listName":"รายการตรวจเครื่องแยงจุ๊บ","listId":"a4b31330-4193-4e49-883c-4c78928fddbe","defaultViewUrl":"/sites/SafetySection/Lists/List10/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจเครื่องแยงจุ๊บ","browseTitle":"รายการตรวจเครื่องแยงจุ๊บ","shortName":"เครื่องแยงจุ๊บ","enName":"Tube Cleaner","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#36B04B","icon":"fa-wand-magic-sparkles","order":11,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e17__x0e48__x0e2d__x0e2b__x0e","title":"ท่อหุ้มแกนหมุนแปลง ไม่มีรอยฉีกขาดจนเห็นลวดสปริงด้านใน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊ก ต้องไม่ฉีกขาด ไม่มีรอยไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e25__x0e48__x0e2d__x0e","title":"กล่องสวิตช์ต้องปิดสนิท ไม่มีรอยแตก และปุ่มเปิด-ปิด (On/Off) ทำงานปกติ ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงรถเข็นและล้อ ตรวจสอบว่าล้อล็อคได้หรือวางตั้งได้มั่นคง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบตัดไฟ: หากเป็นไปได้ควรทดสอบปุระบบตัดไฟ ตรวจสอบว่ามีการต่อผ่านเบรกเกอร์กันดูด (ELCB/RCD)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e38__x0e14__x0e2a__x0e","title":"ชุดสายอ่อนส่งกำลัง ไม่หักพับ จุดเชื่อมต่อมอเตอร์และปลายที่ต่อแปรงต้องแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e41__x0e","title":"หัวแปรง สภาพขนไม่หลุดลุ่ย ขนาดพอดีกับรูท่อ การยึดติดแปรงกับสายอ่อนล็อคแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100BFAD287099ACD44DB38AFA8F783561CD00E9EB8C16BF07E54AAB85106EA8207FBB","Created":"2026-06-28T04:10:18Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"bed6294b-175c-4892-ab33-3c0ab534ca50","ID":3,"InspectionDate":"2026-06-27T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-06-28T04:10:27Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[133118571b17433daf8309c49b850767][1]_[3].jpeg\",\"originalImageName\":\"e5c49a30-6e28-454b-9607-8af37c7abb0d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[0c73bb420e4d4a26b47d59c853d712cd][1]_[5].jpeg\",\"originalImageName\":\"2acf401a-6f8b-4ecb-b2df-ea9f4aa66a15\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a57f76e7fb5c47a8b7f4f9c528920a4c][1]_[7].jpeg\",\"originalImageName\":\"7c5cceac-4d69-45c5-ab5b-d5795e878928\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8c78e50b4ab44efeae6f6aea9bcca90d][1]_[9].jpeg\",\"originalImageName\":\"80503b32-c955-4fc0-bc17-f1dc15ce9ce5\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[54973a82cdb74d10b10994071eeaa483][2]_[11].jpeg\",\"originalImageName\":\"3516be4c-e405-4d53-8439-2514f29ee9ce\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[edbd8070893e4600939bc7248e4433c4][2]_[13].jpeg\",\"originalImageName\":\"fc0789ec-8756-4a00-ae3e-21e699200a2d\"}","OData__x0e01__x0e25__x0e48__x0e2d__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"โปรทรีสเมนท์","OData__x0e0a__x0e38__x0e14__x0e2a__x0e":"Safe","OData__x0e17__x0e48__x0e2d__x0e2b__x0e":"Safe","OData__x0e23__x0e30__x0e1a__x0e1a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e41__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[e954faf04dbb43f18331df55a61dc688][1]_[1].jpeg\",\"originalImageName\":\"701699a7-0436-4b81-ae14-9f034734fd30\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"PO-001"}},{"listName":"รายการตรวจชุดตัดแก๊ส","listId":"6d88b76d-058b-4755-b77e-5532d108e4b1","defaultViewUrl":"/sites/SafetySection/Lists/List12/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจชุดตัดแก๊ส","browseTitle":"รายการตรวจชุดตัดแก๊ส","shortName":"ชุดตัดแก๊ส","enName":"Gas Cutting Set","category":"12 อุปกรณ์หลัก (Power Apps)","isPrimary12":true,"headerColor":"#742774","icon":"fa-fire-flame-curved","order":12,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e21__x0e35__x0e16__x0e31__x0e","title":"มีถังดับเพลิงและพร้อมใช้งาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e16__x0e31__x0e07__x0e2d__x0e","title":"ถังออกซิเจน อยู่ในสภาพไม่ชำรุด บุบรั่ว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e27__x0e32__x0e25__x0e4c__x0e","title":"วาล์วควบคุมการเปิด-ปิด ต้องไม่ชำรุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e27__x0e32__x0e07__x0e16__x0e","title":"วางถังออกซิเจนในแนวตั้งผูกยึดหนาแน่นและมั่นคง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e41__x0e","title":"สายแก๊สและสายออกซิเจน ไม่แตกลาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e40__x0e04__x0e","title":"มีเคลมรัดสายแก๊สและสายออกซิเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e15__x0e","title":"หัวตัดอยู่ในสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e2d__x0e38__x0e","title":"มีอุปกรณ์ป้องกันไฟย้อนกลับครบถ้วน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010040F27DD1AFFD794690DD42EF75020577","Created":"2026-05-17T10:59:05Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"3a992b71-3133-4622-9df2-99c037ebe4e1","ID":2,"InspectionDate":"2026-05-16T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-17T10:59:13Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[9f07b6bcaafe4009bb89743a7d7a3d54][1]_[3].jpeg\",\"originalImageName\":\"ce62b8f7-11e7-43ef-807a-7d33c64aa5df\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[3fd214c0329344fbb31925b15907f67b][1]_[5].jpeg\",\"originalImageName\":\"8554bbae-69d1-4ba9-b26a-1cbc5b1bd0b3\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[8a21462edb1b4b81bcb323345e27e0a2][1]_[7].jpeg\",\"originalImageName\":\"d9629cc4-8f18-44fb-9002-3eeded604c52\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[a6640eb4237e4356a224864796413f75][1]_[9].jpeg\",\"originalImageName\":\"6827de81-4bd8-453e-84ee-bdd85ab60f5a\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[70b219cae7a340b1929b51627bcc4ac0][2]_[11].jpeg\",\"originalImageName\":\"b2e87dc2-91cf-4340-9c20-467587f57965\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[6ec11b68e67141ef88d0e503aec2be59][2]_[13].jpeg\",\"originalImageName\":\"eaba733c-6143-487e-b7e4-c4be6238246c\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[64f4ca62bae44a75995925b41089d58b][2]_[15].jpeg\",\"originalImageName\":\"5210eca5-05e7-4e71-a2f0-2a272216c210\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"TPS","OData__x0e16__x0e31__x0e07__x0e2d__x0e":"Safe","OData__x0e21__x0e35__x0e16__x0e31__x0e":"N/A","OData__x0e21__x0e35__x0e2d__x0e38__x0e":"Safe","OData__x0e21__x0e35__x0e40__x0e04__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e27__x0e32__x0e07__x0e16__x0e":"Safe","OData__x0e27__x0e32__x0e25__x0e4c__x0e":"N/A","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e32__x0e22__x0e41__x0e":"Safe","OData__x0e2b__x0e31__x0e27__x0e15__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[d69066cacb224a878604d97ccdf2c5c0][1]_[1].jpeg\",\"originalImageName\":\"3e1f5e9a-7ea1-418e-8f68-1bf7967b8996\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TPS-001"}},{"listName":"รายการตรวจเข็มขัดนิรภัย","listId":"08cdd40d-553b-48c5-b940-8231dd415f47","defaultViewUrl":"/sites/SafetySection/Lists/List19/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจเข็มขัดนิรภัย","browseTitle":"รายการตรวจเข็มขัดนิรภัย","shortName":"เข็มขัดนิรภัย","enName":"Safety Harness","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-user-shield","order":13,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e40__x0e0a__x0e37__x0e2d__x0e","title":"เชือกช่วยชีวิตเส้นคู่: ต้องไม่มีรอยชำรุด, ไม่มีด้ายหลุดลุ่ย และเชือกทั้ง 2 เส้นต้องยึดติดกับ D-ring","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e48__x0e27__x0e07__x0e","title":"ห่วงรูปตัวดี: ต้องไม่เป็นสนิม, ไม่มีขอบคม, ไม่เบี้ยวผิดรูป และไม่มีรอยดัดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e02__x0e2d__x0e","title":"ตะขอเกี่ยว: ต้องไม่ผิดรูป, ไม่มีรอยร้าว และไม่เป็นสนิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e16__x0e1a__x0e25__x0e","title":"แถบล็อคหน้าและเอว: ต้องมีตัวสลักล็อคอยู่ครบถ้วน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e31__x0e27__x0e40__x0e","title":"หัวเข็มขัดสายรัดอกและขา: ต้องไม่บิดเบี้ยว, ไม่มีขอบคม, ไม่มีเสี้ยนโลหะ, ไม่มีรอยร้าว และไม่เป็นสนิม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายข้อมูล: ต้องมีป้ายข้อมูลติดอยู่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e2d__x0e22__x0e40__x0e","title":"รอยเย็บของสายรัด: รอยเย็บต้องไม่หลุดหรือขาด, ไม่มีรอยด้ายหลุดลุ่ย, ไม่มีรอยไหม้หรือจุดแข็งกระด้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100F7F74401BDC9634FB5B6020ADB9140A6","Created":"2026-11-12T06:57:25Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"5bac45a3-c7c8-44cd-b24b-942848b1418f","ID":2,"InspectionDate":"2026-11-10T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-11-12T06:57:42Z","OData__ColorTag":null,"OData__UIVersionString":"15.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[8c6c52e18d7b4b858cbd72964c7c943e][1]_[1].jpeg\",\"originalImageName\":\"c68e4af9-93dc-4a57-b6a2-bf4efa9bdc59\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[55dda662d3144df393b63e543ba02be5][1]_[3].jpeg\",\"originalImageName\":\"84c5d21b-3ead-430b-8e65-52afc7c133fc\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a9cfcfb6e9604a94972f4c4c029d4aa7][1]_[5].jpeg\",\"originalImageName\":\"4c9cad71-6511-47a4-9c80-9c729c8a936d\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[fa58edf7114c45f485b2f7ab7cdb84b2][1]_[7].jpeg\",\"originalImageName\":\"54d06e29-bfe6-47d7-a1c3-90b9ff475a4c\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[095bed135a114f17a14fc790a15b61f2][1]_[9].jpeg\",\"originalImageName\":\"937bd30d-cb7a-4fd2-9988-fcfd33ec44e0\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[803ffc96246e465a9655d106d06672a8][2]_[11].jpeg\",\"originalImageName\":\"dc9ee9b5-4b6c-43a9-a9e5-072091d5c816\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[a8e7fbedcf6b42019790a50a8feda045][2]_[13].jpeg\",\"originalImageName\":\"0daf6b2a-00b8-4d3c-afc2-ffcdf3738d66\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"พาวเวอร์ออน","OData__x0e15__x0e30__x0e02__x0e2d__x0e":"Safe","OData__x0e1b__x0e49__x0e32__x0e22__x0e":"N/A","OData__x0e23__x0e2d__x0e22__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2b__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e2b__x0e48__x0e27__x0e07__x0e":"Safe","OData__x0e40__x0e0a__x0e37__x0e2d__x0e":"Safe","OData__x0e41__x0e16__x0e1a__x0e25__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"POW-001"}},{"listName":"รายการตรวจเครนเหนือศีรษะ","listId":"17d1c78a-99a5-49c6-833e-d463c5069cc5","defaultViewUrl":"/sites/SafetySection/Lists/List22/AllItems.aspx","itemCount":25,"btnLabel":"ตรวจเครนเหนือศีรษะ","browseTitle":"รายการตรวจเครนเหนือศีรษะ","shortName":"เครนเหนือศีรษะ","enName":"Overhead Crane","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-building-lock","order":14,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e2a__x0e","title":"ตัวสะเก็นไม่มีรอยร้าว รอยบิ่น หรือมีการบิดเบี้ยว และไม่มีการดัดแปลง เชื่อม พอก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e01__x0e19__x0e2a__x0e","title":"แกนสลักต้องตรง ไม่คดงอ และหมุนเข้าได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e01__x0e32__x0e","title":"มีการระบุขนาดและพิกัดน้ำหนักยก (WLL) ที่ชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e31__x0e01__x0e","title":"สลักนิรภัยของตะขอ (Safety Latch) ต้องอยู่ครบถ้วน ใช้งานได้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e21__x0e35__x0e1b__x0e49__x0e","title":"มีป้ายบอกพิกัดรับน้ำหนักที่ปลอดภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e25__x0e27__x0e14__x0e2a__x0e","title":"ลวดสลิงหรือสลิงยกต้องไม่มีความเสียหาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพรีโมท ปุ่มกด ใช้งานได้ มีระยะหยุดไม่เกิน 50 cm.","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01006C5ACB253D478B49B1C5E716009BB359","Created":"2026-07-13T07:47:39Z","Department":"Milling 2","EditorId":12,"FileSystemObjectType":0,"GUID":"56973e63-7daa-420b-8c67-bc3ff7dbb9d2","ID":4,"InspectionDate":"2026-07-14T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-07-15T08:52:04Z","OData__ColorTag":null,"OData__UIVersionString":"18.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[df9b17e2e9ab498fb7c43c77ca81da25][1]_[3].jpeg\",\"originalImageName\":\"2a19fe6d-5f36-49ad-8d44-7dcb91181479\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[931c9778dd044ee9846173e4ea7ee2bf][1]_[5].jpeg\",\"originalImageName\":\"8f2349de-4e54-430e-a34e-2785a9944d1f\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[a2e061b25dd24716a50c23cd5082ee51][1]_[7].jpeg\",\"originalImageName\":\"98ed670f-9bcc-447d-88e5-fb85b5a73469\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[bca2aea5265b44e0bc90119ea6c386cf][1]_[9].jpeg\",\"originalImageName\":\"4cc9af51-2215-44a5-9b79-577525ee4088\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[da61de9f3fbb42b5b228f8f66f573c96][2]_[11].jpeg\",\"originalImageName\":\"0f11780d-b0c8-414b-b2cb-6b6f6e435dfc\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[5b0779e7b2ea4371abbb6c0c5399cd04][2]_[13].jpeg\",\"originalImageName\":\"6fd2e848-53d1-4417-be65-0ff06b38d98f\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e15__x0e31__x0e27__x0e2a__x0e":"Safe","OData__x0e21__x0e35__x0e01__x0e32__x0e":"Safe","OData__x0e21__x0e35__x0e1b__x0e49__x0e":"Safe","OData__x0e25__x0e27__x0e14__x0e2a__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e31__x0e01__x0e":"Safe","OData__x0e41__x0e01__x0e19__x0e2a__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[e2ad41cdcef34e8fab7a5fdf8dc791d9][1]_[1].jpeg\",\"originalImageName\":\"8fb42bb0-6c99-4ac2-99c8-62dd08f95bfd\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"ML2-001"}},{"listName":"รายการตรวจเครื่องกว้าน","listId":"d17fcecc-74e8-40af-a18b-0314e7731503","defaultViewUrl":"/sites/SafetySection/Lists/List20/AllItems.aspx","itemCount":5,"btnLabel":"ตรวจเครื่องกว้าน","browseTitle":"รายการตรวจเครื่องกว้าน","shortName":"เครื่องกว้าน","enName":"Electric Winch","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-compact-disc","order":15,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e","title":"เครื่องกว้านต้องอยู่ในสภาพดี พร้อมใช้งาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e48__x0e27__x0e19__x0e","title":"ส่วนที่หมุนได้ (เช่น เฟือง หรือข้อต่อ) ต้องมีการ์ดป้องกัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e31__x0e19__x0e1a__x0e","title":"คันบังคับการทำงานต้องสมบูรณ์ ไม่ชำรุดหรือผิดปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e14__x0e23__x0e31__x0e21__x0e","title":"ดรัมม้วนสลิงต้องมีพื้นที่เพียงพอสำหรับม้วนสลิงเก็บได้ทั้งหมด (สลิงไม่ล้นดรัม)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e34__x0e07__x0e","title":"สลิงลวดต้องอยู่ในสภาพสมบูรณ์ ไม่แตกหัก ชำรุด หรือบิดเบี้ยว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e22__x0e","title":"การยึดปลายสลิงต้องทำอย่างถูกต้องตามมาตรฐาน (ไม่ผูกปมเองแบบผิดวิธี)","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e25__x0e31__x0e01__x0e","title":"สลักนิรภัย (Safety Latch) ที่ตัวตะขอต้องมีและใช้งานได้ปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องต้องมีการต่อสายดินตามมาตรฐานความปลอดภัยทางไฟฟ้า","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e0","title":"เครื่องกว้านต้องยึดติดกับโครงสร้างที่แข็งแรงอย่างแน่นหนาและเหมาะสม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟต้องไม่ชำรุดเสียหาย และต้องเชื่อมต่อผ่านปลั๊กอุตสาหกรรม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องมีการระบุพิกัดน้ำหนักยกปลอดภัย (Safe Working Load: SWL) ไว้ที่ตัวเครื่องชัดเจน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_1_x002e__x0e23__x0e39__x0","photoLabel":"11. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":true},{"internalName":"_x0031_1_x002e__x0e23__x0e39__x0","title":"11.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":13,"ComplianceAssetId":null,"ContentTypeId":"0x0100B02AF9669A466646B806218F88C49AD6","Created":"2026-07-15T08:23:33Z","Department":"Crystallization-Centrifugal 2","EditorId":13,"FileSystemObjectType":0,"GUID":"300fb2a7-2145-4446-8faa-68ca1f4dfa47","ID":4,"InspectionDate":"2026-07-14T17:00:00Z","InspectorName":"นาย อภิสิทธิ์ เลิศศิริ","Modified":"2026-07-15T08:24:21Z","OData__ColorTag":null,"OData__UIVersionString":"26.0","OData__x0031_0_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_0_x002e__x0e23__x0e39__x0][32]_[fc727771ff7f491eb3ccb511b9ecb091][2]_[19].jpeg\",\"originalImageName\":\"1d0d36a1-aed4-46a6-a32c-b543bdd940f4\"}","OData__x0031_1_x002e__x0e23__x0e39__x0":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031_1_x002e__x0e23__x0e39__x0][32]_[34c50a5c8aa140359a9a9b711eaa8ad6][2]_[21].jpeg\",\"originalImageName\":\"248f346f-3e4f-4041-8ee1-32949b5a759f\"}","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[eab9f337a7554f5b846bdaf91a1d5d85][1]_[1].jpeg\",\"originalImageName\":\"3cf8ac84-7334-4950-b730-29b4ae1717e1\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[6444ad5e7a664a0092301f325d62b7a8][1]_[3].jpeg\",\"originalImageName\":\"eb9b198c-a6e7-4d02-90b0-40ec25b11c9c\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[cd4d706911674aed91e6954f57229c18][1]_[5].jpeg\",\"originalImageName\":\"41bf0c76-7b99-4de2-917b-5f9289c18440\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[1d9eaa200a8840cc9aaf1e1123e51fe8][1]_[7].jpeg\",\"originalImageName\":\"8b4dcb2a-9d31-4075-b476-828b7ed953fc\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[1696cc0a460647dea6b61d4f30fb0ec1][1]_[9].jpeg\",\"originalImageName\":\"b66f44a8-21de-46c6-aff7-358f8207cf3c\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[fa3d3ae679b6463eb10e17894a97e42e][2]_[11].jpeg\",\"originalImageName\":\"788a10ec-7967-4c07-b756-02be95438217\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[40b3ccd4e8aa4d668dd2546134bb68e3][2]_[13].jpeg\",\"originalImageName\":\"4eec5d7f-a0b5-4ce3-9668-bd9f84e6337f\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[b7f7fa2acac541f9ab9b959d29ef7b40][2]_[15].jpeg\",\"originalImageName\":\"1fbc61c0-7ee7-40ee-939f-e74bc6bf6caa\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[01bfb55c79d14c268e8022a097f9b47b][2]_[17].jpeg\",\"originalImageName\":\"72952999-5473-4b68-a143-e0ba73852293\"}","OData__x0e01__x0e32__x0e23__x0e22__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e31__x0e19__x0e1a__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e14__x0e23__x0e31__x0e21__x0e":"N/A","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e15__x0e49__x0e2d__x0e07__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":"2026-07-30T17:00:00Z","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e25__x0e31__x0e01__x0e":"Safe","OData__x0e2a__x0e25__x0e34__x0e07__x0e":"N/A","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e2a__x0e48__x0e27__x0e19__x0e":"N/A","OData__x0e40__x0e04__x0e23__x0e37__x0e":"Safe","OData__x0e40__x0e04__x0e23__x0e37__x0e0":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CEN-01"}},{"listName":"รายการตรวจเลื่อยไฟฟ้า","listId":"420de0bf-4841-4ecc-8b34-5269bb3d3fb4","defaultViewUrl":"/sites/SafetySection/Lists/List13/AllItems.aspx","itemCount":6,"btnLabel":"ตรวจเลื่อยไฟฟ้า","browseTitle":"รายการตรวจเลื่อยไฟฟ้า","shortName":"เลื่อยไฟฟ้า","enName":"Electric Saw","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-scissors","order":16,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊ก ไม่แตก ไม่หัก ฉนวนสมบูรณ์","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องภายนอก ไม่มีรอยแตกหัก น็อตครบทุกตัว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์ควบคุม กดง่าย คืนตัวทันที ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e43__x0e1a__x0e40__x0e25__x0e","title":"ใบเลื่อย คม ตรง ยึดแน่นกับตัวเครื่อง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e48__x0e2d__x0e07__x0e","title":"ช่องระบายอากาศไม่มีฝุ่นอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100486AAA43F7495D40A2BD108F19C64A4B","Created":"2026-05-01T09:07:40Z","Department":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"abfc8db5-c776-4f9a-8267-924486e0bf92","ID":2,"InspectionDate":"2026-04-30T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-01T09:07:49Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[ac03d926822b4602a22a0b3a4e423cf6][1]_[3].jpeg\",\"originalImageName\":\"7ec2ce0b-9555-47e4-8324-bf5c82acdab6\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[40f7dcccc0864e4a851b7b653d13fec6][1]_[5].jpeg\",\"originalImageName\":\"ae89cb14-c849-46af-bf97-b797851bf147\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[49087c3f64ac43989d6dbfac4204de0d][1]_[7].jpeg\",\"originalImageName\":\"4ff78af7-f966-4896-9953-4545f7dcd501\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[e1efe7c9b5f8480f805b1a6af9e1c1fa][1]_[9].jpeg\",\"originalImageName\":\"fd3c4cfd-bcaa-475f-93d9-2d5e1aa965bb\"}","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e48__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","OData__x0e43__x0e1a__x0e40__x0e25__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[5568fb3acf9749f0a5ee58a40492aa52][1]_[1].jpeg\",\"originalImageName\":\"d6edcb16-74bc-460b-9d2f-1c109fa131bb\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY-001"}},{"listName":"รายการตรวจเครื่องเป่าลม","listId":"e74b515f-6933-4da5-ba83-e9a526a713a3","defaultViewUrl":"/sites/SafetySection/Lists/List14/AllItems.aspx","itemCount":2,"btnLabel":"ตรวจเครื่องเป่าลม","browseTitle":"รายการตรวจเครื่องเป่าลม","shortName":"เครื่องเป่าลม","enName":"Air Blower","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-wind","order":17,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","mainPhoto":"PhotoInspection","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e15__x0e31__x0e27__x0e40__x0e","title":"ตัวเครื่องและโครงสร้าง ไม่มีรอยแตกร้าว สกรูยึดแน่น","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e48__x0e2d__x0e40__x0e","title":"ท่อเป่าลม สวมล็อกกับตัวเครื่องแน่นหนา ไม่หลวมหลุดง่าย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์และปุ่มควบคุม กดเปิด-ปิดได้ลื่นไหล ไม่ค้าง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e0a__x0e48__x0e2d__x0e07__x0e","title":"ช่องระบายความร้อนไม่มีฝุ่นหรือเศษวัสดุอุดตัน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟ ต้องไม่ฉักขาด ปลั๊กไฟ ขาปลั๊กไม่บิดงอหรือไหม้","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e49__x0e2d__x0e19__x0e","title":"ก้อนแบตเตอรี่ ไม่มีรอยบวม แตก หน้าสัมผัส จุดเชื่อมต่อระหว่างแบตเตอรี่กับเครื่องต้องสะอาด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"PhotoInspection","photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010085AAF1BEE01AA04A94E0E5E2F37D3EAE","Created":"2026-05-01T09:10:51Z","Department":"Crystallization-Centrifugal 2","EditorId":12,"FileSystemObjectType":0,"GUID":"90cd67e9-ae6d-4844-be55-9a79474fc3a9","ID":2,"InspectionDate":"2026-04-30T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-01T09:11:02Z","OData__ColorTag":null,"OData__UIVersionString":"13.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[48fe24a9328747f4a0148cd9640a9322][1]_[3].jpeg\",\"originalImageName\":\"10b5f9ff-a415-4d1f-b78e-74d5eedc5958\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[43656ec75a2048e2bc5d0648ab3eeeb9][1]_[5].jpeg\",\"originalImageName\":\"ba3649e3-71f8-4a5d-be37-62a93faf33e3\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[dfd5ce63c9104cf080eed070eb5226d0][1]_[7].jpeg\",\"originalImageName\":\"07585aa8-d88b-4eac-be99-53c7de581aa1\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[47903180c7d14701b00cce2f18d4a3fa][1]_[9].jpeg\",\"originalImageName\":\"ff9c1f4b-46c8-4d2d-a49a-a1fce4960928\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[c35f064ddee14d03bed8b5f67ae77832][2]_[11].jpeg\",\"originalImageName\":\"359b39bb-9c4e-4889-8106-edfe2e5f08f4\"}","OData__x0e01__x0e49__x0e2d__x0e19__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e0a__x0e48__x0e2d__x0e07__x0e":"Safe","OData__x0e15__x0e31__x0e27__x0e40__x0e":"Safe","OData__x0e17__x0e48__x0e2d__x0e40__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"Safe","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","PhotoInspection":"{\"fileName\":\"Reserved_ImageAttachment_[15]_[PhotoInspection][32]_[fbc60d187f094ac89de8b36aa774fe77][1]_[1].jpeg\",\"originalImageName\":\"c93c2713-d24f-4bff-a790-48ed14f3ccbf\"}","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"CY-001"}},{"listName":"รายการตรวจปลั๊กไฟ สายไฟ","listId":"ee3c42ae-8396-47e1-8a19-653b4242d8c2","defaultViewUrl":"/sites/SafetySection/Lists/List17/AllItems.aspx","itemCount":160,"btnLabel":"ตรวจปลั๊กไฟ สายไฟ","browseTitle":"รายการตรวจปลั๊กไฟ สายไฟ","shortName":"ปลั๊กไฟ สายไฟ","enName":"Power Plugs \u0026 Cords","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-plug","order":18,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x010064D49169E9BDEA4C85F7BA73E2D0D794","Created":"2026-05-10T07:21:21Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"fb1a43e5-b151-446f-a3b9-264be3825fd2","ID":2,"InspectionDate":"2026-05-09T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-10T07:21:27Z","OData__ColorTag":null,"OData__UIVersionString":"9.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[f5b98cc80ca24cc7b28cb6c38a585a42][1]_[1].jpeg\",\"originalImageName\":\"0cee7fd9-db9c-48b4-b5e4-1f6d2703f93d\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[1f6bfb67f6b14a7cb458ec9c34628a42][1]_[3].jpeg\",\"originalImageName\":\"7ab58acf-5298-44ac-a854-52bb35f836fb\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[4c4ecfacc39248d4a2b56d64ec106ea9][1]_[5].jpeg\",\"originalImageName\":\"c145095d-9fea-4f88-a808-0ac738a218a5\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[aa56552eaba94a4e9ee40a57d5e894c2][1]_[7].jpeg\",\"originalImageName\":\"326956f4-af4d-4447-8351-552766484df3\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"TPS","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TPS-001"}},{"listName":"รายการตรวจพัดลม","listId":"f39cdafa-139f-4d17-af4b-77a9189421cb","defaultViewUrl":"/sites/SafetySection/Lists/List21/AllItems.aspx","itemCount":17,"btnLabel":"ตรวจพัดลม","browseTitle":"รายการตรวจพัดลม","shortName":"พัดลม","enName":"Ventilation Fan","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-arrows-spin","order":19,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพภายนอกและโครงสร้าง: ไม่มีรอยบุบหนัก ยึดแน่นกับขาตั้ง ลูกยางรองขาพัดลมอยู่ครบเพื่อลดการสั่นสะเทือน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e30__x0e41__x0e01__x0e","title":"ตะแกรงหน้า-หลัง: ตะแกรงเหล็กครอบใบพัดต้องอยู่ในสภาพสมบูรณ์ ไม่หัก ไม่บิดเบี้ยว เพื่อป้องกันมือหรือสิ่งแปลกปลอมหลุดเข้าไป","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e32__x0e22__x0e44__x0e","title":"สายไฟและปลั๊กไฟ: สายไฟต้องไม่มีรอยฉีกขาด ฉนวนไม่เปลือย ปลั๊กพ่วงต้องมีระบบสายดิน ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e27__x0e34__x0e15__x0e","title":"สวิตช์และระบบควบคุม: สวิตช์เปิด-ปิด (ตรงหูหิ้ว) ต้องมีฝาครอบกันน้ำ/ฝุ่น สภาพแน่นหนา ไม่หลุดหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e34__x0e28__x0e17__x0e","title":"ทิศทางการหมุนและการไหลของลม: ตรวจสอบลูกศรบอกทิศทางลมข้างตัวถัง ลมต้องเป่าออกไปในทิศทางที่ถูกต้อง ไม่ย้อนกลับ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e0","title":"สภาพใบพัดและการทำงาน: เมื่อเปิดสวิตช์ทดสอบ ใบพัดหมุนนิ่ง ไม่แกว่ง ไม่มีเสียงดังโครกครากผิดปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e1","title":"สภาพเนื้อผ้าใบและขดลวด: ท่อผ้าใบต้องไม่มีรอยฉีกขาด ตะเข็บไม่หลุด ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e01__x0e32__x0e23__x0e15__x0e","title":"การต่อเข้ากับตัวพัดลม: สายรัดหรือห่วงล็อกท่อต้องรัดเข้ากับขอบพัดลมได้แน่นหนา ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e2","title":"สภาพภายในท่อ: ไม่มีสิ่งอุดตัน หรือเศษขยะค้างอยู่ข้างในท่อ ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":124,"ComplianceAssetId":null,"ContentTypeId":"0x01000069BDC0855AE24984FB16851B62C83A","Created":"2026-05-25T09:47:38Z","Department":"ผู้รับเหมา","EditorId":124,"FileSystemObjectType":0,"GUID":"375a1204-abdc-4516-ae20-4efa40176ee9","ID":2,"InspectionDate":"2026-05-18T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-25T09:47:57Z","OData__ColorTag":null,"OData__UIVersionString":"19.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[50ea50e4319947c398be6e7038cd3c56][1]_[1].jpeg\",\"originalImageName\":\"1d4b3a99-43d6-4854-9e7b-4ac7bec689b4\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[f4a111f3a6e142dca960a427253c8404][1]_[3].jpeg\",\"originalImageName\":\"1820106f-3f3b-492e-88dc-83a83a7d4d8f\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a15705fded964dec864a3e334a0149bd][1]_[5].jpeg\",\"originalImageName\":\"bd6b1580-2b59-40c8-b6e9-345d2b1c8102\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[de443f8c286f4bf4993dffaf94b98668][1]_[7].jpeg\",\"originalImageName\":\"c7b9acc3-e99b-43bd-a831-77ca3559419e\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[02ff7b1b2c064970a6b5570f7d1dc7d2][1]_[9].jpeg\",\"originalImageName\":\"18c60428-175f-4c1a-9b34-c1cb4473bb4a\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[d81f2fa4baf34d90b5cdc830d5963a07][2]_[11].jpeg\",\"originalImageName\":\"c99e2029-88ed-4dc9-b9f3-073cc0254447\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[01496463f686478fa5a7bf7aa87a1528][2]_[13].jpeg\",\"originalImageName\":\"4a1ca634-3063-49fa-a2b8-57fb4afce911\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[ae75663752ba48c3a136d624faf4af4b][2]_[15].jpeg\",\"originalImageName\":\"edb23084-520c-4caf-a929-5d6dd8cf3784\"}","OData__x0039__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0039__x002e__x0e23__x0e39__x0e][32]_[ac90f7ed1a91440384c7a20a85b69410][2]_[17].jpeg\",\"originalImageName\":\"15355255-e4f1-4d16-939b-40091b7257b7\"}","OData__x0e01__x0e32__x0e23__x0e15__x0e":"N/A","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"Thai-A","OData__x0e15__x0e30__x0e41__x0e01__x0e":"Safe","OData__x0e17__x0e34__x0e28__x0e17__x0e":"N/A","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e20__x0e32__x0e1e__x0e":"Safe","OData__x0e2a__x0e20__x0e32__x0e1e__x0e0":"N/A","OData__x0e2a__x0e20__x0e32__x0e1e__x0e1":"N/A","OData__x0e2a__x0e20__x0e32__x0e1e__x0e2":"N/A","OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e2a__x0e27__x0e34__x0e15__x0e":"N/A","OData__x0e2a__x0e32__x0e22__x0e44__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"TA-001"}},{"listName":"รายการตรวจนั่งร้าน","listId":"289be5f1-4e41-4dd5-831b-99774c76ec9d","defaultViewUrl":"/sites/SafetySection/Lists/List16/AllItems.aspx","itemCount":14,"btnLabel":"ตรวจนั่งร้าน","browseTitle":"รายการตรวจนั่งร้าน","shortName":"นั่งร้าน","enName":"Scaffolding","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-table-cells","order":20,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department","departmentChoices":["Milling 2","Milling 3","Evaporator 2","Evaporator 3","Crystallization-Centrifugal 2","Crystallization-Centrifugal 3","Refinery_Liquor End","Refinery_Sugar End","Refinery_Packing","Turbine Generator 2","Turbine Generator 3","Maintenance KPPP","Elec.Maintenance","Vehicle-Civil","Instrument","Lathe","QC","Warehouse","Weighing","GS_รถตัด","GS_รถบรรทุก","GS_รถไถ","Environment","Safety","Boiler 2","Boiler 3","Water Treatment","ผู้รับเหมา","Maintenance","ท่าลี่","โคกสีแก้ว","ทุ่งฝน","กุดจับ","กู่แก้ว","ท่าคันโท","น้ำพอง","บ้านเหล่า (เพ็ญ)","หนองกรุงศรี","กุดหมากไฟ","ซิบาโต้","ประจักษ์","วังสามหมอ","เสอเพลอ","อูบมุง","ข้าวสาร","ดงเมืองแอม","บ้านดุง","พิบูลรักษ์","ศรีบุญเรือง","สุวรรณคูหา"]},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e31__x0e27__x0e25__x0e","title":"ตัวล็อก/ข้อต่อ: ต้องใช้ข้อต่อที่ถูกต้อง และล็อกแน่นทุกจุด ไม่มีการใช้ลวดมัดแทน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e41__x0e1c__x0e48__x0e19__x0e","title":"แผ่นทางเดิน : ต้องปูเต็มพื้นที่ ไม่ห่างกันเกินไป ไม่มีช่องว่างที่คนจะตกลงไปได้ และแผ่นไม้/เหล็กต้องไม่ชำรุด","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e0","title":"ค้ำยัน : ต้องมีค้ำยันแนวทแยง เพื่อป้องกันนั่งร้านโย้หรือล้มพับ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":true},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":true},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x0100B2F331B52E60254D90EFD1F7E7A09590","Created":"2026-05-13T08:13:54Z","Department":"ผู้รับเหมา","EditorId":12,"FileSystemObjectType":0,"GUID":"a8b14c78-baaf-43b1-ab63-f5637ef5ed5a","ID":2,"InspectionDate":"2026-05-12T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-05-13T08:14:06Z","OData__ColorTag":null,"OData__UIVersionString":"17.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[76fbf4739ac54b798a430bc234ffbc7d][1]_[1].jpeg\",\"originalImageName\":\"91622c2a-3d70-49ba-bd74-d2644d01a674\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[cae468e25c274b8fb7ac237df11a75a0][1]_[3].jpeg\",\"originalImageName\":\"b9e35641-ba05-4feb-83b5-f177894e6051\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[a5d1f4974a05431497f762269eed0438][1]_[5].jpeg\",\"originalImageName\":\"68817db4-3417-48de-ba8b-3606c2d3a26e\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[f09cbae8554c4cf1b60000e6710d208b][1]_[7].jpeg\",\"originalImageName\":\"b93ee4a4-8fbf-47b3-bf78-b8cf2a790cb0\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[3658362898fa48599afef18f5bd1ebe9][1]_[9].jpeg\",\"originalImageName\":\"508ce5d7-2407-4efc-a27c-25f0ed6efb75\"}","OData__x0036__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0036__x002e__x0e23__x0e39__x0e][32]_[52769f3a8b3b4932b8625e6a2a51344b][2]_[11].jpeg\",\"originalImageName\":\"65e6d4db-bb7c-44a5-9f73-4d206058c1f1\"}","OData__x0037__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0037__x002e__x0e23__x0e39__x0e][32]_[52e051fcdf204f32a50ab3c65732f016][2]_[13].jpeg\",\"originalImageName\":\"edfec942-a7a2-4188-9560-931926da2526\"}","OData__x0038__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0038__x002e__x0e23__x0e39__x0e][32]_[574ff5b422f84ad1ad59168f3ef16765][2]_[15].jpeg\",\"originalImageName\":\"ef144c73-baf5-48ba-9aea-05a69e11d239\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"N/A","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"N/A","OData__x0e04__x0e49__x0e33__x0e22__x0e0":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"สแตนดาสคลูลิ่ง","OData__x0e15__x0e31__x0e27__x0e25__x0e":"Safe","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e41__x0e1c__x0e48__x0e19__x0e":"Safe","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"SCS-001"}},{"listName":"รายการตรวจบันได","listId":"b6918bdc-312b-473e-be3f-7bcf90a22699","defaultViewUrl":"/sites/SafetySection/Lists/List11/AllItems.aspx","itemCount":1,"btnLabel":"ตรวจบันได","browseTitle":"รายการตรวจบันได","shortName":"บันได","enName":"Portable Ladder","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-stairs","order":21,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":217,"ComplianceAssetId":null,"ContentTypeId":"0x010086B99F1646459141A2DD3E81048E71D5","Created":"2026-06-08T07:35:14Z","Department":"GS_รถบรรทุก","EditorId":217,"FileSystemObjectType":0,"GUID":"cf1a1019-7971-4cf4-9805-3a58063090b0","ID":2,"InspectionDate":"2026-06-07T17:00:00Z","InspectorName":"นาย สุขสมมาตร พุกวัฒนะ","Modified":"2026-06-08T07:35:20Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[980008b3a0bc4dac82e1cd031544c0f0][1]_[1].jpeg\",\"originalImageName\":\"d01ffd36-8426-47fc-a0a0-4eccdf546056\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[eac6fc9a49cf4751aba58ec75ce9716f][1]_[3].jpeg\",\"originalImageName\":\"199df19a-4876-4658-a059-f53892d8a234\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[069aa15fa69b40d08a6f6be06aa14038][1]_[5].jpeg\",\"originalImageName\":\"49fd1dfd-e841-493e-9cc6-8b02568e4900\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[d4dd2a1bd8cd4b6ebaa785b0079e93ed][1]_[7].jpeg\",\"originalImageName\":\"cd7a604b-d4be-45cc-8a63-047e62dd6e73\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[904513300b7642229e1a5ca40fb3c72f][1]_[9].jpeg\",\"originalImageName\":\"424ae68f-f9da-4815-ac97-e632e76ad827\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"Safe","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":"Gs Transport ","OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"04"}},{"listName":"รายการตรวจรถลากพาเลท","listId":"17347ba5-b957-49c0-8b90-476fd9490463","defaultViewUrl":"/sites/SafetySection/Lists/List15/AllItems.aspx","itemCount":3,"btnLabel":"ตรวจรถลากพาเลท","browseTitle":"รายการตรวจรถลากพาเลท","shortName":"รถลากพาเลท","enName":"Hand Pallet Truck","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-dolly","order":22,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","contractor":"_x0e0a__x0e37__x0e48__x0e2d__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e42__x0e04__x0e23__x0e07__x0e","title":"โครงสร้างหลัก บันไดต้องไม่เบี้ยวหรือคดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e31__x0e49__x0e19__x0e","title":"ขั้นบันได ต้องยึดแน่น ไม่โยกคลอน ไม่มีรอยแตกร้าว","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e19__x0e47__x0e2d__x0e15__x0e","title":"น็อตและรีเวท ต้องครบถ้วน ไม่หลุดหรือหลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e04__x0e49__x0e33__x0e22__x0e","title":"ค้ำยันกลาง ตัวล็อกเหล็กพับระหว่างขาหน้าและขาหลังต้องล็อกได้สนิทและตรง ไม่คดงอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e02__x0e32__x0e1a__x0e31__x0e","title":"ขาบันได ลูกยางกันลื่น ต้องมีครบทั้ง 4 ขา ไม่ฉีกขาด หรือสึกหรอ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":true},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":true},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":true},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":true},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":true}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":{"Attachments":true,"AuthorId":12,"ComplianceAssetId":null,"ContentTypeId":"0x01006DA22DB90A61D841B3E94BE21147950E","Created":"2026-11-07T10:45:51Z","Department":"Refinery_Packing","EditorId":12,"FileSystemObjectType":0,"GUID":"0c89f9d9-1b29-4f9c-95c1-daa86b99b710","ID":2,"InspectionDate":"2026-11-04T17:00:00Z","InspectorName":"นาย อิทธิวัฒน์ สามแท่น","Modified":"2026-11-07T10:46:01Z","OData__ColorTag":null,"OData__UIVersionString":"11.0","OData__x0031__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0031__x002e__x0e23__x0e39__x0e][32]_[0b89bf27915040809df81591ac92f422][1]_[1].jpeg\",\"originalImageName\":\"ab4e08cd-73a6-46ca-9a93-ba97eba2c145\"}","OData__x0032__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0032__x002e__x0e23__x0e39__x0e][32]_[c3041d4a19704bc4a1f11e9f4998bb95][1]_[3].jpeg\",\"originalImageName\":\"43d072ba-aa7f-4a21-95d9-ca7625effe0a\"}","OData__x0033__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0033__x002e__x0e23__x0e39__x0e][32]_[965b28fa2d8f48cfb93e791393e7698a][1]_[5].jpeg\",\"originalImageName\":\"35b4f9d1-0c67-4464-861e-d926dbe09782\"}","OData__x0034__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0034__x002e__x0e23__x0e39__x0e][32]_[03cb41b9cd0e47d0b03c6c66f60726c2][1]_[7].jpeg\",\"originalImageName\":\"124df8f2-6b0f-4135-b0e0-700f05c97f89\"}","OData__x0035__x002e__x0e23__x0e39__x0e":"{\"fileName\":\"Reserved_ImageAttachment_[32]_[_x0035__x002e__x0e23__x0e39__x0e][32]_[b11517746a1b456d805141e903cbb4dc][1]_[9].jpeg\",\"originalImageName\":\"5c6f6782-ca1c-4a25-a25c-a0534221713b\"}","OData__x0e02__x0e31__x0e49__x0e19__x0e":"Safe","OData__x0e02__x0e32__x0e1a__x0e31__x0e":"Safe","OData__x0e02__x0e49__x0e2d__x0e40__x0e":null,"OData__x0e04__x0e49__x0e33__x0e22__x0e":"Safe","OData__x0e0a__x0e37__x0e48__x0e2d__x0e":null,"OData__x0e19__x0e47__x0e2d__x0e15__x0e":"Safe","OData__x0e27__x0e31__x0e19__x0e17__x0e":null,"OData__x0e2a__x0e23__x0e38__x0e1b__x0e":"ผ่าน","OData__x0e42__x0e04__x0e23__x0e07__x0e":"Safe","Photo_After1":null,"Photo_After2":null,"ServerRedirectedEmbedUri":null,"ServerRedirectedEmbedUrl":"","Title":"RF-001"}},{"listName":"รายการตรวจรถโฟล์คลิฟท์","listId":"af1a9d95-4918-4eb1-a1e5-c56dbf163044","defaultViewUrl":"/sites/SafetySection/Lists/List24/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจรถโฟล์คลิฟท์","browseTitle":"รายการตรวจรถโฟล์คลิฟท์","shortName":"รถโฟล์คลิฟท์","enName":"Forklift","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-truck-ramp-box","order":23,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","departmentChoices":["Warehouse","Vehicle"],"inspector":"InspectorName","inspectorChoices":["นาย อิทธิวัฒน์ สามแท่น","นาย อภิสิทธิ์ เลิศศิริ"],"date":"InspectionDate","title":"Title","department":"Department"},"questions":[{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e","title":"สภาพทั่วไป การรั่วซึม ความเสียหายและความสะอาด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e22__x0e32__x0e07__x0e41__x0e","title":"ยางและล้อ สภาพยาง แรงดัน น็อตล้อ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e07__x0e32__x0e23__x0e2d__x0e","title":"งา รอยร้าว บิดเบี้ยว สึกหรอ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e","title":"ระบบไฮดรอลิก","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e04__x0e23__x0e37__x0e","title":"เครื่องยนต์และแบตเตอรี่ การสตาร์ท ชาร์จ ขั้วแบต","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0035__x002e__x0e23__x0e39__x0e","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e0","title":"ระบบเชื้อเพลิง ดีเซล LPG การรั่วไหล สภาพสายส่ง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0036__x002e__x0e23__x0e39__x0e","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e30__x0e1a__x0e1a__x0e1","title":"ระบบบังคับเลี้ยวราบรื้น ระยะฟรีพวงมาลัย 20-60 มม.","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0037__x002e__x0e23__x0e39__x0e","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e1a__x0e23__x0e01__x0e","title":"เบรก ใช้งานได้ เหยียบแล้วหยุด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0038__x002e__x0e23__x0e39__x0e","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"_x0e40__x0e1a__x0e32__x0e30__x0e","title":"เบาะนั่งและเข็มขัดนิรภัย มีการยึดแน่น","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0039__x002e__x0e23__x0e39__x0e","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"_x0e44__x0e1f__x0e41__x0e15__x0e","title":"ไฟ แตร และสัญญาณเตือน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_0_x002e__x0e23__x0e39__x0","photoLabel":"10. รูปภาพประกอบ"},{"internalName":"_x0e2b__x0e25__x0e31__x0e07__x0e","title":"หลังคา รอยร้าว การยึดติดที่มั่นคง","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_1_x002e__x0e23__x0e39__x0","photoLabel":"11. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายเตือนและป้ายบอกพิกัด","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_2_x002e__x0e23__x0e39__x0","photoLabel":"12. รูปภาพประกอบ"},{"internalName":"_x0e17__x0e14__x0e2a__x0e2d__x0e","title":"ทดสอบการยก การยกขึ้นลง ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_3_x002e__x0e23__x0e39__x0","photoLabel":"13. รูปภาพประกอบ"},{"internalName":"_x0e16__x0e31__x0e07__x0e14__x0e","title":"ถังดับเพลิง พร้อมใช้งาน แรงดัน และวันหมดอายุ","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_4_x002e__x0e23__x0e39__x0","photoLabel":"14. รูปภาพประกอบ"},{"internalName":"_x0e2a__x0e20__x0e32__x0e1e__x0e0","title":"สภาพโดยรวม ทดสอบฟังก์ชันการทำงาน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031_5_x002e__x0e23__x0e39__x0","photoLabel":"15. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false},{"internalName":"_x0035__x002e__x0e23__x0e39__x0e","title":"5.รูปภาพประกอบ","required":false},{"internalName":"_x0036__x002e__x0e23__x0e39__x0e","title":"6.รูปภาพประกอบ","required":false},{"internalName":"_x0037__x002e__x0e23__x0e39__x0e","title":"7.รูปภาพประกอบ","required":false},{"internalName":"_x0038__x002e__x0e23__x0e39__x0e","title":"8.รูปภาพประกอบ","required":false},{"internalName":"_x0039__x002e__x0e23__x0e39__x0e","title":"9.รูปภาพประกอบ","required":false},{"internalName":"_x0031_0_x002e__x0e23__x0e39__x0","title":"10.รูปภาพประกอบ","required":false},{"internalName":"_x0031_1_x002e__x0e23__x0e39__x0","title":"11.รูปภาพประกอบ","required":false},{"internalName":"_x0031_2_x002e__x0e23__x0e39__x0","title":"12.รูปภาพประกอบ","required":false},{"internalName":"_x0031_3_x002e__x0e23__x0e39__x0","title":"13.รูปภาพประกอบ","required":false},{"internalName":"_x0031_4_x002e__x0e23__x0e39__x0","title":"14.รูปภาพประกอบ","required":false},{"internalName":"_x0031_5_x002e__x0e23__x0e39__x0","title":"15.รูปภาพประกอบ","required":false}],"afterPhotoFields":[],"sampleItem":null},{"listName":"รายการตรวจจุดหมุน ป้ายเตือน","listId":"ec42d4d8-2ab2-4828-96ba-7fd48f440365","defaultViewUrl":"/sites/SafetySection/Lists/List23/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจจุดหมุน ป้ายเตือน","browseTitle":"รายการตรวจจุดหมุน ป้ายเตือน","shortName":"จุดหมุน ป้ายเตือน","enName":"Machine Guard \u0026 Signs","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-triangle-exclamation","order":24,"metaFields":{"remark":"_x0e02__x0e49__x0e2d__x0e40__x0e","completedDate":"_x0e27__x0e31__x0e19__x0e17__x0e","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"_x0e2a__x0e23__x0e38__x0e1b__x0e","department":"Department"},"questions":[{"internalName":"_x0e23__x0e32__x0e27__x0e01__x0e","title":"ราวกันตกรอบเครื่องจักร_ทางเดิน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0031__x002e__x0e23__x0e39__x0e","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e31__x0e49__x0e27__x0e","title":"รั้วกันเขตห้ามใกล้จุดหมุน","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0032__x002e__x0e23__x0e39__x0e","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e04__x0e","title":"จุดครอบเฟืองโซ่","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0033__x002e__x0e23__x0e39__x0e","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"_x0e08__x0e38__x0e14__x0e04__x0e0","title":"จุดครอบเพลา","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":"_x0034__x002e__x0e23__x0e39__x0e","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e1b__x0e49__x0e32__x0e22__x0e","title":"ป้ายเตือนอันตราย","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"5. รูปภาพประกอบ"},{"internalName":"_x0e15__x0e49__x0e2d__x0e07__x0e","title":"ต้องติดเทปกันลื่นที่บันได","type":"Choice","required":false,"choices":["Safe","Unsafe","N/A"],"photoField":null,"photoLabel":"6. รูปภาพประกอบ"}],"photoFields":[{"internalName":"_x0031__x002e__x0e23__x0e39__x0e","title":"1.รูปภาพประกอบ","required":false},{"internalName":"_x0032__x002e__x0e23__x0e39__x0e","title":"2.รูปภาพประกอบ","required":false},{"internalName":"_x0033__x002e__x0e23__x0e39__x0e","title":"3.รูปภาพประกอบ","required":false},{"internalName":"_x0034__x002e__x0e23__x0e39__x0e","title":"4.รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจชุดดับเพลิง","listId":"645eab8e-d090-41e1-9013-6bdeee646d0b","defaultViewUrl":"/sites/SafetySection/Lists/List18/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจชุดดับเพลิง","browseTitle":"รายการตรวจชุดดับเพลิง","shortName":"ชุดดับเพลิง","enName":"Fire Fighting Suit","category":"อุปกรณ์เสริมในไซต์ (13 รายการ)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-fire-extinguisher","order":25,"metaFields":{"remark":"Remark","mainPhoto":"PhotoEqiupment","inspector":"InspectorName","inspectorChoices":["กานต์เทพ","อิทธิวัฒน์","อภิสิทธิ์"],"date":"InspectDate","gps":"GPS_location","location":"Location","resultChoices":["ปกติ","ผิดปกติ"],"title":"Title","result":"StatusStatus"},"questions":[{"internalName":"Box","title":"ชุดดับเพลิง","type":"Number","required":false,"choices":null,"photoField":"PhotoEqiupment","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"Light","title":"หมวกดับเพลิง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"2. รูปภาพประกอบ"},{"internalName":"Battery","title":"หมวกผ้าคลุม","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"3. รูปภาพประกอบ"},{"internalName":"Cleaning","title":"ถุงมือหนัง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"4. รูปภาพประกอบ"},{"internalName":"_x0e23__x0e2d__x0e07__x0e40__x0e","title":"รองเท้าบูทดับเพลิง","type":"Number","required":false,"choices":null,"photoField":null,"photoLabel":"5. รูปภาพประกอบ"}],"photoFields":[],"afterPhotoFields":[],"sampleItem":null},{"listName":"รายการตรวจรถไถลาก","listId":"gs-tractor-pulling-026","defaultViewUrl":"/sites/SafetySection/Lists/TractorPulling/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจรถไถลาก","browseTitle":"รายการตรวจรถไถลาก","shortName":"รถไถลาก","enName":"Pulling Tractor","category":"อุปกรณ์อื่นๆ (SafetySection)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-tractor","order":26,"metaFields":{"remark":"Remark","completedDate":"CompletedDate","mainPhoto":"PhotoInspection","contractor":"Contractor","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"OverallResult","department":"Department"},"questions":[{"internalName":"q1_brake_pedal_lock","title":"แป้นเบรกและสลักล็อก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q1","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"q2_tire_condition_pressure","title":"สภาพยางและแรงดันลมยาง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q2","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"q3_lighting_signals","title":"ระบบไฟส่องสว่างและสัญญาณ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q3","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"q4_rops_seatbelt","title":"โครงนิรภัย (ROPS) และเข็มขัดนิรภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q4","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"q5_pto_belt_guard","title":"ฝาครอบป้องกันชิ้นส่วนหมุน ฝาครอบเพลา PTO สายพาน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q5","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"q6_noise_vibration","title":"เสียงและการสั่นสะเทือน","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q6","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"q7_hydraulic_steering","title":"การควบคุมระบบไฮดรอลิกและพวงมาลัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q7","photoLabel":"7. รูปภาพประกอบ"}],"photoFields":[{"internalName":"Photo_Q1","title":"1. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q2","title":"2. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q3","title":"3. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q4","title":"4. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q5","title":"5. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q6","title":"6. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q7","title":"7. รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจรถตัก","listId":"gs-loader-027","defaultViewUrl":"/sites/SafetySection/Lists/Loader/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจรถตัก","browseTitle":"รายการตรวจรถตัก","shortName":"รถตัก","enName":"Loader","category":"อุปกรณ์อื่นๆ (SafetySection)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-truck-monster","order":27,"metaFields":{"remark":"Remark","completedDate":"CompletedDate","mainPhoto":"PhotoInspection","contractor":"Contractor","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"OverallResult","department":"Department"},"questions":[{"internalName":"q1_bucket","title":"บุ้งกี๋ (Bucket): ต้องใช้บุ้งกี๋มาตรฐาน และส่วนเชื่อมต่อรวมถึงตัวบุ้งกี๋ต้องไม่มีรอยร้าว การผิดรูป และความเสียหาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q1","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"q2_track_wheel_tire","title":"สายพาน / ล้อ (ยาง) (Track, Wheel/Tire): ล้อ (ยาง) ต้องไม่มีรอยร้าวหรือการผิดรูป และต้องมีการเชื่อมต่อที่อยู่ในสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q2","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"q3_rear_camera","title":"กล้องวงจรปิดมองหลัง (Rear view surveillance camera): กล้องมองหลังต้องเปิดใช้งานตลอดเวลา และหน้าจอแสดงผลต้องไม่มีปัญหาใดๆ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q3","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"q4_controller_brake","title":"ตัวควบคุมและเบรก (Controller \u0026 Brake): ตัวควบคุม คลัตช์ และเบรก ต้องทำงานได้ดี และต้องคาดเข็มขัดนิรภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q4","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"q5_mirror_alarm","title":"กระจกมองหลังและสัญญาณเตือน (Rear view mirror \u0026 alarm): กระจกมองหลังต้องติดไว้ถูกต้อง และอุปกรณ์สัญญาณเตือน (alarm device) ต้องทำงานได้ตามปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q5","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"q6_hydraulic_cylinder","title":"ระบบไฮดรอลิกและกระบอกสูบ (Hydraulic device \u0026 cylinder): ต้องไม่มีปัญหา เช่น การรั่วไหล ความเสียหาย หรือการสึกหรอ ที่มอเตอร์ไฮดรอลิก กระบอกสูบ และท่อ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q6","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"q7_lamp","title":"โคมไฟ/ไฟส่องสว่าง (Lamp): การทำงานของ ไฟหน้า ไฟท้าย ไฟตัดหมอก และไฟฉุกเฉิน (mars light) ต้องทำงานได้ดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q7","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"q8_counter_weight","title":"น้ำหนักถ่วง (Counter weight): ห้ามเพิ่มน้ำหนักพิเศษเข้าไป และสถานะการเชื่อมต่อของน็อตและสลักเกลียวที่ยึดต้องอยู่ในสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q8","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"q9_other_safety","title":"อุปกรณ์ความปลอดภัยอื่นๆ (Other safety device): ที่เหยียบด้านข้าง (side footboard) อุปกรณ์ป้องกันสำหรับที่นั่งคนขับ และลิมิตสวิตช์สำหรับป้องกันการชน ต้องอยู่ในสภาพที่ปลอดภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q9","photoLabel":"9. รูปภาพประกอบ"}],"photoFields":[{"internalName":"Photo_Q1","title":"1. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q2","title":"2. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q3","title":"3. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q4","title":"4. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q5","title":"5. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q6","title":"6. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q7","title":"7. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q8","title":"8. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q9","title":"9. รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null},{"listName":"รายการตรวจรถแม็คโคร","listId":"gs-excavator-028","defaultViewUrl":"/sites/SafetySection/Lists/Excavator/AllItems.aspx","itemCount":0,"btnLabel":"ตรวจรถแม็คโคร","browseTitle":"รายการตรวจรถแม็คโคร","shortName":"รถแม็คโคร","enName":"Excavator","category":"อุปกรณ์อื่นๆ (SafetySection)","isPrimary12":false,"headerColor":"#36B04B","icon":"fa-snowplow","order":28,"metaFields":{"remark":"Remark","completedDate":"CompletedDate","mainPhoto":"PhotoInspection","contractor":"Contractor","inspector":"InspectorName","date":"InspectionDate","resultChoices":["ผ่าน","ไม่ผ่าน"],"title":"Title","result":"OverallResult","department":"Department"},"questions":[{"internalName":"q1_safety_lever","title":"คันโยกนิรภัย (Safety lever): คันโยกต้องไม่มีการบิดเบี้ยวเสียหาย และเมื่อดึงคันโยกแล้ว การทำงานทั้งหมดของเครื่องจักรต้องหยุดลง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q1","photoLabel":"1. รูปภาพประกอบ"},{"internalName":"q2_rear_camera","title":"กล้องวงจรปิดมองหลัง (Rear view surveillance camera): กล้องมองหลังควรเปิดใช้งานตลอดเวลา และหน้าจอต้องแสดงผลโดยไม่มีปัญหา","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q2","photoLabel":"2. รูปภาพประกอบ"},{"internalName":"q3_controller_brake","title":"ตัวควบคุม / เบรก (Controller / Brake): ตัวควบคุม (เช่น คันบังคับหรือคันเร่ง) คลัตช์ และเบรก ต้องทำงานได้ดี และต้องคาดเข็มขัดนิรภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q3","photoLabel":"3. รูปภาพประกอบ"},{"internalName":"q4_hydraulic_cylinder","title":"ระบบไฮดรอลิกและกระบอกสูบ (Hydraulic device and cylinder): มอเตอร์ไฮดรอลิก กระบอกสูบ และท่อ ต้องไม่มีการรั่วไหล ความเสียหาย หรือรอยถลอก","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q4","photoLabel":"4. รูปภาพประกอบ"},{"internalName":"q5_traveling_turntable","title":"อุปกรณ์ขับเคลื่อน / จานหมุน (Traveling device / Turn table): สลักเกลียว (น็อต) ที่ยึดอุปกรณ์ขับเคลื่อนและจานหมุน ต้องไม่มีความผิดปกติ เช่น ส่วนที่หลวม","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q5","photoLabel":"5. รูปภาพประกอบ"},{"internalName":"q6_track_wheel_tire","title":"สายพานและล้อ (ยาง) (Track \u0026 Wheel/Tire): สายพาน หรือ ล้อ (ยาง) ต้องไม่มีปัญหาใดๆ เช่น รอยร้าว การผิดรูป หรือความเสียหาย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q6","photoLabel":"6. รูปภาพประกอบ"},{"internalName":"q7_counter_weight","title":"น้ำหนักถ่วง (Counter weight): ห้ามเพิ่มน้ำหนักพิเศษเข้าไป และสลักเกลียวและน็อตที่ใช้ยึดต้องอยู่ในสภาพดี","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q7","photoLabel":"7. รูปภาพประกอบ"},{"internalName":"q8_bucket","title":"บุ้งกี๋ (Bucket): ต้องใช้บุ้งกี๋มาตรฐาน และสลักนิรภัยต้องติดตั้งอย่างถูกต้อง","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q8","photoLabel":"8. รูปภาพประกอบ"},{"internalName":"q9_lamps","title":"โคมไฟ/ไฟส่องสว่าง (Lamps): ไฟหน้า ไฟราว ไฟตัดหมอก และไฟส่องสว่างอื่นๆ (mars light) ต้องทำงานได้ตามปกติ","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q9","photoLabel":"9. รูปภาพประกอบ"},{"internalName":"q10_other_safety","title":"อุปกรณ์ความปลอดภัยอื่นๆ (Other safety device): ที่เหยียบด้านข้าง อุปกรณ์ป้องกันสำหรับที่นั่งคนขับ และลิมิตสวิตช์สำหรับป้องกันการชน ต้องอยู่ในสภาพที่ปลอดภัย","type":"Choice","required":true,"choices":["Safe","Unsafe","N/A"],"photoField":"Photo_Q10","photoLabel":"10. รูปภาพประกอบ"}],"photoFields":[{"internalName":"Photo_Q1","title":"1. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q2","title":"2. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q3","title":"3. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q4","title":"4. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q5","title":"5. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q6","title":"6. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q7","title":"7. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q8","title":"8. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q9","title":"9. รูปภาพประกอบ","required":false},{"internalName":"Photo_Q10","title":"10. รูปภาพประกอบ","required":false}],"afterPhotoFields":[{"internalName":"Photo_After1","title":"Photo_After1","required":false},{"internalName":"Photo_After2","title":"Photo_After2","required":false}],"sampleItem":null}]};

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
            "รายการตรวจรถตัก": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="24" y="38" width="44" height="22" rx="4" fill="#eab308"/><path d="M32 38 V22 H56 V38" fill="#fef08a" stroke="#334155" stroke-width="3"/><path d="M68 46 L90 36 L98 58 L84 62 L76 48" fill="none" stroke="#475569" stroke-width="4" stroke-linejoin="round"/><path d="M90 34 L106 54 L92 64 Z" fill="#64748b"/><circle cx="36" cy="64" r="11" fill="#1e293b"/><circle cx="36" cy="64" r="4.5" fill="#fbbf24"/><circle cx="62" cy="64" r="11" fill="#1e293b"/><circle cx="62" cy="64" r="4.5" fill="#fbbf24"/></svg>`,
            "รายการตรวจรถแม็คโคร": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="24" y="60" width="46" height="12" rx="6" fill="#334155"/><circle cx="32" cy="66" r="3" fill="#94a3b8"/><circle cx="47" cy="66" r="3" fill="#94a3b8"/><circle cx="62" cy="66" r="3" fill="#94a3b8"/><rect x="28" y="38" width="38" height="20" rx="4" fill="#f59e0b"/><rect x="44" y="42" width="16" height="11" rx="2" fill="#e0f2fe" stroke="#334155" stroke-width="2"/><path d="M64 44 L82 22 L98 42" fill="none" stroke="#d97706" stroke-width="6" stroke-linecap="round" stroke-linejoin="round"/><path d="M94 42 L106 54 L94 60 L90 50 Z" fill="#475569"/></svg>`,
            "รายการตรวจรถไถลาก": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="34" y="34" width="46" height="22" rx="4" fill="#f97316"/><path d="M40 34 V18 H62 V34" fill="none" stroke="#334155" stroke-width="3.5"/><rect x="76" y="24" width="6" height="12" rx="2" fill="#475569"/><circle cx="44" cy="60" r="16" fill="#334155" stroke="#1e293b" stroke-width="3"/><circle cx="44" cy="60" r="7" fill="#fbbf24"/><circle cx="80" cy="66" r="10" fill="#334155" stroke="#1e293b" stroke-width="3"/><circle cx="80" cy="66" r="4" fill="#fbbf24"/></svg>`,
            "รายการตรวจชุดตัดแก๊ส": `<svg viewBox="0 0 120 90" class="w-full h-full"><rect width="120" height="90" fill="#fff"/><rect x="64" y="18" width="16" height="56" rx="6" fill="#1e293b"/><rect x="40" y="38" width="20" height="36" rx="5" fill="#0284c7"/><path d="M35 20 H85 V76 H35" fill="none" stroke="#16a34a" stroke-width="3"/></svg>`
        };

        // Real Equipment Product Photos (used across Dashboard Grid, Bubbles, Form Selector, and Category Cards)
        const EQUIPMENT_IMAGES = {
            "รายการตรวจรถแม็คโคร": "images/equipment/excavator.jpg",
            "รายการตรวจรถตัก": "images/equipment/loader.jpg",
            "รายการตรวจรถไถลาก": "images/equipment/tractor.jpg",
            "รายการตรวจนั่งร้าน": "images/equipment/scaffolding.jpg",
            "รายการตรวจเครื่องเป่าลม": "images/equipment/blower.jpg",
            "รายการตรวจชุดตัดแก๊ส": "images/equipment/gas-cutting.jpg",
            "รายการตรวจเลื่อยไฟฟ้า": "images/equipment/circular-saw.jpg",
            "รายการตรวจรถโฟล์คลิฟท์": "images/equipment/forklift.jpg",
            "รายการตรวจเครนเหนือศีรษะ": "images/equipment/overhead-crane.png",
            "รายการตรวจพัดลม": "images/equipment/fan.jpg",
            "รายการตรวจเครื่องกว้าน": "images/equipment/electric-hoist.jpg",
            "รายการตรวจเข็มขัดนิรภัย": "images/equipment/safety-harness.jpg",
            "รายการตรวจปลั๊กไฟ สายไฟ": "images/equipment/power-plug-box.png",
            "รายการตรวจบันได": "images/equipment/ladder.png",
            "รายการตรวจเครื่องแยงจุ๊บ": "images/equipment/tube-cleaner.jpg",
            "รายการตรวจไฟเบอร์": "images/equipment/cutoff-saw.jpg",
            "รายการตรวจหินเจียร": "images/equipment/angle-grinder.png",
            "รายการตรวจสว่าน": "images/equipment/drill.jpg",
            "รายการตรวจตู้เชื่อม": "images/equipment/welding-machine.png",
            "รายการตรวจสเก็น": "images/equipment/shackle.png",
            "รายการตรวจรอกสาว": "images/equipment/chain-block.jpg",
            "รายการตรวจรอกโยก": "images/equipment/lever-hoist.jpg",
            "รายการตรวจสลิง": "images/equipment/wire-sling.jpg",
            "Webbing Sling": "images/equipment/webbing-sling.jpg",
            "รายการตรวจรถลากพาเลท": "images/equipment/pallet-jack.png",
            "รายการตรวจแคลมป์ยกแผ่นเหล็ก": "images/equipment/plate-clamp.png"
        };

        // Pastel color palettes matching the Family Budget reference UI
        const PASTEL_THEMES = [
            { name: 'peach', bg: '#fff2e6', border: '#ffd8b8', text: '#e8772e', bar: '#ff9f59', iconBg: '#ffe4cc' },
            { name: 'sky', bg: '#eaf5fc', border: '#c5e4f7', text: '#2b83ba', bar: '#4ea8de', iconBg: '#d5ecfa' },
            { name: 'lavender', bg: '#f3effc', border: '#dcd0f7', text: '#7353ba', bar: '#9b7ede', iconBg: '#e6defa' },
            { name: 'butter', bg: '#fef8e7', border: '#fae7b5', text: '#c48b1b', bar: '#f4b942', iconBg: '#fdf0cc' },
            { name: 'rose', bg: '#fdeef1', border: '#f9ced7', text: '#d14764', bar: '#f2738c', iconBg: '#fbdce3' },
            { name: 'mint', bg: '#e6f9f2', border: '#b8eedb', text: '#1fa97c', bar: '#38c998', iconBg: '#ccf3e5' }
        ];

        const EQUIPMENT_GROUPS = [
            { id: 'ALL', label: 'ทั้งหมด', icon: 'fa-layer-group', theme: PASTEL_THEMES[5], match: () => true },
            { id: 'LIFTING', label: 'งานยก/สลิง', icon: 'fa-anchor', theme: PASTEL_THEMES[1], match: (l) => /สลิง|สเก็น|รอก|แคลมป์/.test(l.listName) || l.listName === 'Webbing Sling' },
            { id: 'HOTWORK', label: 'งานร้อน/ไฟฟ้า', icon: 'fa-fire-flame-curved', theme: PASTEL_THEMES[4], match: (l) => /เชื่อม|เจียร|สว่าน|ไฟเบอร์|แก๊ส|แยงจุ๊บ|สายไฟ|เลื่อย/.test(l.listName) },
            { id: 'HEIGHT', label: 'ที่สูง/ยานพาหนะ', icon: 'fa-stairs', theme: PASTEL_THEMES[3], match: (l) => !(/สลิง|สเก็น|รอก|แคลมป์|เชื่อม|เจียร|สว่าน|ไฟเบอร์|แก๊ส|แยงจุ๊บ|สายไฟ|เลื่อย/.test(l.listName) || l.listName === 'Webbing Sling') }
        ];

        const app = {
            config: APP_CONFIG,
            homeMode: 'ALL',
            categoryFilter: 'ALL',
            activeGroupFilter: 'ALL',
            reportStatusFilter: 'ALL',
            currentTab: 'dashboard',
            currentList: null,
            currentItems: [],
            selectedItem: null,
            isEditMode: false,
            addAnotherAfterSave: false,
            sortAscending: false,
            formPhotos: {},
            formAnswers: {},
            expandedCategories: { 0: true, 1: true },
            donutChart: null,
            deptEquipChart: null,
            deptEquipFilterMode: 'ALL',
            deptEquipSortMode: 'TOTAL',
            deptEquipSearch: '',
            lastDeptEquipMap: {},
            msalInstance: null,
            accessToken: null,
            webhookUrl: localStorage.getItem('ksp_flow_webhook') || '',
            defaultGoogleSheetsUrl: 'https://script.google.com/macros/s/AKfycbz8_USD8_WKBK5vEYE5o2Q-3ScHDqCgxBqcnuTLYnTMfAm7z6Y3NP7sw64ZQDPCAsNw/exec',
            googleSheetsUrl: localStorage.getItem('ksp_google_sheets_url') || 'https://script.google.com/macros/s/AKfycbz8_USD8_WKBK5vEYE5o2Q-3ScHDqCgxBqcnuTLYnTMfAm7z6Y3NP7sw64ZQDPCAsNw/exec',
            googleSheetName: localStorage.getItem('ksp_google_sheet_name') || '',
            googleSheetFileUrl: localStorage.getItem('ksp_google_sheet_file_url') || 'https://docs.google.com/spreadsheets/d/1VyZ4e4Oyks7MCNHx5VhdaLDl8fQEJAdS9oGoYlZVqmg/edit',
            serverHasGoogleSheets: false,
            sheetRecordsByListId: {},
            sheetConnected: false,
            // AI Vision State & Self-Learning Knowledge Base
            geminiApiKey: localStorage.getItem('ksp_gemini_api_key') || '',
            serverHasGeminiKey: false,
            aiPhotos: [],
            aiLastAnalysis: null,
            aiKnowledgeCache: {},

            async init() {
                this.currentList = this.config.equipmentLists[0];
                this.populateDepartmentFilters();
                this.populateReportEquipmentSelect();
                this.renderDashboard();
                this.renderHomeGrid();
                this.renderCategoriesAccordion();
                this.renderManualsScreen();

                // รองรับการส่งลิงก์ Google Sheets Web App URL ผ่าน Query String (?gsurl=...) เพื่อตั้งค่าเครื่องหน้างานอัตโนมัติ
                const params = new URLSearchParams(window.location.search);
                const gsParam = params.get('gsurl');
                if (gsParam && gsParam.includes('script.google.com')) {
                    this.googleSheetsUrl = gsParam.trim();
                    localStorage.setItem('ksp_google_sheets_url', this.googleSheetsUrl);
                }

                const savedClientId = localStorage.getItem('ksp_msal_client_id');
                if (savedClientId) {
                    const el = document.getElementById('msalClientIdInput');
                    if (el) el.value = savedClientId;
                }
                if (this.webhookUrl) {
                    const el = document.getElementById('flowWebhookInput');
                    if (el) el.value = this.webhookUrl;
                }
                if (this.googleSheetsUrl) {
                    const el = document.getElementById('googleSheetUrlInput');
                    if (el) el.value = this.googleSheetsUrl;
                }
                if (this.geminiApiKey) {
                    const el = document.getElementById('geminiApiKeyInput');
                    if (el) el.value = this.geminiApiKey;
                }

                this.updateOfflineQueueBadge();
                await this.checkConnectionStatus();
                await this.checkAiStatus();

                // หากเชื่อมต่อ Google Sheets อยู่ ให้ดึงข้อมูลจริงทั้งหมดทุกหมวดอุปกรณ์มาอัปเดต Dashboard ทันที
                if (this.hasGoogleSheetsConfigured()) {
                    await this.syncAllFromGoogleSheets(false);
                    await this.syncOfflineQueueNow(true);
                }

                // Support deep linking ?list=...
                const qList = params.get('list');
                if (qList) {
                    const match = this.config.equipmentLists.find(l => l.listName === qList || l.shortName === qList);
                    if (match) {
                        await this.openEquipmentModule(match.listName);
                    }
                } else {
                    await this.loadItemsForCurrentList(false);
                }

                // ซิงค์คิวอัตโนมัติเมื่อกลับมาออนไลน์
                window.addEventListener('online', () => {
                    if (this.hasGoogleSheetsConfigured()) {
                        this.syncOfflineQueueNow(true);
                    }
                });
            },

            hasGoogleSheetsConfigured() {
                return Boolean(this.googleSheetsUrl || this.serverHasGoogleSheets);
            },

            async callGoogleSheetsApi(method, paramsObj, bodyObj) {
                if (this.googleSheetsUrl) {
                    if (method === 'GET') {
                        const url = new URL(this.googleSheetsUrl);
                        Object.keys(paramsObj || {}).forEach(k => url.searchParams.set(k, String(paramsObj[k])));
                        const res = await fetch(url.toString(), { method: 'GET', redirect: 'follow' });
                        const text = await res.text();
                        return JSON.parse(text);
                    } else {
                        const res = await fetch(this.googleSheetsUrl, {
                            method: 'POST',
                            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                            redirect: 'follow',
                            body: JSON.stringify(bodyObj || {})
                        });
                        const text = await res.text();
                        return JSON.parse(text);
                    }
                }
                if (this.serverHasGoogleSheets) {
                    if (method === 'GET') {
                        const qs = new URLSearchParams(paramsObj || {}).toString();
                        const res = await fetch('/api/sharepoint?' + qs);
                        return await res.json();
                    } else {
                        const res = await fetch('/api/sharepoint', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify(bodyObj || {})
                        });
                        return await res.json();
                    }
                }
                throw new Error('GOOGLE_SHEETS_NOT_CONFIGURED');
            },

            async syncAllFromGoogleSheets(showToast = false) {
                if (!this.hasGoogleSheetsConfigured()) {
                    if (showToast) this.toast('กรุณาวาง Google Apps Script URL ก่อนซิงค์', 'warning');
                    return false;
                }
                try {
                    const data = await this.callGoogleSheetsApi('GET', { action: 'LOAD_ALL' });
                    if (data && data.ok) {
                        this.sheetConnected = true;
                        this.sheetRecordsByListId = data.byListId || {};
                        if (data.sheetName) {
                            this.googleSheetName = data.sheetName;
                            localStorage.setItem('ksp_google_sheet_name', data.sheetName);
                        }
                        if (data.sheetUrl) {
                            this.googleSheetFileUrl = data.sheetUrl;
                            localStorage.setItem('ksp_google_sheet_file_url', data.sheetUrl);
                        }

                        // อัปเดตตัวเลขรายการจริงในแต่ละอุปกรณ์และแคชลง localStorage เพื่อให้ดูออฟไลน์ได้
                        this.config.equipmentLists.forEach(l => {
                            const remoteArr = this.sheetRecordsByListId[l.listId] || [];
                            l._remoteCount = remoteArr.length;
                            l.itemCount = remoteArr.length;
                            localStorage.setItem(this.getLocalItemsKey(l.listId), JSON.stringify(remoteArr));
                        });

                        this.updateConnectionUi(true, data.sheetName || 'Google Sheets', data.totalRecords || 0);
                        this.populateDepartmentFilters();
                        this.populateReportEquipmentSelect();
                        this.renderDashboard();
                        this.renderHomeGrid();
                        this.renderCategoriesAccordion();
                        if (this.currentList) {
                            this.currentItems = this.sheetRecordsByListId[this.currentList.listId] || [];
                            this.renderBrowseGallery();
                        }
                        if (showToast) {
                            this.toast(`ซิงค์ข้อมูลจาก Google Sheet (${data.sheetName || 'DB'}) สำเร็จ! พบ ${data.totalRecords || 0} รายการ`, 'success');
                        }
                        return true;
                    }
                } catch (err) {
                    if (showToast) this.toast('ไม่สามารถดึงข้อมูลจาก Google Sheets ได้: ' + err.message, 'error');
                }
                return false;
            },

            updateConnectionUi(connected, sheetName, totalRecords) {
                const txt = document.getElementById('connStatusText');
                const modeText = document.getElementById('modalConnModeText');
                const sideBadge = document.getElementById('sideDbBadge');
                const sideUrl = document.getElementById('sideDbUrlText');
                const quickWrap = document.getElementById('sheetQuickLinkWrap');
                const openBtn = document.getElementById('openGoogleSheetBtn');

                if (connected) {
                    const label = sheetName ? `Google Sheets: ${sheetName}` : 'Google Sheets (ออนไลน์)';
                    if (txt) txt.textContent = label;
                    if (modeText) modeText.textContent = `${label} (${totalRecords} รายการจริง)`;
                    if (sideBadge) sideBadge.textContent = 'Connected';
                    if (sideUrl) sideUrl.textContent = sheetName || this.googleSheetsUrl || 'Vercel Env Google Sheets';
                    if (quickWrap && this.googleSheetFileUrl) {
                        quickWrap.classList.remove('hidden');
                        if (openBtn) openBtn.href = this.googleSheetFileUrl;
                    }
                }
            },

            // ==================== OFFLINE SYNC QUEUE ====================
            getOfflineQueue() {
                try {
                    return JSON.parse(localStorage.getItem('ksp_gs_offline_queue') || '[]');
                } catch (e) {
                    return [];
                }
            },

            saveOfflineQueue(queue) {
                localStorage.setItem('ksp_gs_offline_queue', JSON.stringify(queue || []));
                this.updateOfflineQueueBadge();
            },

            enqueueOfflineAction(actionBody) {
                const q = this.getOfflineQueue();
                q.push({ queuedAt: new Date().toISOString(), body: actionBody });
                this.saveOfflineQueue(q);
            },

            updateOfflineQueueBadge() {
                const count = this.getOfflineQueue().length;
                const btn = document.getElementById('offlineQueueBtn');
                const txt = document.getElementById('offlineQueueText');
                const modalTxt = document.getElementById('modalQueueStatusText');
                if (btn) {
                    if (count > 0) btn.classList.remove('hidden');
                    else btn.classList.add('hidden');
                }
                if (txt) txt.textContent = `รอซิงค์ ${count}`;
                if (modalTxt) modalTxt.textContent = count > 0 ? `มี ${count} รายการรออัปโหลดขึ้น Google Sheet` : 'ไม่มีรายการค้างส่ง (ข้อมูลตรงกับ Google Sheet)';
            },

            async syncOfflineQueueNow(silent = false) {
                const queue = this.getOfflineQueue();
                if (queue.length === 0) {
                    if (!silent) this.toast('ไม่มีรายการค้างส่งในคิว', 'info');
                    return;
                }
                if (!this.hasGoogleSheetsConfigured()) {
                    if (!silent) this.toast('กรุณาเชื่อมต่อ Google Sheets URL ก่อนซิงค์คิว', 'warning');
                    return;
                }
                const remaining = [];
                let syncedCount = 0;
                for (const item of queue) {
                    try {
                        const res = await this.callGoogleSheetsApi('POST', null, item.body);
                        if (res && res.ok) syncedCount++;
                        else remaining.push(item);
                    } catch (e) {
                        remaining.push(item);
                    }
                }
                this.saveOfflineQueue(remaining);
                if (syncedCount > 0) {
                    await this.syncAllFromGoogleSheets(false);
                    if (!silent) this.toast(`ส่งคิวค้างขึ้น Google Sheets สำเร็จ ${syncedCount} รายการ!`, 'success');
                } else if (!silent) {
                    this.toast('ยังไม่สามารถส่งคิวได้ กรุณาตรวจสอบอินเทอร์เน็ตหรือ URL', 'warning');
                }
            },

            setViewportMode(mode) {
                const body = document.body;
                const btnWeb = document.getElementById('btnViewWebapp');
                const btnPhone = document.getElementById('btnViewPhone');
                if (mode === 'phone') {
                    body.classList.remove('mode-webapp');
                    body.classList.add('mode-phone-preview');
                    btnPhone.className = 'px-2.5 py-1 rounded-lg bg-white text-slate-800 shadow-sm transition flex items-center gap-1.5';
                    btnWeb.className = 'px-2.5 py-1 rounded-lg text-slate-500 hover:text-slate-800 transition flex items-center gap-1.5';
                } else {
                    body.classList.remove('mode-phone-preview');
                    body.classList.add('mode-webapp');
                    btnWeb.className = 'px-2.5 py-1 rounded-lg bg-white text-slate-800 shadow-sm transition flex items-center gap-1.5';
                    btnPhone.className = 'px-2.5 py-1 rounded-lg text-slate-500 hover:text-slate-800 transition flex items-center gap-1.5';
                }
            },

            switchTab(tabId) {
                ['dashboard', 'inspect', 'categories', 'reports', 'detail', 'manuals'].forEach(t => {
                    const sec = document.getElementById('tab-' + t);
                    if (sec) {
                        if (t === tabId) sec.classList.remove('hidden');
                        else sec.classList.add('hidden');
                    }
                    const bnav = document.getElementById('bnav-' + t);
                    if (bnav) {
                        if (t === tabId) bnav.classList.add('active');
                        else bnav.classList.remove('active');
                    }
                    const snav = document.getElementById('snav-' + t);
                    if (snav) {
                        if (t === tabId) snav.classList.add('active');
                        else snav.classList.remove('active');
                    }
                });
                this.currentTab = tabId;
                window.scrollTo({ top: 0, behavior: 'smooth' });
            },

            navigate(legacyScreen) {
                const map = {
                    home: 'dashboard',
                    manuals: 'manuals',
                    browse: 'reports',
                    detail: 'detail',
                    form: 'inspect'
                };
                this.switchTab(map[legacyScreen] || 'dashboard');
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

            getLocalItemsKey(listId) {
                return 'ksp_items_' + listId;
            },

            getAllItemsForListSync(listObj) {
                const savedLocal = JSON.parse(localStorage.getItem(this.getLocalItemsKey(listObj.listId)) || '[]');
                // หากเชื่อมต่อ Google Sheets อยู่แล้ว ให้ใช้ข้อมูลจริงจาก Sheet โดยไม่เอา sampleItem เดโมมาปน
                if (this.sheetConnected) {
                    return savedLocal;
                }
                const items = [...savedLocal];
                if (listObj.sampleItem) {
                    const sampleId = listObj.sampleItem.ID || listObj.sampleItem.Id;
                    if (!items.some(x => (x.ID || x.Id) == sampleId)) {
                        items.push(listObj.sampleItem);
                    }
                }
                return items;
            },

            isItemUnsafe(item, listObj) {
                if (item && item._sheetIsUnsafe === true) return true;
                const mf = listObj.metaFields || {};
                const res = this.readField(item, mf.result) || item?._sheetOverallResult;
                if (res === 'ไม่ผ่าน' || res === 'Unsafe' || res === 'ผิดปกติ') return true;
                for (const q of (listObj.questions || [])) {
                    const ans = this.readField(item, q.internalName);
                    if (ans === 'Unsafe' || ans === 'ไม่ผ่าน' || ans === 'ผิดปกติ') return true;
                }
                return false;
            },

            escapeHtml(str) {
                return String(str == null ? '' : str)
                    .replace(/&/g, '&amp;')
                    .replace(/</g, '&lt;')
                    .replace(/>/g, '&gt;')
                    .replace(/"/g, '&quot;')
                    .replace(/'/g, '&#39;');
            },

            populateDepartmentFilters() {
                const sel = document.getElementById('dashDeptFilter');
                if (!sel) return;
                const currentVal = sel.value || 'ALL';
                const deptSet = new Set(this.config.defaultDepartments || []);
                (this.config.equipmentLists || []).forEach(l => {
                    const items = this.getAllItemsForListSync(l);
                    items.forEach(it => {
                        const d = (this.readField(it, l.metaFields?.department) || '').toString().trim();
                        if (d) deptSet.add(d);
                    });
                });
                const depts = Array.from(deptSet);
                sel.innerHTML = '<option value="ALL">ทุกแผนก (All Dept)</option>' +
                    depts.map(d => `<option value="${this.escapeHtml(d)}">${this.escapeHtml(d)}</option>`).join('');
                if (currentVal !== 'ALL' && deptSet.has(currentVal)) {
                    sel.value = currentVal;
                }
            },

            populateReportEquipmentSelect() {
                const sel = document.getElementById('reportEquipmentSelect');
                if (!sel) return;
                sel.innerHTML = this.config.equipmentLists.map(l =>
                    `<option value="${l.listName}">${l.shortName || l.browseTitle} (${l.itemCount})</option>`
                ).join('');
            },

            setGroupFilter(groupId) {
                this.activeGroupFilter = groupId;
                this.renderDashboard();
            },

            scrollDashBubbles(deltaPx) {
                const el = document.getElementById('dashGroupBubbles');
                if (el) el.scrollBy({ left: deltaPx, behavior: 'smooth' });
            },

            // ==================== DASHBOARD RENDERER (Screen 1 Style) ====================
            renderDashboard() {
                const deptFilter = document.getElementById('dashDeptFilter')?.value || 'ALL';

                // Render Horizontal Scrollable Equipment Bubbles (All + all 28 Equipment items)
                const bubblesEl = document.getElementById('dashGroupBubbles');
                if (bubblesEl) {
                    const allActive = this.activeGroupFilter === 'ALL';
                    const allBtnHtml = `
                        <button type="button" onclick="app.setGroupFilter('ALL')" class="flex flex-col items-center gap-1 shrink-0 w-16 group">
                            <div class="w-11 h-11 rounded-full flex items-center justify-center text-sm transition shadow-sm ${allActive ? 'ring-2 ring-offset-2 ring-[#2cb687] scale-105' : 'opacity-80 hover:opacity-100'}"
                                 style="background-color: #e6f9f2; color: #1fa97c; border: 1.5px solid #b8eedb;">
                                <i class="fa-solid fa-layer-group"></i>
                            </div>
                            <span class="text-[10px] ${allActive ? 'font-bold text-slate-800' : 'font-medium text-slate-400'} truncate w-full text-center">ทั้งหมด</span>
                        </button>`;

                    const eqBtnsHtml = this.config.equipmentLists.map((l, idx) => {
                        const active = this.activeGroupFilter === l.listName;
                        const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];
                        const safeName = l.listName.replace(/'/g, "\\'");
                        const imgSrc = EQUIPMENT_IMAGES[l.listName];
                        const innerVisual = imgSrc
                            ? `<img src="${imgSrc}" alt="${l.shortName || ''}" loading="lazy" class="w-full h-full object-contain p-1 rounded-full bg-white" />`
                            : `<i class="fa-solid ${l.icon || 'fa-screwdriver-wrench'}"></i>`;
                        return `
                        <button type="button" onclick="app.setGroupFilter('${safeName}')" class="flex flex-col items-center gap-1 shrink-0 w-16 group">
                            <div class="w-11 h-11 rounded-full flex items-center justify-center text-sm transition shadow-sm relative overflow-hidden ${active ? 'ring-2 ring-offset-2 ring-[#2cb687] scale-105' : 'opacity-90 hover:opacity-100'}"
                                 style="background-color: ${imgSrc ? '#ffffff' : theme.bg}; color: ${theme.text}; border: 1.5px solid ${active ? '#2cb687' : theme.border};">
                                ${innerVisual}
                            </div>
                            <span class="text-[10px] ${active ? 'font-bold text-slate-800' : 'font-medium text-slate-400'} truncate w-full text-center">${l.shortName || l.btnLabel}</span>
                        </button>`;
                    }).join('');

                    bubblesEl.innerHTML = allBtnHtml + eqBtnsHtml;
                }

                // Filter by selected equipment (or ALL)
                const filteredLists = this.activeGroupFilter === 'ALL'
                    ? this.config.equipmentLists
                    : this.config.equipmentLists.filter(l => l.listName === this.activeGroupFilter);

                let totalCount = 0;
                let unsafeCount = 0;
                const deptEquipMap = {};

                const listStats = filteredLists.map((l, idx) => {
                    const localItems = this.getAllItemsForListSync(l);
                    let count = this.sheetConnected ? localItems.length : (Number(l.itemCount) || localItems.length);
                    let listUnsafe = 0;
                    const riskDeptMap = {};

                    localItems.forEach(it => {
                        const dept = (this.readField(it, l.metaFields?.department) || 'ไม่ระบุพื้นที่').toString().trim() || 'ไม่ระบุพื้นที่';
                        if (deptFilter === 'ALL' || dept === deptFilter) {
                            const isUnsafe = this.isItemUnsafe(it, l);
                            if (isUnsafe) {
                                listUnsafe++;
                                riskDeptMap[dept] = (riskDeptMap[dept] || 0) + 1;
                            }
                            if (!deptEquipMap[dept]) {
                                deptEquipMap[dept] = { dept, total: 0, safe: 0, unsafe: 0, equipments: {} };
                            }
                            deptEquipMap[dept].total++;
                            if (isUnsafe) deptEquipMap[dept].unsafe++;
                            else deptEquipMap[dept].safe++;

                            if (!deptEquipMap[dept].equipments[l.listName]) {
                                deptEquipMap[dept].equipments[l.listName] = {
                                    list: l,
                                    name: l.shortName || l.browseTitle || l.listName,
                                    total: 0,
                                    safe: 0,
                                    unsafe: 0
                                };
                            }
                            deptEquipMap[dept].equipments[l.listName].total++;
                            if (isUnsafe) deptEquipMap[dept].equipments[l.listName].unsafe++;
                            else deptEquipMap[dept].equipments[l.listName].safe++;
                        }
                    });

                    if (deptFilter !== 'ALL') {
                        const matchingDeptItems = localItems.filter(it => ((this.readField(it, l.metaFields?.department) || 'ไม่ระบุพื้นที่').toString().trim() || 'ไม่ระบุพื้นที่') === deptFilter);
                        count = matchingDeptItems.length;
                    }

                    const listSafe = Math.max(0, count - listUnsafe);
                    totalCount += count;
                    unsafeCount += listUnsafe;
                    return {
                        list: l,
                        count,
                        safe: listSafe,
                        unsafe: listUnsafe,
                        riskDeptMap,
                        theme: PASTEL_THEMES[idx % PASTEL_THEMES.length]
                    };
                }).sort((a, b) => b.count - a.count);

                const safeCount = Math.max(0, totalCount - unsafeCount);
                const safeRateNum = totalCount > 0 ? (safeCount / totalCount) * 100 : 100;
                const safeRate = safeRateNum.toFixed(1);
                const riskRate = totalCount > 0 ? ((unsafeCount / totalCount) * 100).toFixed(1) : '0.0';

                document.getElementById('dashHeroTotal').textContent = totalCount.toLocaleString();
                document.getElementById('dashHeroRateText').textContent = `อัตราความพร้อมใช้งาน ${safeRate}%`;
                document.getElementById('dashSafeCount').textContent = safeCount.toLocaleString();
                document.getElementById('dashUnsafeCount').textContent = unsafeCount.toLocaleString();
                const sideBadge = document.getElementById('sideTotalBadge');
                if (sideBadge) sideBadge.textContent = totalCount.toLocaleString();

                // Update Safety Equipment Percentage Gauge
                const gaugeArc = document.getElementById('dashSafeGaugeArc');
                if (gaugeArc) {
                    const arcLen = 270.18;
                    const pctClamped = totalCount > 0 ? Math.min(100, Math.max(0, safeRateNum)) : 0;
                    gaugeArc.style.strokeDashoffset = String(arcLen - (arcLen * pctClamped) / 100);
                }
                const gaugePctEl = document.getElementById('dashSafeGaugePct');
                if (gaugePctEl) gaugePctEl.textContent = `${totalCount > 0 ? safeRate : '0.0'}%`;
                const gaugeSafeSub = document.getElementById('dashGaugeSafeSub');
                if (gaugeSafeSub) gaugeSafeSub.textContent = `${safeCount.toLocaleString()} / ${totalCount.toLocaleString()} รายการ`;
                const gaugeRiskSub = document.getElementById('dashGaugeRiskSub');
                if (gaugeRiskSub) gaugeRiskSub.textContent = `${unsafeCount.toLocaleString()} รายการ (${riskRate}%)`;

                // Render Breakdown Cards with Total + Pass (Green) / Fail (Red) Stacked Bar
                const breakdownEl = document.getElementById('dashBreakdownList');
                if (breakdownEl) {
                    const activeStats = listStats.filter(s => s.count > 0);
                    const shownStats = activeStats.length > 0 ? activeStats : listStats.slice(0, 6);
                    breakdownEl.innerHTML = shownStats.map(st => {
                        const safeN = st.safe;
                        const failN = st.unsafe;
                        const safeBarPct = st.count > 0 ? Math.round((safeN / st.count) * 100) : 0;
                        const failBarPct = st.count > 0 ? Math.max(0, 100 - safeBarPct) : 0;
                        const imgSrc = EQUIPMENT_IMAGES[st.list.listName];
                        const iconInner = imgSrc
                            ? `<img src="${imgSrc}" alt="${st.list.shortName || ''}" loading="lazy" class="w-full h-full object-contain p-1 rounded-xl bg-white" />`
                            : `<i class="fa-solid ${st.list.icon || 'fa-screwdriver-wrench'}"></i>`;
                        return `
                        <div onclick="app.openEquipmentModule('${st.list.listName.replace(/'/g, "\\'")}')"
                             class="p-3.5 rounded-2xl cursor-pointer transition hover:scale-[1.01] flex items-center gap-3.5 bg-slate-50/80 hover:bg-slate-100/70 border border-slate-200/70">
                            <div class="w-11 h-11 rounded-xl flex items-center justify-center text-base shrink-0 shadow-sm overflow-hidden"
                                 style="background-color: ${imgSrc ? '#ffffff' : st.theme.iconBg}; color: ${st.theme.text}; border: 1px solid ${st.theme.border};">
                                ${iconInner}
                            </div>
                            <div class="flex-1 min-w-0">
                                <div class="flex flex-wrap items-center justify-between gap-1 text-xs">
                                    <span class="font-bold text-slate-800 truncate">${st.list.shortName || st.list.browseTitle}</span>
                                    <div class="flex items-center gap-1.5 text-[11px] font-bold">
                                        <span class="text-slate-700">รวม ${st.count}</span>
                                        <span class="px-1.5 py-0.5 rounded-md bg-emerald-100 text-emerald-700">ผ่าน ${safeN}</span>
                                        <span class="px-1.5 py-0.5 rounded-md ${failN > 0 ? 'bg-rose-100 text-rose-700' : 'bg-slate-100 text-slate-400'}">ไม่ผ่าน ${failN}</span>
                                    </div>
                                </div>
                                <div class="w-full h-2.5 bg-slate-200/80 rounded-full mt-2 overflow-hidden flex">
                                    ${safeN > 0 ? `<div class="h-full bg-emerald-500 transition-all duration-500" style="width: ${safeBarPct}%;" title="ผ่าน ${safeN} รายการ"></div>` : ''}
                                    ${failN > 0 ? `<div class="h-full bg-rose-500 transition-all duration-500" style="width: ${failBarPct}%;" title="ไม่ผ่าน ${failN} รายการ"></div>` : ''}
                                </div>
                            </div>
                        </div>`;
                    }).join('');
                }

                // Render Risk-Only Equipment Horizontal Bar Chart (Name, Risk Count, Areas/Departments)
                this.renderRiskOnlyEquipmentChart(listStats, unsafeCount);

                // Render Department/Area × Equipment Pass/Fail Chart & Breakdown
                this.lastDeptEquipMap = deptEquipMap;
                this.renderDeptEquipChartSection();
            },

            renderRiskOnlyEquipmentChart(listStats, totalRiskCount) {
                const container = document.getElementById('safeOnlyEquipmentChart');
                const badge = document.getElementById('safeOnlyTotalBadge');
                const sub = document.getElementById('safeOnlyChartSub');
                if (badge) badge.textContent = `พบความเสี่ยง ${totalRiskCount.toLocaleString()} รายการ`;
                if (!container) return;

                const riskLists = listStats
                    .filter(s => s.unsafe > 0)
                    .sort((a, b) => b.unsafe - a.unsafe);

                if (sub) {
                    sub.textContent = `พบ ${riskLists.length} หมวดอุปกรณ์ที่มีความเสี่ยง • แสดงชื่อ จำนวน และพื้นที่`;
                }

                if (riskLists.length === 0) {
                    container.innerHTML = `<div class="py-10 text-center text-xs text-emerald-600 font-bold"><i class="fa-solid fa-circle-check text-lg block mb-1"></i>ไม่พบอุปกรณ์ที่มีความเสี่ยงในตัวกรองนี้!</div>`;
                    return;
                }

                const maxRisk = Math.max(1, ...riskLists.map(s => s.unsafe));
                container.innerHTML = riskLists.map(st => {
                    const barPct = Math.max(12, Math.round((st.unsafe / maxRisk) * 100));
                    const sharePct = totalRiskCount > 0 ? Math.round((st.unsafe / totalRiskCount) * 100) : 0;
                    const deptEntries = Object.entries(st.riskDeptMap || {}).sort((a, b) => b[1] - a[1]);
                    const areaChips = deptEntries.slice(0, 4).map(([dName, dCnt]) =>
                        `<span class="px-2 py-0.5 rounded-full bg-white border border-rose-200/80 text-[10px] font-semibold text-slate-700"><i class="fa-solid fa-location-dot text-rose-500 mr-1"></i>${dName} (${dCnt})</span>`
                    ).join('');
                    const moreAreas = deptEntries.length > 4
                        ? `<span class="px-2 py-0.5 rounded-full bg-rose-100 text-[10px] font-bold text-rose-700">+${deptEntries.length - 4} พื้นที่</span>`
                        : '';

                    return `
                    <div onclick="app.openEquipmentModule('${st.list.listName.replace(/'/g, "\\'")}'); app.setReportFilter('UNSAFE');"
                         class="p-3.5 rounded-2xl bg-[#fff5f6] hover:bg-[#fdeef1] border border-rose-200/80 cursor-pointer transition space-y-2">
                        <div class="flex items-center justify-between gap-2">
                            <div class="flex items-center gap-2 min-w-0">
                                ${EQUIPMENT_IMAGES[st.list.listName]
                                    ? `<span class="w-8 h-8 rounded-xl bg-white border border-rose-200 flex items-center justify-center shrink-0 shadow-sm overflow-hidden p-0.5"><img src="${EQUIPMENT_IMAGES[st.list.listName]}" alt="${st.list.shortName || ''}" loading="lazy" class="w-full h-full object-contain" /></span>`
                                    : `<span class="w-7 h-7 rounded-xl bg-rose-500 text-white flex items-center justify-center text-xs shrink-0 shadow-sm"><i class="fa-solid ${st.list.icon || 'fa-triangle-exclamation'}"></i></span>`}
                                <span class="text-xs sm:text-sm font-extrabold text-slate-800 truncate">${st.list.shortName || st.list.browseTitle}</span>
                            </div>
                            <span class="px-2.5 py-0.5 rounded-full bg-rose-600 text-white text-[11px] font-extrabold shrink-0">
                                ${st.unsafe.toLocaleString()} รายการ (${sharePct}%)
                            </span>
                        </div>

                        <!-- Red Horizontal Bar -->
                        <div class="w-full h-2.5 bg-white rounded-full overflow-hidden border border-rose-100">
                            <div class="h-full rounded-full bg-gradient-to-r from-[#fb7185] to-[#e11d48] transition-all duration-500" style="width: ${barPct}%;"></div>
                        </div>

                        <!-- Areas / Departments Chips -->
                        ${deptEntries.length > 0 ? `
                        <div class="flex flex-wrap items-center gap-1 pt-0.5">
                            ${areaChips}${moreAreas}
                        </div>` : ''}
                    </div>`;
                }).join('');
            },

            setDeptEquipFilterMode(mode) {
                this.deptEquipFilterMode = mode === 'UNSAFE' ? 'UNSAFE' : 'ALL';
                const btnAll = document.getElementById('btnDeptEqMode_ALL');
                const btnUnsafe = document.getElementById('btnDeptEqMode_UNSAFE');
                if (btnAll && btnUnsafe) {
                    if (this.deptEquipFilterMode === 'ALL') {
                        btnAll.className = 'px-2.5 py-1 rounded-lg bg-white text-[#1fa97c] shadow-sm transition';
                        btnUnsafe.className = 'px-2.5 py-1 rounded-lg text-slate-500 hover:text-rose-600 transition';
                    } else {
                        btnAll.className = 'px-2.5 py-1 rounded-lg text-slate-500 hover:text-[#1fa97c] transition';
                        btnUnsafe.className = 'px-2.5 py-1 rounded-lg bg-white text-rose-600 shadow-sm transition';
                    }
                }
                this.renderDeptEquipChartSection();
            },

            setDeptEquipSortMode(mode) {
                this.deptEquipSortMode = mode || 'TOTAL';
                this.renderDeptEquipChartSection();
            },

            onDeptEquipSearch(val) {
                this.deptEquipSearch = (val || '').trim().toLowerCase();
                this.renderDeptEquipChartSection();
            },

            async openDeptEquipmentReport(listName, deptName) {
                const searchEl = document.getElementById('browseSearchInput');
                if (searchEl) {
                    searchEl.value = (deptName && deptName !== 'ไม่ระบุพื้นที่') ? deptName : '';
                }
                this.reportStatusFilter = 'ALL';
                await this.openEquipmentModule(listName);
                this.renderBrowseGallery();
            },

            renderDeptEquipChartSection() {
                const badgeEl = document.getElementById('deptEquipTotalBadge');
                const listCountEl = document.getElementById('deptEquipListCount');
                const subEl = document.getElementById('deptEquipSubSummary');
                const breakdownEl = document.getElementById('dashDeptEquipBreakdown');
                const canvasEl = document.getElementById('dashDeptEquipChart');
                const chartInnerEl = document.getElementById('dashDeptEquipChartInner');
                if (!breakdownEl || !canvasEl) return;

                const q = this.deptEquipSearch || '';
                const onlyUnsafe = this.deptEquipFilterMode === 'UNSAFE';

                // Transform and filter rows
                let deptRows = Object.values(this.lastDeptEquipMap || {}).map(d => {
                    const eqList = Object.values(d.equipments || {}).filter(eq => {
                        if (onlyUnsafe && eq.unsafe <= 0) return false;
                        if (q) {
                            const matchDept = d.dept.toLowerCase().includes(q);
                            const matchEq = eq.name.toLowerCase().includes(q) || (eq.list?.listName || '').toLowerCase().includes(q);
                            return matchDept || matchEq;
                        }
                        return true;
                    }).sort((a, b) => {
                        if (this.deptEquipSortMode === 'UNSAFE') return (b.unsafe - a.unsafe) || (b.total - a.total);
                        if (this.deptEquipSortMode === 'SAFE') return (b.safe - a.safe) || (b.total - a.total);
                        return (b.total - a.total) || (b.unsafe - a.unsafe);
                    });

                    const safe = eqList.reduce((acc, e) => acc + e.safe, 0);
                    const unsafe = eqList.reduce((acc, e) => acc + e.unsafe, 0);
                    const total = safe + unsafe;
                    return { dept: d.dept, total, safe, unsafe, eqList };
                }).filter(row => row.total > 0);

                // Sort departments
                deptRows.sort((a, b) => {
                    if (this.deptEquipSortMode === 'UNSAFE') return (b.unsafe - a.unsafe) || (b.total - a.total);
                    if (this.deptEquipSortMode === 'SAFE') return (b.safe - a.safe) || (b.total - a.total);
                    return (b.total - a.total) || (b.unsafe - a.unsafe);
                });

                const sumSafe = deptRows.reduce((s, r) => s + r.safe, 0);
                const sumUnsafe = deptRows.reduce((s, r) => s + r.unsafe, 0);
                const sumTotal = sumSafe + sumUnsafe;
                const totalPairs = deptRows.reduce((s, r) => s + r.eqList.length, 0);

                if (badgeEl) badgeEl.textContent = `${deptRows.length} พื้นที่ • ${sumTotal.toLocaleString()} รายการ`;
                if (listCountEl) listCountEl.textContent = `${deptRows.length} พื้นที่ / ${totalPairs} รายการอุปกรณ์`;
                if (subEl) subEl.textContent = `รวมทั้งหมด ${sumTotal.toLocaleString()} • ผ่าน ${sumSafe.toLocaleString()} • ไม่ผ่าน ${sumUnsafe.toLocaleString()}`;

                // 1. Render Chart.js Stacked Horizontal Bar Chart
                if (this.deptEquipChart) {
                    this.deptEquipChart.destroy();
                    this.deptEquipChart = null;
                }

                if (deptRows.length === 0) {
                    if (chartInnerEl) chartInnerEl.style.height = '180px';
                    breakdownEl.innerHTML = `<div class="py-12 text-center text-xs text-slate-400 font-semibold"><i class="fa-solid fa-magnifying-glass text-lg block mb-1.5 text-slate-300"></i>ไม่พบข้อมูลการตรวจที่ตรงกับเงื่อนไข</div>`;
                    return;
                }

                // Dynamic height for clean readable horizontal bars
                const barHeight = Math.max(240, deptRows.length * 34 + 64);
                if (chartInnerEl) chartInnerEl.style.height = `${barHeight}px`;

                const labels = deptRows.map(r => r.dept.length > 22 ? r.dept.slice(0, 20) + '…' : r.dept);
                const safeData = deptRows.map(r => r.safe);
                const unsafeData = deptRows.map(r => r.unsafe);

                if (typeof Chart !== 'undefined') {
                    const ctx = canvasEl.getContext('2d');
                    this.deptEquipChart = new Chart(ctx, {
                        type: 'bar',
                        data: {
                            labels,
                            datasets: [
                                {
                                    label: 'ผ่าน (Safe)',
                                    data: safeData,
                                    backgroundColor: '#10b981',
                                    hoverBackgroundColor: '#059669',
                                    borderRadius: { topLeft: 6, bottomLeft: 6, topRight: 0, bottomRight: 0 },
                                    barThickness: 18
                                },
                                {
                                    label: 'ไม่ผ่าน (Risk)',
                                    data: unsafeData,
                                    backgroundColor: '#ef4444',
                                    hoverBackgroundColor: '#dc2626',
                                    borderRadius: { topLeft: 0, bottomLeft: 0, topRight: 6, bottomRight: 6 },
                                    barThickness: 18
                                }
                            ]
                        },
                        options: {
                            indexAxis: 'y',
                            responsive: true,
                            maintainAspectRatio: false,
                            interaction: { mode: 'index', intersect: false },
                            plugins: {
                                legend: { display: false },
                                tooltip: {
                                    backgroundColor: 'rgba(15, 23, 42, 0.94)',
                                    titleFont: { family: 'Prompt', size: 12, weight: 'bold' },
                                    bodyFont: { family: 'Prompt', size: 11 },
                                    padding: 10,
                                    cornerRadius: 12,
                                    callbacks: {
                                        title: (items) => {
                                            const idx = items[0]?.dataIndex ?? 0;
                                            const r = deptRows[idx];
                                            return r ? `พื้นที่/แผนก: ${r.dept}` : '';
                                        },
                                        afterBody: (items) => {
                                            const idx = items[0]?.dataIndex ?? 0;
                                            const r = deptRows[idx];
                                            if (!r || !r.eqList.length) return [];
                                            const lines = [`รวมทั้งหมด: ${r.total} รายการ`, '── อุปกรณ์ที่ตรวจ ──'];
                                            r.eqList.slice(0, 8).forEach(eq => {
                                                lines.push(`• ${eq.name}: ผ่าน ${eq.safe} | ไม่ผ่าน ${eq.unsafe}`);
                                            });
                                            if (r.eqList.length > 8) {
                                                lines.push(`...และอีก ${r.eqList.length - 8} อุปกรณ์`);
                                            }
                                            return lines;
                                        }
                                    }
                                }
                            },
                            scales: {
                                x: {
                                    stacked: true,
                                    beginAtZero: true,
                                    ticks: { precision: 0, font: { family: 'Prompt', size: 10 }, color: '#64748b' },
                                    grid: { color: 'rgba(148, 163, 184, 0.18)' }
                                },
                                y: {
                                    stacked: true,
                                    ticks: { font: { family: 'Prompt', size: 11, weight: '600' }, color: '#334155' },
                                    grid: { display: false }
                                }
                            },
                            onClick: (evt, elements) => {
                                if (elements && elements.length > 0) {
                                    const idx = elements[0].index;
                                    const targetCard = document.getElementById(`deptEquipCard_${idx}`);
                                    if (targetCard) {
                                        targetCard.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                                        targetCard.classList.add('ring-2', 'ring-[#38c998]');
                                        setTimeout(() => targetCard.classList.remove('ring-2', 'ring-[#38c998]'), 1600);
                                    }
                                }
                            }
                        }
                    });
                }

                // 2. Render Right-Side Detailed Cards: Area/Dept -> Each Inspected Equipment (Pass Green / Fail Red)
                breakdownEl.innerHTML = deptRows.map((row, rIdx) => {
                    const deptPassPct = row.total > 0 ? Math.round((row.safe / row.total) * 100) : 0;
                    const deptFailPct = row.total > 0 ? Math.max(0, 100 - deptPassPct) : 0;
                    const safeDeptJs = row.dept.replace(/\\/g, '\\\\').replace(/'/g, "\\'");

                    const eqRowsHtml = row.eqList.map(eq => {
                        const eqPassPct = eq.total > 0 ? Math.round((eq.safe / eq.total) * 100) : 0;
                        const eqFailPct = eq.total > 0 ? Math.max(0, 100 - eqPassPct) : 0;
                        const imgSrc = EQUIPMENT_IMAGES[eq.list.listName];
                        const thumb = imgSrc
                            ? `<img src="${imgSrc}" alt="${this.escapeHtml(eq.name)}" loading="lazy" class="w-full h-full object-contain p-0.5 bg-white" />`
                            : `<i class="fa-solid ${eq.list.icon || 'fa-screwdriver-wrench'} text-[11px] text-slate-500"></i>`;
                        const safeListJs = eq.list.listName.replace(/\\/g, '\\\\').replace(/'/g, "\\'");

                        return `
                        <div onclick="app.openDeptEquipmentReport('${safeListJs}', '${safeDeptJs}')"
                             class="flex items-center gap-2.5 p-2 rounded-xl bg-white hover:bg-[#f4fcf9] border border-slate-100 hover:border-[#38c998]/40 cursor-pointer transition">
                            <div class="w-8 h-8 rounded-lg bg-white border border-slate-200/80 flex items-center justify-center shrink-0 overflow-hidden shadow-xs">
                                ${thumb}
                            </div>
                            <div class="flex-1 min-w-0">
                                <div class="flex flex-wrap items-center justify-between gap-1 text-[11px]">
                                    <span class="font-bold text-slate-700 truncate">${this.escapeHtml(eq.name)}</span>
                                    <div class="flex items-center gap-1 text-[10px] font-bold shrink-0">
                                        <span class="text-slate-500">รวม ${eq.total}</span>
                                        <span class="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-700">ผ่าน ${eq.safe}</span>
                                        <span class="px-1.5 py-0.5 rounded ${eq.unsafe > 0 ? 'bg-rose-100 text-rose-700' : 'bg-slate-100 text-slate-400'}">ไม่ผ่าน ${eq.unsafe}</span>
                                    </div>
                                </div>
                                <div class="w-full h-1.5 bg-slate-200/70 rounded-full mt-1.5 overflow-hidden flex">
                                    ${eq.safe > 0 ? `<div class="h-full bg-emerald-500" style="width:${eqPassPct}%"></div>` : ''}
                                    ${eq.unsafe > 0 ? `<div class="h-full bg-rose-500" style="width:${eqFailPct}%"></div>` : ''}
                                </div>
                            </div>
                        </div>`;
                    }).join('');

                    return `
                    <div id="deptEquipCard_${rIdx}" class="p-3.5 rounded-2xl bg-slate-50/90 border ${row.unsafe > 0 ? 'border-rose-200/80' : 'border-slate-200/80'} space-y-2.5 transition">
                        <div class="flex flex-wrap items-center justify-between gap-1.5">
                            <div class="flex items-center gap-1.5 min-w-0">
                                <span class="w-6 h-6 rounded-lg ${row.unsafe > 0 ? 'bg-rose-100 text-rose-600' : 'bg-[#e6f9f2] text-[#1fa97c]'} flex items-center justify-center text-[11px] shrink-0">
                                    <i class="fa-solid fa-location-dot"></i>
                                </span>
                                <span class="text-xs sm:text-sm font-extrabold text-slate-800 truncate">${this.escapeHtml(row.dept)}</span>
                                <span class="text-[10px] text-slate-400 font-semibold shrink-0">(${row.eqList.length} อุปกรณ์)</span>
                            </div>
                            <div class="flex items-center gap-1 text-[10px] font-extrabold shrink-0">
                                <span class="px-2 py-0.5 rounded-full bg-slate-200/80 text-slate-700">รวม ${row.total}</span>
                                <span class="px-2 py-0.5 rounded-full bg-emerald-500 text-white">ผ่าน ${row.safe}</span>
                                <span class="px-2 py-0.5 rounded-full ${row.unsafe > 0 ? 'bg-rose-500 text-white' : 'bg-slate-200/70 text-slate-400'}">ไม่ผ่าน ${row.unsafe}</span>
                            </div>
                        </div>

                        <!-- Department Overall Pass/Fail Stacked Bar -->
                        <div class="w-full h-2 bg-slate-200/80 rounded-full overflow-hidden flex">
                            ${row.safe > 0 ? `<div class="h-full bg-emerald-500 transition-all duration-500" style="width:${deptPassPct}%"></div>` : ''}
                            ${row.unsafe > 0 ? `<div class="h-full bg-rose-500 transition-all duration-500" style="width:${deptFailPct}%"></div>` : ''}
                        </div>

                        <!-- Equipment Rows Inside This Area/Department -->
                        <div class="space-y-1.5 pt-0.5">
                            ${eqRowsHtml}
                        </div>
                    </div>`;
                }).join('');
            },

            setHomeMode(mode) {
                this.homeMode = mode;
                const b12 = document.getElementById('homeTab12');
                const b25 = document.getElementById('homeTab25');
                if (b12 && b25) {
                    if (mode === 'PRIMARY12') {
                        b12.className = 'px-2.5 py-1 rounded-full text-[11px] font-bold bg-[#e6f9f2] text-[#1fa97c]';
                        b25.className = 'px-2.5 py-1 rounded-full text-[11px] font-semibold bg-slate-100 text-slate-500';
                    } else {
                        b25.className = 'px-2.5 py-1 rounded-full text-[11px] font-bold bg-[#e6f9f2] text-[#1fa97c]';
                        b12.className = 'px-2.5 py-1 rounded-full text-[11px] font-semibold bg-slate-100 text-slate-500';
                    }
                }
                this.renderHomeGrid();
            },

            renderHomeGrid() {
                const grid = document.getElementById('homeEquipmentGrid');
                if (!grid) return;

                const lists = this.config.equipmentLists;

                grid.innerHTML = lists.map((l, idx) => {
                    const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];
                    const imgSrc = EQUIPMENT_IMAGES[l.listName];
                    const thumbHtml = imgSrc
                        ? `<img src="${imgSrc}" alt="${l.shortName || ''}" loading="lazy" class="w-full h-full object-contain" />`
                        : (EQUIPMENT_SVGS[l.listName] || `<div class="w-full h-full flex items-center justify-center text-2xl" style="color:${theme.text}"><i class="fa-solid ${l.icon}"></i></div>`);
                    const localItems = this.getAllItemsForListSync(l);
                    const totalN = this.sheetConnected ? localItems.length : Math.max(Number(l.itemCount) || 0, localItems.length);
                    let failN = 0;
                    localItems.forEach(it => {
                        if (this.isItemUnsafe(it, l)) failN++;
                    });
                    const safeN = Math.max(0, totalN - failN);

                    return `
                    <div onclick="app.openEquipmentModule('${l.listName.replace(/'/g, "\\'")}')"
                         class="cursor-pointer group rounded-2xl p-2 transition hover:-translate-y-0.5 flex flex-col items-center gap-1.5 border"
                         style="background-color: ${theme.bg}; border-color: ${theme.border};">
                        <div class="w-full aspect-[4/3] bg-white rounded-xl overflow-hidden p-1.5 relative flex items-center justify-center shadow-sm">
                            ${thumbHtml}
                            <span class="absolute top-1 right-1 px-1.5 py-0.5 rounded-full text-[9px] font-extrabold bg-slate-800/85 text-white" title="ตรวจทั้งหมด">${totalN}</span>
                        </div>
                        <span class="text-[11px] font-bold text-slate-700 truncate w-full text-center">${l.shortName || l.btnLabel}</span>
                        <div class="w-full flex items-center justify-center gap-1 text-[9px] font-extrabold">
                            <span class="px-1.5 py-0.5 rounded-md bg-emerald-100 text-emerald-700">ผ่าน ${safeN}</span>
                            <span class="px-1.5 py-0.5 rounded-md ${failN > 0 ? 'bg-rose-100 text-rose-700' : 'bg-white/70 text-slate-400'}">ไม่ผ่าน ${failN}</span>
                        </div>
                    </div>`;
                }).join('');
            },

            // ==================== TAB 3: MANAGE CATEGORIES ACCORDION (Screen 3 Style) ====================
            setCategoryFilter(mode) {
                this.categoryFilter = mode;
                const bPrimary = document.getElementById('catTabPrimary');
                const bAll = document.getElementById('catTabAll');
                if (mode === 'PRIMARY12') {
                    bPrimary.className = 'flex-1 py-2.5 rounded-xl text-xs font-bold soft-pill-peach transition';
                    bAll.className = 'flex-1 py-2.5 rounded-xl text-xs font-bold text-slate-500 hover:text-slate-800 transition';
                } else {
                    bAll.className = 'flex-1 py-2.5 rounded-xl text-xs font-bold soft-pill-peach transition';
                    bPrimary.className = 'flex-1 py-2.5 rounded-xl text-xs font-bold text-slate-500 hover:text-slate-800 transition';
                }
                this.renderCategoriesAccordion();
            },

            toggleCategoryCollapse(idx) {
                this.expandedCategories[idx] = !this.expandedCategories[idx];
                this.renderCategoriesAccordion();
            },

            renderCategoriesAccordion() {
                const container = document.getElementById('categoriesAccordionList');
                if (!container) return;

                const lists = this.config.equipmentLists;

                container.innerHTML = lists.map((l, idx) => {
                    const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];
                    const isOpen = !!this.expandedCategories[idx];
                    const questions = l.questions || [];
                    const localItems = this.getAllItemsForListSync(l);
                    const totalN = this.sheetConnected ? localItems.length : Math.max(Number(l.itemCount) || 0, localItems.length);
                    let failN = 0;
                    localItems.forEach(it => {
                        if (this.isItemUnsafe(it, l)) failN++;
                    });
                    const safeN = Math.max(0, totalN - failN);
                    const safeBarPct = totalN > 0 ? Math.round((safeN / totalN) * 100) : 0;
                    const failBarPct = totalN > 0 ? Math.max(0, 100 - safeBarPct) : 0;

                    const catImgSrc = EQUIPMENT_IMAGES[l.listName];
                    const catIconHtml = catImgSrc
                        ? `<img src="${catImgSrc}" alt="${l.shortName || ''}" loading="lazy" class="w-full h-full object-contain p-1 rounded-2xl bg-white" />`
                        : `<i class="fa-solid ${l.icon || 'fa-clipboard-check'}"></i>`;

                    return `
                    <div class="rounded-3xl overflow-hidden transition shadow-sm" style="background-color: ${theme.bg}; border: 1.5px solid ${theme.border};">
                        <!-- Pastel Header Bar -->
                        <div onclick="app.toggleCategoryCollapse(${idx})" class="p-4 flex items-center justify-between cursor-pointer select-none">
                            <div class="flex items-center gap-3 min-w-0 flex-1 pr-2">
                                <div class="w-11 h-11 rounded-2xl flex items-center justify-center text-base shrink-0 shadow-sm overflow-hidden"
                                     style="background-color: ${catImgSrc ? '#ffffff' : theme.iconBg}; color: ${theme.text}; border: 1px solid ${theme.border};">
                                    ${catIconHtml}
                                </div>
                                <div class="min-w-0 flex-1">
                                    <div class="flex items-center gap-1.5">
                                        <h4 class="font-extrabold text-sm truncate" style="color: ${theme.text};">${l.browseTitle}</h4>
                                        <i class="fa-solid fa-chevron-${isOpen ? 'up' : 'down'} text-[10px]" style="color: ${theme.text};"></i>
                                    </div>
                                    <div class="flex flex-wrap items-center gap-1.5 mt-1 text-[10px] font-bold">
                                        <span class="text-slate-600">ตรวจทั้งหมด ${totalN}</span>
                                        <span class="px-1.5 py-0.5 rounded-md bg-emerald-100 text-emerald-700">ผ่าน ${safeN}</span>
                                        <span class="px-1.5 py-0.5 rounded-md ${failN > 0 ? 'bg-rose-100 text-rose-700' : 'bg-white/70 text-slate-400'}">ไม่ผ่าน ${failN}</span>
                                        <span class="text-slate-400 font-medium">• ${questions.length} ข้อ</span>
                                    </div>
                                    ${totalN > 0 ? `
                                    <div class="w-full h-1.5 bg-white/80 rounded-full mt-1.5 overflow-hidden flex max-w-[220px]">
                                        ${safeN > 0 ? `<div class="h-full bg-emerald-500" style="width: ${safeBarPct}%;"></div>` : ''}
                                        ${failN > 0 ? `<div class="h-full bg-rose-500" style="width: ${failBarPct}%;"></div>` : ''}
                                    </div>` : ''}
                                </div>
                            </div>

                            <div class="flex items-center gap-1.5 shrink-0" onclick="event.stopPropagation()">
                                <button onclick="app.openEquipmentModule('${l.listName.replace(/'/g, "\\'")}')" title="ดูประวัติการตรวจ"
                                    class="w-8 h-8 rounded-xl bg-white/80 hover:bg-white flex items-center justify-center text-xs shadow-sm" style="color: ${theme.text};">
                                    <i class="fa-solid fa-list-check"></i>
                                </button>
                                <button onclick="app.startInspectForList('${l.listName.replace(/'/g, "\\'")}')" title="ตรวจอุปกรณ์นี้ทันที"
                                    class="w-8 h-8 rounded-xl bg-white hover:scale-105 flex items-center justify-center text-xs shadow-sm font-bold" style="color: ${theme.text};">
                                    <i class="fa-solid fa-plus"></i>
                                </button>
                            </div>
                        </div>

                        <!-- White Inner Sub-Card with Bullet Checklist Questions (Matches Screen 3 Restaurant/Groceries list) -->
                        ${isOpen ? `
                        <div class="px-3.5 pb-3.5">
                            <div class="bg-white rounded-2xl p-3.5 space-y-2.5 shadow-inner border border-white">
                                ${questions.map((q, qIdx) => `
                                    <div class="flex items-start justify-between gap-2.5 text-xs py-1 border-b border-slate-50 last:border-0">
                                        <div class="flex items-start gap-2">
                                            <span class="w-2 h-2 rounded-full mt-1.5 shrink-0" style="background-color: ${theme.bar};"></span>
                                            <span class="text-slate-700 font-medium leading-relaxed">${qIdx + 1}. ${q.title}</span>
                                        </div>
                                        <span class="px-2 py-0.5 rounded-md bg-slate-100 text-slate-400 text-[10px] font-semibold shrink-0">Safe/Unsafe</span>
                                    </div>
                                `).join('')}
                                <div class="pt-2 flex items-center justify-between">
                                    <button onclick="app.openManualDetail('${l.listName.replace(/'/g, "\\'")}', 'คู่มือ${l.shortName}')" class="text-[11px] font-bold text-slate-400 hover:text-slate-600">
                                        <i class="fa-regular fa-file-pdf mr-1 text-rose-400"></i>ดูคู่มือมาตรฐาน
                                    </button>
                                    <button onclick="app.startInspectForList('${l.listName.replace(/'/g, "\\'")}')" class="px-3.5 py-1.5 rounded-xl text-xs font-bold text-white shadow-sm" style="background-color: ${theme.bar};">
                                        + เริ่มตรวจเช็ค
                                    </button>
                                </div>
                            </div>
                        </div>` : ''}
                    </div>`;
                }).join('');
            },

            // ==================== TAB 4: REPORTS & BROWSE LIST (Screen 4 Style) ====================
            async openEquipmentModule(listName) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName) || this.config.equipmentLists[0];
                this.currentList = listObj;

                const sel = document.getElementById('reportEquipmentSelect');
                if (sel) sel.value = listObj.listName;

                this.switchTab('reports');
                await this.loadItemsForCurrentList(true);
            },

            async onReportEquipmentChange(listName) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName);
                if (listObj) {
                    this.currentList = listObj;
                    await this.loadItemsForCurrentList(true);
                }
            },

            openReportsWithFilter(statusFilter) {
                this.reportStatusFilter = statusFilter;
                this.setReportFilter(statusFilter);
                this.switchTab('reports');
            },

            setReportFilter(filter) {
                this.reportStatusFilter = filter;
                ['ALL', 'SAFE', 'UNSAFE'].forEach(f => {
                    const btn = document.getElementById('repFilter_' + f);
                    if (btn) {
                        btn.className = (f === filter)
                            ? 'py-2 rounded-xl bg-[#e6f9f2] text-[#1fa97c] transition font-bold'
                            : 'py-2 rounded-xl text-slate-500 hover:text-slate-800 transition font-semibold';
                    }
                });
                this.renderBrowseGallery();
            },

            async loadItemsForCurrentList(renderAfter = true) {
                const listObj = this.currentList;
                const icon = document.getElementById('browseRefreshIcon');
                if (icon) icon.classList.add('fa-spin');

                try {
                    // 1. Google Sheets (Primary Live Database)
                    if (this.hasGoogleSheetsConfigured()) {
                        const data = await this.callGoogleSheetsApi('GET', { action: 'getItems', listId: listObj.listId });
                        if (data && data.ok && Array.isArray(data.value)) {
                            this.sheetConnected = true;
                            this.currentItems = data.value;
                            listObj.itemCount = this.currentItems.length;
                            this.sheetRecordsByListId[listObj.listId] = this.currentItems;
                            localStorage.setItem(this.getLocalItemsKey(listObj.listId), JSON.stringify(this.currentItems));
                            if (renderAfter) this.renderBrowseGallery();
                            return;
                        }
                    }

                    // 2. Direct SharePoint REST (when opened as .aspx on SharePoint)
                    if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
                        const res = await fetch(`${this.config.siteUrl}/_api/web/lists(guid'${listObj.listId}')/items?$top=200&$orderby=Id desc&$expand=AttachmentFiles`, {
                            headers: { 'Accept': 'application/json;odata=nometadata' },
                            credentials: 'include'
                        });
                        if (res.ok) {
                            const data = await res.json();
                            this.currentItems = data.value || [];
                            listObj.itemCount = this.currentItems.length;
                            if (renderAfter) this.renderBrowseGallery();
                            return;
                        }
                    }

                    // 3. Power Automate Webhook
                    if (this.webhookUrl) {
                        const res = await fetch(this.webhookUrl, {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({ action: 'getItems', siteUrl: this.config.siteUrl, listId: listObj.listId })
                        });
                        if (res.ok) {
                            const data = await res.json();
                            this.currentItems = data.value || data || [];
                            if (renderAfter) this.renderBrowseGallery();
                            return;
                        }
                    }

                    // 4. Vercel API SharePoint Fallback
                    const headers = {};
                    if (this.accessToken) headers['Authorization'] = `Bearer ${this.accessToken}`;
                    const apiRes = await fetch(`/api/sharepoint?action=getItems&listId=${listObj.listId}`, { headers });
                    if (apiRes.ok) {
                        const data = await apiRes.json();
                        if (data && Array.isArray(data.value)) {
                            this.currentItems = data.value;
                            if (renderAfter) this.renderBrowseGallery();
                            return;
                        }
                    }
                } catch (e) {} finally {
                    if (icon) icon.classList.remove('fa-spin');
                }

                this.currentItems = this.getAllItemsForListSync(listObj);
                if (renderAfter) this.renderBrowseGallery();
            },

            renderBrowseGallery() {
                const listObj = this.currentList;
                if (!listObj) return;
                const mf = listObj.metaFields || {};

                document.getElementById('reportHeaderTitle').textContent = listObj.browseTitle;
                document.getElementById('reportHeaderSub').textContent = `ฐานข้อมูล SharePoint: ${listObj.listName} (${listObj.questions?.length || 0} ข้อตรวจ)`;

                // Compute summary ring gauge & department breakdown bars (Green = Pass, Red = Fail)
                const allItems = this.currentItems.length > 0 ? this.currentItems : this.getAllItemsForListSync(listObj);
                const totalItems = this.sheetConnected ? allItems.length : Math.max(Number(listObj.itemCount) || 0, allItems.length);
                let unsafeItemsCount = 0;
                const deptStats = {};

                allItems.forEach(it => {
                    const isUnsafe = this.isItemUnsafe(it, listObj);
                    if (isUnsafe) unsafeItemsCount++;
                    const d = this.readField(it, mf.department) || 'ไม่ระบุแผนก';
                    if (!deptStats[d]) deptStats[d] = { total: 0, safe: 0, fail: 0 };
                    deptStats[d].total += 1;
                    if (isUnsafe) deptStats[d].fail += 1;
                    else deptStats[d].safe += 1;
                });

                const safeItemsCount = Math.max(0, totalItems - unsafeItemsCount);
                const safePct = totalItems > 0 ? Math.round((safeItemsCount / totalItems) * 100) : 0;
                const failPct = totalItems > 0 ? Math.max(0, 100 - safePct) : 0;

                document.getElementById('repTotalText').textContent = `ทั้งหมด: ${totalItems} รายการ`;
                const safeEl = document.getElementById('repSafeText');
                if (safeEl) {
                    safeEl.innerHTML = `<span class="w-2.5 h-2.5 rounded-full bg-emerald-500 inline-block shrink-0"></span><span>ผ่าน (Safe): ${safeItemsCount} รายการ (${safePct}%)</span>`;
                }
                const unsafeEl = document.getElementById('repUnsafeText');
                if (unsafeEl) {
                    unsafeEl.innerHTML = `<span class="w-2.5 h-2.5 rounded-full bg-rose-500 inline-block shrink-0"></span><span>ไม่ผ่าน (พบเสี่ยง): ${unsafeItemsCount} รายการ (${failPct}%)</span>`;
                }

                const pctEl = document.getElementById('repGaugePercent');
                if (pctEl) pctEl.textContent = `${safePct}%`;
                const failPctEl = document.getElementById('repGaugeFailPercent');
                if (failPctEl) failPctEl.textContent = `ไม่ผ่าน ${failPct}%`;

                const circum = 251.2;
                const passCircle = document.getElementById('repGaugeCircle');
                const failCircle = document.getElementById('repGaugeFailCircle');
                if (passCircle && failCircle) {
                    if (totalItems === 0) {
                        passCircle.style.strokeDashoffset = String(circum);
                        failCircle.style.strokeDashoffset = String(circum);
                    } else {
                        // Fill full ring with Red if any fail exists, then overlay Green for Pass percentage
                        failCircle.style.strokeDashoffset = unsafeItemsCount > 0 ? '0' : String(circum);
                        passCircle.style.strokeDashoffset = String(circum - (circum * safePct) / 100);
                    }
                }

                const subEl = document.getElementById('repDeptSummarySub');
                if (subEl) {
                    const deptCountTotal = Object.keys(deptStats).length;
                    subEl.textContent = `รวม ${totalItems} รายการ จาก ${deptCountTotal} แผนก/ศูนย์ (ผ่าน ${safeItemsCount} • ไม่ผ่าน ${unsafeItemsCount})`;
                }

                // Render Stacked Green (Pass) / Red (Fail) Horizontal Bars for ALL Departments
                const deptBarsEl = document.getElementById('repDeptBars');
                if (deptBarsEl) {
                    const entries = Object.entries(deptStats).sort((a, b) => b[1].total - a[1].total);
                    const maxDeptTotal = Math.max(1, ...entries.map(([, s]) => s.total));
                    deptBarsEl.innerHTML = entries.length === 0
                        ? '<p class="text-xs text-slate-400">ยังไม่มีข้อมูลแยกแผนก</p>'
                        : entries.map(([dName, st]) => {
                            const barTotalWidth = Math.max(18, Math.round((st.total / maxDeptTotal) * 100));
                            const passShare = st.total > 0 ? Math.round((st.safe / st.total) * 100) : 0;
                            const failShare = st.total > 0 ? Math.max(0, 100 - passShare) : 0;
                            return `
                            <div class="space-y-1.5">
                                <div class="flex flex-wrap items-center justify-between gap-1 text-xs">
                                    <span class="font-bold text-slate-700 truncate">${dName}</span>
                                    <div class="flex items-center gap-1.5 text-[11px] font-bold shrink-0">
                                        <span class="text-slate-700">รวม ${st.total}</span>
                                        <span class="px-1.5 py-0.5 rounded-md bg-emerald-100 text-emerald-700">ผ่าน ${st.safe}</span>
                                        <span class="px-1.5 py-0.5 rounded-md ${st.fail > 0 ? 'bg-rose-100 text-rose-700' : 'bg-slate-100 text-slate-400'}">ไม่ผ่าน ${st.fail}</span>
                                    </div>
                                </div>
                                <div class="w-full h-3.5 rounded-full bg-slate-100 overflow-hidden p-0.5">
                                    <div class="h-full rounded-full overflow-hidden flex transition-all duration-500" style="width: ${barTotalWidth}%;">
                                        ${st.safe > 0 ? `<div class="h-full bg-emerald-500" style="width: ${passShare}%;" title="${dName} ผ่าน ${st.safe} รายการ"></div>` : ''}
                                        ${st.fail > 0 ? `<div class="h-full bg-rose-500" style="width: ${failShare}%;" title="${dName} ไม่ผ่าน ${st.fail} รายการ"></div>` : ''}
                                    </div>
                                </div>
                            </div>`;
                        }).join('');
                }

                // Filter & Sort Recent Items List
                const q = (document.getElementById('browseSearchInput')?.value || '').trim().toLowerCase();
                let items = [...allItems].filter(item => {
                    const isUnsafe = this.isItemUnsafe(item, listObj);
                    if (this.reportStatusFilter === 'SAFE' && isUnsafe) return false;
                    if (this.reportStatusFilter === 'UNSAFE' && !isUnsafe) return false;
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

                const container = document.getElementById('browseGalleryContainer');
                if (items.length === 0) {
                    container.innerHTML = `
                        <div class="py-12 text-center text-slate-400 space-y-3">
                            <div class="w-12 h-12 rounded-2xl bg-slate-100 text-slate-400 flex items-center justify-center mx-auto text-lg">
                                <i class="fa-solid fa-clipboard-list"></i>
                            </div>
                            <p class="text-xs font-medium">ไม่พบรายการตรวจในตัวกรองนี้</p>
                            <button onclick="app.openNewForm()" class="soft-pill-mint px-4 py-2 rounded-xl text-xs font-bold">
                                + บันทึกการตรวจใหม่
                            </button>
                        </div>`;
                    return;
                }

                container.innerHTML = items.map((item, idx) => {
                    const itemId = String(item.RecordID || item.ID || item.Id || (idx + 1));
                    const safeItemId = itemId.replace(/'/g, "\\'");
                    const rawDate = this.readField(item, mf.date) || item.Created;
                    const dateStr = rawDate ? new Date(rawDate).toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: 'numeric' }) : '-';
                    const dept = this.readField(item, mf.department) || 'ไม่ระบุแผนก';
                    const inspector = this.readField(item, mf.inspector) || '';
                    const isUnsafe = this.isItemUnsafe(item, listObj);
                    const theme = isUnsafe ? PASTEL_THEMES[4] : PASTEL_THEMES[idx % PASTEL_THEMES.length];

                    return `
                    <div onclick="app.openDetailView('${safeItemId}')"
                         class="p-3.5 rounded-2xl bg-white hover:bg-slate-50/80 border border-slate-100 shadow-sm cursor-pointer flex items-center justify-between gap-3 transition">
                        <div class="flex items-center gap-3.5 min-w-0">
                            <div class="w-11 h-11 rounded-2xl flex items-center justify-center text-base shrink-0"
                                 style="background-color: ${theme.bg}; color: ${theme.text};">
                                <i class="fa-solid ${isUnsafe ? 'fa-triangle-exclamation' : (listObj.icon || 'fa-circle-check')}"></i>
                            </div>
                            <div class="min-w-0">
                                <div class="flex items-center gap-2">
                                    <h4 class="text-sm font-extrabold text-slate-800 truncate">${item.Title || '-'}</h4>
                                    <span class="text-[11px] font-semibold text-slate-500 truncate">• ${dept}</span>
                                </div>
                                <p class="text-[11px] text-slate-400 mt-0.5 truncate">
                                    <i class="fa-regular fa-calendar mr-1"></i>${dateStr} ${inspector ? '• ' + inspector : ''}
                                </p>
                            </div>
                        </div>
                        <div class="flex items-center gap-2 shrink-0">
                            <span class="px-2.5 py-1 rounded-full text-[11px] font-extrabold ${isUnsafe ? 'bg-[#fdeef1] text-[#d14764]' : 'bg-[#e6f9f2] text-[#1fa97c]'}">
                                ${isUnsafe ? 'พบความเสี่ยง' : 'Safe (ผ่าน)'}
                            </span>
                            <i class="fa-solid fa-chevron-right text-slate-300 text-xs"></i>
                        </div>
                    </div>`;
                }).join('');
            },

            // ==================== TAB 2: ADD / EDIT INSPECTION FORM (Screen 2 Style) ====================
            startQuickInspect() {
                this.startInspectForList(this.currentList ? this.currentList.listName : this.config.equipmentLists[0].listName);
            },

            startInspectForList(listName) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName) || this.config.equipmentLists[0];
                this.currentList = listObj;
                this.openNewForm();
            },

            openNewForm() {
                this.isEditMode = false;
                this.selectedItem = null;
                this.formPhotos = {};
                this.formAnswers = {};
                this.renderFormScreen(null);
                this.switchTab('inspect');
            },

            openEditForm() {
                this.isEditMode = true;
                this.formPhotos = {};
                this.formAnswers = {};
                this.renderFormScreen(this.selectedItem);
                this.switchTab('inspect');
            },

            cancelForm() {
                this.switchTab(this.isEditMode ? 'detail' : 'dashboard');
            },

            appendCodePrefix(prefix) {
                const input = document.getElementById('pa_Title');
                if (!input) return;
                if (prefix === '001') {
                    input.value = (input.value || 'ML3-') + '001';
                } else {
                    input.value = prefix;
                }
                input.focus();
            },

            selectFormEquipment(listName) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName);
                if (!listObj) return;
                this.currentList = listObj;
                this.renderFormScreen(this.isEditMode ? this.selectedItem : null);
            },

            setQuestionAnswer(internalName, choice) {
                this.formAnswers[internalName] = choice;
                const hiddenSel = document.getElementById('pa_q_' + internalName);
                if (hiddenSel) hiddenSel.value = choice;

                // Update pill visual classes
                ['Safe', 'Unsafe', 'N/A'].forEach(c => {
                    const key = c === 'N/A' ? 'NA' : c;
                    const btn = document.getElementById(`pill_${internalName}_${key}`);
                    if (btn) {
                        btn.className = 'ans-pill flex-1 py-2 px-3 rounded-xl text-xs font-semibold flex items-center justify-center gap-1.5 ' +
                            (c === choice ? `selected-${key}` : '');
                    }
                });

                this.autoUpdateOverallResult();
            },

            markAllQuestionsSafe() {
                (this.currentList.questions || []).forEach(q => {
                    this.setQuestionAnswer(q.internalName, 'Safe');
                });
                this.toast('เลือก Safe (ปกติ) ครบทุกข้อแล้ว', 'success');
            },

            renderFormScreen(item) {
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const depts = mf.departmentChoices || this.config.defaultDepartments || [];
                const inspectors = mf.inspectorChoices || this.config.defaultInspectors || [];

                document.getElementById('formHeaderTitle').textContent = this.isEditMode
                    ? `แก้ไข: ${listObj.browseTitle}`
                    : listObj.browseTitle;
                document.getElementById('formListBadge').textContent = listObj.shortName || listObj.btnLabel;

                // 1. Render Circular Equipment Avatars Selector (Like Dad / Mom / Child in Screen 2)
                const avatarsEl = document.getElementById('formEquipmentAvatars');
                if (avatarsEl) {
                    avatarsEl.innerHTML = this.config.equipmentLists.map((l, idx) => {
                        const active = l.listName === listObj.listName;
                        const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];
                        const fImg = EQUIPMENT_IMAGES[l.listName];
                        return `
                        <button type="button" onclick="app.selectFormEquipment('${l.listName.replace(/'/g, "\\'")}')"
                                class="flex flex-col items-center gap-1.5 shrink-0 group">
                            <div class="w-14 h-14 rounded-full flex items-center justify-center text-lg relative transition ${active ? 'ring-3 ring-[#2cb687] scale-105 shadow-md' : 'opacity-85 hover:opacity-100'}"
                                 style="background-color: ${fImg ? '#ffffff' : theme.bg}; color: ${theme.text}; border: 2px solid ${active ? '#2cb687' : theme.border};">
                                ${fImg
                                    ? `<img src="${fImg}" alt="${l.shortName || ''}" loading="lazy" class="w-full h-full object-contain p-1.5 rounded-full" />`
                                    : `<i class="fa-solid ${l.icon || 'fa-screwdriver-wrench'}"></i>`}
                                ${active ? '<span class="w-5 h-5 rounded-full bg-[#2cb687] text-white text-[10px] flex items-center justify-center absolute -bottom-0.5 -right-0.5 shadow"><i class="fa-solid fa-check"></i></span>' : ''}
                            </div>
                            <span class="text-[11px] ${active ? 'font-extrabold text-slate-800' : 'font-medium text-slate-400'} max-w-[72px] truncate">${l.shortName || l.btnLabel}</span>
                        </button>`;
                    }).join('');
                }

                // 2. Populate Equipment Code
                const titleVal = item ? (item.Title || '') : '';
                const titleInput = document.getElementById('pa_Title');
                if (titleInput) titleInput.value = titleVal;

                const deptVal = item ? (this.readField(item, mf.department) || '') : '';
                const contractorVal = item ? (this.readField(item, mf.contractor) || '') : '';
                const rawDate = item ? (this.readField(item, mf.date)) : new Date().toISOString();
                const dateVal = rawDate ? new Date(rawDate).toISOString().split('T')[0] : new Date().toISOString().split('T')[0];
                const remarkVal = item ? (this.readField(item, mf.remark) || '') : '';
                const resultVal = item ? (this.readField(item, mf.result) || 'ผ่าน') : 'ผ่าน';
                const inspectorVal = item ? (this.readField(item, mf.inspector) || '') : '';
                const completedRaw = item ? this.readField(item, mf.completedDate) : null;
                const completedVal = completedRaw ? new Date(completedRaw).toISOString().split('T')[0] : '';

                // 3. Render Meta Fields (Department + Quick Department Chips + Date + Inspector)
                const quickDepts = ['Milling 2', 'Milling 3', 'Boiler 2', 'Boiler 3', 'Maintenance', 'ผู้รับเหมา'];
                document.getElementById('formMetaFieldsContainer').innerHTML = `
                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <div>
                            <label class="block text-xs font-bold text-slate-600 mb-1.5">แผนก / พื้นที่ใช้งาน (${mf.department || 'Department'})</label>
                            <select id="pa_Department" required class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs font-semibold text-slate-800 outline-none focus:border-[#38c998]">
                                <option value="">-- เลือกแผนก --</option>
                                ${depts.map(d => `<option value="${d}" ${d === deptVal ? 'selected' : ''}>${d}</option>`).join('')}
                            </select>
                        </div>
                        <div>
                            <label class="block text-xs font-bold text-slate-600 mb-1.5">วันที่ตรวจ (Inspection Date)</label>
                            <input type="date" id="pa_InspectionDate" value="${dateVal}" required
                                class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs font-semibold text-slate-800 outline-none focus:border-[#38c998]" />
                        </div>
                    </div>

                    <!-- Quick Department Subcategory Chips (Matches Restaurant / Groceries / Delivery chips in Screen 2) -->
                    <div class="flex items-center gap-1.5 flex-wrap">
                        <span class="text-[10px] font-bold text-slate-400 mr-1">เลือกด่วน:</span>
                        ${quickDepts.map((qd, i) => `
                            <button type="button" onclick="document.getElementById('pa_Department').value='${qd}'"
                                class="px-2.5 py-1 rounded-full text-[11px] font-semibold transition hover:opacity-90"
                                style="background-color: ${PASTEL_THEMES[i % PASTEL_THEMES.length].bg}; color: ${PASTEL_THEMES[i % PASTEL_THEMES.length].text};">
                                ${qd}
                            </button>
                        `).join('')}
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <div>
                            <label class="block text-xs font-bold text-slate-600 mb-1.5">ผู้ตรวจสอบ (Inspector Name)</label>
                            <select id="pa_InspectorName" required class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs font-semibold text-slate-800 outline-none focus:border-[#38c998]">
                                <option value="">-- เลือกชื่อผู้ตรวจ --</option>
                                ${inspectors.map(ins => `<option value="${ins}" ${ins === inspectorVal ? 'selected' : ''}>${ins}</option>`).join('')}
                            </select>
                        </div>
                        <div>
                            <label class="block text-xs font-bold text-slate-600 mb-1.5">ชื่อบริษัท (กรณีผู้รับเหมา)</label>
                            <input type="text" id="pa_Contractor" value="${contractorVal.replace(/"/g, '&quot;')}" placeholder="ระบุชื่อบริษัทผู้รับเหมา (ถ้ามี)"
                                class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs text-slate-800 outline-none focus:border-[#38c998]" />
                        </div>
                    </div>
                `;

                // 4. Render Checklist Questions with Pill Buttons & Rounded Blue Camera Upload Button (Matches Screen 2 Details Section)
                let qHtml = '';
                (listObj.questions || []).forEach((q, idx) => {
                    const curAns = item ? (this.readField(item, q.internalName) || 'Safe') : 'Safe';
                    this.formAnswers[q.internalName] = curAns;
                    const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];

                    qHtml += `
                    <div class="p-4 rounded-2xl bg-[#f8fafc] border border-slate-200/80 space-y-3">
                        <div class="flex items-start justify-between gap-3">
                            <div class="flex items-start gap-2.5">
                                <span class="w-6 h-6 rounded-lg flex items-center justify-center text-xs font-extrabold shrink-0 mt-0.5"
                                      style="background-color: ${theme.bg}; color: ${theme.text};">${idx + 1}</span>
                                <div class="space-y-1">
                                    <label class="text-xs sm:text-sm font-bold text-slate-800 leading-relaxed block">${q.title}</label>
                                    <div id="ai_note_${q.internalName}" class="hidden text-[11px] rounded-xl px-2.5 py-1.5 leading-relaxed"></div>
                                </div>
                            </div>
                        </div>

                        <select id="pa_q_${q.internalName}" class="hidden">
                            <option value="Safe" ${curAns === 'Safe' ? 'selected' : ''}>Safe</option>
                            <option value="Unsafe" ${curAns === 'Unsafe' ? 'selected' : ''}>Unsafe</option>
                            <option value="N/A" ${curAns === 'N/A' ? 'selected' : ''}>N/A</option>
                        </select>

                        <div class="flex items-center gap-2">
                            <button type="button" id="pill_${q.internalName}_Safe" onclick="app.setQuestionAnswer('${q.internalName}', 'Safe')"
                                class="ans-pill flex-1 py-2 px-3 rounded-xl text-xs font-semibold flex items-center justify-center gap-1.5 ${curAns === 'Safe' ? 'selected-Safe' : ''}">
                                <i class="fa-solid fa-circle-check"></i> Safe (ปกติ)
                            </button>
                            <button type="button" id="pill_${q.internalName}_Unsafe" onclick="app.setQuestionAnswer('${q.internalName}', 'Unsafe')"
                                class="ans-pill flex-1 py-2 px-3 rounded-xl text-xs font-semibold flex items-center justify-center gap-1.5 ${curAns === 'Unsafe' ? 'selected-Unsafe' : ''}">
                                <i class="fa-solid fa-triangle-exclamation"></i> Unsafe (เสี่ยง)
                            </button>
                            <button type="button" id="pill_${q.internalName}_NA" onclick="app.setQuestionAnswer('${q.internalName}', 'N/A')"
                                class="ans-pill py-2 px-3 rounded-xl text-xs font-semibold flex items-center justify-center ${curAns === 'N/A' ? 'selected-NA' : ''}">
                                N/A
                            </button>

                            ${q.photoField ? `
                            <label title="${q.photoLabel || 'แนบรูปภาพประกอบ'}" class="w-10 h-10 rounded-xl bg-[#eaf5fc] hover:bg-sky-200 text-[#4ea8de] flex items-center justify-center cursor-pointer shrink-0 transition shadow-sm">
                                <input type="file" accept="image/*" class="hidden" onchange="app.handlePhotoUpload('${q.photoField}', this)" />
                                <i class="fa-solid fa-camera text-sm"></i>
                            </label>` : ''}
                        </div>

                        ${q.photoField ? `
                        <div id="wrap_preview_${q.photoField}" class="hidden pt-1">
                            <img id="preview_${q.photoField}" class="w-32 h-24 object-cover rounded-xl border border-slate-200 shadow-sm" />
                        </div>` : ''}
                    </div>`;
                });

                const resChoices = mf.resultChoices || ['ผ่าน', 'ไม่ผ่าน'];
                qHtml += `
                    <div class="p-4 rounded-2xl bg-white border border-slate-200 space-y-3.5">
                        <div class="flex items-start gap-2.5">
                            <div class="flex-1">
                                <label class="block text-xs font-bold text-slate-600 mb-1">ข้อเสนอแนะแก้ไขปรับปรุง (Notes / Action)</label>
                                <textarea id="pa_Remark" rows="2" placeholder="ระบุรายละเอียดความเสี่ยงหรือการแก้ไข..."
                                    class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs text-slate-800 outline-none focus:border-[#38c998]">${remarkVal}</textarea>
                            </div>
                            <!-- Blue Rounded Square Camera Button like Screen 2 Details Section -->
                            <label title="แนบรูปหลังแก้ไข (Photo After)" class="mt-5 w-12 h-12 rounded-2xl bg-[#4ea8de] hover:bg-sky-500 text-white flex flex-col items-center justify-center cursor-pointer shrink-0 shadow-md transition">
                                <input type="file" accept="image/*" class="hidden" onchange="app.handlePhotoUpload('Photo_After1', this)" />
                                <i class="fa-solid fa-camera text-base"></i>
                            </label>
                        </div>
                        <div id="wrap_preview_Photo_After1" class="hidden">
                            <img id="preview_Photo_After1" class="w-32 h-24 object-cover rounded-xl border border-slate-200" />
                        </div>

                        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                            <div>
                                <label class="block text-xs font-bold text-slate-600 mb-1">สรุปผลตรวจ (Overall Result)</label>
                                <select id="pa_Result" class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs font-extrabold text-slate-800 outline-none">
                                    ${resChoices.map(rc => `<option value="${rc}" ${rc === resultVal ? 'selected' : ''}>${rc}</option>`).join('')}
                                </select>
                            </div>
                            <div>
                                <label class="block text-xs font-bold text-slate-600 mb-1">วันที่ดำเนินการแก้ไขเสร็จสิ้น</label>
                                <input type="date" id="pa_CompletedDate" value="${completedVal}"
                                    class="w-full px-3.5 py-2.5 rounded-2xl bg-slate-50 border border-slate-200 text-xs text-slate-800 outline-none" />
                            </div>
                        </div>
                    </div>
                `;

                document.getElementById('formFieldsContainer').innerHTML = qHtml;

                // Reset AI inspection widget state for the currently selected equipment & load learned KSP rules
                this.resetAiWidgetForCurrentList();
            },

            // ==================== AI VISION INSPECTION & SELF-LEARNING LOOP ====================
            async checkAiStatus() {
                const badge = document.getElementById('modalAiStatusBadge');
                try {
                    const res = await fetch('/api/ai-inspect?action=status');
                    if (res.ok) {
                        const data = await res.json();
                        if (data.serverConfigured) {
                            this.serverHasGeminiKey = true;
                            if (badge) badge.textContent = `พร้อมใช้งาน (${data.model || 'Gemini'})`;
                            return;
                        }
                    }
                } catch (e) {}

                if (badge) {
                    badge.textContent = this.geminiApiKey ? 'พร้อมใช้งาน (Key ในเครื่อง)' : 'รอใส่ API Key';
                }
            },

            saveGeminiApiKey() {
                const val = document.getElementById('geminiApiKeyInput')?.value.trim() || '';
                this.geminiApiKey = val;
                if (val) {
                    localStorage.setItem('ksp_gemini_api_key', val);
                    this.toast('บันทึก Gemini API Key เรียบร้อยแล้ว พร้อมให้ AI ตรวจภาพ!', 'success');
                } else {
                    localStorage.removeItem('ksp_gemini_api_key');
                    this.toast('ล้าง Gemini API Key ในเครื่องแล้ว', 'info');
                }
                this.checkAiStatus();
            },

            getLocalAiKb(listId) {
                try {
                    const all = JSON.parse(localStorage.getItem('ksp_ai_kb_local') || '{}');
                    return all[listId] || [];
                } catch (e) {
                    return [];
                }
            },

            saveLocalAiKb(listId, entries) {
                try {
                    const all = JSON.parse(localStorage.getItem('ksp_ai_kb_local') || '{}');
                    const cur = all[listId] || [];
                    all[listId] = [...entries, ...cur].slice(0, 20);
                    localStorage.setItem('ksp_ai_kb_local', JSON.stringify(all));
                } catch (e) {}
            },

            async loadAiKnowledgeForList(listId) {
                const localKb = this.getLocalAiKb(listId);
                let combined = [...localKb];
                if (this.hasGoogleSheetsConfigured()) {
                    try {
                        const data = await this.callGoogleSheetsApi('GET', { action: 'GET_AI_KB', listId });
                        if (data && data.ok && Array.isArray(data.knowledge)) {
                            combined = data.knowledge;
                        }
                    } catch (e) {}
                }
                this.aiKnowledgeCache[listId] = combined;
                const badge = document.getElementById('aiKbBadge');
                if (badge) badge.textContent = `เรียนรู้แล้ว ${combined.length} เคส`;
                return combined;
            },

            resetAiWidgetForCurrentList() {
                this.aiPhotos = [];
                this.aiLastAnalysis = null;
                const preview = document.getElementById('aiPhotoPreviewList');
                if (preview) {
                    preview.innerHTML = '';
                    preview.classList.add('hidden');
                }
                const banner = document.getElementById('aiResultBanner');
                if (banner) {
                    banner.innerHTML = '';
                    banner.classList.add('hidden');
                }
                const btn = document.getElementById('btnRunAiInspect');
                if (btn) btn.disabled = true;

                if (this.currentList) {
                    this.loadAiKnowledgeForList(this.currentList.listId);
                }
            },

            async handleAiPhotosSelected(inputEl) {
                const files = Array.from(inputEl.files || []);
                if (files.length === 0) return;

                for (const file of files) {
                    if (this.aiPhotos.length >= 4) break;
                    try {
                        const dataUrl = await this.compressImageToDataUrl(file, 1024, 0.78);
                        this.aiPhotos.push(dataUrl);
                    } catch (e) {}
                }
                inputEl.value = '';
                this.renderAiPhotosPreview();
            },

            removeAiPhoto(idx) {
                this.aiPhotos.splice(idx, 1);
                this.renderAiPhotosPreview();
            },

            renderAiPhotosPreview() {
                const preview = document.getElementById('aiPhotoPreviewList');
                const btn = document.getElementById('btnRunAiInspect');
                if (!preview) return;

                if (this.aiPhotos.length === 0) {
                    preview.innerHTML = '';
                    preview.classList.add('hidden');
                    if (btn) btn.disabled = true;
                    return;
                }

                preview.classList.remove('hidden');
                if (btn) btn.disabled = false;

                preview.innerHTML = this.aiPhotos.map((src, i) => `
                    <div class="relative shrink-0">
                        <img src="${src}" class="w-20 h-20 object-cover rounded-2xl border-2 border-purple-200 shadow-sm" />
                        <button type="button" onclick="app.removeAiPhoto(${i})"
                            class="w-5 h-5 rounded-full bg-rose-500 text-white text-[10px] flex items-center justify-center absolute -top-1.5 -right-1.5 shadow">
                            <i class="fa-solid fa-xmark"></i>
                        </button>
                    </div>
                `).join('');
            },

            async runAiInspection() {
                if (this.aiPhotos.length === 0) {
                    this.toast('กรุณาถ่ายหรืออัปโหลดรูปภาพอุปกรณ์ก่อน', 'warning');
                    return;
                }
                if (!this.serverHasGeminiKey && !this.geminiApiKey) {
                    this.toast('กรุณาใส่ Gemini API Key ในหน้าตั้งค่าก่อนใช้งาน AI', 'warning');
                    this.openAuthModal();
                    return;
                }

                const listObj = this.currentList;
                const btn = document.getElementById('btnRunAiInspect');
                const btnText = document.getElementById('btnRunAiInspectText');
                const banner = document.getElementById('aiResultBanner');

                if (btn) btn.disabled = true;
                if (btnText) btnText.textContent = 'AI กำลังสแกนรูปภาพและเทียบเกณฑ์เช็คลิสต์...';

                try {
                    const kbCases = this.aiKnowledgeCache[listObj.listId] || await this.loadAiKnowledgeForList(listObj.listId);

                    const res = await fetch('/api/ai-inspect', {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json',
                            ...(this.geminiApiKey ? { 'x-gemini-api-key': this.geminiApiKey } : {})
                        },
                        body: JSON.stringify({
                            equipmentName: listObj.browseTitle || listObj.listName,
                            questions: (listObj.questions || []).map(q => ({
                                internalName: q.internalName,
                                title: q.title
                            })),
                            images: this.aiPhotos,
                            knowledgeCases: kbCases.slice(0, 12)
                        })
                    });

                    const data = await res.json();
                    if (!res.ok || !data.ok || !data.analysis) {
                        throw new Error(data.message || data.error || 'AI ไม่สามารถวิเคราะห์ภาพได้');
                    }

                    const analysis = data.analysis;
                    this.aiLastAnalysis = analysis;

                    // 1. Auto-fill detected equipment code (OCR) if Title box is currently empty
                    const titleInput = document.getElementById('pa_Title');
                    if (analysis.detectedCode && titleInput && !titleInput.value.trim()) {
                        titleInput.value = analysis.detectedCode;
                    }

                    // 2. Auto-attach first AI photo into first checklist photo slot so it gets uploaded to Google Drive too
                    const firstPhotoField = (listObj.questions || []).find(q => q.photoField)?.photoField;
                    if (firstPhotoField && !this.formPhotos[firstPhotoField] && this.aiPhotos[0]) {
                        this.formPhotos[firstPhotoField] = this.aiPhotos[0];
                        const img = document.getElementById('preview_' + firstPhotoField);
                        const wrap = document.getElementById('wrap_preview_' + firstPhotoField);
                        if (img) { img.src = this.aiPhotos[0]; img.classList.remove('hidden'); }
                        if (wrap) wrap.classList.remove('hidden');
                    }

                    // 3. Apply per-question AI answers & display visual reason badges
                    let unsafeByAi = 0;
                    let manualCheckCount = 0;
                    const aiItems = Array.isArray(analysis.items) ? analysis.items : [];
                    aiItems.forEach(aiItem => {
                        const qKey = aiItem.internalName;
                        const ans = ['Safe', 'Unsafe', 'N/A'].includes(aiItem.answer) ? aiItem.answer : 'Safe';
                        this.setQuestionAnswer(qKey, ans);
                        if (ans === 'Unsafe') unsafeByAi++;
                        if (aiItem.needsManualCheck) manualCheckCount++;

                        const noteEl = document.getElementById('ai_note_' + qKey);
                        if (noteEl) {
                            const conf = aiItem.confidence ? ` (${aiItem.confidence}%)` : '';
                            if (aiItem.needsManualCheck) {
                                noteEl.className = 'text-[11px] rounded-xl px-2.5 py-1.5 leading-relaxed bg-amber-50 border border-amber-200 text-amber-800';
                                noteEl.innerHTML = `<i class="fa-solid fa-hand-pointer mr-1"></i><strong>AI แนะนำตรวจหน้างานเพิ่ม:</strong> ${aiItem.reason || 'ไม่สามารถตรวจสอบจากภาพนิ่งได้'}`;
                            } else if (ans === 'Unsafe') {
                                noteEl.className = 'text-[11px] rounded-xl px-2.5 py-1.5 leading-relaxed bg-rose-50 border border-rose-200 text-rose-700';
                                noteEl.innerHTML = `<i class="fa-solid fa-robot mr-1"></i><strong>AI พบความเสี่ยง${conf}:</strong> ${aiItem.reason || '-'}`;
                            } else {
                                noteEl.className = 'text-[11px] rounded-xl px-2.5 py-1.5 leading-relaxed bg-purple-50 border border-purple-200 text-purple-800';
                                noteEl.innerHTML = `<i class="fa-solid fa-robot mr-1"></i><strong>AI ประเมินปกติ${conf}:</strong> ${aiItem.reason || '-'}`;
                            }
                            noteEl.classList.remove('hidden');
                        }
                    });

                    // 4. Fill recommended action into Remark box if empty or append AI summary
                    const remarkEl = document.getElementById('pa_Remark');
                    if (remarkEl && analysis.recommendedAction && !remarkEl.value.trim()) {
                        remarkEl.value = `[AI] ${analysis.recommendedAction}`;
                    }

                    // 5. Render AI Summary Banner
                    if (banner) {
                        const isRisk = unsafeByAi > 0 || analysis.overallResult === 'ไม่ผ่าน';
                        const mismatchWarn = analysis.matchesSelectedEquipment === false
                            ? `<div class="p-2 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 font-bold"><i class="fa-solid fa-triangle-exclamation mr-1"></i>ภาพที่อัปโหลดดูเหมือน "${analysis.detectedEquipment || 'อุปกรณ์อื่น'}" ไม่ตรงกับหมวดที่เลือก (${listObj.shortName})</div>`
                            : '';
                        banner.innerHTML = `
                            ${mismatchWarn}
                            <div class="flex items-center justify-between gap-2">
                                <span class="font-extrabold text-slate-800 flex items-center gap-1.5">
                                    <i class="fa-solid fa-sparkles text-purple-600"></i>
                                    ผลวิเคราะห์ AI: ${analysis.detectedEquipment || listObj.shortName}
                                </span>
                                <span class="px-2.5 py-0.5 rounded-full text-[11px] font-extrabold ${isRisk ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">
                                    ${isRisk ? `พบจุดเสี่ยง ${unsafeByAi} ข้อ` : 'เบื้องต้นปกติ (Safe)'}
                                </span>
                            </div>
                            <p class="text-slate-600 leading-relaxed">${analysis.summary || ''}</p>
                            ${manualCheckCount > 0 ? `<p class="text-[11px] text-amber-700 font-semibold"><i class="fa-solid fa-circle-info mr-1"></i>มี ${manualCheckCount} ข้อที่ต้องทดสอบด้วยตนเองหน้างาน กรุณาตรวจทานก่อนกดบันทึก</p>` : ''}
                            <p class="text-[10px] text-purple-600 font-semibold"><i class="fa-solid fa-brain mr-1"></i>หากคุณแก้ไขคำตอบของ AI แล้วกดบันทึก ระบบจะจดจำเคสนี้ลง AI_Knowledge_Base เพื่อให้ AI ฉลาดขึ้นในครั้งถัดไป!</p>
                        `;
                        banner.classList.remove('hidden');
                    }

                    this.toast('AI วิเคราะห์ภาพและเติมเช็คลิสต์ให้แล้ว กรุณาตรวจทานและกดบันทึก', 'success');
                } catch (err) {
                    this.toast('AI Error: ' + err.message, 'error');
                } finally {
                    if (btn) btn.disabled = false;
                    if (btnText) btnText.textContent = 'วิเคราะห์ภาพใหม่อีกครั้งด้วย AI';
                }
            },

            async sendAiCorrectionFeedback(listObj, finalAnswersObj, inspectorVal, remarkVal, recordId) {
                if (!this.aiLastAnalysis || !Array.isArray(this.aiLastAnalysis.items)) return;
                const entries = [];
                this.aiLastAnalysis.items.forEach(aiItem => {
                    const humanAns = finalAnswersObj[aiItem.internalName];
                    if (!humanAns) return;
                    // บันทึกเคสที่คนแก้ผลของ AI (หรือทุกเคสที่ AI มั่นใจน้อยกว่า 75% เพื่อสอน AI)
                    const wasCorrected = String(aiItem.answer) !== String(humanAns);
                    if (wasCorrected) {
                        const qObj = (listObj.questions || []).find(q => q.internalName === aiItem.internalName);
                        entries.push({
                            listId: listObj.listId,
                            equipmentName: listObj.shortName || listObj.browseTitle,
                            questionKey: aiItem.internalName,
                            questionTitle: qObj ? qObj.title : aiItem.internalName,
                            aiAnswer: aiItem.answer,
                            humanAnswer: humanAns,
                            reason: remarkVal || `เจ้าหน้าที่ปรับผลจาก ${aiItem.answer} เป็น ${humanAns}`,
                            inspectorName: inspectorVal,
                            recordId: String(recordId || '')
                        });
                    }
                });

                if (entries.length === 0) return;

                // บันทึกลง Local Cache ทันทีและส่งเข้าแท็บ AI_Knowledge_Base ใน Google Sheet
                this.saveLocalAiKb(listObj.listId, entries);
                if (this.hasGoogleSheetsConfigured()) {
                    try {
                        await this.callGoogleSheetsApi('POST', null, {
                            action: 'SAVE_AI_FEEDBACK',
                            entries
                        });
                    } catch (e) {}
                }
            },

            compressImageToDataUrl(file, maxDim = 1280, quality = 0.72) {
                return new Promise((resolve, reject) => {
                    const reader = new FileReader();
                    reader.onload = e => {
                        const img = new Image();
                        img.onload = () => {
                            let w = img.width;
                            let h = img.height;
                            if (w > maxDim || h > maxDim) {
                                if (w > h) {
                                    h = Math.round((h * maxDim) / w);
                                    w = maxDim;
                                } else {
                                    w = Math.round((w * maxDim) / h);
                                    h = maxDim;
                                }
                            }
                            const canvas = document.createElement('canvas');
                            canvas.width = w;
                            canvas.height = h;
                            const ctx = canvas.getContext('2d');
                            ctx.drawImage(img, 0, 0, w, h);
                            resolve(canvas.toDataURL('image/jpeg', quality));
                        };
                        img.onerror = () => resolve(e.target.result);
                        img.src = e.target.result;
                    };
                    reader.onerror = reject;
                    reader.readAsDataURL(file);
                });
            },

            async handlePhotoUpload(fieldKey, inputEl) {
                const file = inputEl.files?.[0];
                if (!file) return;
                try {
                    const dataUrl = await this.compressImageToDataUrl(file, 1280, 0.72);
                    this.formPhotos[fieldKey] = dataUrl;
                    const img = document.getElementById('preview_' + fieldKey);
                    const wrap = document.getElementById('wrap_preview_' + fieldKey);
                    if (img) {
                        img.src = dataUrl;
                        img.classList.remove('hidden');
                    }
                    if (wrap) wrap.classList.remove('hidden');
                    this.toast('ย่อขนาดและแนบรูปภาพเรียบร้อยแล้ว (พร้อมส่งขึ้น Google Drive)', 'success');
                } catch (err) {
                    this.toast('ไม่สามารถอ่านไฟล์รูปภาพได้', 'error');
                }
            },

            autoUpdateOverallResult() {
                const listObj = this.currentList;
                let hasUnsafe = false;
                (listObj.questions || []).forEach(q => {
                    const val = document.getElementById('pa_q_' + q.internalName)?.value;
                    if (val === 'Unsafe' || val === 'ไม่ผ่าน' || val === 'ผิดปกติ') hasUnsafe = true;
                });
                const resSel = document.getElementById('pa_Result');
                if (resSel) {
                    resSel.value = hasUnsafe ? 'ไม่ผ่าน' : 'ผ่าน';
                }
            },

            submitAndAddAnother() {
                this.addAnotherAfterSave = true;
                const form = document.getElementById('paEditForm');
                if (form) form.requestSubmit();
            },

            async submitForm(event) {
                event.preventDefault();
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const submitBtn = document.getElementById('formSubmitBtn');
                const originalBtnHtml = submitBtn ? submitBtn.innerHTML : '';
                if (submitBtn) {
                    submitBtn.disabled = true;
                    submitBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i><span>กำลังบันทึกข้อมูลและรูปภาพ...</span>';
                }

                const titleVal = document.getElementById('pa_Title')?.value.trim() || '';
                const deptVal = document.getElementById('pa_Department')?.value || '';
                const contractorVal = document.getElementById('pa_Contractor')?.value.trim() || '';
                const dateRaw = document.getElementById('pa_InspectionDate')?.value;
                const dateIso = dateRaw ? new Date(dateRaw).toISOString() : new Date().toISOString();
                const remarkVal = document.getElementById('pa_Remark')?.value.trim() || '';
                const resultVal = document.getElementById('pa_Result')?.value || 'ผ่าน';
                const inspectorVal = document.getElementById('pa_InspectorName')?.value || '';
                const completedRaw = document.getElementById('pa_CompletedDate')?.value;
                const completedIso = completedRaw ? new Date(completedRaw).toISOString() : '';

                const payload = { Title: titleVal };
                if (mf.department) payload[this.ODataKey(mf.department)] = deptVal || null;
                if (mf.contractor) payload[this.ODataKey(mf.contractor)] = contractorVal || null;
                if (mf.date) payload[this.ODataKey(mf.date)] = dateIso;
                if (mf.remark) payload[this.ODataKey(mf.remark)] = remarkVal || null;
                if (mf.result) payload[this.ODataKey(mf.result)] = resultVal || null;
                if (mf.inspector) payload[this.ODataKey(mf.inspector)] = inspectorVal || null;
                if (mf.completedDate) payload[this.ODataKey(mf.completedDate)] = completedIso || null;

                const answersObj = {};
                (listObj.questions || []).forEach(q => {
                    const val = document.getElementById('pa_q_' + q.internalName)?.value || 'Safe';
                    payload[this.ODataKey(q.internalName)] = val;
                    answersObj[q.internalName] = val;
                });

                // ผสานรูปเดิมที่เคยบันทึกไว้ (กรณีแก้ไข) + รูปใหม่ที่เพิ่งอัปโหลด
                const mergedPhotos = {};
                if (this.isEditMode && this.selectedItem) {
                    (listObj.questions || []).forEach(q => {
                        if (q.photoField) {
                            const oldPhoto = this.readField(this.selectedItem, q.photoField);
                            if (oldPhoto && typeof oldPhoto === 'string' && oldPhoto.startsWith('http')) {
                                mergedPhotos[q.photoField] = oldPhoto;
                            }
                        }
                    });
                    ['Photo_After1', 'Photo_After2'].forEach(pf => {
                        const oldP = this.readField(this.selectedItem, pf);
                        if (oldP && typeof oldP === 'string' && oldP.startsWith('http')) {
                            mergedPhotos[pf] = oldP;
                        }
                    });
                }
                Object.keys(this.formPhotos).forEach(pk => {
                    mergedPhotos[pk] = this.formPhotos[pk];
                });

                const existingRecordId = this.isEditMode && this.selectedItem
                    ? (this.selectedItem.RecordID || this.selectedItem.ID || this.selectedItem.Id)
                    : null;

                const gsRequestBody = {
                    action: this.isEditMode ? 'updateItem' : 'createItem',
                    recordId: existingRecordId,
                    itemId: existingRecordId,
                    listId: listObj.listId,
                    listName: listObj.listName,
                    equipmentShortName: listObj.shortName || listObj.browseTitle,
                    meta: {
                        title: titleVal,
                        department: deptVal,
                        contractor: contractorVal,
                        inspectionDate: dateIso,
                        inspectorName: inspectorVal,
                        overallResult: resultVal,
                        remark: remarkVal,
                        completedDate: completedIso
                    },
                    questions: (listObj.questions || []).map(q => ({ internalName: q.internalName, title: q.title })),
                    answers: answersObj,
                    photos: mergedPhotos,
                    payload
                };

                let savedRemotely = false;
                let remoteSourceLabel = '';
                let returnedItem = null;

                try {
                    if (this.hasGoogleSheetsConfigured()) {
                        const gsRes = await this.callGoogleSheetsApi('POST', null, gsRequestBody);
                        if (gsRes && gsRes.ok) {
                            savedRemotely = true;
                            remoteSourceLabel = 'Google Sheets + Drive';
                            returnedItem = gsRes.item || null;
                            if (gsRes.sheetUrl) {
                                this.googleSheetFileUrl = gsRes.sheetUrl;
                                localStorage.setItem('ksp_google_sheet_file_url', gsRes.sheetUrl);
                            }
                        } else {
                            this.enqueueOfflineAction(gsRequestBody);
                        }
                    } else if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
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
                            if (spRes.ok) {
                                savedRemotely = true;
                                remoteSourceLabel = 'SharePoint Online';
                            }
                        }
                    } else if (this.webhookUrl) {
                        const res = await fetch(this.webhookUrl, {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({
                                action: this.isEditMode ? 'updateItem' : 'createItem',
                                siteUrl: this.config.siteUrl,
                                listId: listObj.listId,
                                itemId: existingRecordId,
                                payload
                            })
                        });
                        if (res.ok) {
                            savedRemotely = true;
                            remoteSourceLabel = 'SharePoint Webhook';
                        }
                    } else {
                        const headers = { 'Content-Type': 'application/json' };
                        if (this.accessToken) headers['Authorization'] = `Bearer ${this.accessToken}`;
                        const apiRes = await fetch('/api/sharepoint', {
                            method: 'POST',
                            headers,
                            body: JSON.stringify(gsRequestBody)
                        });
                        if (apiRes.ok) {
                            savedRemotely = true;
                            remoteSourceLabel = 'Cloud API';
                        }
                    }
                } catch (e) {
                    if (this.hasGoogleSheetsConfigured()) {
                        this.enqueueOfflineAction(gsRequestBody);
                    }
                } finally {
                    if (submitBtn) {
                        submitBtn.disabled = false;
                        submitBtn.innerHTML = originalBtnHtml;
                    }
                }

                const localKey = this.getLocalItemsKey(listObj.listId);
                const localItems = JSON.parse(localStorage.getItem(localKey) || '[]');
                const newRecord = returnedItem || {
                    ID: existingRecordId || ('LOCAL-' + Date.now()),
                    RecordID: existingRecordId || ('LOCAL-' + Date.now()),
                    Created: new Date().toISOString(),
                    ...payload
                };
                if (!returnedItem) {
                    Object.keys(mergedPhotos).forEach(pk => {
                        newRecord[this.ODataKey(pk)] = mergedPhotos[pk];
                    });
                }

                if (this.isEditMode && this.selectedItem) {
                    const idx = localItems.findIndex(x => String(x.RecordID || x.ID || x.Id) === String(newRecord.RecordID || newRecord.ID || newRecord.Id));
                    if (idx >= 0) localItems[idx] = newRecord;
                    else localItems.unshift(newRecord);
                } else {
                    localItems.unshift(newRecord);
                    listObj.itemCount = this.sheetConnected ? localItems.length : ((Number(listObj.itemCount) || 0) + 1);
                }
                localStorage.setItem(localKey, JSON.stringify(localItems));

                if (savedRemotely) {
                    this.toast(`บันทึกลง ${remoteSourceLabel} สำเร็จแล้ว!`, 'success');
                } else if (this.hasGoogleSheetsConfigured()) {
                    this.toast('เน็ตขัดข้อง — พักข้อมูลลงคิว Offline ไว้แล้ว จะซิงค์ขึ้น Google Sheet อัตโนมัติ', 'warning');
                } else {
                    this.toast('บันทึกในเครื่องแล้ว (ตั้งค่า Google Sheets URL เพื่อเก็บข้อมูลออนไลน์ทุกเครื่อง)', 'warning');
                }

                // ส่งเคสที่เจ้าหน้าที่แก้ไขผลของ AI ไปสอน AI ลงแท็บ AI_Knowledge_Base (Self-Learning Loop)
                if (this.aiLastAnalysis) {
                    const finalRecId = newRecord.RecordID || newRecord.ID || newRecord.Id || '';
                    this.sendAiCorrectionFeedback(listObj, answersObj, inspectorVal, remarkVal, finalRecId);
                    this.aiLastAnalysis = null;
                }

                this.renderDashboard();
                this.renderHomeGrid();
                this.populateReportEquipmentSelect();
                await this.loadItemsForCurrentList(true);

                if (this.addAnotherAfterSave) {
                    this.addAnotherAfterSave = false;
                    this.openNewForm();
                } else {
                    this.switchTab('reports');
                }
            },

            // ==================== TAB 5: DETAIL VIEW ====================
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

            openDetailView(itemId) {
                const listObj = this.currentList;
                const mf = listObj.metaFields || {};
                const allItems = this.currentItems.length > 0 ? this.currentItems : this.getAllItemsForListSync(listObj);
                const item = allItems.find(x => String(x.RecordID || x.ID || x.Id) === String(itemId)) || allItems[0];
                if (!item) return;
                this.selectedItem = item;

                document.getElementById('detailHeaderTitle').textContent = `${listObj.shortName || listObj.browseTitle} • ${item.Title || '-'}`;

                const rawDate = this.readField(item, mf.date) || item.Created;
                const dateStr = rawDate ? new Date(rawDate).toLocaleDateString('th-TH', { day: 'numeric', month: 'long', year: 'numeric' }) : '-';
                const dept = this.readField(item, mf.department) || '-';
                const contractor = this.readField(item, mf.contractor) || '-';
                const remark = this.readField(item, mf.remark) || '-';
                const inspector = this.readField(item, mf.inspector) || '-';
                const isUnsafe = this.isItemUnsafe(item, listObj);

                const renderPhotoBlock = (fieldInternalName) => {
                    const rawVal = this.readField(item, fieldInternalName);
                    if (!rawVal) return '';
                    if (typeof rawVal === 'string' && rawVal.startsWith('data:image')) {
                        return `<img src="${rawVal}" class="w-40 h-28 object-cover rounded-xl border border-slate-200 mt-2 shadow-sm" />`;
                    }
                    const spImgUrl = this.parseThumbnailUrl(rawVal, item);
                    if (spImgUrl) {
                        return `<img src="${spImgUrl}" onerror="this.outerHTML='<div class=\'mt-2 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-100 text-xs text-slate-500\'><i class=\'fa-regular fa-image\'></i>มีรูปแนบใน SharePoint</div>'" class="w-40 h-28 object-cover rounded-xl border border-slate-200 mt-2 shadow-sm" />`;
                    }
                    return `<div class="mt-2 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-100 text-xs text-slate-500"><i class="fa-regular fa-image"></i>มีรูปภาพประกอบใน SharePoint</div>`;
                };

                let html = `
                    <div class="soft-card p-5 grid grid-cols-2 sm:grid-cols-4 gap-4">
                        <div>
                            <span class="text-[11px] text-slate-400 font-semibold block">รหัสอุปกรณ์</span>
                            <span class="text-base font-extrabold text-slate-800">${item.Title || '-'}</span>
                        </div>
                        <div>
                            <span class="text-[11px] text-slate-400 font-semibold block">แผนก (Department)</span>
                            <span class="text-sm font-bold text-slate-700">${dept}</span>
                        </div>
                        <div>
                            <span class="text-[11px] text-slate-400 font-semibold block">วันที่ตรวจ</span>
                            <span class="text-xs font-bold text-slate-700">${dateStr}</span>
                        </div>
                        <div>
                            <span class="text-[11px] text-slate-400 font-semibold block">สถานะภาพรวม</span>
                            <span class="inline-block mt-0.5 px-2.5 py-0.5 rounded-full text-xs font-extrabold ${isUnsafe ? 'bg-[#fdeef1] text-[#d14764]' : 'bg-[#e6f9f2] text-[#1fa97c]'}">
                                ${isUnsafe ? 'พบความเสี่ยง' : 'Safe (ผ่าน)'}
                            </span>
                        </div>
                        <div class="col-span-2">
                            <span class="text-[11px] text-slate-400 font-semibold block">ผู้ตรวจสอบ (Inspector)</span>
                            <span class="text-xs font-bold text-slate-700">${inspector}</span>
                        </div>
                        <div class="col-span-2">
                            <span class="text-[11px] text-slate-400 font-semibold block">บริษัทผู้รับเหมา</span>
                            <span class="text-xs font-bold text-slate-700">${contractor}</span>
                        </div>
                    </div>

                    <div class="soft-card p-5 space-y-3">
                        <h3 class="text-sm font-bold text-slate-800">ผลการตรวจเช็คลิสต์ (${(listObj.questions || []).length} ข้อ)</h3>
                        <div class="divide-y divide-slate-100">
                            ${(listObj.questions || []).map((q, idx) => {
                                const ans = this.readField(item, q.internalName) || 'Safe';
                                const qUnsafe = ans === 'Unsafe' || ans === 'ไม่ผ่าน';
                                return `
                                <div class="py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                                    <div class="space-y-1">
                                        <p class="text-xs sm:text-sm font-semibold text-slate-700">${idx + 1}. ${q.title}</p>
                                        ${q.photoField ? renderPhotoBlock(q.photoField) : ''}
                                    </div>
                                    <span class="self-start sm:self-center px-3 py-1 rounded-full text-xs font-extrabold shrink-0 ${qUnsafe ? 'bg-[#fdeef1] text-[#d14764]' : 'bg-[#e6f9f2] text-[#1fa97c]'}">
                                        ${ans}
                                    </span>
                                </div>`;
                            }).join('')}
                        </div>
                    </div>

                    <div class="soft-card p-5 space-y-2">
                        <span class="text-xs font-bold text-slate-500 block">ข้อเสนอแนะแก้ไขปรับปรุง</span>
                        <p class="text-sm text-slate-800">${remark}</p>
                        ${renderPhotoBlock('Photo_After1')}
                    </div>
                `;

                document.getElementById('detailBodyContainer').innerHTML = html;
                this.switchTab('detail');
            },

            async deleteCurrentItem() {
                if (!this.selectedItem) return;
                if (!confirm(`ต้องการลบรายการ "${this.selectedItem.Title || ''}" ใช่หรือไม่?`)) return;

                const itemId = String(this.selectedItem.RecordID || this.selectedItem.ID || this.selectedItem.Id);
                let deletedRemotely = false;

                if (this.hasGoogleSheetsConfigured()) {
                    try {
                        const gsRes = await this.callGoogleSheetsApi('POST', null, {
                            action: 'deleteItem',
                            recordId: itemId,
                            itemId: itemId,
                            listId: this.currentList.listId,
                            listName: this.currentList.listName,
                            equipmentShortName: this.currentList.shortName || this.currentList.browseTitle
                        });
                        if (gsRes && gsRes.ok) deletedRemotely = true;
                    } catch (e) {}
                }

                const localKey = this.getLocalItemsKey(this.currentList.listId);
                const localItems = JSON.parse(localStorage.getItem(localKey) || '[]')
                    .filter(x => String(x.RecordID || x.ID || x.Id) !== itemId);
                localStorage.setItem(localKey, JSON.stringify(localItems));

                this.currentItems = this.currentItems.filter(x => String(x.RecordID || x.ID || x.Id) !== itemId);
                if (this.sheetConnected) {
                    this.currentList.itemCount = this.currentItems.length;
                }
                this.toast(deletedRemotely ? 'ลบรายการออกจาก Google Sheet เรียบร้อยแล้ว' : 'ลบรายการเรียบร้อยแล้ว', 'info');
                this.populateReportEquipmentSelect();
                this.renderDashboard();
                this.renderHomeGrid();
                this.renderBrowseGallery();
                this.switchTab('reports');
            },

            // ==================== TAB 6: MANUALS ====================
            renderManualsScreen() {
                const grid = document.getElementById('manualsTwoColGrid');
                if (!grid) return;

                grid.innerHTML = this.config.powerAppsManuals.map((m, idx) => {
                    const theme = PASTEL_THEMES[idx % PASTEL_THEMES.length];
                    return `
                    <div onclick="app.openManualDetail('${m.listName.replace(/'/g, "\\'")}', '${m.title.replace(/'/g, "\\'")}')"
                         class="soft-card-sm p-4 flex items-center justify-between gap-3 cursor-pointer hover:scale-[1.01] transition"
                         style="background-color: ${theme.bg}; border-color: ${theme.border};">
                        <div class="flex items-center gap-3 min-w-0">
                            <div class="w-10 h-10 rounded-2xl bg-white flex flex-col items-center justify-center shrink-0 shadow-sm" style="color: ${theme.text};">
                                <i class="fa-regular fa-file-pdf text-sm"></i>
                                <span class="text-[8px] font-extrabold">PDF</span>
                            </div>
                            <div class="min-w-0">
                                <h4 class="text-xs sm:text-sm font-extrabold text-slate-800 truncate">${m.title}</h4>
                                <p class="text-[10px] text-slate-500 truncate">มาตรฐานความปลอดภัย KSP</p>
                            </div>
                        </div>
                        <i class="fa-solid fa-chevron-right text-xs" style="color: ${theme.text};"></i>
                    </div>`;
                }).join('');
            },

            openManualForCurrentList() {
                if (!this.currentList) return;
                this.openManualDetail(this.currentList.listName, 'คู่มือ' + (this.currentList.shortName || this.currentList.browseTitle));
            },

            openManualDetail(listName, manualTitle) {
                const listObj = this.config.equipmentLists.find(l => l.listName === listName) || this.currentList;
                document.getElementById('manualModalTitle').textContent = manualTitle;
                const body = document.getElementById('manualModalBody');

                if (listObj) {
                    body.innerHTML = `
                        <div class="p-3.5 rounded-2xl bg-[#fff2e6] border border-[#ffd8b8] text-xs">
                            <p class="font-bold text-[#e8772e]">มาตรฐานการตรวจเช็คความปลอดภัย (${listObj.browseTitle})</p>
                            <p class="mt-0.5 text-slate-600">SharePoint List: <code>${listObj.listName}</code></p>
                        </div>
                        <div class="space-y-2">
                            <h4 class="font-bold text-slate-800 text-xs">รายการจุดตรวจสำคัญ (${listObj.questions.length} ข้อ):</h4>
                            <ol class="list-decimal list-inside space-y-2 text-xs text-slate-700">
                                ${listObj.questions.map(q => `<li class="p-2.5 rounded-xl bg-slate-50 border border-slate-200/80 leading-relaxed">${q.title}</li>`).join('')}
                            </ol>
                        </div>
                    `;
                    const btn = document.getElementById('manualModalInspectBtn');
                    btn.onclick = () => {
                        this.closeManualModal();
                        this.startInspectForList(listObj.listName);
                    };
                }
                document.getElementById('manualModal').classList.remove('hidden');
            },

            closeManualModal() {
                document.getElementById('manualModal').classList.add('hidden');
            },

            // ==================== CONNECTION & AUTH ====================
            async checkConnectionStatus() {
                const txt = document.getElementById('connStatusText');
                const modeText = document.getElementById('modalConnModeText');

                if (window.location.hostname.toLowerCase().includes('sharepoint.com')) {
                    if (txt) txt.textContent = 'SharePoint Online (Direct)';
                    if (modeText) modeText.textContent = 'Direct SharePoint Session';
                    return;
                }

                try {
                    const res = await fetch('/api/sharepoint?action=status');
                    if (res.ok) {
                        const data = await res.json();
                        if (data.hasGoogleSheets || data.configuredMode === 'GOOGLE_SHEETS') {
                            this.serverHasGoogleSheets = true;
                            if (txt) txt.textContent = 'Google Sheets (Vercel API)';
                            if (modeText) modeText.textContent = 'Google Sheets (ตั้งค่าผ่าน Vercel Env แล้ว)';
                            return;
                        }
                        if (data.configuredMode === 'POWER_AUTOMATE_WEBHOOK' || data.configuredMode === 'AZURE_APP_ONLY') {
                            if (txt) txt.textContent = 'SharePoint API Connected';
                            if (modeText) modeText.textContent = data.configuredMode;
                            return;
                        }
                    }
                } catch (e) {}

                if (this.googleSheetsUrl) {
                    if (txt) txt.textContent = this.googleSheetName ? `Google Sheets: ${this.googleSheetName}` : 'Google Sheets (เชื่อมต่อแล้ว)';
                    if (modeText) modeText.textContent = 'Google Sheets Web App URL พร้อมใช้งาน';
                } else {
                    if (txt) txt.textContent = 'โหมดในเครื่อง (รอเชื่อม Google Sheet)';
                    if (modeText) modeText.textContent = 'ยังไม่ได้เชื่อม Google Sheets (เก็บในเบราว์เซอร์ชั่วคราว)';
                }
            },

            async testGoogleSheetsConnection() {
                const urlInput = document.getElementById('googleSheetUrlInput')?.value.trim();
                if (!urlInput) {
                    this.toast('กรุณาวาง Google Apps Script Web App URL (.../exec)', 'warning');
                    return;
                }
                try {
                    const testUrl = new URL(urlInput);
                    testUrl.searchParams.set('action', 'PING');
                    const res = await fetch(testUrl.toString(), { method: 'GET', redirect: 'follow' });
                    const data = JSON.parse(await res.text());
                    if (data && data.ok) {
                        this.toast(data.message || `เชื่อมต่อ Google Sheet (${data.sheetName}) สำเร็จ!`, 'success');
                        const modeText = document.getElementById('modalConnModeText');
                        if (modeText) modeText.textContent = `ทดสอบผ่าน: ${data.sheetName} (${data.totalRecords || 0} รายการ)`;
                    } else {
                        this.toast('เชื่อมต่อไม่สำเร็จ: ' + (data.error || 'รูปแบบคำตอบไม่ถูกต้อง'), 'error');
                    }
                } catch (err) {
                    this.toast('ไม่สามารถเชื่อมต่อ URL นี้ได้ ตรวจสอบว่า Deploy เป็น "Anyone" แล้ว', 'error');
                }
            },

            async saveGoogleSheetsUrl() {
                const urlInput = document.getElementById('googleSheetUrlInput')?.value.trim() || '';
                this.googleSheetsUrl = urlInput;
                if (urlInput) {
                    localStorage.setItem('ksp_google_sheets_url', urlInput);
                    const ok = await this.syncAllFromGoogleSheets(true);
                    if (ok) {
                        await this.syncOfflineQueueNow(true);
                        this.closeAuthModal();
                    }
                } else {
                    localStorage.removeItem('ksp_google_sheets_url');
                    this.sheetConnected = false;
                    await this.checkConnectionStatus();
                    this.toast('ล้างค่า Google Sheets URL แล้ว (กลับสู่โหมดในเครื่อง)', 'info');
                }
            },

            async refreshCurrentList() {
                if (this.hasGoogleSheetsConfigured()) {
                    await this.syncAllFromGoogleSheets(true);
                } else {
                    await this.loadItemsForCurrentList(true);
                    this.toast('ซิงค์ข้อมูลล่าสุดเรียบร้อยแล้ว', 'success');
                }
            },

            toggleSortOrder() {
                this.sortAscending = !this.sortAscending;
                this.renderBrowseGallery();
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
                    document.getElementById('connStatusText').textContent = 'เชื่อมต่อ MSAL แล้ว';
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
                const bg = type === 'success' ? 'soft-pill-mint' : (type === 'warning' ? 'soft-pill-peach' : 'bg-rose-500');
                const el = document.createElement('div');
                el.className = `pointer-events-auto px-4 py-3 rounded-2xl shadow-lg text-white text-xs sm:text-sm font-bold flex items-center gap-2 ${bg}`;
                el.innerHTML = `<i class="fa-solid fa-circle-check"></i><span>${msg}</span>`;
                container.appendChild(el);
                setTimeout(() => el.remove(), 3200);
            }
        };

        window.addEventListener('DOMContentLoaded', () => app.init());
    </script>
</body>
</html>