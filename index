<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <meta name="referrer" content="no-referrer-when-downgrade">
    <title>EV Map VN - Bản đồ Trạm Sạc Xe Điện</title>
    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Google Fonts: Inter -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <!-- Leaflet CSS & JS -->
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <!-- Font Awesome Icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css" />
    <!-- SheetJS (xlsx) for Excel/CSV Import & Export -->
    <script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js"></script>

    <style>
        body {
            font-family: 'Inter', sans-serif;
        }
        /* Custom scrollbar for sidebar */
        ::-webkit-scrollbar {
            width: 6px;
            height: 6px;
        }
        ::-webkit-scrollbar-track {
            background: #f1f5f9;
        }
        ::-webkit-scrollbar-thumb {
            background: #cbd5e1;
            border-radius: 9999px;
        }
        ::-webkit-scrollbar-thumb:hover {
            background: #94a3b8;
        }
        /* Custom Marker Styles */
        .custom-ev-marker {
            background: transparent;
            border: none;
        }
        .marker-pin {
            width: 36px;
            height: 36px;
            border-radius: 50% 50% 50% 0;
            position: absolute;
            transform: rotate(-45deg);
            left: 50%;
            top: 50%;
            margin: -30px 0 0 -18px;
            display: flex;
            align-items: center;
            justify-content: center;
            box-shadow: 0 4px 10px rgba(0, 0, 0, 0.3);
            border: 2.5px solid #ffffff;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }
        .marker-pin:hover {
            transform: rotate(-45deg) scale(1.15);
            box-shadow: 0 6px 14px rgba(0, 0, 0, 0.4);
            z-index: 999 !important;
        }
        .marker-content {
            transform: rotate(45deg);
            color: #ffffff;
            font-weight: 800;
            font-size: 9px;
            letter-spacing: -0.3px;
            text-align: center;
            line-height: 1;
            user-select: none;
        }
        /* Leaflet Popup Overrides */
        .leaflet-popup-content-wrapper {
            border-radius: 14px;
            padding: 0;
            overflow: hidden;
            box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.15), 0 8px 10px -6px rgba(0, 0, 0, 0.1);
        }
        .leaflet-popup-content {
            margin: 0;
            width: 280px !important;
        }
        .leaflet-popup-tip {
            background: #ffffff;
        }
        /* Map picking cursor */
        .picking-location {
            cursor: crosshair !important;
        }
        /* Ensure map container always has explicit dimensions */
        #map {
            min-height: 550px;
            height: 100%;
            width: 100%;
            background-color: #e2e8f0;
        }
    </style>
</head>
<body class="bg-slate-50 text-slate-800 overflow-hidden h-screen flex flex-col">

    <!-- Top Header (Mobile & Desktop) -->
    <header class="bg-white border-b border-slate-200 px-4 py-2.5 flex items-center justify-between z-[1001] shadow-sm shrink-0">
        <div class="flex items-center gap-3">
            <button id="toggleSidebarBtn" class="lg:hidden p-2 rounded-lg text-slate-600 hover:bg-slate-100 transition" aria-label="Mở/Đóng danh sách">
                <i class="fa-solid fa-bars text-lg"></i>
            </button>
            <div class="flex items-center gap-2.5">
                <div class="w-9 h-9 rounded-xl bg-gradient-to-br from-emerald-500 to-teal-600 flex items-center justify-center text-white shadow-md shadow-emerald-200">
                    <i class="fa-solid fa-charging-station text-lg"></i>
                </div>
                <div>
                    <h1 class="text-base sm:text-lg font-bold text-slate-900 leading-tight flex items-center gap-1.5">
                        EV Map <span class="text-emerald-600">VN</span>
                        <span class="hidden sm:inline-block text-[10px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200 px-2 py-0.5 rounded-full">Live</span>
                    </h1>
                    <p class="text-[11px] text-slate-500 hidden sm:block">Hệ thống quản lý & bản đồ trạm sạc xe điện</p>
                </div>
            </div>
        </div>

        <!-- Quick Actions in Header -->
        <div class="flex items-center gap-1.5 sm:gap-2">
            <button onclick="openAddModal()" class="px-3 py-1.5 sm:px-3.5 sm:py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs sm:text-sm font-medium rounded-xl shadow-sm shadow-emerald-200 transition flex items-center gap-1.5">
                <i class="fa-solid fa-plus"></i>
                <span class="hidden sm:inline">Thêm trạm</span>
            </button>
            <button onclick="openImportModal('excel')" class="px-2.5 py-1.5 sm:px-3 sm:py-2 bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 text-xs sm:text-sm font-medium rounded-xl transition flex items-center gap-1.5" title="Nhập từ Excel / CSV">
                <i class="fa-solid fa-file-excel"></i>
                <span class="hidden md:inline">Excel/CSV</span>
            </button>
            <button onclick="openImportModal('drive')" class="px-2.5 py-1.5 sm:px-3 sm:py-2 bg-amber-50 hover:bg-amber-100 text-amber-700 border border-amber-200 text-xs sm:text-sm font-medium rounded-xl transition flex items-center gap-1.5" title="Nhập từ Google Sheets / Drive">
                <i class="fa-brands fa-google-drive"></i>
                <span class="hidden md:inline">Sheets</span>
            </button>
            <button onclick="exportToExcel()" class="p-1.5 sm:px-3 sm:py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs sm:text-sm font-medium rounded-xl transition flex items-center gap-1.5" title="Xuất file Excel">
                <i class="fa-solid fa-download"></i>
                <span class="hidden xl:inline">Xuất Excel</span>
            </button>
        </div>
    </header>

    <!-- Main Container: Sidebar + Map -->
    <div class="flex-1 flex relative overflow-hidden">

        <!-- Mobile Overlay Backdrop -->
        <div id="sidebarBackdrop" class="fixed inset-0 bg-slate-900/40 z-[998] hidden lg:hidden" onclick="toggleSidebar(false)"></div>

        <!-- Left Sidebar -->
        <aside id="sidebar" class="fixed lg:static inset-y-0 left-0 w-[340px] sm:w-[390px] max-w-[90vw] bg-white border-r border-slate-200 flex flex-col z-[999] transform -translate-x-full lg:translate-x-0 transition-transform duration-300 ease-in-out shadow-xl lg:shadow-none h-full">

            <!-- Summary Stats Dashboard -->
            <div class="p-3.5 bg-gradient-to-br from-slate-900 to-slate-800 text-white shrink-0">
                <div class="flex items-center justify-between mb-2.5">
                    <span class="text-xs font-medium text-slate-300 uppercase tracking-wider">Tổng quan trạm sạc</span>
                    <button onclick="resetSampleData()" class="text-[11px] text-slate-300 hover:text-white underline decoration-slate-500 underline-offset-2 transition">
                        Khôi phục mẫu
                    </button>
                </div>
                <div class="grid grid-cols-3 gap-2">
                    <div class="bg-white/10 backdrop-blur rounded-xl p-2.5 border border-white/10">
                        <div class="text-[11px] text-slate-300">Tổng số trạm</div>
                        <div class="text-xl font-bold text-white flex items-baseline gap-1 mt-0.5">
                            <span id="statTotal">0</span>
                            <span class="text-[10px] font-normal text-emerald-300">trạm</span>
                        </div>
                    </div>
                    <div class="bg-emerald-500/20 backdrop-blur rounded-xl p-2.5 border border-emerald-400/20">
                        <div class="text-[11px] text-emerald-200">Đang hiển thị</div>
                        <div class="text-xl font-bold text-emerald-300 mt-0.5" id="statFiltered">0</div>
                    </div>
                    <div class="bg-white/10 backdrop-blur rounded-xl p-2.5 border border-white/10">
                        <div class="text-[11px] text-slate-300">AC / DC</div>
                        <div class="text-sm font-bold text-white mt-1.5 flex items-center gap-1.5">
                            <span class="text-sky-300" id="statAC">0</span>
                            <span class="text-slate-500">/</span>
                            <span class="text-amber-300" id="statDC">0</span>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Search & Filters -->
            <div class="p-3.5 border-b border-slate-200 space-y-2.5 bg-slate-50/70 shrink-0">
                <!-- Search Input -->
                <div class="relative">
                    <i class="fa-solid fa-magnifying-glass absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 text-sm"></i>
                    <input id="searchInput" type="text" placeholder="Tìm tên trạm hoặc địa chỉ..." class="w-full pl-9 pr-8 py-2 bg-white border border-slate-300 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 transition">
                    <button id="clearSearchBtn" onclick="clearSearch()" class="hidden absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600">
                        <i class="fa-solid fa-circle-xmark text-sm"></i>
                    </button>
                </div>

                <!-- Filter Grid -->
                <div class="grid grid-cols-2 gap-2">
                    <div>
                        <label class="block text-[10px] font-semibold text-slate-500 uppercase mb-1">Đơn vị vận hành</label>
                        <select id="filterOperator" class="w-full py-1.5 px-2.5 bg-white border border-slate-300 rounded-lg text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-emerald-500">
                            <option value="ALL">Tất cả đơn vị</option>
                        </select>
                    </div>
                    <div>
                        <label class="block text-[10px] font-semibold text-slate-500 uppercase mb-1">Công suất</label>
                        <select id="filterPower" class="w-full py-1.5 px-2.5 bg-white border border-slate-300 rounded-lg text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-emerald-500">
                            <option value="ALL">Tất cả công suất</option>
                            <option value="LOW">&lt;= 22 kW (Chậm)</option>
                            <option value="MID">30 - 60 kW (Nhanh)</option>
                            <option value="HIGH">&gt; 60 kW (Siêu nhanh)</option>
                        </select>
                    </div>
                </div>

                <!-- Type Filter Chips + Reset -->
                <div class="flex items-center justify-between pt-0.5">
                    <div class="flex items-center gap-1" id="typeFilterGroup">
                        <button data-type="ALL" class="type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-800 text-white transition">Tất cả</button>
                        <button data-type="AC" class="type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-white border border-slate-300 text-slate-600 hover:bg-slate-100 transition">AC</button>
                        <button data-type="DC" class="type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-white border border-slate-300 text-slate-600 hover:bg-slate-100 transition">DC</button>
                    </div>
                    <button onclick="resetFilters()" class="text-xs font-medium text-emerald-600 hover:text-emerald-700 flex items-center gap-1 transition">
                        <i class="fa-solid fa-rotate-left text-[11px]"></i> Đặt lại
                    </button>
                </div>
            </div>

            <!-- Station List -->
            <div class="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-100/60" id="stationList">
                <!-- Populated dynamically by JS -->
            </div>

            <!-- Footer Info -->
            <div class="px-3.5 py-2 bg-white border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500 shrink-0">
                <span><i class="fa-solid fa-database mr-1 text-emerald-500"></i> Lưu tự động trên trình duyệt</span>
                <button onclick="clearAllData()" class="text-rose-500 hover:text-rose-600 font-medium">Xóa hết</button>
            </div>
        </aside>

        <!-- Map Container -->
        <main class="flex-1 relative h-full w-full min-h-[550px] flex flex-col">
            <div id="map" class="w-full h-full min-h-[550px] flex-1 z-10"></div>

            <!-- Tile Fallback Warning Banner -->
            <div id="tileErrorBanner" class="hidden absolute top-4 left-4 z-[1000] max-w-xs bg-amber-50/95 backdrop-blur border border-amber-300 text-amber-900 px-3.5 py-2.5 rounded-xl shadow-lg text-xs flex items-start gap-2.5">
                <i class="fa-solid fa-triangle-exclamation text-amber-600 mt-0.5 text-sm shrink-0"></i>
                <div class="space-y-1">
                    <p class="font-bold">Bản đồ nền tải chậm hoặc bị chặn mạng</p>
                    <p class="text-amber-800">Vui lòng nhấn biểu tượng lớp bản đồ ở góc trên bên phải để chuyển sang <strong>CartoDB Sáng</strong> hoặc <strong>Vệ tinh</strong>. Các marker trạm sạc vẫn hoạt động bình thường.</p>
                </div>
                <button onclick="document.getElementById('tileErrorBanner').classList.add('hidden')" class="text-amber-500 hover:text-amber-800 shrink-0" aria-label="Đóng">
                    <i class="fa-solid fa-xmark"></i>
                </button>
            </div>

            <!-- Pick Location Banner (shown when picking coords on map) -->
            <div id="pickLocationBanner" class="hidden absolute top-4 left-1/2 -translate-x-1/2 z-[1000] bg-slate-900/90 backdrop-blur text-white px-4 py-2.5 rounded-2xl shadow-xl flex items-center gap-3 border border-white/10">
                <i class="fa-solid fa-location-crosshairs text-emerald-400 animate-pulse"></i>
                <span class="text-xs sm:text-sm font-medium">Hãy nhấp vào một vị trí trên bản đồ để lấy tọa độ</span>
                <button onclick="cancelMapPick()" class="px-2.5 py-1 bg-white/20 hover:bg-white/30 rounded-lg text-xs font-semibold transition">Hủy</button>
            </div>

            <!-- Operator Legend Card (Bottom Right) -->
            <div id="legendCard" class="absolute bottom-5 right-3 sm:right-5 z-[997] bg-white/95 backdrop-blur border border-slate-200 rounded-2xl shadow-lg p-3 max-w-[210px] sm:max-w-[230px]">
                <div class="flex items-center justify-between mb-2">
                    <span class="text-[11px] font-bold text-slate-700 uppercase tracking-wide flex items-center gap-1.5">
                        <i class="fa-solid fa-layer-group text-emerald-600"></i> Đơn vị vận hành
                    </span>
                    <button onclick="toggleLegend()" class="text-slate-400 hover:text-slate-600 text-xs" title="Thu gọn/Mở rộng">
                        <i id="legendToggleIcon" class="fa-solid fa-chevron-down"></i>
                    </button>
                </div>
                <div id="legendList" class="space-y-1.5 max-h-48 overflow-y-auto pr-1">
                    <!-- Populated dynamically -->
                </div>
            </div>
        </main>
    </div>

    <!-- MODAL: Add / Edit Station -->
    <div id="stationModal" class="fixed inset-0 z-[2000] hidden items-center justify-center p-3 sm:p-4 bg-slate-900/50 backdrop-blur-sm">
        <div class="bg-white rounded-2xl shadow-2xl w-full max-w-lg overflow-hidden border border-slate-200 flex flex-col max-h-[92vh]">
            <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
                <h2 id="stationModalTitle" class="text-base font-bold text-slate-900 flex items-center gap-2">
                    <i class="fa-solid fa-charging-station text-emerald-600"></i> Thêm trạm sạc mới
                </h2>
                <button onclick="closeStationModal()" class="text-slate-400 hover:text-slate-600 p-1">
                    <i class="fa-solid fa-xmark text-lg"></i>
                </button>
            </div>
            <form id="stationForm" class="p-5 overflow-y-auto space-y-3.5" onsubmit="saveStationForm(event)">
                <input type="hidden" id="editStationId">
                <div>
                    <label class="block text-xs font-semibold text-slate-700 mb-1">Tên trạm sạc <span class="text-rose-500">*</span></label>
                    <input id="inputName" type="text" required placeholder="VD: Trạm sạc EV ONE Landmark 81" class="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 outline-none">
                </div>
                <div>
                    <label class="block text-xs font-semibold text-slate-700 mb-1">Địa chỉ <span class="text-rose-500">*</span></label>
                    <input id="inputAddress" type="text" required placeholder="VD: 720A Điện Biên Phủ, Bình Thạnh, TP.HCM" class="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 outline-none">
                </div>
                <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                        <label class="block text-xs font-semibold text-slate-700 mb-1">Đơn vị vận hành <span class="text-rose-500">*</span></label>
                        <input id="inputOperator" list="operatorDatalist" required placeholder="VD: EV ONE, EBOOST..." class="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 outline-none">
                        <datalist id="operatorDatalist">
                            <option value="EV ONE">
                            <option value="EBOOST">
                            <option value="Rabbit EVC">
                            <option value="Charge+">
                            <option value="eSky">
                            <option value="EVPower">
                        </datalist>
                    </div>
                    <div>
                        <label class="block text-xs font-semibold text-slate-700 mb-1">Loại trụ sạc <span class="text-rose-500">*</span></label>
                        <select id="inputType" required class="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 outline-none bg-white">
                            <option value="AC">AC (Sạc thường/chậm)</option>
                            <option value="DC">DC (Sạc nhanh)</option>
                            <option value="AC/DC">AC/DC (Hỗn hợp)</option>
                        </select>
                    </div>
                </div>
                <div>
                    <label class="block text-xs font-semibold text-slate-700 mb-1">Công suất <span class="text-rose-500">*</span></label>
                    <input id="inputPower" type="text" required placeholder="VD: 60kW, 22kW, 180kW..." class="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 outline-none">
                </div>
                <div class="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2">
                    <div class="flex items-center justify-between">
                        <label class="text-xs font-semibold text-slate-700">Tọa độ bản đồ (Vĩ độ / Kinh độ)</label>
                        <button type="button" onclick="startMapPick()" class="text-xs font-semibold text-emerald-600 hover:text-emerald-700 bg-emerald-50 px-2.5 py-1 rounded-lg border border-emerald-200 transition flex items-center gap-1">
                            <i class="fa-solid fa-location-crosshairs"></i> Chọn trên bản đồ
                        </button>
                    </div>
                    <div class="grid grid-cols-2 gap-2.5">
                        <div>
                            <input id="inputLat" type="number" step="any" placeholder="Vĩ độ (Lat) VD: 10.794" class="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-emerald-500 outline-none">
                        </div>
                        <div>
                            <input id="inputLng" type="number" step="any" placeholder="Kinh độ (Lng) VD: 106.721" class="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-emerald-500 outline-none">
                        </div>
                    </div>
                    <p class="text-[11px] text-slate-500">Nếu để trống, hệ thống sẽ tự sinh tọa độ ngẫu nhiên quanh TP. Hồ Chí Minh.</p>
                </div>
                <div class="pt-2 flex items-center justify-end gap-2">
                    <button type="button" onclick="closeStationModal()" class="px-4 py-2 text-sm font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-xl transition">Hủy</button>
                    <button type="submit" class="px-5 py-2 text-sm font-semibold text-white bg-emerald-600 hover:bg-emerald-700 rounded-xl shadow-sm transition">Lưu trạm sạc</button>
                </div>
            </form>
        </div>
    </div>

    <!-- MODAL: Import Data (Excel/CSV & Google Sheets/Drive) -->
    <div id="importModal" class="fixed inset-0 z-[2000] hidden items-center justify-center p-3 sm:p-4 bg-slate-900/50 backdrop-blur-sm">
        <div class="bg-white rounded-2xl shadow-2xl w-full max-w-2xl overflow-hidden border border-slate-200 flex flex-col max-h-[92vh]">
            <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
                <h2 class="text-base font-bold text-slate-900 flex items-center gap-2">
                    <i class="fa-solid fa-cloud-arrow-up text-blue-600"></i> Cập nhật dữ liệu hàng loạt
                </h2>
                <button onclick="closeImportModal()" class="text-slate-400 hover:text-slate-600 p-1">
                    <i class="fa-solid fa-xmark text-lg"></i>
                </button>
            </div>

            <!-- Tabs -->
            <div class="flex border-b border-slate-200 bg-white px-5 pt-2 gap-4">
                <button id="tabExcel" onclick="switchImportTab('excel')" class="pb-2.5 text-sm font-semibold border-b-2 border-emerald-600 text-emerald-700 flex items-center gap-1.5">
                    <i class="fa-solid fa-file-excel"></i> File Excel / CSV
                </button>
                <button id="tabDrive" onclick="switchImportTab('drive')" class="pb-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-700 flex items-center gap-1.5">
                    <i class="fa-brands fa-google-drive"></i> Google Sheets / Drive
                </button>
            </div>

            <div class="p-5 overflow-y-auto space-y-4">
                <!-- Tab 1: Excel / CSV -->
                <div id="panelExcel" class="space-y-4">
                    <div class="bg-blue-50 border border-blue-200 rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                        <div class="text-xs text-blue-800 space-y-1">
                            <p class="font-semibold">Cấu trúc cột được hỗ trợ tự động:</p>
                            <p>Tên trạm sạc, Địa chỉ, Loại trụ sạc, Công suất, Đơn vị vận hành, Vĩ độ (Lat), Kinh độ (Lng)</p>
                        </div>
                        <button onclick="downloadTemplateExcel()" class="shrink-0 px-3 py-1.5 bg-white hover:bg-blue-100 text-blue-700 border border-blue-300 rounded-lg text-xs font-semibold transition flex items-center gap-1.5">
                            <i class="fa-solid fa-download"></i> Tải file mẫu
                        </button>
                    </div>

                    <label class="block border-2 border-dashed border-slate-300 hover:border-emerald-500 rounded-2xl p-6 text-center cursor-pointer transition bg-slate-50 hover:bg-emerald-50/40">
                        <input id="excelFileInput" type="file" accept=".xlsx,.xls,.csv" class="hidden" onchange="handleExcelFile(event)">
                        <i class="fa-solid fa-file-arrow-up text-3xl text-emerald-600 mb-2"></i>
                        <p class="text-sm font-semibold text-slate-700">Nhấp để chọn file Excel (.xlsx, .xls) hoặc .CSV</p>
                        <p class="text-xs text-slate-500 mt-1">Dữ liệu được đọc trực tiếp trên trình duyệt, an toàn tuyệt đối</p>
                    </label>
                </div>

                <!-- Tab 2: Google Sheets / Drive -->
                <div id="panelDrive" class="hidden space-y-4">
                    <div class="bg-amber-50 border border-amber-200 rounded-xl p-3.5 text-xs text-amber-900 space-y-1.5">
                        <p class="font-bold flex items-center gap-1.5"><i class="fa-solid fa-circle-info"></i> Cách lấy link từ Google Sheets / Drive:</p>
                        <ol class="list-decimal list-inside space-y-1 text-amber-800">
                            <li>Mở file Google Sheets của bạn (đặt quyền chia sẻ: <strong>Bất kỳ ai có đường liên kết đều có thể xem</strong>).</li>
                            <li>Dán trực tiếp link Google Sheets vào ô dưới đây (hệ thống tự động chuyển sang định dạng CSV).</li>
                            <li>Hoặc chọn <em>Tệp → Chia sẻ → Xuất bản lên web → Chọn CSV</em> và dán link đó vào.</li>
                        </ol>
                    </div>
                    <div class="flex flex-col sm:flex-row gap-2">
                        <input id="driveUrlInput" type="url" placeholder="https://docs.google.com/spreadsheets/d/.../edit" class="flex-1 px-3 py-2 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-emerald-500 outline-none">
                        <button onclick="fetchFromGoogleSheets()" class="px-4 py-2 bg-amber-600 hover:bg-amber-700 text-white text-sm font-semibold rounded-xl transition flex items-center justify-center gap-1.5 shrink-0">
                            <i class="fa-solid fa-cloud-arrow-down"></i> Tải dữ liệu
                        </button>
                    </div>
                    <div id="driveStatus" class="hidden text-xs p-2.5 rounded-lg"></div>
                </div>

                <!-- Preview Imported Data -->
                <div id="importPreviewSection" class="hidden space-y-3 pt-2 border-t border-slate-200">
                    <div class="flex items-center justify-between">
                        <h3 class="text-sm font-bold text-slate-800">
                            Xem trước dữ liệu (<span id="previewCount" class="text-emerald-600">0</span> trạm)
                        </h3>
                        <div class="flex items-center gap-3 text-xs">
                            <label class="flex items-center gap-1.5 cursor-pointer">
                                <input type="radio" name="importMode" value="append" checked class="text-emerald-600 focus:ring-emerald-500">
                                <span>Thêm vào dữ liệu hiện có</span>
                            </label>
                            <label class="flex items-center gap-1.5 cursor-pointer">
                                <input type="radio" name="importMode" value="replace" class="text-emerald-600 focus:ring-emerald-500">
                                <span>Ghi đè toàn bộ</span>
                            </label>
                        </div>
                    </div>
                    <div class="max-h-48 overflow-auto border border-slate-200 rounded-xl">
                        <table class="w-full text-left text-xs">
                            <thead class="bg-slate-100 text-slate-600 sticky top-0">
                                <tr>
                                    <th class="px-3 py-2">Tên trạm</th>
                                    <th class="px-3 py-2">Đơn vị</th>
                                    <th class="px-3 py-2">Loại</th>
                                    <th class="px-3 py-2">Công suất</th>
                                    <th class="px-3 py-2">Tọa độ</th>
                                </tr>
                            </thead>
                            <tbody id="previewTableBody" class="divide-y divide-slate-100"></tbody>
                        </table>
                    </div>
                    <div class="flex justify-end gap-2">
                        <button onclick="cancelImportPreview()" class="px-4 py-2 text-xs font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-xl">Hủy bỏ</button>
                        <button onclick="confirmImportData()" class="px-5 py-2 text-xs font-semibold text-white bg-emerald-600 hover:bg-emerald-700 rounded-xl shadow-sm">
                            <i class="fa-solid fa-check mr-1"></i> Cập nhật lên bản đồ
                        </button>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Custom Toast Notification Container -->
    <div id="toastContainer" class="fixed bottom-5 left-1/2 -translate-x-1/2 z-[3000] flex flex-col gap-2 pointer-events-none"></div>

    <script>
        // ============================================================
        // 1. CẤU HÌNH ĐƠN VỊ VẬN HÀNH & MÀU SẮC MARKER
        // ============================================================
        const OPERATOR_STYLES = {
            "EV ONE": { color: "#10b981", abbr: "EO" },      // Xanh lá
            "EBOOST": { color: "#3b82f6", abbr: "EB" },      // Xanh dương
            "Rabbit EVC": { color: "#f97316", abbr: "RB" },  // Cam
            "Charge+": { color: "#8b5cf6", abbr: "C+" },     // Tím
            "eSky": { color: "#ec4899", abbr: "ES" },        // Đỏ hồng
            "EVPower": { color: "#06b6d4", abbr: "EP" },     // Xanh ngọc
            "Khác": { color: "#64748b", abbr: "?" }          // Xám
        };

        const FALLBACK_COLORS = [
            "#e11d48", "#4f46e5", "#0d9488", "#d97706", "#9333ea", "#0284c7", "#16a34a", "#db2777"
        ];

        function getOperatorStyle(operator) {
            const name = (operator || "Khác").trim();
            if (OPERATOR_STYLES[name]) {
                return OPERATOR_STYLES[name];
            }
            // Generate consistent color & abbr for new/custom operators
            let hash = 0;
            for (let i = 0; i < name.length; i++) {
                hash = name.charCodeAt(i) + ((hash << 5) - hash);
            }
            const color = FALLBACK_COLORS[Math.abs(hash) % FALLBACK_COLORS.length];
            const words = name.split(/\s+/).filter(Boolean);
            let abbr = name.slice(0, 2).toUpperCase();
            if (words.length >= 2) {
                abbr = (words[0][0] + words[1][0]).toUpperCase();
            }
            OPERATOR_STYLES[name] = { color, abbr };
            return OPERATOR_STYLES[name];
        }

        // ============================================================
        // 2. DỮ LIỆU MẪU BAN ĐẦU (~10 trạm tại TP.HCM)
        // ============================================================
        const DEFAULT_STATIONS = [
            {
                id: "st-1",
                name: "Trạm sạc EV ONE - Landmark 81",
                address: "720A Điện Biên Phủ, P.22, Bình Thạnh, TP.HCM",
                type: "AC/DC",
                power: "180kW",
                operator: "EV ONE",
                lat: 10.7942,
                lng: 106.7218
            },
            {
                id: "st-2",
                name: "EBOOST - Saigon Centre (Takashimaya)",
                address: "65 Lê Lợi, Bến Nghé, Quận 1, TP.HCM",
                type: "AC",
                power: "22kW",
                operator: "EBOOST",
                lat: 10.7731,
                lng: 106.7007
            },
            {
                id: "st-3",
                name: "Rabbit EVC - Crescent Mall",
                address: "101 Tôn Dật Tiên, Tân Phú, Quận 7, TP.HCM",
                type: "DC",
                power: "60kW",
                operator: "Rabbit EVC",
                lat: 10.7289,
                lng: 106.7186
            },
            {
                id: "st-4",
                name: "Charge+ - Estella Place",
                address: "88 Song Hành, An Phú, TP. Thủ Đức, TP.HCM",
                type: "AC",
                power: "11kW",
                operator: "Charge+",
                lat: 10.8027,
                lng: 106.7484
            },
            {
                id: "st-5",
                name: "eSky - Sân bay Tân Sơn Nhất (Khu Bãi Xe)",
                address: "Trường Sơn, P.2, Tân Bình, TP.HCM",
                type: "DC",
                power: "120kW",
                operator: "eSky",
                lat: 10.8152,
                lng: 106.6639
            },
            {
                id: "st-6",
                name: "EV ONE - Thiso Mall Sala",
                address: "10 Mai Chí Thọ, Thủ Thiêm, TP. Thủ Đức, TP.HCM",
                type: "DC",
                power: "150kW",
                operator: "EV ONE",
                lat: 10.7712,
                lng: 106.7239
            },
            {
                id: "st-7",
                name: "EBOOST - Diamond Plaza",
                address: "34 Lê Duẩn, Bến Nghé, Quận 1, TP.HCM",
                type: "AC",
                power: "7.2kW",
                operator: "EBOOST",
                lat: 10.7810,
                lng: 106.6983
            },
            {
                id: "st-8",
                name: "Rabbit EVC - Aeon Mall Tân Phú",
                address: "30 Tân Thắng, Sơn Kỳ, Tân Phú, TP.HCM",
                type: "AC/DC",
                power: "60kW",
                operator: "Rabbit EVC",
                lat: 10.8016,
                lng: 106.6177
            },
            {
                id: "st-9",
                name: "Charge+ - Bitexco Financial Tower",
                address: "2 Hải Triều, Bến Nghé, Quận 1, TP.HCM",
                type: "AC",
                power: "22kW",
                operator: "Charge+",
                lat: 10.7716,
                lng: 106.7044
            },
            {
                id: "st-10",
                name: "EVPower - Gigamall Thủ Đức",
                address: "240-242 Phạm Văn Đồng, Hiệp Bình Chánh, Thủ Đức",
                type: "DC",
                power: "90kW",
                operator: "EVPower",
                lat: 10.8277,
                lng: 106.7213
            },
            {
                id: "st-11",
                name: "EV ONE - Vincom Center Đồng Khởi",
                address: "72 Lê Thánh Tôn, Bến Nghé, Quận 1, TP.HCM",
                type: "AC/DC",
                power: "60kW",
                operator: "EV ONE",
                lat: 10.7781,
                lng: 106.7019
            },
            {
                id: "st-12",
                name: "EBOOST - SC VivoCity Quận 7",
                address: "1058 Nguyễn Văn Linh, Tân Phong, Quận 7, TP.HCM",
                type: "AC",
                power: "22kW",
                operator: "EBOOST",
                lat: 10.7299,
                lng: 106.7036
            }
        ];

        const STORAGE_KEY = "ev_map_vn_stations_v1";
        let stations = [];
        let filteredStations = [];
        let map = null;
        let markersLayer = null;
        let markerMap = {};
        let currentTypeFilter = "ALL";
        let isPickingLocation = false;
        let pendingImportData = [];

        // ============================================================
        // 3. KHỞI TẠO BẢN ĐỒ & ỨNG DỤNG
        // ============================================================
        let appInitialized = false;
        let tileErrorCount = 0;
        let tileLoadedAny = false;

        function bootstrapApp() {
            if (appInitialized) return;
            appInitialized = true;
            loadStationsFromStorage();
            initMap();
            bindUIEvents();
            refreshOperatorDropdown();
            applyFilters();
        }

        document.addEventListener("DOMContentLoaded", bootstrapApp);
        window.addEventListener("load", () => {
            bootstrapApp();
            if (map) {
                map.invalidateSize();
            }
        });

        function initMap() {
            // Trung tâm TP.HCM
            map = L.map("map", {
                zoomControl: false,
                preferCanvas: false
            }).setView([10.7769, 106.7009], 12);

            L.control.zoom({ position: "topright" }).addTo(map);

            // Các lớp bản đồ nền miễn phí, KHÔNG cần API Key
            const cartoVoyager = L.tileLayer("https://{s}.basemaps.cartocdn.com/rastertiles/voyager/{z}/{x}/{y}{r}.png", {
                attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OSM</a> &copy; <a href="https://carto.com/attributions">CARTO</a>',
                subdomains: "abcd",
                maxZoom: 19
            });

            const osmStandard = L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
                attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors',
                maxZoom: 19
            });

            const esriStreet = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}", {
                attribution: "Tiles &copy; Esri &mdash; Source: Esri, DeLorme, NAVTEQ, USGS, Intermap, iPC, NRCAN, Esri Japan, METI, Esri China (Hong Kong), Esri (Thailand), TomTom",
                maxZoom: 19
            });

            const esriSatellite = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", {
                attribution: "Tiles &copy; Esri &mdash; Source: Esri, Maxar, Earthstar Geographics",
                maxZoom: 19
            });

            // Cơ chế tự động Fallback sang Esri World Street Map nếu CartoDB Voyager lỗi nhiều
            let fallbackTriggered = false;
            cartoVoyager.on("tileload", () => {
                tileLoadedAny = true;
                document.getElementById("tileErrorBanner")?.classList.add("hidden");
            });
            cartoVoyager.on("tileerror", () => {
                tileErrorCount++;
                if (!tileLoadedAny && tileErrorCount >= 4 && !fallbackTriggered) {
                    fallbackTriggered = true;
                    map.removeLayer(cartoVoyager);
                    esriStreet.addTo(map);
                    showToast("Đã tự động chuyển sang bản đồ Esri World Street Map", "info");
                }
            });

            [osmStandard, esriStreet, esriSatellite].forEach(layer => {
                layer.on("tileload", () => {
                    tileLoadedAny = true;
                    document.getElementById("tileErrorBanner")?.classList.add("hidden");
                });
            });

            // Kiểm tra sau 3 giây nếu chưa tải được tile nào
            setTimeout(() => {
                if (!tileLoadedAny && !fallbackTriggered) {
                    fallbackTriggered = true;
                    if (map.hasLayer(cartoVoyager)) {
                        map.removeLayer(cartoVoyager);
                        esriStreet.addTo(map);
                    }
                    document.getElementById("tileErrorBanner")?.classList.remove("hidden");
                }
            }, 3000);

            // Mặc định dùng CartoDB Voyager (sáng đẹp, không cần API Key)
            cartoVoyager.addTo(map);

            // Nút chuyển đổi lớp bản đồ trực quan ở góc trên bên phải
            L.control.layers({
                "CartoDB Voyager (Mặc định)": cartoVoyager,
                "OpenStreetMap Tiêu chuẩn": osmStandard,
                "Esri World Street Map": esriStreet,
                "Vệ tinh (Esri World Imagery)": esriSatellite
            }, null, { position: "topright" }).addTo(map);

            markersLayer = L.layerGroup().addTo(map);

            // Gọi invalidateSize nhiều lần để đảm bảo bản đồ không bị xám hoặc lệch tile
            [100, 400, 1000].forEach(delay => {
                setTimeout(() => {
                    if (map) map.invalidateSize();
                }, delay);
            });

            // Theo dõi thay đổi kích thước container bằng ResizeObserver
            const mapEl = document.getElementById("map");
            if (window.ResizeObserver && mapEl) {
                const resizeObserver = new ResizeObserver(() => {
                    if (map) map.invalidateSize();
                });
                resizeObserver.observe(mapEl);
            }

            window.addEventListener("resize", () => {
                if (map) map.invalidateSize();
            });

            // Click on map when picking coordinates
            map.on("click", function (e) {
                if (!isPickingLocation) return;
                const { lat, lng } = e.latlng;
                document.getElementById("inputLat").value = lat.toFixed(6);
                document.getElementById("inputLng").value = lng.toFixed(6);
                cancelMapPick();
                document.getElementById("stationModal").classList.remove("hidden");
                document.getElementById("stationModal").classList.add("flex");
                showToast(`Đã chọn tọa độ: ${lat.toFixed(4)}, ${lng.toFixed(4)}`, "success");
            });
        }

        function bindUIEvents() {
            document.getElementById("toggleSidebarBtn").addEventListener("click", () => toggleSidebar());
            document.getElementById("searchInput").addEventListener("input", (e) => {
                document.getElementById("clearSearchBtn").classList.toggle("hidden", !e.target.value);
                applyFilters();
            });
            document.getElementById("filterOperator").addEventListener("change", applyFilters);
            document.getElementById("filterPower").addEventListener("change", applyFilters);

            document.querySelectorAll(".type-chip").forEach(btn => {
                btn.addEventListener("click", () => {
                    document.querySelectorAll(".type-chip").forEach(b => {
                        b.className = "type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-white border border-slate-300 text-slate-600 hover:bg-slate-100 transition";
                    });
                    btn.className = "type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-800 text-white transition";
                    currentTypeFilter = btn.dataset.type;
                    applyFilters();
                });
            });
        }

        // ============================================================
        // 4. QUẢN LÝ LƯU TRỮ (LOCALSTORAGE)
        // ============================================================
        function loadStationsFromStorage() {
            try {
                const raw = localStorage.getItem(STORAGE_KEY);
                if (raw) {
                    const parsed = JSON.parse(raw);
                    if (Array.isArray(parsed)) {
                        stations = parsed;
                        return;
                    }
                }
            } catch (err) {
                console.error("Lỗi đọc localStorage:", err);
            }
            stations = JSON.parse(JSON.stringify(DEFAULT_STATIONS));
            saveStationsToStorage();
        }

        function saveStationsToStorage() {
            try {
                localStorage.setItem(STORAGE_KEY, JSON.stringify(stations));
            } catch (err) {
                console.error("Lỗi lưu localStorage:", err);
            }
        }

        function resetSampleData() {
            stations = JSON.parse(JSON.stringify(DEFAULT_STATIONS));
            saveStationsToStorage();
            refreshOperatorDropdown();
            applyFilters();
            showToast("Đã khôi phục 10 trạm sạc mẫu tại TP.HCM", "info");
        }

        function clearAllData() {
            stations = [];
            saveStationsToStorage();
            refreshOperatorDropdown();
            applyFilters();
            showToast("Đã xóa toàn bộ dữ liệu trạm sạc", "info");
        }

        // ============================================================
        // 5. LỌC & HIỂN THỊ DỮ LIỆU
        // ============================================================
        function parsePowerValue(powerStr) {
            if (!powerStr) return 0;
            const match = String(powerStr).replace(",", ".").match(/[\d.]+/);
            return match ? parseFloat(match[0]) : 0;
        }

        function applyFilters() {
            const keyword = document.getElementById("searchInput").value.trim().toLowerCase();
            const operator = document.getElementById("filterOperator").value;
            const powerRange = document.getElementById("filterPower").value;

            filteredStations = stations.filter(st => {
                // Search keyword
                if (keyword) {
                    const haystack = `${st.name} ${st.address} ${st.operator}`.toLowerCase();
                    if (!haystack.includes(keyword)) return false;
                }
                // Operator filter
                if (operator !== "ALL" && st.operator !== operator) return false;
                // Type filter (AC / DC)
                if (currentTypeFilter !== "ALL") {
                    const t = (st.type || "").toUpperCase();
                    if (currentTypeFilter === "AC" && !t.includes("AC")) return false;
                    if (currentTypeFilter === "DC" && !t.includes("DC")) return false;
                }
                // Power filter
                if (powerRange !== "ALL") {
                    const kw = parsePowerValue(st.power);
                    if (powerRange === "LOW" && kw > 22) return false;
                    if (powerRange === "MID" && (kw < 30 || kw > 60)) return false;
                    if (powerRange === "HIGH" && kw <= 60) return false;
                }
                return true;
            });

            updateStats();
            renderMapMarkers();
            renderStationList();
            renderLegend();
        }

        function resetFilters() {
            document.getElementById("searchInput").value = "";
            document.getElementById("clearSearchBtn").classList.add("hidden");
            document.getElementById("filterOperator").value = "ALL";
            document.getElementById("filterPower").value = "ALL";
            currentTypeFilter = "ALL";
            document.querySelectorAll(".type-chip").forEach(b => {
                if (b.dataset.type === "ALL") {
                    b.className = "type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-800 text-white transition";
                } else {
                    b.className = "type-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-white border border-slate-300 text-slate-600 hover:bg-slate-100 transition";
                }
            });
            applyFilters();
        }

        function clearSearch() {
            document.getElementById("searchInput").value = "";
            document.getElementById("clearSearchBtn").classList.add("hidden");
            applyFilters();
        }

        function refreshOperatorDropdown() {
            const select = document.getElementById("filterOperator");
            const currentVal = select.value;
            const operators = [...new Set(stations.map(s => s.operator).filter(Boolean))].sort();

            select.innerHTML = `<option value="ALL">Tất cả đơn vị (${operators.length})</option>`;
            operators.forEach(op => {
                const opt = document.createElement("option");
                opt.value = op;
                opt.textContent = op;
                select.appendChild(opt);
            });
            if (operators.includes(currentVal)) {
                select.value = currentVal;
            }
        }

        function updateStats() {
            document.getElementById("statTotal").textContent = stations.length;
            document.getElementById("statFiltered").textContent = filteredStations.length;
            const acCount = stations.filter(s => (s.type || "").toUpperCase().includes("AC")).length;
            const dcCount = stations.filter(s => (s.type || "").toUpperCase().includes("DC")).length;
            document.getElementById("statAC").textContent = acCount;
            document.getElementById("statDC").textContent = dcCount;
        }

        function renderMapMarkers() {
            markersLayer.clearLayers();
            markerMap = {};

            filteredStations.forEach(st => {
                if (typeof st.lat !== "number" || typeof st.lng !== "number" || isNaN(st.lat) || isNaN(st.lng)) return;
                const style = getOperatorStyle(st.operator);

                const icon = L.divIcon({
                    className: "custom-ev-marker",
                    html: `
                        <div class="marker-pin" style="background-color: ${style.color};">
                            <span class="marker-content">${style.abbr}</span>
                        </div>
                    `,
                    iconSize: [36, 44],
                    iconAnchor: [18, 42],
                    popupAnchor: [0, -38]
                });

                const typeBadgeColor = (st.type || "").includes("DC")
                    ? "bg-amber-100 text-amber-800 border-amber-200"
                    : "bg-sky-100 text-sky-800 border-sky-200";

                const popupHtml = `
                    <div class="font-sans">
                        <div class="px-3.5 py-2.5 text-white flex items-center justify-between" style="background-color: ${style.color};">
                            <span class="text-xs font-bold tracking-wide uppercase flex items-center gap-1.5">
                                <i class="fa-solid fa-bolt"></i> ${escapeHtml(st.operator)}
                            </span>
                            <span class="text-[10px] font-bold bg-white/25 px-2 py-0.5 rounded-full">${escapeHtml(st.power)}</span>
                        </div>
                        <div class="p-3.5 bg-white space-y-2">
                            <h3 class="font-bold text-slate-900 text-sm leading-snug">${escapeHtml(st.name)}</h3>
                            <p class="text-xs text-slate-600 flex items-start gap-1.5">
                                <i class="fa-solid fa-location-dot text-slate-400 mt-0.5"></i>
                                <span>${escapeHtml(st.address)}</span>
                            </p>
                            <div class="flex items-center gap-2 pt-1">
                                <span class="text-[11px] font-bold px-2 py-0.5 rounded-md border ${typeBadgeColor}">
                                    ${escapeHtml(st.type)}
                                </span>
                                <span class="text-[11px] text-slate-500">
                                    ${st.lat.toFixed(4)}, ${st.lng.toFixed(4)}
                                </span>
                            </div>
                            <div class="pt-2 border-t border-slate-100 flex items-center justify-between gap-1.5">
                                <a href="https://www.google.com/maps/dir/?api=1&destination=${st.lat},${st.lng}" target="_blank" rel="noopener noreferrer" class="flex-1 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-semibold transition flex items-center justify-center gap-1 shadow-sm">
                                    <i class="fa-solid fa-diamond-turn-right"></i> Chỉ đường
                                </a>
                                <button onclick="openEditModal('${st.id}')" class="px-2.5 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg text-xs font-semibold transition flex items-center justify-center gap-1" title="Sửa">
                                    <i class="fa-solid fa-pen-to-square"></i>
                                </button>
                                <button onclick="deleteStation('${st.id}')" class="px-2.5 py-1.5 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded-lg text-xs font-semibold transition flex items-center justify-center gap-1" title="Xóa">
                                    <i class="fa-solid fa-trash"></i>
                                </button>
                            </div>
                        </div>
                    </div>
                `;

                const marker = L.marker([st.lat, st.lng], { icon }).bindPopup(popupHtml);
                marker.addTo(markersLayer);
                markerMap[st.id] = marker;
            });
        }

        function renderStationList() {
            const container = document.getElementById("stationList");
            if (filteredStations.length === 0) {
                container.innerHTML = `
                    <div class="text-center py-10 px-4">
                        <div class="w-12 h-12 mx-auto rounded-full bg-slate-200 flex items-center justify-center text-slate-400 mb-3">
                            <i class="fa-solid fa-charging-station text-xl"></i>
                        </div>
                        <p class="text-sm font-semibold text-slate-700">Không tìm thấy trạm sạc</p>
                        <p class="text-xs text-slate-500 mt-1">Hãy thử đổi bộ lọc hoặc thêm trạm mới.</p>
                    </div>
                `;
                return;
            }

            container.innerHTML = filteredStations.map(st => {
                const style = getOperatorStyle(st.operator);
                const isDC = (st.type || "").toUpperCase().includes("DC");
                return `
                    <div onclick="focusStation('${st.id}')" class="bg-white rounded-xl p-3 border border-slate-200 hover:border-emerald-400 hover:shadow-md transition cursor-pointer group">
                        <div class="flex items-start justify-between gap-2">
                            <div class="flex items-center gap-2 min-w-0">
                                <span class="w-6 h-6 rounded-lg text-white text-[9px] font-bold flex items-center justify-center shrink-0 shadow-sm" style="background-color: ${style.color};">
                                    ${style.abbr}
                                </span>
                                <span class="text-[11px] font-bold truncate" style="color: ${style.color};">${escapeHtml(st.operator)}</span>
                            </div>
                            <span class="text-[10px] font-bold px-2 py-0.5 rounded-md shrink-0 ${isDC ? 'bg-amber-50 text-amber-700 border border-amber-200' : 'bg-sky-50 text-sky-700 border border-sky-200'}">
                                ${escapeHtml(st.type)}
                            </span>
                        </div>
                        <h4 class="text-sm font-bold text-slate-800 mt-1.5 group-hover:text-emerald-700 transition line-clamp-1">${escapeHtml(st.name)}</h4>
                        <p class="text-xs text-slate-500 mt-0.5 line-clamp-1 flex items-center gap-1">
                            <i class="fa-solid fa-location-dot text-[10px] text-slate-400"></i> ${escapeHtml(st.address)}
                        </p>
                        <div class="flex items-center justify-between mt-2.5 pt-2 border-t border-slate-100">
                            <span class="text-xs font-semibold text-slate-700 flex items-center gap-1">
                                <i class="fa-solid fa-bolt text-emerald-500"></i> ${escapeHtml(st.power)}
                            </span>
                            <div class="flex items-center gap-1" onclick="event.stopPropagation()">
                                <button onclick="openEditModal('${st.id}')" class="p-1.5 text-slate-400 hover:text-blue-600 rounded-lg hover:bg-blue-50 transition" title="Chỉnh sửa">
                                    <i class="fa-solid fa-pen text-xs"></i>
                                </button>
                                <button onclick="deleteStation('${st.id}')" class="p-1.5 text-slate-400 hover:text-rose-600 rounded-lg hover:bg-rose-50 transition" title="Xóa">
                                    <i class="fa-solid fa-trash text-xs"></i>
                                </button>
                            </div>
                        </div>
                    </div>
                `;
            }).join("");
        }

        function renderLegend() {
            const counts = {};
            stations.forEach(s => {
                counts[s.operator] = (counts[s.operator] || 0) + 1;
            });
            const legendList = document.getElementById("legendList");
            const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]);

            if (entries.length === 0) {
                legendList.innerHTML = `<p class="text-[11px] text-slate-400">Chưa có dữ liệu</p>`;
                return;
            }

            legendList.innerHTML = entries.map(([op, count]) => {
                const style = getOperatorStyle(op);
                return `
                    <div class="flex items-center justify-between gap-2 text-xs">
                        <div class="flex items-center gap-2 min-w-0">
                            <span class="w-4 h-4 rounded-full text-[8px] font-bold text-white flex items-center justify-center shrink-0" style="background-color: ${style.color};">${style.abbr.slice(0,2)}</span>
                            <span class="text-slate-700 font-medium truncate">${escapeHtml(op)}</span>
                        </div>
                        <span class="text-[10px] font-bold text-slate-500 bg-slate-100 px-1.5 py-0.5 rounded-full">${count}</span>
                    </div>
                `;
            }).join("");
        }

        function focusStation(id) {
            const st = stations.find(s => s.id === id);
            if (!st) return;
            map.setView([st.lat, st.lng], 15, { animate: true });
            const marker = markerMap[id];
            if (marker) {
                setTimeout(() => marker.openPopup(), 250);
            }
            if (window.innerWidth < 1024) {
                toggleSidebar(false);
            }
        }

        // ============================================================
        // 6. THÊM / SỬA / XÓA TRẠM SẠC (NHẬP TAY)
        // ============================================================
        function openAddModal() {
            document.getElementById("stationModalTitle").innerHTML = `<i class="fa-solid fa-charging-station text-emerald-600"></i> Thêm trạm sạc mới`;
            document.getElementById("stationForm").reset();
            document.getElementById("editStationId").value = "";
            document.getElementById("stationModal").classList.remove("hidden");
            document.getElementById("stationModal").classList.add("flex");
        }

        function openEditModal(id) {
            const st = stations.find(s => s.id === id);
            if (!st) return;
            document.getElementById("stationModalTitle").innerHTML = `<i class="fa-solid fa-pen-to-square text-blue-600"></i> Chỉnh sửa trạm sạc`;
            document.getElementById("editStationId").value = st.id;
            document.getElementById("inputName").value = st.name;
            document.getElementById("inputAddress").value = st.address;
            document.getElementById("inputOperator").value = st.operator;
            document.getElementById("inputType").value = st.type;
            document.getElementById("inputPower").value = st.power;
            document.getElementById("inputLat").value = st.lat;
            document.getElementById("inputLng").value = st.lng;
            document.getElementById("stationModal").classList.remove("hidden");
            document.getElementById("stationModal").classList.add("flex");
        }

        function closeStationModal() {
            document.getElementById("stationModal").classList.add("hidden");
            document.getElementById("stationModal").classList.remove("flex");
        }

        function startMapPick() {
            isPickingLocation = true;
            closeStationModal();
            document.getElementById("pickLocationBanner").classList.remove("hidden");
            document.getElementById("map").classList.add("picking-location");
            if (window.innerWidth < 1024) toggleSidebar(false);
        }

        function cancelMapPick() {
            isPickingLocation = false;
            document.getElementById("pickLocationBanner").classList.add("hidden");
            document.getElementById("map").classList.remove("picking-location");
        }

        function saveStationForm(e) {
            e.preventDefault();
            const editId = document.getElementById("editStationId").value;
            let lat = parseFloat(document.getElementById("inputLat").value);
            let lng = parseFloat(document.getElementById("inputLng").value);

            if (isNaN(lat) || isNaN(lng)) {
                // Tự động sinh tọa độ ngẫu nhiên gần TP.HCM nếu để trống
                lat = 10.7769 + (Math.random() - 0.5) * 0.08;
                lng = 106.7009 + (Math.random() - 0.5) * 0.08;
            }

            const newStation = {
                id: editId || "st-" + Date.now(),
                name: document.getElementById("inputName").value.trim(),
                address: document.getElementById("inputAddress").value.trim(),
                operator: document.getElementById("inputOperator").value.trim() || "Khác",
                type: document.getElementById("inputType").value,
                power: document.getElementById("inputPower").value.trim(),
                lat,
                lng
            };

            if (editId) {
                const idx = stations.findIndex(s => s.id === editId);
                if (idx !== -1) stations[idx] = newStation;
                showToast("Đã cập nhật thông tin trạm sạc", "success");
            } else {
                stations.unshift(newStation);
                showToast("Đã thêm trạm sạc mới lên bản đồ", "success");
            }

            saveStationsToStorage();
            refreshOperatorDropdown();
            applyFilters();
            closeStationModal();
            focusStation(newStation.id);
        }

        function deleteStation(id) {
            stations = stations.filter(s => s.id !== id);
            saveStationsToStorage();
            refreshOperatorDropdown();
            applyFilters();
            showToast("Đã xóa trạm sạc", "info");
        }

        // ============================================================
        // 7. IMPORT EXCEL/CSV & GOOGLE SHEETS / DRIVE
        // ============================================================
        function openImportModal(tab = "excel") {
            switchImportTab(tab);
            document.getElementById("importModal").classList.remove("hidden");
            document.getElementById("importModal").classList.add("flex");
        }

        function closeImportModal() {
            document.getElementById("importModal").classList.add("hidden");
            document.getElementById("importModal").classList.remove("flex");
            cancelImportPreview();
        }

        function switchImportTab(tab) {
            const isExcel = tab === "excel";
            document.getElementById("panelExcel").classList.toggle("hidden", !isExcel);
            document.getElementById("panelDrive").classList.toggle("hidden", isExcel);

            document.getElementById("tabExcel").className = isExcel
                ? "pb-2.5 text-sm font-semibold border-b-2 border-emerald-600 text-emerald-700 flex items-center gap-1.5"
                : "pb-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-700 flex items-center gap-1.5";
            document.getElementById("tabDrive").className = !isExcel
                ? "pb-2.5 text-sm font-semibold border-b-2 border-amber-500 text-amber-700 flex items-center gap-1.5"
                : "pb-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-700 flex items-center gap-1.5";
        }

        function normalizeImportedRows(rows) {
            return rows.map((row, idx) => {
                // Fuzzy match column headers in Vietnamese/English
                const findVal = (keys) => {
                    for (const k of Object.keys(row)) {
                        const lk = k.toLowerCase().trim();
                        if (keys.some(key => lk.includes(key))) {
                            return row[k];
                        }
                    }
                    return "";
                };

                const name = String(findVal(["tên", "ten", "name", "trạm"]) || `Trạm sạc #${idx + 1}`).trim();
                const address = String(findVal(["địa chỉ", "dia chi", "address", "vị trí"]) || "TP. Hồ Chí Minh").trim();
                const typeRaw = String(findVal(["loại", "loai", "type", "trụ"]) || "AC").trim().toUpperCase();
                const type = typeRaw.includes("AC") && typeRaw.includes("DC") ? "AC/DC" : (typeRaw.includes("DC") ? "DC" : "AC");
                const power = String(findVal(["công suất", "cong suat", "power", "kw"]) || "22kW").trim();
                const operator = String(findVal(["đơn vị", "don vi", "vận hành", "operator", "hãng"]) || "Khác").trim();

                let lat = parseFloat(String(findVal(["vĩ độ", "vi do", "lat"])).replace(",", "."));
                let lng = parseFloat(String(findVal(["kinh độ", "kinh do", "lng", "lon"])).replace(",", "."));

                if (isNaN(lat) || isNaN(lng)) {
                    // Generate random coordinate near HCMC if missing
                    lat = +(10.7769 + (Math.random() - 0.5) * 0.09).toFixed(6);
                    lng = +(106.7009 + (Math.random() - 0.5) * 0.09).toFixed(6);
                }

                return {
                    id: `imp-${Date.now()}-${idx}`,
                    name,
                    address,
                    type,
                    power,
                    operator,
                    lat,
                    lng
                };
            }).filter(item => item.name);
        }

        function handleExcelFile(event) {
            const file = event.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = function (e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: "array" });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    const jsonRows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

                    if (!jsonRows.length) {
                        showToast("File không có dữ liệu!", "error");
                        return;
                    }
                    const normalized = normalizeImportedRows(jsonRows);
                    showImportPreview(normalized);
                } catch (err) {
                    console.error(err);
                    showToast("Không thể đọc file. Vui lòng kiểm tra định dạng.", "error");
                }
            };
            reader.readAsArrayBuffer(file);
            event.target.value = "";
        }

        async function fetchFromGoogleSheets() {
            const urlInput = document.getElementById("driveUrlInput").value.trim();
            const statusEl = document.getElementById("driveStatus");
            if (!urlInput) {
                showToast("Vui lòng dán đường link Google Sheets", "error");
                return;
            }

            // Convert standard Google Sheets URL to CSV export URL
            let csvUrl = urlInput;
            const match = urlInput.match(/\/d\/([a-zA-Z0-9-_]+)/);
            if (match && !urlInput.includes("output=csv") && !urlInput.includes("format=csv")) {
                csvUrl = `https://docs.google.com/spreadsheets/d/${match[1]}/export?format=csv`;
            }

            statusEl.className = "text-xs p-2.5 rounded-lg bg-blue-50 text-blue-700 block";
            statusEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> Đang tải dữ liệu từ Google Sheets...`;

            try {
                const res = await fetch(csvUrl);
                if (!res.ok) throw new Error("Không thể truy cập file (HTTP " + res.status + ")");
                const csvText = await res.text();
                const workbook = XLSX.read(csvText, { type: "string" });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonRows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

                if (!jsonRows.length) throw new Error("Bảng tính trống");
                const normalized = normalizeImportedRows(jsonRows);
                statusEl.className = "text-xs p-2.5 rounded-lg bg-emerald-50 text-emerald-700 block";
                statusEl.innerHTML = `<i class="fa-solid fa-check-circle mr-1"></i> Tải thành công ${normalized.length} trạm sạc!`;
                showImportPreview(normalized);
            } catch (err) {
                console.error(err);
                statusEl.className = "text-xs p-2.5 rounded-lg bg-rose-50 text-rose-700 block";
                statusEl.innerHTML = `<i class="fa-solid fa-triangle-exclamation mr-1"></i> Lỗi: Hãy đảm bảo file Google Sheets đã bật quyền chia sẻ công khai (hoặc xuất bản dạng CSV).`;
            }
        }

        function showImportPreview(data) {
            pendingImportData = data;
            document.getElementById("previewCount").textContent = data.length;
            const tbody = document.getElementById("previewTableBody");
            tbody.innerHTML = data.slice(0, 50).map(st => `
                <tr class="hover:bg-slate-50">
                    <td class="px-3 py-1.5 font-medium text-slate-800">${escapeHtml(st.name)}</td>
                    <td class="px-3 py-1.5">${escapeHtml(st.operator)}</td>
                    <td class="px-3 py-1.5">${escapeHtml(st.type)}</td>
                    <td class="px-3 py-1.5">${escapeHtml(st.power)}</td>
                    <td class="px-3 py-1.5 text-slate-500">${st.lat.toFixed(4)}, ${st.lng.toFixed(4)}</td>
                </tr>
            `).join("");
            document.getElementById("importPreviewSection").classList.remove("hidden");
        }

        function cancelImportPreview() {
            pendingImportData = [];
            document.getElementById("importPreviewSection").classList.add("hidden");
            document.getElementById("driveStatus").classList.add("hidden");
        }

        function confirmImportData() {
            if (!pendingImportData.length) return;
            const mode = document.querySelector('input[name="importMode"]:checked').value;
            if (mode === "replace") {
                stations = [...pendingImportData];
            } else {
                stations = [...pendingImportData, ...stations];
            }
            saveStationsToStorage();
            refreshOperatorDropdown();
            applyFilters();
            showToast(`Đã cập nhật ${pendingImportData.length} trạm sạc lên bản đồ!`, "success");
            closeImportModal();
        }

        function downloadTemplateExcel() {
            const templateData = [
                {
                    "Tên trạm sạc": "Trạm sạc mẫu EV ONE",
                    "Địa chỉ": "123 Nguyễn Huệ, Quận 1, TP.HCM",
                    "Loại trụ sạc": "DC",
                    "Công suất": "120kW",
                    "Đơn vị vận hành": "EV ONE",
                    "Vĩ độ (Lat)": 10.7745,
                    "Kinh độ (Lng)": 106.7034
                },
                {
                    "Tên trạm sạc": "Trạm sạc mẫu EBOOST",
                    "Địa chỉ": "45 Lê Lợi, Quận 1, TP.HCM",
                    "Loại trụ sạc": "AC",
                    "Công suất": "22kW",
                    "Đơn vị vận hành": "EBOOST",
                    "Vĩ độ (Lat)": 10.7720,
                    "Kinh độ (Lng)": 106.6990
                }
            ];
            const ws = XLSX.utils.json_to_sheet(templateData);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Mau_Tram_Sac");
            XLSX.writeFile(wb, "Mau_Danh_Sach_Tram_Sac_EV.xlsx");
            showToast("Đã tải xuống file Excel mẫu", "info");
        }

        function exportToExcel() {
            if (!stations.length) {
                showToast("Không có dữ liệu để xuất!", "error");
                return;
            }
            const exportRows = stations.map(st => ({
                "Tên trạm sạc": st.name,
                "Địa chỉ": st.address,
                "Loại trụ sạc": st.type,
                "Công suất": st.power,
                "Đơn vị vận hành": st.operator,
                "Vĩ độ (Lat)": st.lat,
                "Kinh độ (Lng)": st.lng
            }));
            const ws = XLSX.utils.json_to_sheet(exportRows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Tram_Sac_EV");
            XLSX.writeFile(wb, "Danh_Sach_Tram_Sac_EV_VN.xlsx");
            showToast("Đã xuất file Excel thành công", "success");
        }

        // ============================================================
        // 8. TIỆN ÍCH UI (SIDEBAR, LEGEND, TOAST)
        // ============================================================
        function toggleSidebar(forceState) {
            const sidebar = document.getElementById("sidebar");
            const backdrop = document.getElementById("sidebarBackdrop");
            const isOpen = !sidebar.classList.contains("-translate-x-full");
            const nextState = typeof forceState === "boolean" ? forceState : !isOpen;

            if (nextState) {
                sidebar.classList.remove("-translate-x-full");
                backdrop.classList.remove("hidden");
            } else {
                sidebar.classList.add("-translate-x-full");
                backdrop.classList.add("hidden");
            }
        }

        function toggleLegend() {
            const list = document.getElementById("legendList");
            const icon = document.getElementById("legendToggleIcon");
            list.classList.toggle("hidden");
            icon.classList.toggle("fa-chevron-down");
            icon.classList.toggle("fa-chevron-up");
        }

        function showToast(message, type = "info") {
            const container = document.getElementById("toastContainer");
            const colors = {
                success: "bg-emerald-600 text-white",
                error: "bg-rose-600 text-white",
                info: "bg-slate-800 text-white"
            };
            const icons = {
                success: "fa-circle-check",
                error: "fa-circle-exclamation",
                info: "fa-circle-info"
            };
            const toast = document.createElement("div");
            toast.className = `${colors[type]} px-4 py-2.5 rounded-xl shadow-lg text-xs sm:text-sm font-medium flex items-center gap-2 transition-all duration-300 opacity-0 translate-y-2`;
            toast.innerHTML = `<i class="fa-solid ${icons[type]}"></i><span>${escapeHtml(message)}</span>`;
            container.appendChild(toast);

            requestAnimationFrame(() => {
                toast.classList.remove("opacity-0", "translate-y-2");
            });

            setTimeout(() => {
                toast.classList.add("opacity-0", "translate-y-2");
                setTimeout(() => toast.remove(), 300);
            }, 3000);
        }

        function escapeHtml(str) {
            return String(str || "")
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;")
                .replace(/"/g, "&quot;")
                .replace(/'/g, "&#039;");
        }
    </script>
</body>
</html>
