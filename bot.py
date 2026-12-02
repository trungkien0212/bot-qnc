<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta name="apple-mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
  <meta name="apple-mobile-web-app-title" content="Kho QNC" />
  <meta name="theme-color" content="#0f172a" />
  <title>Phần mềm bán hàng và Quản Lý Kho QNComputer</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: #f1f5f9;
      -webkit-tap-highlight-color: transparent;
    }
    ::-webkit-scrollbar { width: 6px; height: 6px; }
    ::-webkit-scrollbar-track { background: #f1f5f9; }
    ::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 3px; }
    ::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
    
    @keyframes bellRing {
      0%, 100% { transform: rotate(0deg); }
      15% { transform: rotate(18deg); }
      30% { transform: rotate(-16deg); }
      45% { transform: rotate(12deg); }
      60% { transform: rotate(-10deg); }
      75% { transform: rotate(6deg); }
    }
    .bell-ringing {
      display: inline-block;
      animation: bellRing 0.8s ease-in-out 2;
    }
    @page {
      size: A5 portrait;
      margin: 8mm;
    }
    @media print {
      html, body {
        width: 148mm;
        height: 210mm;
        margin: 0 !important;
        padding: 0 !important;
        background: #fff !important;
      }
      body * { visibility: hidden; }
      #printArea, #printArea * { visibility: visible; }
      #printArea {
        position: absolute;
        left: 0;
        top: 0;
        width: 132mm;
        padding: 2mm;
        background: white;
        font-family: 'Times New Roman', Times, serif !important;
        font-size: 11pt !important;
        line-height: 1.3 !important;
        color: #000 !important;
      }
      .no-print { display: none !important; }
    }
  </style>
</head>
<body class="text-slate-800 pb-20 md:pb-6">

  <!-- LOGIN SCREEN OVERLAY -->
  <div id="loginOverlay" class="fixed inset-0 bg-slate-950/95 backdrop-blur-sm z-50 flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-md w-full p-6 sm:p-8 shadow-2xl space-y-5 border border-slate-200">
      <div class="text-center space-y-2">
        <div class="w-100 h-14 mx-auto rounded-2xl bg-[#5B322C] text-[#FDC221] flex items-center justify-center font-extrabold text-lg leading-none shadow-lg shrink-0 border border-[#FDC221]/30">
          QUẢNG NGÃI COMPUTER
        </div>
        <h2 class="text-xl font-bold text-slate-900">ĐĂNG NHẬP KHO QNC</h2>
        <p class="text-xs text-slate-500">Công ty TNHH MTV Công Nghệ QNC • Phường Nghĩa Lộ, Quảng Ngãi</p>
      </div>

      <form onsubmit="handleLogin(event)" class="space-y-4">
        <div>
          <label class="block text-xs font-bold text-slate-700 uppercase mb-1">Tên đăng nhập (Username)</label>
          <input type="text" id="loginUsername" required autocomplete="username" placeholder="Nhập tài khoản (VD: admin, kho, kythuat)" class="w-full px-3.5 py-2.5 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-blue-500 outline-none" />
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 uppercase mb-1">Mật khẩu (Password)</label>
          <input type="password" id="loginPassword" required autocomplete="current-password" placeholder="••••••••" class="w-full px-3.5 py-2.5 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-blue-500 outline-none" />
        </div>
        <div class="flex items-center justify-between text-xs">
          <span class="text-slate-500">🔒 Tự động khóa phiên khi thoát trình duyệt</span>
          <button type="button" onclick="toggleQuickAccounts()" class="text-blue-600 hover:underline font-medium">Tài khoản mặc định</button>
        </div>

        <div id="quickAccountsBox" class="hidden bg-slate-50 p-3 rounded-xl border border-slate-200 text-xs space-y-1.5 text-slate-600">
          <div class="font-bold text-slate-700">Danh sách tài khoản khởi tạo:</div>
          <div class="flex justify-between"><span>👑 Quản trị (Toàn quyền):</span> <code class="font-mono font-bold text-blue-700">admin / qnc2026</code></div>
          <div class="flex justify-between"><span>📦 Thủ kho (Nhập/Xuất):</span> <code class="font-mono font-bold text-emerald-700">kho / 123456</code></div>
          <div class="flex justify-between"><span>🛠️ Kỹ thuật (Xem/Xuất):</span> <code class="font-mono font-bold text-indigo-700">kythuat / 123456</code></div>
        </div>

        <div id="loginCloudSyncNote" class="hidden text-[11px] text-sky-700 bg-sky-50 border border-sky-200 p-2 rounded-lg text-center"></div>
        <div id="loginErrorMsg" class="hidden text-xs text-rose-600 bg-rose-50 border border-rose-200 p-2.5 rounded-lg font-medium text-center"></div>

        <button type="submit" class="w-full py-3 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-xl text-sm shadow-md transition">
          🔐 Đăng Nhập Hệ Thống
        </button>
      </form>
    </div>
  </div>

  <!-- APP SHELL (Hidden until logged in) -->
  <div id="appShell" class="hidden">
    <!-- Top Navbar -->
    <header class="bg-slate-900 text-white sticky top-0 z-30 shadow-md">
      <div class="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between gap-2">
        <div class="flex items-center gap-2.5">
<div class="w-10 h-10 rounded-xl bg-[#5B322C] text-[#FDC221] flex items-center justify-center font-extrabold text-lg shadow-inner shrink-0 border border-[#FDC221]/30">
  QNC
</div>
          <div>
            <div class="flex items-center gap-2">
<h1 class="font-extrabold text-sm sm:text-base md:text-lg leading-tight tracking-tight text-[#FDC221]">
  QUẢNG NGÃI COMPUTER
</h1>
              <span id="cloudStatusBadge" onclick="switchTab('sync')" class="cursor-pointer text-[10px] sm:text-xs px-2 py-0.5 rounded-full bg-amber-500/20 text-amber-300 border border-amber-500/40 font-medium">
                ⚪ Chưa nối Cloud
              </span>
            </div>
            <p class="text-[11px] text-slate-400">
              Xin chào, <b id="currentUserDisplay" class="text-white">Admin</b> (<span id="currentRoleDisplay" class="text-sky-300">Quản trị</span>)
            </p>
          </div>
        </div>

        <!-- Desktop Navigation -->
        <nav class="hidden lg:flex items-center gap-1 bg-slate-800/80 p-1 rounded-xl">
          <button onclick="switchTab('inventory')" id="nav-inventory" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium bg-blue-600 text-white transition">📦 Tồn Kho (<span id="badgeCount">52</span>)</button>
          <button onclick="switchTab('inbound')" id="nav-inbound" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">📥 Nhập Kho</button>
          <button onclick="switchTab('outbound')" id="nav-outbound" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">📤 Xuất Bán / KT</button>
          <button onclick="switchTab('history')" id="nav-history" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">📊 Báo Cáo & LS</button>
          <button onclick="switchTab('sync')" id="nav-sync" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">☁️ Cloud & User</button>
        </nav>

        <!-- Action Buttons -->
        <div class="flex items-center gap-1.5 sm:gap-2">
          <!-- Bell Notification Widget -->
          <div class="relative" id="notifWrapper">
            <button onclick="toggleNotifDropdown(event)" id="btnNotifBell" class="relative bg-slate-800 hover:bg-slate-700 text-white px-2.5 py-2 rounded-lg text-sm font-semibold flex items-center justify-center border border-slate-700 shadow transition" title="Thông báo biến động mặt hàng">
              <span id="bellIconSpan" class="text-base leading-none">🔔</span>
              <span id="notifBadge" class="hidden absolute -top-1.5 -right-1.5 min-w-[18px] h-[18px] px-1 rounded-full bg-rose-600 text-white text-[10px] font-bold flex items-center justify-center shadow ring-2 ring-slate-900">0</span>
            </button>
            <!-- Dropdown Panel -->
            <div id="notifDropdown" class="hidden absolute right-0 mt-2 w-80 sm:w-96 bg-white text-slate-800 rounded-2xl shadow-2xl border border-slate-200 z-50 overflow-hidden">
              <div class="px-4 py-3 bg-slate-900 text-white flex items-center justify-between">
                <div class="flex items-center gap-2">
                  <span>🔔</span>
                  <span class="font-bold text-xs sm:text-sm">Biến Động Mặt Hàng</span>
                  <span id="notifUnreadText" class="text-[10px] bg-rose-500/20 text-rose-300 border border-rose-500/40 px-1.5 py-0.5 rounded-full">0 mới</span>
                </div>
                <div class="flex items-center gap-2 text-[11px]">
                  <button onclick="markAllNotifsRead()" class="text-sky-300 hover:text-white font-medium">Đã đọc</button>
                  <span class="text-slate-600">|</span>
                  <button onclick="clearAllNotifs()" class="text-slate-400 hover:text-rose-300 font-medium">Xóa</button>
                </div>
              </div>
              <div id="notifListBody" class="max-h-80 overflow-y-auto divide-y divide-slate-100 text-xs">
                <div class="p-6 text-center text-slate-400">Chưa có biến động mặt hàng nào</div>
              </div>
              <div class="px-3 py-2 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500">
                <span>🔄 Tự kiểm tra biến động mỗi 30 giây</span>
                <button onclick="pullFromCloud(true)" class="text-blue-600 font-semibold hover:underline">Kiểm tra ngay</button>
              </div>
            </div>
          </div>

          <button onclick="pullFromCloud(true)" id="btnPullCloud" class="bg-sky-600 hover:bg-sky-500 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Tải dữ liệu mới nhất từ Google Sheets">
            <span>🔄</span><span class="hidden sm:inline">Làm mới</span>
          </button>
          <button onclick="exportBotExcel()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Xuất chuẩn kho_hang.xlsx">
            <span>⬇️</span><span class="hidden sm:inline">Xuất .xlsx</span>
          </button>
          <button onclick="logoutUser()" class="bg-rose-600/90 hover:bg-rose-600 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Đăng xuất tài khoản">
            <span>🚪</span><span class="hidden md:inline">Thoát</span>
          </button>
        </div>
      </div>
    </header>

    <!-- Mobile Bottom Navigation -->
    <nav class="lg:hidden fixed bottom-0 left-0 right-0 bg-white border-t border-slate-200 z-30 flex justify-around py-1.5 shadow-lg">
      <button onclick="switchTab('inventory')" id="mnav-inventory" class="mnav-btn flex flex-col items-center p-1 text-blue-600 font-semibold text-[11px]">
        <span class="text-lg">📦</span><span>Tồn Kho</span>
      </button>
      <button onclick="switchTab('inbound')" id="mnav-inbound" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">📥</span><span>Nhập Kho</span>
      </button>
      <button onclick="switchTab('outbound')" id="mnav-outbound" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">📤</span><span>Xuất Bán</span>
      </button>
      <button onclick="switchTab('history')" id="mnav-history" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">📊</span><span>BC & LS</span>
      </button>
      <button onclick="switchTab('sync')" id="mnav-sync" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">☁️</span><span>Cloud/User</span>
      </button>
    </nav>

    <!-- Main Container -->
    <main class="max-w-7xl mx-auto px-4 pt-5">

      <!-- KPI Summary Bar -->
      <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-5">
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Tổng mặt hàng</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalSkus" class="text-2xl font-bold text-slate-800">52</span>
            <span id="kpiTotalGroups" class="text-xs text-blue-600 font-medium bg-blue-50 px-2 py-0.5 rounded-full">0 nhóm MaSP</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Tổng số lượng tồn</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalQty" class="text-2xl font-bold text-slate-800">0</span>
            <span class="text-xs text-slate-500">Đơn vị tính</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Giá trị kho (giá bán)</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalValue" class="text-lg sm:text-2xl font-bold text-emerald-600">0 đ</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Sắp hết / Hết (≤ 1)</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiLowStock" class="text-2xl font-bold text-amber-600">0</span>
            <button onclick="filterLowStock()" class="text-xs text-amber-700 underline font-medium">Xem ngay</button>
          </div>
        </div>
      </div>

      <!-- TAB 1: TỒN KHO -->
      <section id="tab-inventory" class="tab-section space-y-4">
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80 flex flex-col md:flex-row gap-3 justify-between">
          <div class="flex flex-1 gap-2">
            <div class="relative flex-1">
              <input type="text" id="searchInput" oninput="renderInventory()" placeholder="Tìm theo MaSP (CAMERA, RAM, SSD...) hoặc Tên sản phẩm..." class="w-full pl-9 pr-4 py-2.5 bg-slate-50 border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none" />
              <span class="absolute left-3 top-2.5 text-slate-400">🔍</span>
            </div>
            <select id="groupFilter" onchange="renderInventory()" class="bg-slate-50 border border-slate-300 rounded-lg px-3 py-2.5 text-sm font-medium text-slate-700 outline-none focus:ring-2 focus:ring-blue-500 max-w-[150px] sm:max-w-[210px]">
              <option value="">Tất cả MaSP</option>
            </select>
          </div>
          <div class="flex flex-wrap gap-2 justify-end">
            <button onclick="toggleLowStockFilter()" id="btnLowFilter" class="px-3 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50 transition">
              ⚠️ Tồn thấp (≤1)
            </button>
            <label id="btnImportExcelWrap" class="cursor-pointer bg-slate-100 hover:bg-slate-200 text-slate-700 px-3 py-2 rounded-lg text-sm font-medium flex items-center gap-1 border border-slate-300 transition">
              <span>📂 Nạp Excel</span>
              <input type="file" id="importExcelInput" accept=".xlsx,.xls" class="hidden" onchange="handleImportExcel(event)" />
            </label>
            <button id="btnAddProduct" onclick="openAddProductModal()" class="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg text-sm font-semibold shadow-sm transition flex items-center gap-1">
              <span>+ Thêm Mã Mới</span>
            </button>
          </div>
        </div>

        <!-- Inventory Table -->
        <div class="bg-white rounded-xl shadow-sm border border-slate-200/80 overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-left border-collapse">
              <thead>
                <tr class="bg-slate-800 text-white text-xs uppercase tracking-wider">
                  <th class="py-3 px-3 font-semibold w-10 text-center">#</th>
                  <th class="py-3 px-3 font-semibold">MaSP</th>
                  <th class="py-3 px-3 font-semibold min-w-[240px]">TenSP (Tên Linh Kiện / Thiết Bị)</th>
                  <th class="py-3 px-3 font-semibold text-center">TonKho</th>
                  <th class="py-3 px-3 font-semibold text-right">GiaBan (VNĐ)</th>
                  <th class="py-3 px-3 font-semibold text-center">DonVi</th>
                  <th class="py-3 px-3 font-semibold min-w-[150px]">GhiChu</th>
                  <th class="py-3 px-3 font-semibold text-center">Thao tác</th>
                </tr>
              </thead>
              <tbody id="inventoryTableBody" class="divide-y divide-slate-200 text-sm">
              </tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- TAB 2: NHẬP KHO -->
      <section id="tab-inbound" class="tab-section hidden">
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-5">
          <div class="lg:col-span-2 bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
            <div class="flex items-center justify-between border-b pb-3">
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">📥 Lập Phiếu Nhập Kho Linh Kiện</h2>
              <span class="text-xs bg-blue-50 text-blue-700 font-semibold px-2.5 py-1 rounded-md" id="inboundVoucherCode">PN-20261201-01</span>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Nhà cung cấp / Nguồn nhập</label>
                <input type="text" id="inSupplier" placeholder="VD: Viễn Sơn, Thủy Linh, Dahua VN..." class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Người nhận / Thủ kho</label>
                <input type="text" id="inStaff" value="Kho QNC" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-slate-50" />
              </div>
            </div>

            <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-3">
              <div class="flex items-center justify-between">
                <span class="text-xs font-bold uppercase text-slate-600">Thêm mặt hàng vào phiếu nhập</span>
                <button onclick="openAddProductModal()" class="text-xs text-blue-600 font-semibold hover:underline">+ Tạo mã sản phẩm mới</button>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-6">
                  <select id="inProductSelect" onchange="onSelectInboundProduct()" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                  </select>
                </div>
                <div class="sm:col-span-2">
                  <input type="number" id="inQty" value="1" min="1" placeholder="SL" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm text-center font-semibold" />
                </div>
                <div class="sm:col-span-4">
                  <input type="number" id="inCostPrice" placeholder="Giá nhập (tuỳ chọn)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm" />
                </div>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-8">
                  <input type="text" id="inNoteUpdate" placeholder="Cập nhật GhiChu (VD: Kệ A2 - Bảo hành 36T, Serial...)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm" />
                </div>
                <div class="sm:col-span-4">
                  <button onclick="addToInboundCart()" class="w-full bg-blue-600 hover:bg-blue-700 text-white font-semibold py-2 px-3 rounded-lg text-sm transition">
                    + Thêm vào phiếu
                  </button>
                </div>
              </div>
            </div>

            <div class="overflow-x-auto border rounded-lg">
              <table class="w-full text-left text-sm">
                <thead class="bg-slate-100 text-slate-600 text-xs uppercase">
                  <tr>
                    <th class="p-2.5">MaSP</th>
                    <th class="p-2.5">Tên sản phẩm</th>
                    <th class="p-2.5 text-center">SL Nhập</th>
                    <th class="p-2.5 text-right">Đơn giá nhập</th>
                    <th class="p-2.5">Ghi chú mới</th>
                    <th class="p-2.5 text-center">Xóa</th>
                  </tr>
                </thead>
                <tbody id="inboundCartBody" class="divide-y">
                  <tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có linh kiện nào trong phiếu nhập</td></tr>
                </tbody>
              </table>
            </div>

            <div class="flex justify-end gap-2 pt-2">
              <button onclick="clearInboundCart()" class="px-4 py-2 border border-slate-300 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-50">Làm mới</button>
              <button onclick="submitInboundVoucher()" class="px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-sm font-bold shadow">
                ✅ Xác Nhận Nhập Kho & Đồng Bộ
              </button>
            </div>
          </div>

          <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3 h-fit">
            <h3 class="font-bold text-slate-800 text-base">☁️ Tự động đồng bộ Cloud & Bot</h3>
            <p class="text-xs text-slate-600 leading-relaxed">
              Mọi phiếu nhập kho đều tự động ghi nhận tài khoản người thực hiện và đồng bộ ngay lên Google Sheets QNC.
            </p>
          </div>
        </div>
      </section>

      <!-- TAB 3: XUẤT BÁN / GIAO KỸ THUẬT -->
      <section id="tab-outbound" class="tab-section hidden">
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-5">
          <div class="lg:col-span-2 bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
            <div class="flex items-center justify-between border-b pb-3">
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">📤 Lập Phiếu Xuất Bán / Giao Kỹ Thuật</h2>
              <span class="text-xs bg-indigo-50 text-indigo-700 font-semibold px-2.5 py-1 rounded-md" id="outboundVoucherCode">PX-20261201-01</span>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Loại xuất kho</label>
                <select id="outType" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white">
                  <option value="Bán lẻ / Khách hàng">Bán lẻ / Khách hàng</option>
                  <option value="Xuất Kỹ Thuật lắp đặt">Xuất Kỹ Thuật lắp đặt</option>
                  <option value="Dự án / Cơ quan">Dự án / Cơ quan</option>
                  <option value="Xuất bảo hành / Đổi trả">Xuất bảo hành / Đổi trả</option>
                </select>
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Khách hàng / Kỹ thuật nhận</label>
                <input type="text" id="outCustomer" placeholder="Tên khách hàng hoặc KTV..." class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">SĐT / Địa chỉ lắp đặt</label>
                <input type="text" id="outPhone" placeholder="090x... / Phường Nghĩa Lộ" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm" />
              </div>
            </div>

            <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-3">
              <span class="text-xs font-bold uppercase text-slate-600 block">Chọn linh kiện / thiết bị xuất kho</span>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-6 relative" id="outSearchWrapper">
                  <input type="hidden" id="outProductSelect" value="" />
                  <div class="relative">
                    <input type="text" id="outProductSearchInput" autocomplete="off"
                      oninput="filterOutboundSuggestions()"
                      onfocus="filterOutboundSuggestions()"
                      placeholder="🔍 Gõ MaSP hoặc tên linh kiện (VD: ssd, dahua, ram)..."
                      class="w-full pl-3 pr-8 py-2 bg-white border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none" />
                    <button type="button" id="btnClearOutSearch" onclick="clearOutboundSearch()" class="hidden absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 text-sm font-bold px-1" title="Xóa tìm kiếm">&times;</button>
                  </div>
                  <div id="outProductSuggestBox" class="hidden absolute left-0 right-0 mt-1 bg-white border border-slate-300 rounded-xl shadow-xl z-40 max-h-64 overflow-y-auto divide-y divide-slate-100 text-xs"></div>
                </div>
                <div class="sm:col-span-2">
                  <input type="number" id="outQty" value="1" min="1" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm text-center font-semibold" />
                </div>
                <div class="sm:col-span-4">
                  <input type="number" id="outPrice" placeholder="Đơn giá bán" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm font-semibold text-emerald-700" />
                </div>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-8">
                  <input type="text" id="outSerial" placeholder="Số Serial / IMEI / Ghi chú bảo hành trên phiếu xuất..." class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm" />
                </div>
                <div class="sm:col-span-4">
                  <button onclick="addToOutboundCart()" class="w-full bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded-lg text-sm transition">
                    + Thêm vào đơn
                  </button>
                </div>
              </div>
            </div>

            <div class="overflow-x-auto border rounded-lg">
              <table class="w-full text-left text-sm">
                <thead class="bg-slate-100 text-slate-600 text-xs uppercase">
                  <tr>
                    <th class="p-2.5">MaSP</th>
                    <th class="p-2.5">Tên thiết bị</th>
                    <th class="p-2.5 text-center">SL</th>
                    <th class="p-2.5 text-right">Đơn giá</th>
                    <th class="p-2.5 text-right">Thành tiền</th>
                    <th class="p-2.5 text-center">Xóa</th>
                  </tr>
                </thead>
                <tbody id="outboundCartBody" class="divide-y">
                  <tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có sản phẩm nào trong phiếu xuất</td></tr>
                </tbody>
                <tfoot class="bg-slate-50 font-bold text-slate-800">
                  <tr>
                    <td colspan="4" class="p-2.5 text-right">Tổng cộng thanh toán:</td>
                    <td class="p-2.5 text-right text-indigo-700 text-base" id="outboundTotalAmount">0 đ</td>
                    <td></td>
                  </tr>
                </tfoot>
              </table>
            </div>

            <div class="flex flex-wrap justify-end gap-2 pt-2">
              <button onclick="clearOutboundCart()" class="px-4 py-2 border border-slate-300 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-50">Hủy đơn</button>
              <button onclick="openOutboundPrintPreview()" class="px-4 py-2.5 bg-amber-500 hover:bg-amber-600 text-white rounded-lg text-sm font-bold shadow transition">
                👁️ Print Preview (Xem Trước A5)
              </button>
              <button onclick="submitOutboundVoucher(true)" class="px-4 py-2.5 bg-slate-800 hover:bg-slate-900 text-white rounded-lg text-sm font-semibold shadow">
                🖨️ Xuất Kho & In Phiếu QNC
              </button>
              <button onclick="submitOutboundVoucher(false)" class="px-5 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-bold shadow">
                ✅ Xác Nhận Xuất Kho & Đồng Bộ
              </button>
            </div>
          </div>

          <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3 h-fit text-center">
            <div class="flex items-center justify-between border-b pb-2">
              <h3 class="font-bold text-slate-800 text-sm">📱 Mã VietQR Thanh Toán</h3>
              <span class="text-[11px] font-semibold px-2 py-0.5 rounded bg-blue-50 text-blue-700">VietinBank</span>
            </div>
            <div class="bg-slate-50 p-3 rounded-xl border border-slate-200 flex flex-col items-center justify-center">
              <img id="outboundLiveQrImg" src="https://img.vietqr.io/image/ICB-110002954797-compact2.png?amount=0&addInfo=THANH%20TOAN%20QNC&accountName=CONG%20TY%20TNHH%20MTV%20CONG%20NGHE%20QNC" alt="VietQR VietinBank QNC" class="w-48 h-48 object-contain rounded-lg bg-white p-1 shadow-xs" />
              <div class="mt-2 text-xs font-bold text-slate-800" id="qrAccountNameDisplay">CONG TY TNHH MTV CONG NGHE QNC</div>
              <div class="text-xs font-mono font-semibold text-blue-700" id="qrAccountNoDisplay">STK: 110002954797 • VietinBank</div>
              <div class="text-sm font-bold text-emerald-700 mt-1" id="qrAmountDisplay">0 đ</div>
            </div>
            <button type="button" onclick="openQrModalFromOutbound()" class="w-full py-2 bg-sky-600 hover:bg-sky-700 text-white rounded-lg text-xs font-bold shadow-xs transition">
              🔍 Phóng To Mã QR Cho Khách Quét
            </button>
            <p class="text-[11px] text-slate-500 leading-relaxed text-left">
              Mã QR tự động điền sẵn <b>số tiền đơn hàng</b> và <b>mã phiếu xuất</b>. Khi bấm <b>Xuất Kho & In Phiếu QNC</b>, mã QR cũng tự động in kèm ở góc dưới phiếu.
            </p>
          </div>
        </div>
      </section>

      <!-- TAB 4: BÁO CÁO BÁN HÀNG & LỊCH SỬ GIAO DỊCH -->
      <section id="tab-history" class="tab-section hidden space-y-4">
        <!-- Thanh lọc thời gian dùng chung cho Báo cáo & Lịch sử -->
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <div class="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
            <div>
              <h2 class="text-lg font-bold text-slate-800">📊 Báo Cáo Bán Hàng & Nhật Ký Nhập – Xuất</h2>
              <p class="text-xs text-slate-500" id="reportPeriodSubtitle">Đang xem: Tất cả thời gian</p>
            </div>
            <div id="adminExportBtns" class="hidden flex flex-wrap gap-2">
              <button onclick="exportPeriodReportExcel()" class="bg-emerald-600 hover:bg-emerald-700 text-white px-3.5 py-2 rounded-lg text-xs font-bold shadow-xs">
                📥 Xuất Excel Kỳ Này
              </button>
              <button onclick="exportFullReportExcel()" class="bg-slate-800 hover:bg-slate-700 text-white px-3.5 py-2 rounded-lg text-xs font-semibold">
                📊 Xuất Tổng Hợp (.xlsx)
              </button>
            </div>
          </div>

          <div class="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <div class="flex flex-wrap items-center gap-1.5">
              <button type="button" onclick="setReportPeriod('today')" id="btnPeriod-today" class="period-btn px-3 py-1.5 rounded-lg text-xs font-semibold border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 transition">Hôm nay</button>
              <button type="button" onclick="setReportPeriod('week')" id="btnPeriod-week" class="period-btn px-3 py-1.5 rounded-lg text-xs font-semibold border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 transition">Tuần này</button>
              <button type="button" onclick="setReportPeriod('month')" id="btnPeriod-month" class="period-btn px-3 py-1.5 rounded-lg text-xs font-semibold border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 transition">Tháng này</button>
              <button type="button" onclick="setReportPeriod('all')" id="btnPeriod-all" class="period-btn px-3 py-1.5 rounded-lg text-xs font-semibold border border-blue-600 bg-blue-600 text-white transition">Tất cả</button>
            </div>
            <div class="flex flex-wrap items-center gap-2 text-xs">
              <div class="flex items-center gap-1">
                <span class="text-slate-500 font-medium">Từ:</span>
                <input type="date" id="repDateFrom" onchange="onCustomDateChange()" class="px-2 py-1.5 border border-slate-300 rounded-lg text-xs bg-slate-50" />
              </div>
              <div class="flex items-center gap-1">
                <span class="text-slate-500 font-medium">Đến:</span>
                <input type="date" id="repDateTo" onchange="onCustomDateChange()" class="px-2 py-1.5 border border-slate-300 rounded-lg text-xs bg-slate-50" />
              </div>
              <select id="repTypeFilter" onchange="renderHistory()" class="px-2.5 py-1.5 border border-slate-300 rounded-lg text-xs font-medium bg-slate-50 text-slate-700">
                <option value="all">Tất cả loại phiếu</option>
                <option value="XUẤT KHO">Chỉ Xuất kho</option>
                <option value="NHẬP KHO">Chỉ Nhập kho</option>
              </select>
            </div>
          </div>
        </div>

        <!-- KHUNG BÁO CÁO DOANH THU (CHỈ HIỂN THỊ CHO ADMIN) -->
        <div id="adminReportPanel" class="hidden space-y-4">
          <div class="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div class="bg-white p-4 rounded-xl shadow-sm border border-emerald-200/80">
              <div class="text-[11px] font-bold text-emerald-700 uppercase">💰 Doanh thu bán hàng</div>
              <div id="repRevenue" class="mt-1 text-lg sm:text-2xl font-extrabold text-emerald-600">0 đ</div>
              <div id="repRevenueSub" class="text-[11px] text-slate-500 mt-0.5">0 đơn xuất kho</div>
            </div>
            <div class="bg-white p-4 rounded-xl shadow-sm border border-indigo-200/80">
              <div class="text-[11px] font-bold text-indigo-700 uppercase">📦 SL linh kiện đã xuất</div>
              <div id="repItemsSold" class="mt-1 text-2xl font-extrabold text-indigo-700">0</div>
              <div class="text-[11px] text-slate-500 mt-0.5">Tổng đơn vị tính</div>
            </div>
            <div class="bg-white p-4 rounded-xl shadow-sm border border-sky-200/80">
              <div class="text-[11px] font-bold text-sky-700 uppercase">🧾 Phiếu nhập / xuất</div>
              <div id="repVoucherSummary" class="mt-1 text-xl font-extrabold text-slate-800">0 / 0</div>
              <div class="text-[11px] text-slate-500 mt-0.5">Nhập kho / Xuất kho</div>
            </div>
            <div class="bg-white p-4 rounded-xl shadow-sm border border-amber-200/80">
              <div class="text-[11px] font-bold text-amber-700 uppercase">📥 Tổng giá trị nhập</div>
              <div id="repInboundTotal" class="mt-1 text-lg sm:text-2xl font-extrabold text-amber-600">0 đ</div>
              <div class="text-[11px] text-slate-500 mt-0.5">Theo đơn giá nhập ghi nhận</div>
            </div>
          </div>

          <!-- Phân bổ theo loại xuất & Top mặt hàng bán chạy -->
          <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
            <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80 space-y-2.5">
              <h3 class="font-bold text-sm text-slate-800 border-b pb-2">📌 Doanh Thu Theo Kênh Xuất</h3>
              <div id="repChannelBreakdown" class="space-y-2 text-xs">
                <div class="text-slate-400 text-center py-3">Chưa có dữ liệu xuất bán trong kỳ</div>
              </div>
            </div>

            <div class="lg:col-span-2 bg-white rounded-xl shadow-sm border border-slate-200/80 overflow-hidden">
              <div class="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
                <h3 class="font-bold text-sm text-slate-800">🏆 Top Mặt Hàng Bán Chạy Trong Kỳ</h3>
                <span id="repTopCount" class="text-[11px] font-semibold text-blue-700 bg-blue-50 px-2 py-0.5 rounded-full">0 mặt hàng</span>
              </div>
              <div class="overflow-x-auto max-h-56 overflow-y-auto">
                <table class="w-full text-left text-xs">
                  <thead class="bg-slate-100 text-slate-600 uppercase sticky top-0">
                    <tr>
                      <th class="p-2.5 text-center w-8">#</th>
                      <th class="p-2.5">MaSP</th>
                      <th class="p-2.5">Tên sản phẩm</th>
                      <th class="p-2.5 text-center">SL Xuất</th>
                      <th class="p-2.5 text-right">Doanh Thu</th>
                    </tr>
                  </thead>
                  <tbody id="repTopProductsBody" class="divide-y divide-slate-100">
                    <tr><td colspan="5" class="p-4 text-center text-slate-400">Chưa có dữ liệu bán hàng trong kỳ này</td></tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>

        <!-- Bảng lịch sử chi tiết phiếu -->
        <div class="bg-white rounded-xl shadow-sm border border-slate-200/80 overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-left text-sm">
              <thead class="bg-slate-800 text-white text-xs uppercase">
                <tr>
                  <th class="p-3">Mã Phiếu</th>
                  <th class="p-3">Thời Gian</th>
                  <th class="p-3">Loại</th>
                  <th class="p-3">Đối Tác / Khách</th>
                  <th class="p-3">Người Lập</th>
                  <th class="p-3">Chi Tiết Mặt Hàng</th>
                  <th id="histTotalHeader" class="p-3 text-right">Tổng Tiền</th>
                  <th class="p-3 text-center">In Phiếu</th>
                </tr>
              </thead>
              <tbody id="historyTableBody" class="divide-y divide-slate-200">
              </tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- TAB 5: CẤU HÌNH CLOUD, USER & BOT TELEGRAM -->
      <section id="tab-sync" class="tab-section hidden space-y-5">

        <!-- QUẢN LÝ TÀI KHOẢN ĐĂNG NHẬP (ADMIN ONLY) -->
        <div id="userManagementCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b pb-3">
            <div>
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">👥 Quản Lý Tài Khoản Đăng Nhập (User Login)</h2>
              <p class="text-xs text-slate-500">Tạo tài khoản cho nhân viên kho và kỹ thuật viên. Danh sách User tự động đồng bộ lên sheet <b>Users</b> của Google Sheets.</p>
            </div>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-12 gap-2 bg-slate-50 p-3.5 rounded-xl border border-slate-200">
            <div class="sm:col-span-3">
              <input type="text" id="newUsername" placeholder="Tên đăng nhập (vd: ktv1)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm lowercase" />
            </div>
            <div class="sm:col-span-3">
              <input type="text" id="newPassword" placeholder="Mật khẩu" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm" />
            </div>
            <div class="sm:col-span-3">
              <input type="text" id="newFullName" placeholder="Họ tên hiển thị (vd: Anh Tuấn)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm" />
            </div>
            <div class="sm:col-span-3 flex gap-2">
              <select id="newUserRole" class="flex-1 px-2.5 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                <option value="kythuat">Kỹ thuật / Bán hàng</option>
                <option value="kho">Thủ kho</option>
                <option value="admin">Quản trị (Admin)</option>
              </select>
              <button onclick="addNewUser()" class="bg-blue-600 hover:bg-blue-700 text-white px-3.5 py-2 rounded-lg text-sm font-bold whitespace-nowrap">
                + Tạo
              </button>
            </div>
          </div>

          <div class="overflow-x-auto border rounded-lg">
            <table class="w-full text-left text-sm">
              <thead class="bg-slate-100 text-slate-700 text-xs uppercase">
                <tr>
                  <th class="p-2.5">Username</th>
                  <th class="p-2.5">Họ Tên</th>
                  <th class="p-2.5">Quyền Hạn</th>
                  <th class="p-2.5">Mật Khẩu</th>
                  <th class="p-2.5 text-center">Thao Tác</th>
                </tr>
              </thead>
              <tbody id="usersTableBody" class="divide-y">
              </tbody>
            </table>
          </div>
        </div>

        <!-- Card 1: Trạng thái Đồng Bộ Cloud (URL gắn cố định trong mã nguồn) -->
        <div id="cloudConfigCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b pb-3">
            <div>
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">☁️ Đồng Bộ Dữ Liệu Cloud (Google Sheets)</h2>
              <p class="text-xs text-slate-500">Kết nối máy chủ Google Sheets đã được gắn cố định trong hệ thống — tự động đồng bộ trên mọi trình duyệt và thiết bị.</p>
            </div>
            <span id="syncLastTime" class="text-xs font-medium text-slate-500 bg-slate-100 px-2.5 py-1 rounded">Chưa đồng bộ</span>
          </div>

          <div class="flex flex-wrap items-center gap-2">
            <button onclick="forcePushAllToCloud()" class="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg text-xs sm:text-sm font-bold shadow-xs transition">
              ⬆️ Đẩy Dữ Liệu Lên Cloud Ngay
            </button>
            <button onclick="pullFromCloud(true)" class="bg-slate-800 hover:bg-slate-900 text-white px-4 py-2 rounded-lg text-xs sm:text-sm font-semibold transition">
              ⬇️ Tải Dữ Liệu Mới Từ Cloud
            </button>
          </div>
        </div>

        <!-- Card Bank VietQR Config -->
        <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <div class="flex items-center justify-between border-b pb-2">
            <h3 class="font-bold text-sm text-slate-800">🏦 Cấu Hình Tài Khoản Nhận Thanh Toán VietQR</h3>
            <span class="text-xs text-emerald-700 font-medium">Mặc định: VietinBank QNC</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Ngân hàng (Mã VietQR)</label>
              <select id="bankCodeInput" class="w-full px-3 py-2 border rounded-lg text-xs bg-white">
                <option value="ICB" selected>VietinBank (ICB)</option>
                <option value="VCB">Vietcombank (VCB)</option>
                <option value="BIDV">BIDV</option>
                <option value="VBA">Agribank (VBA)</option>
                <option value="MB">MB Bank (MB)</option>
                <option value="TCB">Techcombank (TCB)</option>
                <option value="ACB">ACB</option>
                <option value="STB">Sacombank (STB)</option>
              </select>
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Số tài khoản</label>
              <input type="text" id="bankAccNoInput" value="110002954797" class="w-full px-3 py-2 border rounded-lg text-xs font-mono font-bold" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Tên chủ tài khoản (Không dấu)</label>
              <input type="text" id="bankAccNameInput" value="CONG TY TNHH MTV CONG NGHE QNC" class="w-full px-3 py-2 border rounded-lg text-xs uppercase font-semibold" />
            </div>
          </div>
          <div>
            <button onclick="saveBankConfig()" class="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold">💾 Lưu Thông Tin Ngân Hàng</button>
          </div>
        </div>

        <!-- Card 2: Telegram Bot API -->
        <div id="tgConfigCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <h3 class="font-bold text-sm text-slate-800">🤖 Tùy chọn thêm: Tự động báo cáo qua Telegram Bot API</h3>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <input type="password" id="tgBotToken" placeholder="Bot Token (7123456:AAH...)" class="px-3 py-2 border rounded-lg text-xs" />
            <input type="text" id="tgChatId" placeholder="Chat ID (-100123456789)" class="px-3 py-2 border rounded-lg text-xs" />
            <label class="flex items-center gap-2 text-xs font-medium text-slate-700 px-3 py-2 bg-slate-50 rounded-lg border">
              <input type="checkbox" id="tgAutoNotify" class="rounded text-blue-600" />
              <span>Tự báo tin Telegram khi nhập/xuất</span>
            </label>
          </div>
          <div class="flex gap-2">
            <button onclick="saveTelegramConfig()" class="px-3.5 py-2 bg-slate-200 hover:bg-slate-300 text-slate-800 rounded-lg text-xs font-semibold">Lưu cấu hình Telegram</button>
            <button onclick="sendExcelToTelegram()" class="px-4 py-2 bg-sky-600 hover:bg-sky-700 text-white rounded-lg text-xs font-semibold">
              ✈️ Gửi file kho_hang.xlsx lên Telegram ngay
            </button>
          </div>
        </div>
      </section>

    </main>
  </div>

  <!-- MODAL: THÊM / SỬA MÃ SẢN PHẨM -->
  <div id="productModal" class="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 hidden flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-md w-full p-5 shadow-2xl space-y-4">
      <div class="flex justify-between items-center border-b pb-3">
        <h3 id="modalTitle" class="font-bold text-base text-slate-800">Thêm Linh Kiện / Thiết Bị Mới</h3>
        <button onclick="closeProductModal()" class="text-slate-400 hover:text-slate-700 text-xl font-bold">&times;</button>
      </div>
      <input type="hidden" id="editIndex" value="-1" />
      <div class="space-y-3 text-sm">
        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">MaSP (Mã nhóm) *</label>
            <input type="text" id="mMaSP" list="maspSuggestions" placeholder="VD: CAMERA, SSD, RAM" class="w-full px-3 py-2 border rounded-lg uppercase font-semibold" />
            <datalist id="maspSuggestions"></datalist>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Đơn vị tính *</label>
            <input type="text" id="mDonVi" value="Cái" placeholder="Cái, Thẻ, Mét..." class="w-full px-3 py-2 border rounded-lg" />
          </div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">TenSP (Tên đầy đủ sản phẩm) *</label>
          <input type="text" id="mTenSP" placeholder="VD: Camera Dahua DH-IPC-HFW1230S1P..." class="w-full px-3 py-2 border rounded-lg" />
        </div>
        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Tồn kho hiện tại *</label>
            <input type="number" id="mTonKho" value="1" min="0" class="w-full px-3 py-2 border rounded-lg font-semibold" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Giá bán (VNĐ) *</label>
            <input type="number" id="mGiaBan" value="0" min="0" step="1000" class="w-full px-3 py-2 border rounded-lg font-semibold text-emerald-700" />
          </div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">Ghi chú (Vị trí kệ / Bảo hành)</label>
          <input type="text" id="mGhiChu" placeholder="VD: Kệ A1 - Bảo hành 24T" class="w-full px-3 py-2 border rounded-lg" />
        </div>
      </div>
      <div class="flex justify-end gap-2 pt-2 border-t">
        <button onclick="closeProductModal()" class="px-4 py-2 border rounded-lg text-sm font-medium text-slate-600">Hủy</button>
        <button onclick="saveProductModal()" class="px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-sm font-bold">Lưu & Đồng Bộ Cloud</button>
      </div>
    </div>
  </div>

  <!-- MODAL: PHÓNG TO MÃ QR THANH TOÁN CHO KHÁCH -->
  <div id="qrPaymentModal" class="fixed inset-0 bg-slate-950/80 backdrop-blur-xs z-50 hidden flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-sm w-full p-5 shadow-2xl text-center space-y-3 border border-slate-200">
      <div class="flex justify-between items-center border-b pb-2">
        <span class="font-bold text-sm text-slate-800">📱 Quét Mã Thanh Toán VietQR</span>
        <button onclick="closeQrModal()" class="text-slate-400 hover:text-slate-700 text-2xl font-bold leading-none">&times;</button>
      </div>
      <div class="bg-gradient-to-b from-blue-50 to-white p-3 rounded-xl border border-blue-100">
        <img id="modalQrImg" src="" alt="VietQR" class="w-64 h-64 mx-auto object-contain rounded-lg bg-white p-1.5 shadow" />
      </div>
      <div class="space-y-1">
        <div id="modalQrAccName" class="font-bold text-sm text-slate-900">CONG TY TNHH MTV CONG NGHE QNC</div>
        <div id="modalQrBankInfo" class="text-xs font-mono font-semibold text-blue-700">VietinBank • STK: 110002954797</div>
        <div id="modalQrAmount" class="text-xl font-extrabold text-emerald-600 pt-1">0 đ</div>
        <div id="modalQrContent" class="text-xs text-slate-500 bg-slate-100 py-1 px-2 rounded font-mono">ND: THANH TOAN QNC</div>
      </div>
      <button onclick="closeQrModal()" class="w-full py-2.5 bg-slate-800 hover:bg-slate-900 text-white rounded-xl text-sm font-bold">Đóng</button>
    </div>
  </div>

  <!-- MODAL: PRINT PREVIEW (XEM TRƯỚC PHIẾU IN KHỔ A5) -->
  <div id="printPreviewModal" class="fixed inset-0 bg-slate-950/80 backdrop-blur-xs z-50 hidden flex items-center justify-center p-2 sm:p-4 no-print">
    <div class="bg-slate-100 rounded-2xl max-w-2xl w-full max-h-[94vh] flex flex-col shadow-2xl border border-slate-300 overflow-hidden">
      <div class="px-4 py-3 bg-slate-900 text-white flex items-center justify-between shrink-0">
        <div class="flex items-center gap-2">
          <span>👁️</span>
          <div>
            <h3 class="font-bold text-sm sm:text-base leading-tight">Print Preview — Xem Trước Phiếu In (Khổ A5)</h3>
            <p id="previewModeNote" class="text-[11px] text-amber-300">Bản xem trước nháp • Chưa trừ tồn kho</p>
          </div>
        </div>
        <button onclick="closePrintPreview()" class="text-slate-300 hover:text-white text-2xl font-bold leading-none px-1">&times;</button>
      </div>

      <div class="flex-1 overflow-y-auto p-3 sm:p-6 flex justify-center bg-slate-200/80">
        <div id="printPreviewPaper" class="bg-white shadow-xl border border-slate-300 w-full max-w-[148mm] min-h-[180mm] p-4 sm:p-[8mm] text-black">
          <div id="printPreviewContent"></div>
        </div>
      </div>

      <div class="px-4 py-3 bg-white border-t border-slate-200 flex flex-wrap items-center justify-end gap-2 shrink-0">
        <button onclick="closePrintPreview()" class="px-4 py-2 border border-slate-300 rounded-lg text-xs sm:text-sm font-medium text-slate-700 hover:bg-slate-50">
          Đóng / Sửa lại
        </button>
        <button id="btnPreviewPrintDraft" onclick="printCurrentPreviewOnly()" class="px-4 py-2 bg-slate-700 hover:bg-slate-800 text-white rounded-lg text-xs sm:text-sm font-semibold shadow">
          🖨️ In Nháp (Chưa trừ kho)
        </button>
        <button id="btnPreviewConfirmAndPrint" onclick="confirmOutboundAndPrintFromPreview()" class="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-xs sm:text-sm font-bold shadow">
          ✅ Xác Nhận Xuất Kho & In Ngay
        </button>
        <button id="btnPreviewPrintHistory" onclick="printCurrentPreviewOnly()" class="hidden px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs sm:text-sm font-bold shadow">
          🖨️ In Phiếu A5 Ngay
        </button>
      </div>
    </div>
  </div>

  <!-- HIDDEN PRINT AREA -->
  <div id="printArea" class="hidden"></div>

  <!-- Toast Notification -->
  <div id="toast" class="fixed bottom-16 md:bottom-5 right-5 bg-slate-900 text-white px-4 py-3 rounded-xl shadow-lg text-sm font-medium transform translate-y-20 opacity-0 transition-all duration-300 z-50"></div>

  <script>
    const INITIAL_INVENTORY = [{"MaSP": "BKAV", "TenSP": "Phần mềm diệt virus BKAV Pro 1PC", "TonKho": 1, "GiaBan": 250000, "DonVi": "Thẻ", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera Dahua IP xoay 360 độ 2MP ngoài trời", "TonKho": 2, "GiaBan": 25000000, "DonVi": "Cái", "GhiChu": "Kệ A1 - Bảo hành 24T"}, {"MaSP": "CAMERA", "TenSP": "Camera IP IMOU 4G IIPC-K7FP-3H0TE, 3MP, full color, quay 355°, đèn cảnh báo", "TonKho": 1, "GiaBan": 1350000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera Imou", "TonKho": 1, "GiaBan": 1100000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera quan sát IMOU IPC F52FP", "TonKho": 1, "GiaBan": 1200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPHDMI3M", "TenSP": "Cáp HDMI 3m", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPHDMI5M", "TenSP": "Cáp HDMI 5m", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPMANG", "TenSP": "Dây cáp mạng Cat6 (Thùng 305m)", "TonKho": 1, "GiaBan": 11000, "DonVi": "Mét", "GhiChu": "Kho tầng 1"}, {"MaSP": "CAPMAYIN", "TenSP": "Cáp máy USB in 1,5m", "TonKho": 1, "GiaBan": 90000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPMAYIN", "TenSP": "Cáp máy USB in 3m", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CASE", "TenSP": "Case XIGMATEK MYX AIR 3F", "TonKho": 1, "GiaBan": 750000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CASE", "TenSP": "Vỏ thùng máy tính VSP 2896", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTCODAY", "TenSP": "Chuột có dây Logitech B100", "TonKho": 1, "GiaBan": 130000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTKODAY", "TenSP": "Chuột không dây Logitech B175", "TonKho": 1, "GiaBan": 220000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTKODAY", "TenSP": "Chuột Không Dây DAREU LM135G", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CPU", "TenSP": "CPU INTEL CORE I5 14600KF", "TonKho": 1, "GiaBan": 5650000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CPU", "TenSP": "CPU i3 14100 tray new", "TonKho": 1, "GiaBan": 3300000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CUMDRUM", "TenSP": "Cụm drum", "TonKho": 1, "GiaBan": 550000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "DRUMMAYIN", "TenSP": "Thay drum", "TonKho": 1, "GiaBan": 180000, "DonVi": "Thanh", "GhiChu": ""}, {"MaSP": "FAN", "TenSP": "FAN CPU Gen 12 Socket 1700", "TonKho": 1, "GiaBan": 230000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "GATMAYIN", "TenSP": "Thay gat", "TonKho": 1, "GiaBan": 150000, "DonVi": "Thanh", "GhiChu": ""}, {"MaSP": "GIAYIN", "TenSP": "giấy in nhiệt K57 x 38 ( thùng 100 cuộn)", "TonKho": 1, "GiaBan": 450000, "DonVi": "Thùng", "GhiChu": ""}, {"MaSP": "HOPMUCCOQUAN", "TenSP": "Hộp mực máy in bán cơ quan", "TonKho": 1, "GiaBan": 600000, "DonVi": "Hộp", "GhiChu": ""}, {"MaSP": "HOPMUCMAYIN2", "TenSP": "Hộp mực máy in bán khách lẻ", "TonKho": 1, "GiaBan": 400000, "DonVi": "Hộp", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 5 cổng 100MB", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 5 cổng 1GB", "TonKho": 1, "GiaBan": 385000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 8 cổng 100MB", "TonKho": 1, "GiaBan": 300000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 8 cổng 1GB", "TonKho": 1, "GiaBan": 425000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUBUSSB", "TenSP": "Bộ chia 4 cổng USB 2.0 Ugreen 20277 màu đen", "TonKho": 1, "GiaBan": 220000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "IN2900", "TenSP": "Máy in Canon LBP 2900", "TonKho": 1, "GiaBan": 4200000, "DonVi": "Cái", "GhiChu": "Đang về hàng"}, {"MaSP": "LAPTOPCU", "TenSP": "Dell 7290 i5 8th/8/128/HD 12.5inch", "TonKho": 3, "GiaBan": 4200000, "DonVi": "Cái", "GhiChu": "Tặng kèm chuột, lót chuột, túi xách"}, {"MaSP": "LAPTOPCU", "TenSP": "Dell latitude 5320 i5/8/256 13.3inch", "TonKho": 2, "GiaBan": 5600000, "DonVi": "Cái", "GhiChu": "Tặng kèm chuột, lót chuột, túi xách"}, {"MaSP": "LOEPMAYIN", "TenSP": "Cụm Lô ép máy in", "TonKho": 1, "GiaBan": 280000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "LOSAYMAYIN", "TenSP": "Lô sấy máy in", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "LOTCHUOT", "TenSP": "Lót chuột may viền (KT: 20*25)", "TonKho": 1, "GiaBan": 45000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MAIN", "TenSP": "MAIN ASUS PRIME H610M K DDR4", "TonKho": 1, "GiaBan": 1740000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MAIN", "TenSP": "Mainboard Asus B760M-A", "TonKho": 1, "GiaBan": 2850000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình LCD Dahua DHI-LM24-B221, 23.8 inch", "TonKho": 1, "GiaBan": 2200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình LCD ASUS 25inch VG259Q5A FHD IPS 200Hz HDMI, DP", "TonKho": 1, "GiaBan": 2900000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình Dell E2225HM (21.5\" - FHD - 100Hz- 5ms (VGA-HDMI-DP)", "TonKho": 1, "GiaBan": 2450000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH22IN", "TenSP": "Màn hình 22 in", "TonKho": 1, "GiaBan": 2000000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "PHIMLOGITECH", "TenSP": "Bàn phím Logitech K120", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "PINLAPTOP", "TenSP": "Pin laptop Hp Pavilion HT03XL ZIN", "TonKho": 1, "GiaBan": 485000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "RAM", "TenSP": "DDR4 8GB", "TonKho": 1, "GiaBan": 1450000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "RAM", "TenSP": "Bộ nhớ RAM OCPC SUPPER CLOCK 8GB/3200MHz DDR4 (tản nhiệt)", "TonKho": 1, "GiaBan": 1650000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SACMUC", "TenSP": "Sạc mực", "TonKho": 1, "GiaBan": 100000, "DonVi": "Bình", "GhiChu": ""}, {"MaSP": "SSD", "TenSP": "Ổ cứng 240 Lexar N100", "TonKho": 1, "GiaBan": 1750000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SSD", "TenSP": "Ổ cứng SSD 512GB NVMe ADATA", "TonKho": 1, "GiaBan": 2500000, "DonVi": "Cái", "GhiChu": "Tủ kính 2 - Bảo hành 36T"}, {"MaSP": "SSD", "TenSP": "Ổ cứng SSD HIKSEMI (2.5inchSATA3) dung lượng 512GB P/N:HS-SSD-WAVE(S) 512G", "TonKho": 1, "GiaBan": 1900000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SWITCH", "TenSP": "Switch MERCUSYS 6 cổng 10/100Mbps (4 cổng PoE+) MS106LP", "TonKho": 1, "GiaBan": 480000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "TRUCTU", "TenSP": "Trục từ máy in", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "WIFI", "TenSP": "Thiết bị thu phát wifi Ruijie RG-EW1200", "TonKho": 1, "GiaBan": 625000, "DonVi": "Cái", "GhiChu": ""}];
    // Đường dẫn Google Apps Script Web App mã hóa XOR + Base64 (dễ thay đổi chuỗi mã hóa khi cần):
    const DEFAULT_GAS_URL_KEY = "QNC2026_GAS";
    const DEFAULT_GAS_URL = "OTo3QkMIGXA0IiE4PjccV11ZOCskfTIhLh1dU1UtKDJ8ImECeVZLVT0wKgkfHhBbf3hFGgArOzIcEQBZBWZtInQmYQ05amNAXWhqeAZoNBtTe3dFCnAgOQcpBQpRAHMyMy4eOih1BHJkUydoJCs0LQ==";

    function decodeDefaultGasUrl(encodedStr, key = DEFAULT_GAS_URL_KEY) {
      if (!encodedStr) return '';
      try {
        const raw = atob(encodedStr.trim());
        let out = '';
        for (let i = 0; i < raw.length; i++) {
          out += String.fromCharCode(raw.charCodeAt(i) ^ key.charCodeAt(i % key.length));
        }
        return decodeURIComponent(escape(out)).trim();
      } catch (e) {
        return '';
      }
    }
    // Cấu hình mặc định Ngân hàng & Telegram (tự động cập nhật khi bấm Tải Bản Gắn Sẵn Link):
    const DEFAULT_APP_CONFIG = {
      bankCode: "ICB",
      accNo: "110002954797",
      accName: "CONG TY TNHH MTV CONG NGHE QNC",
      tgBotToken: "",
      tgChatId: "",
      tgAutoNotify: "false"
    };

    const DEFAULT_USERS = [
      { username: 'admin', password: 'qnc2026', fullName: 'Quản trị QNC', role: 'admin' },
      { username: 'kho', password: '123456', fullName: 'Thủ kho QNC', role: 'kho' },
      { username: 'kythuat', password: '123456', fullName: 'Kỹ thuật viên QNC', role: 'kythuat' }
    ];

    function getActiveGasUrl() {
      const direct = (DEFAULT_GAS_URL || '').trim();
      if (direct.startsWith('https://script.google.com/')) return direct;
      const decoded = decodeDefaultGasUrl(direct);
      if (decoded.startsWith('https://script.google.com/')) return decoded;
      return '';
    }

    let usersList = [];
    let currentUser = null;
    let inventory = [];
    let transactions = [];
    let inboundCart = [];
    let outboundCart = [];
    let onlyLowStock = false;

    // =========================================================================
    // HỆ THỐNG THÔNG BÁO QUẢ CHUÔNG BIẾN ĐỘNG MẶT HÀNG
    // =========================================================================
    let notifications = [];
    let unreadNotifCount = 0;
    let autoPollTimer = null;

    function playBellChime() {
      try {
        const AudioCtx = window.AudioContext || window.webkitAudioContext;
        if (!AudioCtx) return;
        const ctx = new AudioCtx();
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(880, ctx.currentTime);
        osc.frequency.exponentialRampToValueAtTime(1320, ctx.currentTime + 0.12);
        gain.gain.setValueAtTime(0.08, ctx.currentTime);
        gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.35);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start();
        osc.stop(ctx.currentTime + 0.35);
      } catch (e) {}
    }

    function addInventoryNotification(type, title, detail) {
      const item = {
        id: Date.now() + Math.random(),
        type: type,
        title: title,
        detail: detail,
        time: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit', second: '2-digit' }),
        read: false
      };
      notifications.unshift(item);
      if (notifications.length > 50) notifications.pop();
      unreadNotifCount++;
      renderNotifications();
      triggerBellAnimation();
      playBellChime();
    }

    function triggerBellAnimation() {
      const icon = document.getElementById('bellIconSpan');
      if (!icon) return;
      icon.classList.remove('bell-ringing');
      void icon.offsetWidth;
      icon.classList.add('bell-ringing');
    }

    function renderNotifications() {
      const badge = document.getElementById('notifBadge');
      const unreadText = document.getElementById('notifUnreadText');
      const body = document.getElementById('notifListBody');
      if (!badge || !body) return;

      if (unreadNotifCount > 0) {
        badge.textContent = unreadNotifCount > 99 ? '99+' : unreadNotifCount;
        badge.classList.remove('hidden');
      } else {
        badge.classList.add('hidden');
      }
      if (unreadText) unreadText.textContent = `${unreadNotifCount} mới`;

      if (notifications.length === 0) {
        body.innerHTML = '<div class="p-6 text-center text-slate-400">Chưa có biến động mặt hàng nào</div>';
        return;
      }

      body.innerHTML = '';
      notifications.forEach((n) => {
        let icon = '🔔';
        let colorBg = 'bg-slate-100 text-slate-700';
        if (n.type === 'in') { icon = '📥'; colorBg = 'bg-emerald-100 text-emerald-700'; }
        else if (n.type === 'out') { icon = '📤'; colorBg = 'bg-indigo-100 text-indigo-700'; }
        else if (n.type === 'add') { icon = '🆕'; colorBg = 'bg-blue-100 text-blue-700'; }
        else if (n.type === 'edit') { icon = '✏️'; colorBg = 'bg-amber-100 text-amber-700'; }
        else if (n.type === 'sync') { icon = '☁️'; colorBg = 'bg-sky-100 text-sky-700'; }

        const div = document.createElement('div');
        div.className = `p-3 flex items-start gap-2.5 transition ${n.read ? 'bg-white' : 'bg-blue-50/60'}`;
        div.innerHTML = `
          <div class="w-8 h-8 rounded-full ${colorBg} flex items-center justify-center text-sm shrink-0">${icon}</div>
          <div class="flex-1 min-w-0">
            <div class="flex items-center justify-between gap-2">
              <span class="font-bold text-slate-800 truncate">${n.title}</span>
              <span class="text-[10px] text-slate-400 shrink-0">${n.time}</span>
            </div>
            <div class="text-[11px] text-slate-600 mt-0.5 leading-snug">${n.detail}</div>
          </div>
          ${!n.read ? '<span class="w-2 h-2 rounded-full bg-rose-500 mt-1.5 shrink-0"></span>' : ''}
        `;
        body.appendChild(div);
      });
    }

    function toggleNotifDropdown(e) {
      if (e) e.stopPropagation();
      const dd = document.getElementById('notifDropdown');
      if (!dd) return;
      const willOpen = dd.classList.contains('hidden');
      dd.classList.toggle('hidden');
      if (willOpen && unreadNotifCount > 0) {
        markAllNotifsRead();
      }
    }

    function markAllNotifsRead() {
      notifications.forEach(n => n.read = true);
      unreadNotifCount = 0;
      renderNotifications();
    }

    function clearAllNotifs() {
      notifications = [];
      unreadNotifCount = 0;
      renderNotifications();
    }

    document.addEventListener('click', function(e) {
      const wrap = document.getElementById('notifWrapper');
      const dd = document.getElementById('notifDropdown');
      if (wrap && dd && !dd.classList.contains('hidden') && !wrap.contains(e.target)) {
        dd.classList.add('hidden');
      }
    });

    function detectInventoryChanges(oldInv, newInv) {
      if (!Array.isArray(oldInv) || oldInv.length === 0 || !Array.isArray(newInv)) return;
      const oldMap = new Map();
      oldInv.forEach(it => oldMap.set(`${it.MaSP}||${it.TenSP}`, it));

      const changes = [];
      newInv.forEach(it => {
        const key = `${it.MaSP}||${it.TenSP}`;
        const prev = oldMap.get(key);
        if (!prev) {
          changes.push({ type: 'add', title: `Thêm mã mới [${it.MaSP}]`, detail: `${it.TenSP} (Tồn: ${it.TonKho} ${it.DonVi})` });
        } else if (Number(prev.TonKho) !== Number(it.TonKho)) {
          const diff = Number(it.TonKho) - Number(prev.TonKho);
          const sign = diff > 0 ? `+${diff}` : `${diff}`;
          changes.push({
            type: diff > 0 ? 'in' : 'out',
            title: `Biến động tồn [${it.MaSP}] (${sign})`,
            detail: `${it.TenSP}: Tồn ${prev.TonKho} → ${it.TonKho} ${it.DonVi}`
          });
        } else if (Number(prev.GiaBan) !== Number(it.GiaBan)) {
          changes.push({
            type: 'edit',
            title: `Đổi giá [${it.MaSP}]`,
            detail: `${it.TenSP}: ${formatVND(prev.GiaBan)} → ${formatVND(it.GiaBan)}`
          });
        }
      });

      if (changes.length > 0 && changes.length <= 5) {
        changes.forEach(ch => addInventoryNotification(ch.type, ch.title, ch.detail));
      } else if (changes.length > 5) {
        addInventoryNotification('sync', `Cập nhật ${changes.length} mặt hàng từ Cloud`, 'Dữ liệu kho vừa được đồng bộ từ thiết bị khác.');
      }
    }

    function startAutoPollCloud() {
      if (autoPollTimer) clearInterval(autoPollTimer);
      autoPollTimer = setInterval(() => {
        if (currentUser && getActiveGasUrl()) {
          pullFromCloud(false, true);
        }
      }, 30000);
    }


    function initApp() {

      const savedUsers = localStorage.getItem('qnc_warehouse_users_v1');
      if (savedUsers) {
        usersList = JSON.parse(savedUsers);
      } else {
        usersList = JSON.parse(JSON.stringify(DEFAULT_USERS));
        localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      }

      const savedInv = localStorage.getItem('qnc_warehouse_inventory_v2');
      const savedTx = localStorage.getItem('qnc_warehouse_transactions_v2');
      if (savedInv) {
        inventory = JSON.parse(savedInv);
      } else {
        inventory = JSON.parse(JSON.stringify(INITIAL_INVENTORY));
        saveLocalState();
      }
      if (savedTx) {
        transactions = JSON.parse(savedTx);
      }

      localStorage.removeItem('qnc_gas_url');
      const savedGasUrl = getActiveGasUrl();
      applyConfigToInputs();

      // Xóa mọi phiên đăng nhập lưu vĩnh viễn cũ; chỉ giữ phiên tạm trong tab hiện tại (đóng trình duyệt là bắt đăng nhập lại)
      localStorage.removeItem('qnc_current_user');
      const sessionUserStr = sessionStorage.getItem('qnc_current_user');
      if (sessionUserStr) {
        try {
          currentUser = JSON.parse(sessionUserStr);
          enterApp();
        } catch (e) {}
      }

      if (savedGasUrl) {
        pullFromCloud(false);
      }
    }

    function toggleQuickAccounts() {
      const box = document.getElementById('quickAccountsBox');
      box.classList.toggle('hidden');
    }

    function handleLogin(e) {
      e.preventDefault();
      const uName = document.getElementById('loginUsername').value.trim().toLowerCase();
      const uPass = document.getElementById('loginPassword').value.trim();
      const errBox = document.getElementById('loginErrorMsg');

      const found = usersList.find(u => u.username.toLowerCase() === uName && u.password === uPass);
      if (!found) {
        errBox.textContent = '❌ Sai tên đăng nhập hoặc mật khẩu!';
        errBox.classList.remove('hidden');
        return;
      }

      errBox.classList.add('hidden');
      currentUser = found;
      localStorage.removeItem('qnc_current_user');
      sessionStorage.setItem('qnc_current_user', JSON.stringify(found));
      enterApp();
    }

    function logoutUser() {
      localStorage.removeItem('qnc_current_user');
      sessionStorage.removeItem('qnc_current_user');
      currentUser = null;
      if (autoPollTimer) { clearInterval(autoPollTimer); autoPollTimer = null; }
      clearAllNotifs();
      document.getElementById('appShell').classList.add('hidden');
      document.getElementById('loginOverlay').classList.remove('hidden');
      document.getElementById('loginPassword').value = '';
    }

    function getRoleLabel(role) {
      if (role === 'admin') return 'Quản trị viên';
      if (role === 'kho') return 'Thủ kho';
      return 'Kỹ thuật / Bán hàng';
    }

    function enterApp() {
      document.getElementById('loginOverlay').classList.add('hidden');
      document.getElementById('appShell').classList.remove('hidden');

      document.getElementById('currentUserDisplay').textContent = currentUser.fullName || currentUser.username;
      document.getElementById('currentRoleDisplay').textContent = getRoleLabel(currentUser.role);
      document.getElementById('inStaff').value = currentUser.fullName || currentUser.username;

      applyRolePermissions();
      updateVoucherCodes();
      refreshAll();
      startAutoPollCloud();
    }

    function applyRolePermissions() {
      const role = currentUser.role;
      const isAdmin = role === 'admin';
      const isKTV = role === 'kythuat';

      // Chỉ Admin mới thấy khung Quản lý User & Báo cáo Doanh thu
      document.getElementById('userManagementCard').style.display = isAdmin ? 'block' : 'none';
      const repPanel = document.getElementById('adminReportPanel');
      if (repPanel) repPanel.classList.toggle('hidden', !isAdmin);
      const expBtns = document.getElementById('adminExportBtns');
      if (expBtns) expBtns.classList.toggle('hidden', !isAdmin);
      const totalTh = document.getElementById('histTotalHeader');
      if (totalTh) totalTh.style.display = isAdmin ? '' : 'none';

      // Kỹ thuật viên không nhập kho / không sửa giá gốc / không import đè Excel
      document.getElementById('nav-inbound').style.display = isKTV ? 'none' : 'inline-block';
      document.getElementById('mnav-inbound').style.display = isKTV ? 'none' : 'flex';
      document.getElementById('btnAddProduct').style.display = isKTV ? 'none' : 'flex';
      document.getElementById('btnImportExcelWrap').style.display = isAdmin ? 'flex' : 'none';
    }

    // USER MANAGEMENT FUNCTIONS
    function renderUsersTable() {
      const tbody = document.getElementById('usersTableBody');
      if (!tbody) return;
      tbody.innerHTML = '';
      usersList.forEach((u, idx) => {
        const isProtected = u.username === 'admin';
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-blue-700">${u.username}</td>
          <td class="p-2.5 font-medium">${u.fullName}</td>
          <td class="p-2.5 text-xs">
            <span class="px-2 py-0.5 rounded-full font-semibold ${u.role === 'admin' ? 'bg-purple-100 text-purple-800' : (u.role === 'kho' ? 'bg-emerald-100 text-emerald-800' : 'bg-sky-100 text-sky-800')}">
              ${getRoleLabel(u.role)}
            </span>
          </td>
          <td class="p-2.5 font-mono text-xs text-slate-600">${u.password}</td>
          <td class="p-2.5 text-center space-x-1">
            <button onclick="changeUserPassword(${idx})" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-medium">🔑 Đổi MK</button>
            ${!isProtected ? `<button onclick="deleteUser(${idx})" class="px-2 py-1 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded text-xs font-medium">Xóa</button>` : ''}
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    async function addNewUser() {
      const username = document.getElementById('newUsername').value.trim().toLowerCase();
      const password = document.getElementById('newPassword').value.trim();
      const fullName = document.getElementById('newFullName').value.trim();
      const role = document.getElementById('newUserRole').value;

      if (!username || !password || !fullName) {
        alert('Vui lòng nhập đầy đủ Tên đăng nhập, Mật khẩu và Họ tên!');
        return;
      }
      if (usersList.some(u => u.username === username)) {
        alert('Tên đăng nhập này đã tồn tại!');
        return;
      }

      usersList.push({ username, password, fullName, role });
      localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      document.getElementById('newUsername').value = '';
      document.getElementById('newPassword').value = '';
      document.getElementById('newFullName').value = '';
      renderUsersTable();
      showToast(`✅ Đã tạo tài khoản "${username}"!`);
      await syncUsersToCloud();
    }

    async function changeUserPassword(idx) {
      const newPass = prompt(`Nhập mật khẩu mới cho tài khoản "${usersList[idx].username}":`, usersList[idx].password);
      if (newPass && newPass.trim()) {
        usersList[idx].password = newPass.trim();
        localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
        renderUsersTable();
        showToast('✅ Đã cập nhật mật khẩu!');
        await syncUsersToCloud();
      }
    }

    async function deleteUser(idx) {
      if (!confirm(`Xóa tài khoản "${usersList[idx].username}"?`)) return;
      usersList.splice(idx, 1);
      localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      renderUsersTable();
      showToast('🗑️ Đã xóa tài khoản!');
      await syncUsersToCloud();
    }

    async function syncUsersToCloud() {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;
      try {
        await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'syncUsers', users: usersList })
        });
      } catch (e) {}
    }

    function saveLocalState() {
      localStorage.setItem('qnc_warehouse_inventory_v2', JSON.stringify(inventory));
      localStorage.setItem('qnc_warehouse_transactions_v2', JSON.stringify(transactions));
    }

    function setCloudBadge(state, text) {
      const badge = document.getElementById('cloudStatusBadge');
      badge.className = 'cursor-pointer text-[10px] sm:text-xs px-2 py-0.5 rounded-full font-medium border ';
      if (state === 'ok') {
        badge.className += 'bg-emerald-500/20 text-emerald-300 border-emerald-500/40';
      } else if (state === 'syncing') {
        badge.className += 'bg-sky-500/20 text-sky-300 border-sky-500/40';
      } else if (state === 'error') {
        badge.className += 'bg-rose-500/20 text-rose-300 border-rose-500/40';
      } else {
        badge.className += 'bg-amber-500/20 text-amber-300 border-amber-500/40';
      }
      badge.textContent = text;
    }

    async function pushToCloud(txRecord = null) {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;

      setCloudBadge('syncing', '☁️ Đang đồng bộ...');
      try {
        const res = await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'syncAll',
            inventory: inventory,
            transaction: txRecord
          })
        });
        const data = await res.json();
        if (data.status === 'ok') {
          const timeStr = new Date().toLocaleTimeString('vi-VN');
          setCloudBadge('ok', '🟢 Cloud Đã Đồng Bộ');
          document.getElementById('syncLastTime').textContent = 'Đồng bộ lúc ' + timeStr;
        } else {
          setCloudBadge('error', '🔴 Lỗi Cloud');
        }
      } catch (err) {
        setCloudBadge('error', '🔴 Mất kết nối Cloud');
      }
    }

    async function pullFromCloud(notifyUser = true, isAutoPoll = false) {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) {
        if (notifyUser) {
          switchTab('sync');
          alert('Vui lòng dán Google Apps Script Web App URL vào ô cấu hình trước!');
        }
        return;
      }

      setCloudBadge('syncing', '🔄 Đang tải...');
      try {
        const res = await fetch(`${gasUrl}?action=getAll&t=${Date.now()}`);
        const data = await res.json();
        if (data.status === 'ok') {
          if (Array.isArray(data.inventory) && data.inventory.length > 0) {
            if (isAutoPoll || notifyUser) {
              detectInventoryChanges(inventory, data.inventory);
            }
            inventory = data.inventory;
          }
          if (Array.isArray(data.transactions)) {
            transactions = data.transactions;
          }
          if (Array.isArray(data.users) && data.users.length > 0) {
            usersList = data.users;
            localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
          }
          if (data.config && typeof data.config === 'object') {
            if (data.config.bankCode) localStorage.setItem('qnc_bank_code', data.config.bankCode);
            if (data.config.accNo) localStorage.setItem('qnc_bank_accno', data.config.accNo);
            if (data.config.accName) localStorage.setItem('qnc_bank_accname', data.config.accName);
            if (data.config.tgBotToken !== undefined) localStorage.setItem('qnc_tg_token', data.config.tgBotToken);
            if (data.config.tgChatId !== undefined) localStorage.setItem('qnc_tg_chatid', data.config.tgChatId);
            if (data.config.tgAutoNotify !== undefined) localStorage.setItem('qnc_tg_autonotify', data.config.tgAutoNotify);
            applyConfigToInputs();
          }
          saveLocalState();
          updateVoucherCodes();
          refreshAll();
          const timeStr = new Date().toLocaleTimeString('vi-VN');
          setCloudBadge('ok', '🟢 Cloud Đã Đồng Bộ');
          document.getElementById('syncLastTime').textContent = 'Cập nhật lúc ' + timeStr;
          const loginNote = document.getElementById('loginCloudSyncNote');
          if (loginNote) {
            loginNote.textContent = '🟢 Đã đồng bộ tài khoản & kho từ Google Sheets';
            loginNote.classList.remove('hidden');
          }
          if (notifyUser) showToast('✅ Đã tải dữ liệu & danh sách User mới nhất từ Cloud!');
        } else {
          setCloudBadge('error', '🔴 Lỗi dữ liệu Cloud');
        }
      } catch (err) {
        setCloudBadge('error', '🔴 Lỗi kết nối Cloud');
        if (notifyUser) showToast('⚠️ Không kết nối được Google Sheets, đang dùng bản lưu offline.');
      }
    }

    async function forcePushAllToCloud() {
      if (!getActiveGasUrl()) {
        alert('Chưa cấu hình DEFAULT_GAS_URL trong mã nguồn!');
        return;
      }
      showToast('⏳ Đang đẩy dữ liệu kho, tài khoản & cấu hình lên Google Sheets...');
      await pushToCloud(null);
      await syncUsersToCloud();
      await syncConfigToCloud();
      showToast('✅ Đã đồng bộ xong toàn bộ dữ liệu lên Google Sheets!');
    }

    function refreshAll() {
      updateKPIs();
      populateGroupDropdowns();
      renderInventory();
      populateProductSelects();
      renderHistory();
      renderUsersTable();
    }

    function formatVND(num) {
      return Number(num || 0).toLocaleString('vi-VN') + ' đ';
    }

    function showToast(msg) {
      const t = document.getElementById('toast');
      t.textContent = msg;
      t.classList.remove('translate-y-20', 'opacity-0');
      setTimeout(() => {
        t.classList.add('translate-y-20', 'opacity-0');
      }, 3000);
    }

    function switchTab(tabName) {
      document.querySelectorAll('.tab-section').forEach(el => el.classList.add('hidden'));
      document.getElementById('tab-' + tabName).classList.remove('hidden');

      document.querySelectorAll('.nav-btn').forEach(btn => {
        btn.classList.remove('bg-blue-600', 'text-white');
        btn.classList.add('text-slate-300');
      });
      const activeNav = document.getElementById('nav-' + tabName);
      if (activeNav) {
        activeNav.classList.add('bg-blue-600', 'text-white');
        activeNav.classList.remove('text-slate-300');
      }

      document.querySelectorAll('.mnav-btn').forEach(btn => {
        btn.classList.remove('text-blue-600', 'font-semibold');
        btn.classList.add('text-slate-500');
      });
      const activeMNav = document.getElementById('mnav-' + tabName);
      if (activeMNav) {
        activeMNav.classList.add('text-blue-600', 'font-semibold');
        activeMNav.classList.remove('text-slate-500');
      }
    }

    function updateKPIs() {
      const totalSkus = inventory.length;
      const groups = new Set(inventory.map(i => i.MaSP));
      const totalQty = inventory.reduce((sum, i) => sum + Number(i.TonKho || 0), 0);
      const totalVal = inventory.reduce((sum, i) => sum + (Number(i.TonKho || 0) * Number(i.GiaBan || 0)), 0);
      const lowCount = inventory.filter(i => Number(i.TonKho || 0) <= 1).length;

      document.getElementById('badgeCount').textContent = totalSkus;
      document.getElementById('kpiTotalSkus').textContent = totalSkus;
      document.getElementById('kpiTotalGroups').textContent = `${groups.size} nhóm MaSP`;
      document.getElementById('kpiTotalQty').textContent = totalQty.toLocaleString('vi-VN');
      document.getElementById('kpiTotalValue').textContent = formatVND(totalVal);
      document.getElementById('kpiLowStock').textContent = lowCount;
    }

    function populateGroupDropdowns() {
      const groups = [...new Set(inventory.map(i => i.MaSP))].sort();
      const filterSel = document.getElementById('groupFilter');
      const currentVal = filterSel.value;
      filterSel.innerHTML = '<option value="">Tất cả MaSP (' + groups.length + ')</option>';
      const datalist = document.getElementById('maspSuggestions');
      datalist.innerHTML = '';

      groups.forEach(g => {
        const opt = document.createElement('option');
        opt.value = g;
        opt.textContent = g;
        filterSel.appendChild(opt);

        const dopt = document.createElement('option');
        dopt.value = g;
        datalist.appendChild(dopt);
      });
      filterSel.value = currentVal;
    }

    function toggleLowStockFilter() {
      onlyLowStock = !onlyLowStock;
      const btn = document.getElementById('btnLowFilter');
      if (onlyLowStock) {
        btn.classList.add('bg-amber-100', 'border-amber-400', 'text-amber-800');
      } else {
        btn.classList.remove('bg-amber-100', 'border-amber-400', 'text-amber-800');
      }
      renderInventory();
    }

    function filterLowStock() {
      switchTab('inventory');
      onlyLowStock = true;
      document.getElementById('btnLowFilter').classList.add('bg-amber-100', 'border-amber-400', 'text-amber-800');
      renderInventory();
    }

    function renderInventory() {
      const q = document.getElementById('searchInput').value.toLowerCase().trim();
      const grp = document.getElementById('groupFilter').value;
      const tbody = document.getElementById('inventoryTableBody');
      tbody.innerHTML = '';

      const isKTV = currentUser && currentUser.role === 'kythuat';

      let filtered = inventory.map((item, idx) => ({ ...item, _idx: idx })).filter(item => {
        const matchQ = !q || item.MaSP.toLowerCase().includes(q) || item.TenSP.toLowerCase().includes(q) || (item.GhiChu && item.GhiChu.toLowerCase().includes(q));
        const matchG = !grp || item.MaSP === grp;
        const matchLow = !onlyLowStock || Number(item.TonKho) <= 1;
        return matchQ && matchG && matchLow;
      });

      if (filtered.length === 0) {
        tbody.innerHTML = '<tr><td colspan="8" class="p-6 text-center text-slate-400">Không tìm thấy linh kiện phù hợp</td></tr>';
        return;
      }

      filtered.forEach((item, i) => {
        const qty = Number(item.TonKho || 0);
        let qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800">${qty}</span>`;
        if (qty === 0) qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-rose-100 text-rose-700">Hết (0)</span>`;
        else if (qty === 1) qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">${qty}</span>`;

        const tr = document.createElement('tr');
        tr.className = 'hover:bg-slate-50 transition';
        tr.innerHTML = `
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">${i + 1}</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">${item.MaSP}</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">${item.TenSP}</td>
          <td class="py-2.5 px-3 text-center">${qtyBadge}</td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">${Number(item.GiaBan).toLocaleString('vi-VN')}</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">${item.DonVi}</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">${item.GhiChu || '—'}</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            ${!isKTV ? `<button onclick="quickInbound(${item._idx})" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>` : ''}
            <button onclick="quickOutbound(${item._idx})" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            ${!isKTV ? `<button onclick="openEditProductModal(${item._idx})" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>` : ''}
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function quickInbound(idx) {
      switchTab('inbound');
      document.getElementById('inProductSelect').value = idx;
      onSelectInboundProduct();
      document.getElementById('inQty').focus();
    }

    function quickOutbound(idx) {
      switchTab('outbound');
      selectOutboundProductByIndex(idx);
    }

    function populateProductSelects() {
      const inSel = document.getElementById('inProductSelect');
      inSel.innerHTML = '';

      inventory.forEach((item, idx) => {
        const label = `[${item.MaSP}] ${item.TenSP} (Tồn: ${item.TonKho} ${item.DonVi})`;
        const opt1 = document.createElement('option');
        opt1.value = idx;
        opt1.textContent = label;
        inSel.appendChild(opt1);
      });

      onSelectInboundProduct();
      // Đồng bộ lại thông tin sản phẩm đang chọn ở ô tìm kiếm Xuất kho (nếu có)
      const curOutIdx = document.getElementById('outProductSelect').value;
      if (curOutIdx !== '' && inventory[curOutIdx]) {
        const it = inventory[curOutIdx];
        document.getElementById('outProductSearchInput').value = `[${it.MaSP}] ${it.TenSP} (Tồn: ${it.TonKho} ${it.DonVi})`;
        document.getElementById('btnClearOutSearch').classList.remove('hidden');
        onSelectOutboundProduct();
      }
    }

    function filterOutboundSuggestions() {
      const inputEl = document.getElementById('outProductSearchInput');
      const box = document.getElementById('outProductSuggestBox');
      const clearBtn = document.getElementById('btnClearOutSearch');
      const q = (inputEl.value || '').trim().toLowerCase();

      if (q.length > 0) clearBtn.classList.remove('hidden');
      else clearBtn.classList.add('hidden');

      // Nếu người dùng đang gõ tự do thì xóa chỉ số cũ để tránh thêm nhầm
      const curIdx = document.getElementById('outProductSelect').value;
      if (curIdx !== '' && inventory[curIdx]) {
        const expected = `[${inventory[curIdx].MaSP}] ${inventory[curIdx].TenSP} (Tồn: ${inventory[curIdx].TonKho} ${inventory[curIdx].DonVi})`;
        if (inputEl.value !== expected) {
          document.getElementById('outProductSelect').value = '';
        }
      }

      const keywords = q.split(/\s+/).filter(Boolean);
      const matched = inventory
        .map((item, idx) => ({ ...item, _idx: idx }))
        .filter(item => {
          if (keywords.length === 0) return true;
          const haystack = `${item.MaSP} ${item.TenSP} ${item.GhiChu || ''}`.toLowerCase();
          return keywords.every(k => haystack.includes(k));
        })
        .slice(0, 30);

      if (matched.length === 0) {
        box.innerHTML = '<div class="p-3 text-center text-slate-400">Không tìm thấy linh kiện phù hợp</div>';
        box.classList.remove('hidden');
        return;
      }

      box.innerHTML = '';
      matched.forEach(item => {
        const qty = Number(item.TonKho || 0);
        const qtyColor = qty === 0 ? 'text-rose-600 font-bold' : (qty === 1 ? 'text-amber-600 font-bold' : 'text-emerald-700 font-bold');
        const div = document.createElement('div');
        div.className = 'p-2.5 hover:bg-indigo-50 cursor-pointer flex items-center justify-between gap-2 transition';
        div.onmousedown = function(e) {
          e.preventDefault();
          selectOutboundProductByIndex(item._idx);
        };
        div.innerHTML = `
          <div class="min-w-0 flex-1">
            <div class="flex items-center gap-1.5">
              <span class="font-mono font-bold text-indigo-700 bg-indigo-50 px-1.5 py-0.5 rounded">${item.MaSP}</span>
              <span class="font-medium text-slate-800 truncate">${item.TenSP}</span>
            </div>
          </div>
          <div class="text-right shrink-0">
            <div class="${qtyColor}">Tồn: ${qty} ${item.DonVi}</div>
            <div class="text-slate-500 font-semibold">${Number(item.GiaBan || 0).toLocaleString('vi-VN')}đ</div>
          </div>
        `;
        box.appendChild(div);
      });
      box.classList.remove('hidden');
    }

    function selectOutboundProductByIndex(idx) {
      const item = inventory[idx];
      if (!item) return;
      document.getElementById('outProductSelect').value = idx;
      document.getElementById('outProductSearchInput').value = `[${item.MaSP}] ${item.TenSP} (Tồn: ${item.TonKho} ${item.DonVi})`;
      document.getElementById('btnClearOutSearch').classList.remove('hidden');
      document.getElementById('outProductSuggestBox').classList.add('hidden');
      onSelectOutboundProduct();
      document.getElementById('outQty').focus();
    }

    function clearOutboundSearch() {
      document.getElementById('outProductSelect').value = '';
      document.getElementById('outProductSearchInput').value = '';
      document.getElementById('outPrice').value = '';
      document.getElementById('btnClearOutSearch').classList.add('hidden');
      document.getElementById('outProductSearchInput').focus();
      filterOutboundSuggestions();
    }

    document.addEventListener('click', function(e) {
      const wrap = document.getElementById('outSearchWrapper');
      const box = document.getElementById('outProductSuggestBox');
      if (wrap && box && !box.classList.contains('hidden') && !wrap.contains(e.target)) {
        box.classList.add('hidden');
      }
    });

    function onSelectInboundProduct() {
      const idx = document.getElementById('inProductSelect').value;
      if (inventory[idx]) {
        document.getElementById('inNoteUpdate').value = inventory[idx].GhiChu || '';
      }
    }

    function onSelectOutboundProduct() {
      const idx = document.getElementById('outProductSelect').value;
      if (inventory[idx]) {
        document.getElementById('outPrice').value = inventory[idx].GiaBan || 0;
      }
    }

    function openAddProductModal() {
      document.getElementById('modalTitle').textContent = 'Thêm Linh Kiện / Thiết Bị Mới';
      document.getElementById('editIndex').value = '-1';
      document.getElementById('mMaSP').value = '';
      document.getElementById('mTenSP').value = '';
      document.getElementById('mTonKho').value = '1';
      document.getElementById('mGiaBan').value = '0';
      document.getElementById('mDonVi').value = 'Cái';
      document.getElementById('mGhiChu').value = '';
      document.getElementById('productModal').classList.remove('hidden');
    }

    function openEditProductModal(idx) {
      const item = inventory[idx];
      document.getElementById('modalTitle').textContent = 'Cập Nhật Thông Tin Sản Phẩm';
      document.getElementById('editIndex').value = idx;
      document.getElementById('mMaSP').value = item.MaSP;
      document.getElementById('mTenSP').value = item.TenSP;
      document.getElementById('mTonKho').value = item.TonKho;
      document.getElementById('mGiaBan').value = item.GiaBan;
      document.getElementById('mDonVi').value = item.DonVi;
      document.getElementById('mGhiChu').value = item.GhiChu || '';
      document.getElementById('productModal').classList.remove('hidden');
    }

    function closeProductModal() {
      document.getElementById('productModal').classList.add('hidden');
    }

    async function saveProductModal() {
      const idx = parseInt(document.getElementById('editIndex').value);
      const ma = document.getElementById('mMaSP').value.trim().toUpperCase();
      const ten = document.getElementById('mTenSP').value.trim();
      const ton = parseInt(document.getElementById('mTonKho').value) || 0;
      const gia = parseInt(document.getElementById('mGiaBan').value) || 0;
      const dv = document.getElementById('mDonVi').value.trim() || 'Cái';
      const gc = document.getElementById('mGhiChu').value.trim();

      if (!ma || !ten) {
        alert('Vui lòng nhập đầy đủ MaSP và TenSP!');
        return;
      }

      const obj = { MaSP: ma, TenSP: ten, TonKho: ton, GiaBan: gia, DonVi: dv, GhiChu: gc };
      if (idx >= 0) {
        const oldItem = inventory[idx];
        inventory[idx] = obj;
        showToast('✅ Đã cập nhật thông tin sản phẩm');
        addInventoryNotification('edit', `Cập nhật [${obj.MaSP}]`, `${obj.TenSP} • Tồn: ${oldItem.TonKho} → ${obj.TonKho} ${obj.DonVi} • Giá: ${formatVND(obj.GiaBan)}`);
      } else {
        inventory.push(obj);
        inventory.sort((a, b) => a.MaSP.localeCompare(b.MaSP));
        showToast('✅ Đã thêm mã sản phẩm mới vào kho');
        addInventoryNotification('add', `Thêm mã mới [${obj.MaSP}]`, `${obj.TenSP} • Tồn: ${obj.TonKho} ${obj.DonVi} • Giá: ${formatVND(obj.GiaBan)}`);
      }

      saveLocalState();
      refreshAll();
      closeProductModal();
      await pushToCloud(null);
    }

    // INBOUND LOGIC
    function addToInboundCart() {
      const idx = parseInt(document.getElementById('inProductSelect').value);
      const qty = parseInt(document.getElementById('inQty').value) || 0;
      const cost = parseInt(document.getElementById('inCostPrice').value) || 0;
      const note = document.getElementById('inNoteUpdate').value.trim();

      if (qty <= 0) {
        alert('Số lượng nhập phải lớn hơn 0');
        return;
      }

      const item = inventory[idx];
      inboundCart.push({
        invIndex: idx,
        MaSP: item.MaSP,
        TenSP: item.TenSP,
        DonVi: item.DonVi,
        qty: qty,
        costPrice: cost,
        newNote: note
      });
      renderInboundCart();
    }

    function renderInboundCart() {
      const tbody = document.getElementById('inboundCartBody');
      if (inboundCart.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có linh kiện nào trong phiếu nhập</td></tr>';
        return;
      }
      tbody.innerHTML = '';
      inboundCart.forEach((c, i) => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-xs text-blue-700">${c.MaSP}</td>
          <td class="p-2.5 text-xs font-medium">${c.TenSP}</td>
          <td class="p-2.5 text-center font-bold text-emerald-700">+${c.qty} ${c.DonVi}</td>
          <td class="p-2.5 text-right text-xs">${c.costPrice ? formatVND(c.costPrice) : '—'}</td>
          <td class="p-2.5 text-xs text-slate-500">${c.newNote || '—'}</td>
          <td class="p-2.5 text-center"><button onclick="inboundCart.splice(${i},1);renderInboundCart()" class="text-rose-500 font-bold">✕</button></td>
        `;
        tbody.appendChild(tr);
      });
    }

    function clearInboundCart() {
      inboundCart = [];
      renderInboundCart();
    }

    async function submitInboundVoucher() {
      if (inboundCart.length === 0) {
        alert('Vui lòng thêm ít nhất 1 sản phẩm vào phiếu nhập!');
        return;
      }
      const supplier = document.getElementById('inSupplier').value.trim() || 'Nhà cung cấp';
      const staff = document.getElementById('inStaff').value.trim() || (currentUser ? currentUser.fullName : 'Kho QNC');
      const code = document.getElementById('inboundVoucherCode').textContent;

      let totalAmount = 0;
      inboundCart.forEach(c => {
        inventory[c.invIndex].TonKho = Number(inventory[c.invIndex].TonKho || 0) + c.qty;
        if (c.newNote) {
          inventory[c.invIndex].GhiChu = c.newNote;
        }
        totalAmount += (c.qty * c.costPrice);
      });

      const txRecord = {
        id: code,
        time: new Date().toLocaleString('vi-VN'),
        type: 'NHẬP KHO',
        subType: 'Nhập hàng',
        partner: `${supplier} (Nhận: ${staff})`,
        phone: '',
        items: JSON.parse(JSON.stringify(inboundCart)),
        total: totalAmount,
        createdBy: currentUser ? currentUser.fullName : staff
      };

      transactions.unshift(txRecord);
      saveLocalState();
      clearInboundCart();
      updateVoucherCodes();
      refreshAll();
      showToast(`✅ Đã hoàn tất phiếu nhập ${code} & cộng tồn kho!`);
      const inSummary = txRecord.items.map(x => `[${x.MaSP}] +${x.qty}`).join(', ');
      addInventoryNotification('in', `Nhập kho ${code}`, `${inSummary} • NCC: ${supplier}`);

      await pushToCloud(txRecord);
      if (document.getElementById('tgAutoNotify').checked) {
        sendTelegramMessage(txRecord);
      }
    }

    // OUTBOUND LOGIC
    function addToOutboundCart() {
      const rawIdx = document.getElementById('outProductSelect').value;
      const idx = rawIdx === '' ? -1 : parseInt(rawIdx);
      const qty = parseInt(document.getElementById('outQty').value) || 0;
      const price = parseInt(document.getElementById('outPrice').value) || 0;
      const serial = document.getElementById('outSerial').value.trim();

      const item = inventory[idx];
      if (!item) {
        alert('Vui lòng gõ từ khóa và bấm chọn 1 linh kiện từ danh sách gợi ý!');
        document.getElementById('outProductSearchInput').focus();
        return;
      }
      if (qty <= 0) {
        alert('Số lượng xuất phải lớn hơn 0');
        return;
      }
      if (qty > Number(item.TonKho)) {
        alert(`Cảnh báo: Tồn kho hiện tại của "${item.TenSP}" chỉ còn ${item.TonKho} ${item.DonVi}!`);
        return;
      }

      outboundCart.push({
        invIndex: idx,
        MaSP: item.MaSP,
        TenSP: item.TenSP,
        DonVi: item.DonVi,
        qty: qty,
        price: price,
        serial: serial
      });
      document.getElementById('outSerial').value = '';
      document.getElementById('outProductSelect').value = '';
      document.getElementById('outProductSearchInput').value = '';
      document.getElementById('outPrice').value = '';
      document.getElementById('outQty').value = '1';
      document.getElementById('btnClearOutSearch').classList.add('hidden');
      renderOutboundCart();
      document.getElementById('outProductSearchInput').focus();
    }

    function renderOutboundCart() {
      const tbody = document.getElementById('outboundCartBody');
      if (outboundCart.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có sản phẩm nào trong phiếu xuất</td></tr>';
        document.getElementById('outboundTotalAmount').textContent = '0 đ';
        updateLiveOutboundQr(0);
        return;
      }
      tbody.innerHTML = '';
      let total = 0;
      outboundCart.forEach((c, i) => {
        const lineTotal = c.qty * c.price;
        total += lineTotal;
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-xs text-indigo-700">${c.MaSP}</td>
          <td class="p-2.5 text-xs">
            <div class="font-medium">${c.TenSP}</div>
            ${c.serial ? `<div class="text-[11px] text-slate-500">SN/BH: ${c.serial}</div>` : ''}
          </td>
          <td class="p-2.5 text-center font-bold">${c.qty} ${c.DonVi}</td>
          <td class="p-2.5 text-right text-xs">${Number(c.price).toLocaleString('vi-VN')}</td>
          <td class="p-2.5 text-right font-semibold text-xs">${Number(lineTotal).toLocaleString('vi-VN')}</td>
          <td class="p-2.5 text-center"><button onclick="outboundCart.splice(${i},1);renderOutboundCart()" class="text-rose-500 font-bold">✕</button></td>
        `;
        tbody.appendChild(tr);
      });
      document.getElementById('outboundTotalAmount').textContent = formatVND(total);
      updateLiveOutboundQr(total);
    }

    function clearOutboundCart() {
      outboundCart = [];
      renderOutboundCart();
    }

    async function submitOutboundVoucher(shouldPrint) {
      if (outboundCart.length === 0) {
        alert('Vui lòng thêm ít nhất 1 sản phẩm vào phiếu xuất!');
        return;
      }
      const outType = document.getElementById('outType').value;
      const customer = document.getElementById('outCustomer').value.trim() || 'Khách lẻ';
      const phone = document.getElementById('outPhone').value.trim();
      const code = document.getElementById('outboundVoucherCode').textContent;

      let totalAmount = 0;
      outboundCart.forEach(c => {
        inventory[c.invIndex].TonKho = Math.max(0, Number(inventory[c.invIndex].TonKho || 0) - c.qty);
        totalAmount += (c.qty * c.price);
      });

      const txRecord = {
        id: code,
        time: new Date().toLocaleString('vi-VN'),
        type: 'XUẤT KHO',
        subType: outType,
        partner: customer,
        phone: phone,
        items: JSON.parse(JSON.stringify(outboundCart)),
        total: totalAmount,
        createdBy: currentUser ? currentUser.fullName : ''
      };

      transactions.unshift(txRecord);
      saveLocalState();
      clearOutboundCart();
      updateVoucherCodes();
      refreshAll();
      showToast(`✅ Đã xuất kho phiếu ${code} & trừ tồn kho!`);
      const outSummary = txRecord.items.map(x => `[${x.MaSP}] -${x.qty}`).join(', ');
      addInventoryNotification('out', `Xuất kho ${code} (${formatVND(totalAmount)})`, `${outSummary} • Khách/KTV: ${customer}`);

      if (shouldPrint) {
        printVoucher(txRecord);
      }

      await pushToCloud(txRecord);
      if (document.getElementById('tgAutoNotify').checked) {
        sendTelegramMessage(txRecord);
      }
    }

    function updateVoucherCodes() {
      const now = new Date();
      const dStr = now.getFullYear().toString() + String(now.getMonth() + 1).padStart(2, '0') + String(now.getDate()).padStart(2, '0');
      const count = transactions.length + 1;
      document.getElementById('inboundVoucherCode').textContent = `PN-${dStr}-${String(count).padStart(2, '0')}`;
      document.getElementById('outboundVoucherCode').textContent = `PX-${dStr}-${String(count).padStart(2, '0')}`;
    }

    // APP CONFIG SYNC (BANK + TELEGRAM)
    function getBankConfig() {
      return {
        bankCode: localStorage.getItem('qnc_bank_code') || DEFAULT_APP_CONFIG.bankCode || 'ICB',
        accNo: localStorage.getItem('qnc_bank_accno') || DEFAULT_APP_CONFIG.accNo || '110002954797',
        accName: localStorage.getItem('qnc_bank_accname') || DEFAULT_APP_CONFIG.accName || 'CONG TY TNHH MTV CONG NGHE QNC'
      };
    }

    function getTelegramConfig() {
      return {
        token: (localStorage.getItem('qnc_tg_token') || DEFAULT_APP_CONFIG.tgBotToken || '').trim(),
        chatId: (localStorage.getItem('qnc_tg_chatid') || DEFAULT_APP_CONFIG.tgChatId || '').trim(),
        autoNotify: (localStorage.getItem('qnc_tg_autonotify') || DEFAULT_APP_CONFIG.tgAutoNotify || 'false') === 'true'
      };
    }

    function applyConfigToInputs() {
      const bCfg = getBankConfig();
      if (document.getElementById('bankCodeInput')) document.getElementById('bankCodeInput').value = bCfg.bankCode;
      if (document.getElementById('bankAccNoInput')) document.getElementById('bankAccNoInput').value = bCfg.accNo;
      if (document.getElementById('bankAccNameInput')) document.getElementById('bankAccNameInput').value = bCfg.accName;

      const tCfg = getTelegramConfig();
      if (document.getElementById('tgBotToken')) document.getElementById('tgBotToken').value = tCfg.token;
      if (document.getElementById('tgChatId')) document.getElementById('tgChatId').value = tCfg.chatId;
      if (document.getElementById('tgAutoNotify')) document.getElementById('tgAutoNotify').checked = tCfg.autoNotify;

      updateLiveOutboundQr(getCurrentOutboundTotal());
    }

    async function syncConfigToCloud() {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;
      const bCfg = getBankConfig();
      const tCfg = getTelegramConfig();
      try {
        await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'syncConfig',
            config: {
              bankCode: bCfg.bankCode,
              accNo: bCfg.accNo,
              accName: bCfg.accName,
              tgBotToken: tCfg.token,
              tgChatId: tCfg.chatId,
              tgAutoNotify: tCfg.autoNotify ? 'true' : 'false'
            }
          })
        });
      } catch (e) {}
    }

    async function saveBankConfig() {
      const code = document.getElementById('bankCodeInput').value.trim() || 'ICB';
      const no = document.getElementById('bankAccNoInput').value.trim() || '110002954797';
      const name = document.getElementById('bankAccNameInput').value.trim().toUpperCase() || 'CONG TY TNHH MTV CONG NGHE QNC';
      localStorage.setItem('qnc_bank_code', code);
      localStorage.setItem('qnc_bank_accno', no);
      localStorage.setItem('qnc_bank_accname', name);
      updateLiveOutboundQr(getCurrentOutboundTotal());
      showToast('⏳ Đang lưu & đồng bộ thông tin ngân hàng lên Cloud...');
      await syncConfigToCloud();
      showToast('💾 Đã lưu & đồng bộ tài khoản VietQR lên Google Sheets!');
    }

    function buildVietQrUrl(amount, addInfo) {
      const cfg = getBankConfig();
      const amt = Math.max(0, Math.round(Number(amount || 0)));
      const info = encodeURIComponent(addInfo || 'THANH TOAN QNC');
      const name = encodeURIComponent(cfg.accName);
      return `https://img.vietqr.io/image/${cfg.bankCode}-${cfg.accNo}-compact2.png?amount=${amt}&addInfo=${info}&accountName=${name}`;
    }

    function getCurrentOutboundTotal() {
      return outboundCart.reduce((sum, c) => sum + (c.qty * c.price), 0);
    }

    function updateLiveOutboundQr(totalAmount) {
      const cfg = getBankConfig();
      const code = document.getElementById('outboundVoucherCode') ? document.getElementById('outboundVoucherCode').textContent : 'QNC';
      const addInfo = `TT ${code}`;
      const imgEl = document.getElementById('outboundLiveQrImg');
      if (imgEl) {
        imgEl.src = buildVietQrUrl(totalAmount, addInfo);
      }
      const nameEl = document.getElementById('qrAccountNameDisplay');
      const noEl = document.getElementById('qrAccountNoDisplay');
      const amtEl = document.getElementById('qrAmountDisplay');
      if (nameEl) nameEl.textContent = cfg.accName;
      if (noEl) noEl.textContent = `STK: ${cfg.accNo} • ${cfg.bankCode === 'ICB' ? 'VietinBank' : cfg.bankCode}`;
      if (amtEl) amtEl.textContent = formatVND(totalAmount);
    }

    function openQrModal(amount, addInfo) {
      const cfg = getBankConfig();
      document.getElementById('modalQrImg').src = buildVietQrUrl(amount, addInfo);
      document.getElementById('modalQrAccName').textContent = cfg.accName;
      document.getElementById('modalQrBankInfo').textContent = `${cfg.bankCode === 'ICB' ? 'VietinBank' : cfg.bankCode} • STK: ${cfg.accNo}`;
      document.getElementById('modalQrAmount').textContent = formatVND(amount);
      document.getElementById('modalQrContent').textContent = `Nội dung CK: ${addInfo}`;
      document.getElementById('qrPaymentModal').classList.remove('hidden');
    }

    function openQrModalFromOutbound() {
      const total = getCurrentOutboundTotal();
      const code = document.getElementById('outboundVoucherCode').textContent;
      openQrModal(total, `TT ${code}`);
    }

    function openQrByHistoryIndex(idx) {
      const tx = transactions[idx];
      if (!tx) return;
      openQrModal(tx.total, `TT ${tx.id}`);
    }

    function closeQrModal() {
      document.getElementById('qrPaymentModal').classList.add('hidden');
    }

    // =========================================================================
    // BÁO CÁO BÁN HÀNG THEO NGÀY / TUẦN / THÁNG (CHỈ ADMIN XEM DOANH THU)
    // =========================================================================
    let currentReportPeriod = 'all'; // 'today' | 'week' | 'month' | 'all' | 'custom'

    function toInputDateStr(d) {
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return `${y}-${m}-${day}`;
    }

    function parseTxDate(tx) {
      if (!tx) return null;
      // Ưu tiên tách ngày chuẩn từ mã phiếu: PX-YYYYMMDD-XX hoặc PN-YYYYMMDD-XX
      const idMatch = String(tx.id || '').match(/(\d{4})(\d{2})(\d{2})/);
      if (idMatch) {
        return new Date(Number(idMatch[1]), Number(idMatch[2]) - 1, Number(idMatch[3]));
      }
      // Dự phòng tách từ chuỗi thời gian dd/mm/yyyy
      const tMatch = String(tx.time || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
      if (tMatch) {
        return new Date(Number(tMatch[3]), Number(tMatch[2]) - 1, Number(tMatch[1]));
      }
      const d = new Date(tx.time);
      return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
    }

    function setReportPeriod(period) {
      currentReportPeriod = period;
      const now = new Date();
      const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      const fromEl = document.getElementById('repDateFrom');
      const toEl = document.getElementById('repDateTo');

      if (period === 'today') {
        fromEl.value = toInputDateStr(today);
        toEl.value = toInputDateStr(today);
      } else if (period === 'week') {
        const dayOfWeek = today.getDay(); // 0=CN, 1=T2...
        const diffToMon = (dayOfWeek === 0 ? -6 : 1 - dayOfWeek);
        const monday = new Date(today);
        monday.setDate(today.getDate() + diffToMon);
        fromEl.value = toInputDateStr(monday);
        toEl.value = toInputDateStr(today);
      } else if (period === 'month') {
        const firstDay = new Date(today.getFullYear(), today.getMonth(), 1);
        fromEl.value = toInputDateStr(firstDay);
        toEl.value = toInputDateStr(today);
      } else {
        fromEl.value = '';
        toEl.value = '';
      }

      document.querySelectorAll('.period-btn').forEach(btn => {
        btn.classList.remove('bg-blue-600', 'text-white', 'border-blue-600');
        btn.classList.add('bg-white', 'text-slate-700', 'border-slate-300');
      });
      const activeBtn = document.getElementById('btnPeriod-' + period);
      if (activeBtn) {
        activeBtn.classList.add('bg-blue-600', 'text-white', 'border-blue-600');
        activeBtn.classList.remove('bg-white', 'text-slate-700', 'border-slate-300');
      }

      renderHistory();
    }

    function onCustomDateChange() {
      currentReportPeriod = 'custom';
      document.querySelectorAll('.period-btn').forEach(btn => {
        btn.classList.remove('bg-blue-600', 'text-white', 'border-blue-600');
        btn.classList.add('bg-white', 'text-slate-700', 'border-slate-300');
      });
      renderHistory();
    }

    function getFilteredTransactionsWithIndex() {
      const fromVal = document.getElementById('repDateFrom') ? document.getElementById('repDateFrom').value : '';
      const toVal = document.getElementById('repDateTo') ? document.getElementById('repDateTo').value : '';
      const typeFilter = document.getElementById('repTypeFilter') ? document.getElementById('repTypeFilter').value : 'all';

      let fromDate = null;
      let toDate = null;
      if (fromVal) {
        const [y, m, d] = fromVal.split('-').map(Number);
        fromDate = new Date(y, m - 1, d);
      }
      if (toVal) {
        const [y, m, d] = toVal.split('-').map(Number);
        toDate = new Date(y, m - 1, d);
      }

      return transactions
        .map((tx, origIdx) => ({ tx, origIdx, txDate: parseTxDate(tx) }))
        .filter(({ tx, txDate }) => {
          if (typeFilter !== 'all' && tx.type !== typeFilter) return false;
          if (fromDate && (!txDate || txDate < fromDate)) return false;
          if (toDate && (!txDate || txDate > toDate)) return false;
          return true;
        });
    }

    function renderSalesReportForAdmin(filteredList) {
      const isAdmin = currentUser && currentUser.role === 'admin';
      const panel = document.getElementById('adminReportPanel');
      if (!panel) return;
      if (!isAdmin) {
        panel.classList.add('hidden');
        return;
      }
      panel.classList.remove('hidden');

      let totalRevenue = 0;
      let outboundCount = 0;
      let inboundCount = 0;
      let totalInboundAmt = 0;
      let totalItemsSold = 0;
      const channelMap = {};
      const productMap = {};

      filteredList.forEach(({ tx }) => {
        if (tx.type === 'XUẤT KHO') {
          outboundCount++;
          const amt = Number(tx.total || 0);
          totalRevenue += amt;
          const ch = tx.subType || 'Khác';
          if (!channelMap[ch]) channelMap[ch] = { count: 0, total: 0 };
          channelMap[ch].count++;
          channelMap[ch].total += amt;

          (tx.items || []).forEach(it => {
            const q = Number(it.qty || 0);
            const lineTotal = q * Number(it.price || 0);
            totalItemsSold += q;
            const pKey = `${it.MaSP || ''}||${it.TenSP || ''}`;
            if (!productMap[pKey]) {
              productMap[pKey] = { MaSP: it.MaSP || '', TenSP: it.TenSP || '', DonVi: it.DonVi || 'Cái', qty: 0, revenue: 0 };
            }
            productMap[pKey].qty += q;
            productMap[pKey].revenue += lineTotal;
          });
        } else if (tx.type === 'NHẬP KHO') {
          inboundCount++;
          totalInboundAmt += Number(tx.total || 0);
        }
      });

      document.getElementById('repRevenue').textContent = formatVND(totalRevenue);
      document.getElementById('repRevenueSub').textContent = `${outboundCount} đơn xuất kho`;
      document.getElementById('repItemsSold').textContent = totalItemsSold.toLocaleString('vi-VN');
      document.getElementById('repVoucherSummary').textContent = `${inboundCount} / ${outboundCount}`;
      document.getElementById('repInboundTotal').textContent = formatVND(totalInboundAmt);

      // Kênh xuất
      const chBody = document.getElementById('repChannelBreakdown');
      const chEntries = Object.entries(channelMap).sort((a, b) => b[1].total - a[1].total);
      if (chEntries.length === 0) {
        chBody.innerHTML = '<div class="text-slate-400 text-center py-4">Chưa có dữ liệu xuất bán trong kỳ</div>';
      } else {
        chBody.innerHTML = chEntries.map(([chName, info]) => {
          const pct = totalRevenue > 0 ? Math.round((info.total / totalRevenue) * 100) : 0;
          return `
            <div class="p-2.5 rounded-lg bg-slate-50 border border-slate-200/70">
              <div class="flex justify-between items-center font-semibold text-slate-700">
                <span>${chName} (${info.count} đơn)</span>
                <span class="text-emerald-700 font-bold">${formatVND(info.total)}</span>
              </div>
              <div class="w-full bg-slate-200 h-1.5 rounded-full mt-1.5 overflow-hidden">
                <div class="bg-blue-600 h-1.5 rounded-full" style="width:${pct}%"></div>
              </div>
            </div>
          `;
        }).join('');
      }

      // Top mặt hàng bán chạy
      const topList = Object.values(productMap).sort((a, b) => b.revenue - a.revenue || b.qty - a.qty);
      document.getElementById('repTopCount').textContent = `${topList.length} mặt hàng`;
      const topBody = document.getElementById('repTopProductsBody');
      if (topList.length === 0) {
        topBody.innerHTML = '<tr><td colspan="5" class="p-4 text-center text-slate-400">Chưa có dữ liệu bán hàng trong kỳ này</td></tr>';
      } else {
        topBody.innerHTML = topList.map((p, idx) => `
          <tr class="hover:bg-slate-50">
            <td class="p-2.5 text-center font-bold text-slate-400">${idx + 1}</td>
            <td class="p-2.5 font-mono font-bold text-blue-700">${p.MaSP}</td>
            <td class="p-2.5 font-medium text-slate-800">${p.TenSP}</td>
            <td class="p-2.5 text-center font-bold text-indigo-700">${p.qty} ${p.DonVi}</td>
            <td class="p-2.5 text-right font-bold text-emerald-700">${formatVND(p.revenue)}</td>
          </tr>
        `).join('');
      }
    }

    function exportPeriodReportExcel() {
      if (!currentUser || currentUser.role !== 'admin') {
        alert('Chỉ tài khoản Admin mới có quyền xuất báo cáo doanh thu!');
        return;
      }
      const filtered = getFilteredTransactionsWithIndex();
      const outboundOnly = filtered.filter(x => x.tx.type === 'XUẤT KHO');
      if (outboundOnly.length === 0) {
        alert('Không có đơn xuất bán nào trong kỳ đang chọn để xuất báo cáo!');
        return;
      }

      const productMap = {};
      const orderRows = outboundOnly.map(({ tx }) => {
        (tx.items || []).forEach(it => {
          const q = Number(it.qty || 0);
          const rev = q * Number(it.price || 0);
          const key = `${it.MaSP}||${it.TenSP}`;
          if (!productMap[key]) {
            productMap[key] = { MaSP: it.MaSP, TenSP: it.TenSP, DonVi: it.DonVi || 'Cái', SoLuongXuat: 0, DoanhThu: 0 };
          }
          productMap[key].SoLuongXuat += q;
          productMap[key].DoanhThu += rev;
        });
        return {
          MaPhieu: tx.id,
          ThoiGian: tx.time,
          HinhThuc: tx.subType || '',
          KhachHang: tx.partner,
          SDT: tx.phone || '',
          NguoiLap: tx.createdBy || '',
          ChiTiet: (tx.items || []).map(i => `[${i.MaSP}] ${i.TenSP} (x${i.qty})`).join('; '),
          TongTien: Number(tx.total || 0)
        };
      });

      const topRows = Object.values(productMap).sort((a, b) => b.DoanhThu - a.DoanhThu);
      const wb = XLSX.utils.book_new();
      const wsOrders = XLSX.utils.json_to_sheet(orderRows);
      const wsTop = XLSX.utils.json_to_sheet(topRows);
      XLSX.utils.book_append_sheet(wb, wsTop, 'TopMatHangBanChay');
      XLSX.utils.book_append_sheet(wb, wsOrders, 'ChiTietDonXuat');

      const fromVal = document.getElementById('repDateFrom').value || 'All';
      const toVal = document.getElementById('repDateTo').value || 'All';
      const fname = currentReportPeriod === 'all'
        ? 'BaoCao_BanHang_TatCa_QNC.xlsx'
        : `BaoCao_BanHang_${fromVal}_den_${toVal}.xlsx`;
      XLSX.writeFile(wb, fname);
      showToast(`📥 Đã xuất báo cáo doanh thu ${fname}!`);
    }

    function renderHistory() {
      const tbody = document.getElementById('historyTableBody');
      const isAdmin = currentUser && currentUser.role === 'admin';
      const filtered = getFilteredTransactionsWithIndex();

      // Cập nhật dòng phụ đề kỳ báo cáo
      const subEl = document.getElementById('reportPeriodSubtitle');
      if (subEl) {
        const fromVal = document.getElementById('repDateFrom') ? document.getElementById('repDateFrom').value : '';
        const toVal = document.getElementById('repDateTo') ? document.getElementById('repDateTo').value : '';
        let label = 'Tất cả thời gian';
        if (currentReportPeriod === 'today') label = `Hôm nay (${fromVal})`;
        else if (currentReportPeriod === 'week') label = `Tuần này (${fromVal} → ${toVal})`;
        else if (currentReportPeriod === 'month') label = `Tháng này (${fromVal} → ${toVal})`;
        else if (fromVal || toVal) label = `Khoảng thời gian: ${fromVal || '...'} → ${toVal || '...'}`;
        subEl.textContent = `Đang xem: ${label} • ${filtered.length} phiếu`;
      }

      renderSalesReportForAdmin(filtered);

      if (filtered.length === 0) {
        tbody.innerHTML = `<tr><td colspan="${isAdmin ? 8 : 7}" class="p-6 text-center text-slate-400">Không có giao dịch nhập/xuất nào trong khoảng thời gian này</td></tr>`;
        return;
      }

      tbody.innerHTML = '';
      filtered.forEach(({ tx, origIdx }) => {
        const isIn = tx.type === 'NHẬP KHO';
        const badge = isIn
          ? '<span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 text-xs font-bold">NHẬP KHO</span>'
          : '<span class="px-2 py-0.5 rounded bg-indigo-100 text-indigo-800 text-xs font-bold">XUẤT KHO</span>';
        const summaryItems = (tx.items || []).map(i => `${i.TenSP} (x${i.qty})`).join(', ');
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-3 font-mono font-bold text-xs">${tx.id}</td>
          <td class="p-3 text-xs text-slate-500">${tx.time}</td>
          <td class="p-3">${badge}</td>
          <td class="p-3 text-xs font-medium">${tx.partner} ${tx.phone ? ' - ' + tx.phone : ''}</td>
          <td class="p-3 text-xs text-slate-600">${tx.createdBy || '—'}</td>
          <td class="p-3 text-xs text-slate-600 max-w-xs truncate" title="${summaryItems}">${summaryItems}</td>
          ${isAdmin ? `<td class="p-3 text-right font-bold text-xs">${formatVND(tx.total)}</td>` : ''}
          <td class="p-3 text-center whitespace-nowrap space-x-1">
            ${!isIn ? `<button onclick='openQrByHistoryIndex(${origIdx})' class="px-2 py-1 bg-sky-50 hover:bg-sky-100 text-sky-700 rounded text-xs font-semibold" title="Hiện mã QR thanh toán">📱 QR</button>` : ''}
            <button onclick='openHistoryPrintPreview(${origIdx})' class="px-2 py-1 bg-amber-50 hover:bg-amber-100 text-amber-700 rounded text-xs font-semibold" title="Xem trước phiếu A5">👁️ Xem</button>
            <button onclick='printVoucherByIndex(${origIdx})' class="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-semibold">🖨️ In</button>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    let currentPreviewTx = null;
    let isCurrentPreviewDraft = false;

    function buildVoucherHtml(tx) {
      const cfg = getBankConfig();
      const rowsHtml = tx.items.map((item, i) => `
        <tr>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${i + 1}</td>
          <td style="border:1px solid #000; padding:3px 4px;">${item.TenSP} ${item.serial ? '<br/><i style="font-size:9.5pt;">(SN/BH: ' + item.serial + ')</i>' : ''}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${item.DonVi}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${item.qty}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:right;">${Number(item.price || item.costPrice || 0).toLocaleString('vi-VN')}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:right;">${Number((item.price || item.costPrice || 0) * item.qty).toLocaleString('vi-VN')}</td>
        </tr>
      `).join('');

      return `
        <div style="width:100%; font-family: 'Times New Roman', Times, serif; font-size: 11pt; line-height: 1.3; color: #000;">
          <div style="display:flex; justify-content:space-between; align-items:flex-start; border-bottom: 1.5px solid #000; padding-bottom: 5px; margin-bottom: 8px;">
            <div style="width:62%;">
              <div style="font-weight:bold; font-size:11.5pt; color:#0b4f9f;">CÔNG TY TNHH MTV CÔNG NGHỆ QNC</div>
              <div style="font-size:9.5pt;">ĐC: Phường Nghĩa Lộ, tỉnh Quảng Ngãi</div>
              <div style="font-size:9.5pt;">Tel/Zalo: 0904455609</div>
              <div style="font-size:9.5pt;">STK: ${cfg.accNo} - VietinBank CN Quảng Ngãi</div>
            </div>
            <div style="width:38%; text-align:right; font-size:9.5pt;">
              <div style="font-weight:bold;">Số: ${tx.id}</div>
              <div>Ngày: ${tx.time}</div>
              ${tx.createdBy ? `<div>Lập: ${tx.createdBy}</div>` : ''}
            </div>
          </div>

          <h2 style="text-align:center; font-weight:bold; font-size:13pt; margin: 6px 0 8px 0; text-transform:uppercase;">
            ${tx.type === 'NHẬP KHO' ? 'PHIẾU NHẬP KHO LINH KIỆN' : 'PHIẾU XUẤT KHO KIÊM BẢO HÀNH'}
          </h2>

          <div style="margin-bottom: 8px; font-size:10.5pt;">
            <div><b>Khách hàng / Đơn vị nhận:</b> ${tx.partner}</div>
            ${tx.phone ? `<div><b>Điện thoại / Địa chỉ:</b> ${tx.phone}</div>` : ''}
            ${tx.subType ? `<div><b>Hình thức:</b> ${tx.subType}</div>` : ''}
          </div>

          <table style="width:100%; border-collapse:collapse; margin-bottom:10px; font-size:10pt;">
            <thead>
              <tr style="background:#f2f2f2;">
                <th style="border:1px solid #000; padding:4px 3px; width:26px;">STT</th>
                <th style="border:1px solid #000; padding:4px 4px;">Tên linh kiện / Thiết bị</th>
                <th style="border:1px solid #000; padding:4px 3px; width:38px;">ĐVT</th>
                <th style="border:1px solid #000; padding:4px 3px; width:30px;">SL</th>
                <th style="border:1px solid #000; padding:4px 4px; width:72px;">Đơn giá</th>
                <th style="border:1px solid #000; padding:4px 4px; width:80px;">Thành tiền</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              <tr>
                <td colspan="5" style="border:1px solid #000; padding:4px; text-align:right; font-weight:bold;">TỔNG CỘNG:</td>
                <td style="border:1px solid #000; padding:4px; text-align:right; font-weight:bold;">${Number(tx.total).toLocaleString('vi-VN')} đ</td>
              </tr>
            </tbody>
          </table>

          <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-top:10px; font-size:10pt;">
            ${tx.type === 'XUẤT KHO' && Number(tx.total) > 0 ? `
            <div style="width:34%; text-align:center; border:1px dashed #666; padding:4px; border-radius:4px;">
              <img class="voucher-qr-img" src="${buildVietQrUrl(tx.total, 'TT ' + tx.id)}" style="width:92px; height:92px; margin:0 auto; display:block;" />
              <div style="font-size:8.5pt; font-weight:bold; margin-top:2px;">Quét QR thanh toán</div>
              <div style="font-size:8pt;">STK: ${cfg.accNo}</div>
            </div>` : '<div style="width:10%;"></div>'}
            <div style="width:32%; text-align:center;">
              <b>Người nhận hàng</b><br/>
              <i style="font-size:9pt;">(Ký, ghi rõ họ tên)</i>
            </div>
            <div style="width:32%; text-align:center;">
              <b>Đại diện Công ty QNC</b><br/>
              <i style="font-size:9pt;">(Ký, đóng dấu)</i>
            </div>
          </div>
        </div>
      `;
    }

    function openOutboundPrintPreview() {
      if (outboundCart.length === 0) {
        alert('Vui lòng thêm ít nhất 1 sản phẩm vào phiếu xuất trước khi xem trước!');
        return;
      }
      const outType = document.getElementById('outType').value;
      const customer = document.getElementById('outCustomer').value.trim() || 'Khách lẻ';
      const phone = document.getElementById('outPhone').value.trim();
      const code = document.getElementById('outboundVoucherCode').textContent;
      const totalAmount = outboundCart.reduce((sum, c) => sum + (c.qty * c.price), 0);

      const draftTx = {
        id: code,
        time: new Date().toLocaleString('vi-VN'),
        type: 'XUẤT KHO',
        subType: outType,
        partner: customer,
        phone: phone,
        items: JSON.parse(JSON.stringify(outboundCart)),
        total: totalAmount,
        createdBy: currentUser ? currentUser.fullName : ''
      };
      openPrintPreviewModal(draftTx, true);
    }

    function openHistoryPrintPreview(idx) {
      const tx = transactions[idx];
      if (!tx) return;
      openPrintPreviewModal(tx, false);
    }

    function openPrintPreviewModal(tx, isDraft) {
      currentPreviewTx = tx;
      isCurrentPreviewDraft = isDraft;
      document.getElementById('printPreviewContent').innerHTML = buildVoucherHtml(tx);

      const noteEl = document.getElementById('previewModeNote');
      const btnDraft = document.getElementById('btnPreviewPrintDraft');
      const btnConfirm = document.getElementById('btnPreviewConfirmAndPrint');
      const btnHist = document.getElementById('btnPreviewPrintHistory');

      if (isDraft) {
        noteEl.textContent = `Bản xem trước phiếu ${tx.id} • Chưa lưu & chưa trừ tồn kho`;
        btnDraft.classList.remove('hidden');
        btnConfirm.classList.remove('hidden');
        btnHist.classList.add('hidden');
      } else {
        noteEl.textContent = `Phiếu đã lưu: ${tx.id} • Khổ giấy A5`;
        btnDraft.classList.add('hidden');
        btnConfirm.classList.add('hidden');
        btnHist.classList.remove('hidden');
      }

      document.getElementById('printPreviewModal').classList.remove('hidden');
    }

    function closePrintPreview() {
      document.getElementById('printPreviewModal').classList.add('hidden');
    }

    function printCurrentPreviewOnly() {
      if (!currentPreviewTx) return;
      const txToPrint = currentPreviewTx;
      closePrintPreview();
      printVoucher(txToPrint);
    }

    async function confirmOutboundAndPrintFromPreview() {
      closePrintPreview();
      await submitOutboundVoucher(true);
    }

    function printVoucherByIndex(idx) {
      printVoucher(transactions[idx]);
    }

    function printVoucher(tx) {
      const printArea = document.getElementById('printArea');
      printArea.innerHTML = buildVoucherHtml(tx);
      printArea.classList.remove('hidden');

      let printed = false;
      const triggerPrint = () => {
        if (printed) return;
        printed = true;
        window.print();
        printArea.classList.add('hidden');
      };

      const qrImg = printArea.querySelector('.voucher-qr-img');
      if (qrImg && !qrImg.complete) {
        qrImg.onload = () => setTimeout(triggerPrint, 120);
        qrImg.onerror = () => setTimeout(triggerPrint, 120);
        setTimeout(triggerPrint, 1800);
      } else {
        setTimeout(triggerPrint, 200);
      }
    }

    function buildBotWorkbook() {
      const rows = inventory.map(item => ({
        MaSP: String(item.MaSP || '').trim().toUpperCase(),
        TenSP: String(item.TenSP || '').trim(),
        TonKho: Number(item.TonKho || 0),
        GiaBan: Number(item.GiaBan || 0),
        DonVi: String(item.DonVi || 'Cái').trim(),
        GhiChu: item.GhiChu ? String(item.GhiChu).trim() : ''
      }));

      const ws = XLSX.utils.json_to_sheet(rows, {
        header: ['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']
      });

      ws['!cols'] = [
        { wch: 16 },
        { wch: 62 },
        { wch: 10 },
        { wch: 14 },
        { wch: 10 },
        { wch: 32 }
      ];

      for (let r = 2; r <= rows.length + 1; r++) {
        const cellRef = 'D' + r;
        if (ws[cellRef]) {
          ws[cellRef].z = '#,##0';
        }
      }

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
      return wb;
    }

    function exportBotExcel() {
      const wb = buildBotWorkbook();
      XLSX.writeFile(wb, 'kho_hang.xlsx');
      showToast('⬇️ Đã xuất file kho_hang.xlsx chuẩn!');
    }

    function exportFullReportExcel() {
      const wb = buildBotWorkbook();
      const txRows = transactions.map(t => ({
        MaPhieu: t.id,
        ThoiGian: t.time,
        LoaiGiaoDich: t.type,
        DoiTac: t.partner,
        NguoiLap: t.createdBy || '',
        ChiTiet: t.items.map(i => `${i.MaSP} - ${i.TenSP} (x${i.qty})`).join('; '),
        TongTien: t.total
      }));
      const wsTx = XLSX.utils.json_to_sheet(txRows);
      XLSX.utils.book_append_sheet(wb, wsTx, 'LichSuNhapXuat');
      XLSX.writeFile(wb, 'BaoCao_Kho_QNC.xlsx');
      showToast('📊 Đã xuất báo cáo tổng hợp Excel!');
    }

    function handleImportExcel(event) {
      const file = event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = async function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

        if (jsonData.length === 0) {
          alert('File Excel trống!');
          return;
        }

        const parsed = [];
        jsonData.forEach(row => {
          const ma = String(row.MaSP || row['Mã SP'] || '').trim().toUpperCase();
          const ten = String(row.TenSP || row['Tên SP'] || '').trim();
          if (!ma && !ten) return;
          let gc = String(row.GhiChu || row['Ghi chú'] || '').trim();
          if (gc === '0') gc = '';
          parsed.push({
            MaSP: ma,
            TenSP: ten,
            TonKho: parseInt(row.TonKho || row['Tồn kho'] || 0) || 0,
            GiaBan: parseInt(row.GiaBan || row['Giá bán'] || 0) || 0,
            DonVi: String(row.DonVi || row['Đơn vị'] || 'Cái').trim() || 'Cái',
            GhiChu: gc
          });
        });

        if (parsed.length > 0) {
          inventory = parsed;
          saveLocalState();
          refreshAll();
          showToast(`📂 Đã nạp ${parsed.length} mặt hàng & đang đồng bộ Cloud...`);
          addInventoryNotification('sync', `Nạp Excel (${parsed.length} mặt hàng)`, 'Đã cập nhật lại danh mục kho từ file Excel.');
          await pushToCloud(null);
        } else {
          alert('Không tìm thấy cột MaSP / TenSP hợp lệ trong file Excel.');
        }
        event.target.value = '';
      };
      reader.readAsArrayBuffer(file);
    }

    async function saveTelegramConfig() {
      localStorage.setItem('qnc_tg_token', document.getElementById('tgBotToken').value.trim());
      localStorage.setItem('qnc_tg_chatid', document.getElementById('tgChatId').value.trim());
      localStorage.setItem('qnc_tg_autonotify', document.getElementById('tgAutoNotify').checked ? 'true' : 'false');
      showToast('⏳ Đang lưu & đồng bộ cấu hình Telegram lên Cloud...');
      await syncConfigToCloud();
      showToast('💾 Đã lưu & đồng bộ cấu hình Telegram lên Google Sheets!');
    }

    async function sendTelegramMessage(txRecord) {
      const tCfg = getTelegramConfig();
      const token = tCfg.token;
      const chatId = tCfg.chatId;
      if (!token || !chatId) return;

      const lines = txRecord.items.map(i => `• [${i.MaSP}] ${i.TenSP}: <b>${i.qty} ${i.DonVi}</b>`).join('\n');
      const icon = txRecord.type === 'NHẬP KHO' ? '📥' : '📤';
      const text = `${icon} <b>${txRecord.type} (${txRecord.id})</b>\n👤 Đối tác: ${txRecord.partner}\n🧑‍💻 Người lập: ${txRecord.createdBy || 'QNC'}\n${lines}\n💰 Tổng: <b>${formatVND(txRecord.total)}</b>`;

      try {
        await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML' })
        });
      } catch (e) {}
    }

    async function sendExcelToTelegram() {
      const token = document.getElementById('tgBotToken').value.trim();
      const chatId = document.getElementById('tgChatId').value.trim();
      if (!token || !chatId) {
        alert('Vui lòng nhập Bot Token và Chat ID trước khi gửi!');
        return;
      }
      saveTelegramConfig();
      const wb = buildBotWorkbook();
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      const formData = new FormData();
      formData.append('chat_id', chatId);
      formData.append('document', blob, 'kho_hang.xlsx');
      formData.append('caption', `📦 File kho_hang.xlsx đồng bộ từ QNC Warehouse (${new Date().toLocaleString('vi-VN')})`);

      try {
        showToast('⏳ Đang gửi file kho_hang.xlsx lên Telegram...');
        const res = await fetch(`https://api.telegram.org/bot${token}/sendDocument`, {
          method: 'POST',
          body: formData
        });
        const result = await res.json();
        if (result.ok) {
          showToast('✅ Đã gửi file kho_hang.xlsx lên Telegram thành công!');
        } else {
          alert('Lỗi Telegram API: ' + result.description);
        }
      } catch (err) {
        alert('Không thể kết nối tới Telegram API: ' + err.message);
      }
    }

    window.addEventListener('DOMContentLoaded', initApp);
  </script>
</body>
</html>
