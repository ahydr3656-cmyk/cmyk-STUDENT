<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>نظام إدارة الغيابات - التراكمي</title>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        /* ===== متغيرات التحكم في الحجم ===== */
        :root {
            --scale-factor: 1;
            --base-font-size: 14px;
            --header-height: 50px;
            --table-font-size: 12px;
            --cell-size: 28px;
            --spacing: 8px;
        }

        /* ===== التطبيق العام ===== */
        * { margin: 0; padding: 0; box-sizing: border-box; }
        
        body {
            font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
            background: #e8ecf0;
            color: #2c3e50;
            direction: rtl;
            padding: calc(10px * var(--scale-factor));
            font-size: calc(var(--base-font-size) * var(--scale-factor));
        }

        .container {
            max-width: calc(1400px * var(--scale-factor));
            margin: 0 auto;
            background: white;
            border-radius: calc(8px * var(--scale-factor));
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            overflow: hidden;
        }

        /* ===== الهيدر ===== */
        .header {
            background: #2c3e50;
            color: white;
            padding: calc(12px * var(--scale-factor)) calc(20px * var(--scale-factor));
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: calc(10px * var(--scale-factor));
            min-height: calc(var(--header-height) * var(--scale-factor));
        }
        .header h1 { 
            font-size: calc(20px * var(--scale-factor)); 
            display: flex; 
            align-items: center; 
            gap: calc(10px * var(--scale-factor)); 
        }
        .header-info { 
            display: flex; 
            align-items: center; 
            gap: calc(15px * var(--scale-factor)); 
            font-size: calc(13px * var(--scale-factor)); 
        }
        .header-info .badge {
            background: rgba(255,255,255,0.15);
            padding: calc(4px * var(--scale-factor)) calc(14px * var(--scale-factor));
            border-radius: calc(15px * var(--scale-factor));
        }

        /* ===== شريط التحكم ===== */
        .controls {
            background: #f8f9fa;
            padding: calc(10px * var(--scale-factor)) calc(15px * var(--scale-factor));
            border-bottom: 2px solid #dee2e6;
            display: flex;
            flex-wrap: wrap;
            gap: calc(12px * var(--scale-factor));
            align-items: center;
        }
        .controls label { 
            font-weight: 600; 
            font-size: calc(13px * var(--scale-factor)); 
            color: #2c3e50; 
        }
        .controls select {
            padding: calc(5px * var(--scale-factor)) calc(10px * var(--scale-factor));
            border: 2px solid #ced4da;
            border-radius: calc(4px * var(--scale-factor));
            font-size: calc(13px * var(--scale-factor));
            background: white;
            cursor: pointer;
            min-width: calc(80px * var(--scale-factor));
        }
        .controls select:focus { border-color: #3498db; outline: none; }
        
        /* ===== الأزرار ===== */
        .btn {
            padding: calc(5px * var(--scale-factor)) calc(15px * var(--scale-factor));
            border: none;
            border-radius: calc(4px * var(--scale-factor));
            font-size: calc(13px * var(--scale-factor));
            font-weight: 600;
            cursor: pointer;
            transition: 0.2s;
        }
        .btn-primary { background: #3498db; color: white; }
        .btn-primary:hover { background: #2980b9; }
        .btn-success { background: #27ae60; color: white; }
        .btn-success:hover { background: #1e8449; }
        .btn-danger { background: #e74c3c; color: white; }
        .btn-danger:hover { background: #c0392b; }
        .btn-warning { background: #f39c12; color: white; }
        .btn-warning:hover { background: #d68910; }
        .btn-info { background: #4a90d9; color: white; }
        .btn-info:hover { background: #2e86c1; }
        .btn-secondary { background: #6c757d; color: white; }
        .btn-secondary:hover { background: #5a6268; }
        .btn-sm { padding: calc(3px * var(--scale-factor)) calc(10px * var(--scale-factor)); font-size: calc(12px * var(--scale-factor)); }
        .btn-group { display: flex; gap: calc(6px * var(--scale-factor)); flex-wrap: wrap; }
        
        /* ===== أزرار التحكم في الحجم ===== */
        .zoom-controls {
            display: flex;
            align-items: center;
            gap: calc(5px * var(--scale-factor));
            background: white;
            padding: calc(3px * var(--scale-factor)) calc(8px * var(--scale-factor));
            border-radius: calc(6px * var(--scale-factor));
            border: 1px solid #ced4da;
        }
        .zoom-controls .zoom-btn {
            background: #e9ecef;
            border: none;
            border-radius: calc(4px * var(--scale-factor));
            padding: calc(3px * var(--scale-factor)) calc(10px * var(--scale-factor));
            font-size: calc(16px * var(--scale-factor));
            cursor: pointer;
            font-weight: bold;
            transition: 0.2s;
            min-width: calc(30px * var(--scale-factor));
        }
        .zoom-controls .zoom-btn:hover {
            background: #dee2e6;
        }
        .zoom-controls .zoom-btn:active {
            background: #ced4da;
            transform: scale(0.95);
        }
        .zoom-controls .zoom-level {
            font-size: calc(12px * var(--scale-factor));
            font-weight: 600;
            min-width: calc(50px * var(--scale-factor));
            text-align: center;
            color: #2c3e50;
        }
        .zoom-controls .zoom-reset {
            background: #6c757d;
            color: white;
            border: none;
            border-radius: calc(4px * var(--scale-factor));
            padding: calc(2px * var(--scale-factor)) calc(8px * var(--scale-factor));
            font-size: calc(11px * var(--scale-factor));
            cursor: pointer;
        }
        .zoom-controls .zoom-reset:hover {
            background: #5a6268;
        }

        /* ===== التنقل بين الأشهر ===== */
        .month-nav {
            background: #f8f9fa;
            padding: calc(8px * var(--scale-factor)) calc(15px * var(--scale-factor));
            border-bottom: 1px solid #dee2e6;
            display: flex;
            align-items: center;
            gap: calc(15px * var(--scale-factor));
            flex-wrap: wrap;
        }
        .month-nav .nav-btn {
            background: #e9ecef;
            border: 1px solid #ced4da;
            border-radius: calc(4px * var(--scale-factor));
            padding: calc(6px * var(--scale-factor)) calc(16px * var(--scale-factor));
            font-size: calc(18px * var(--scale-factor));
            cursor: pointer;
            transition: 0.2s;
            font-weight: bold;
        }
        .month-nav .nav-btn:hover {
            background: #dee2e6;
            border-color: #adb5bd;
        }
        .month-nav .nav-btn:active {
            background: #ced4da;
            transform: scale(0.95);
        }
        .month-nav .month-title {
            font-size: calc(18px * var(--scale-factor));
            font-weight: 700;
            color: #2c3e50;
            min-width: calc(160px * var(--scale-factor));
            text-align: center;
        }
        .month-nav .month-info {
            font-size: calc(12px * var(--scale-factor));
            color: #6c757d;
            margin-right: calc(5px * var(--scale-factor));
        }

        /* ===== الجدول ===== */
        .table-wrapper { 
            padding: calc(10px * var(--scale-factor)) calc(15px * var(--scale-factor)) calc(15px * var(--scale-factor)); 
            overflow: auto; 
        }
        .table-wrapper table {
            width: 100%;
            border-collapse: collapse;
            font-size: calc(var(--table-font-size) * var(--scale-factor));
            min-width: calc(750px * var(--scale-factor));
        }
        .table-wrapper th {
            background: #2c3e50;
            color: white;
            padding: calc(6px * var(--scale-factor)) calc(4px * var(--scale-factor));
            text-align: center;
            border: 1px solid #2c3e50;
            font-weight: 600;
            position: sticky;
            top: 0;
            z-index: 10;
            white-space: nowrap;
            font-size: calc(var(--table-font-size) * var(--scale-factor));
        }
        .table-wrapper td {
            padding: calc(3px * var(--scale-factor)) calc(2px * var(--scale-factor));
            text-align: center;
            border: 1px solid #dee2e6;
            vertical-align: middle;
            font-size: calc(var(--table-font-size) * var(--scale-factor));
        }
        .table-wrapper tbody tr:nth-child(even) { background: #f8f9fa; }
        .table-wrapper tbody tr:hover { background: #e8f4fd; }
        .table-wrapper .col-id { 
            font-weight: 700; 
            color: #2c3e50; 
            width: calc(35px * var(--scale-factor)); 
        }
        .table-wrapper .col-name {
            text-align: right;
            padding-right: calc(8px * var(--scale-factor));
            font-weight: 500;
            min-width: calc(120px * var(--scale-factor));
            white-space: nowrap;
        }
        .table-wrapper .col-name .note {
            font-size: calc(9px * var(--scale-factor));
            background: #f39c12;
            color: white;
            padding: calc(1px * var(--scale-factor)) calc(6px * var(--scale-factor));
            border-radius: calc(8px * var(--scale-factor));
            margin-right: calc(4px * var(--scale-factor));
        }
        .warning-col {
            font-weight: 700;
            min-width: calc(70px * var(--scale-factor));
            font-size: calc(var(--table-font-size) * var(--scale-factor));
        }
        .warning-first { color: #f39c12; }
        .warning-final { color: #e74c3c; }
        .warning-expel { color: #2c3e50; }
        .warning-none { color: #27ae60; }

        /* ===== خلايا الحضور ===== */
        .status-cell {
            cursor: pointer;
            border-radius: calc(3px * var(--scale-factor));
            transition: 0.2s;
            min-width: calc(var(--cell-size) * var(--scale-factor));
            height: calc(var(--cell-size) * var(--scale-factor));
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: 700;
            font-size: calc(13px * var(--scale-factor));
            margin: auto;
        }
        .status-cell:hover {
            transform: scale(1.15);
            box-shadow: 0 2px 8px rgba(0,0,0,0.2);
        }
        .status-h { background: #d5f5e3; color: #27ae60; }
        .status-g { background: #fadbd8; color: #e74c3c; }
        .status-m { background: #fdebd0; color: #f39c12; }
        .status-a { background: #e8daef; color: #8e44ad; }

        /* ===== الإحصائيات ===== */
        .stats {
            background: #f8f9fa;
            padding: calc(8px * var(--scale-factor)) calc(15px * var(--scale-factor));
            border-top: 2px solid #dee2e6;
            border-bottom: 1px solid #dee2e6;
            display: flex;
            flex-wrap: wrap;
            gap: calc(6px * var(--scale-factor)) calc(20px * var(--scale-factor));
        }
        .stats .stat {
            display: flex;
            align-items: center;
            gap: calc(5px * var(--scale-factor));
            font-size: calc(13px * var(--scale-factor));
            padding: calc(3px * var(--scale-factor)) calc(10px * var(--scale-factor));
            background: white;
            border-radius: calc(4px * var(--scale-factor));
            border-right: calc(3px * var(--scale-factor)) solid #3498db;
        }
        .stats .stat .num { 
            font-weight: 700; 
            font-size: calc(16px * var(--scale-factor)); 
            color: #2c3e50; 
        }
        .stats .stat-present { border-right-color: #27ae60; }
        .stats .stat-present .num { color: #27ae60; }
        .stats .stat-absent { border-right-color: #e74c3c; }
        .stats .stat-absent .num { color: #e74c3c; }
        .stats .stat-excused { border-right-color: #f39c12; }
        .stats .stat-excused .num { color: #f39c12; }
        .stats .stat-total { border-right-color: #8e44ad; }
        .stats .stat-total .num { color: #8e44ad; }

        /* ===== شريط الإجراءات ===== */
        .actions {
            background: #f8f9fa;
            padding: calc(8px * var(--scale-factor)) calc(15px * var(--scale-factor));
            display: flex;
            flex-wrap: wrap;
            gap: calc(8px * var(--scale-factor));
            align-items: center;
        }
        .actions .spacer { flex: 1; }
        .actions .saved { 
            font-size: calc(12px * var(--scale-factor)); 
            color: #6c757d; 
        }

        /* ===== النوافذ المنبثقة ===== */
        .modal {
            display: none;
            position: fixed;
            z-index: 1000;
            left: 0;
            top: 0;
            width: 100%;
            height: 100%;
            background: rgba(0,0,0,0.5);
            backdrop-filter: blur(3px);
        }
        .modal-content {
            background: white;
            margin: 5% auto;
            border-radius: calc(8px * var(--scale-factor));
            width: 92%;
            max-width: calc(900px * var(--scale-factor));
            max-height: 85vh;
            box-shadow: 0 10px 40px rgba(0,0,0,0.3);
            animation: slideDown 0.3s ease;
        }
        @keyframes slideDown {
            from { transform: translateY(-30px); opacity: 0; }
            to { transform: translateY(0); opacity: 1; }
        }
        .modal-header {
            background: #2c3e50;
            color: white;
            padding: calc(12px * var(--scale-factor)) calc(20px * var(--scale-factor));
            border-radius: calc(8px * var(--scale-factor)) calc(8px * var(--scale-factor)) 0 0;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .modal-header h2 { 
            font-size: calc(18px * var(--scale-factor)); 
        }
        .modal-close {
            font-size: calc(24px * var(--scale-factor));
            cursor: pointer;
            transition: 0.3s;
            line-height: 1;
        }
        .modal-close:hover { transform: rotate(90deg); color: #e74c3c; }
        .modal-body { 
            padding: calc(15px * var(--scale-factor)) calc(20px * var(--scale-factor)); 
            max-height: 55vh; 
            overflow-y: auto; 
        }
        .modal-footer {
            padding: calc(10px * var(--scale-factor)) calc(20px * var(--scale-factor));
            border-top: 1px solid #dee2e6;
            display: flex;
            justify-content: flex-end;
            gap: calc(10px * var(--scale-factor));
        }

        /* ===== التقرير ===== */
        .report-container { 
            padding: calc(10px * var(--scale-factor)); 
            font-size: calc(13px * var(--scale-factor)); 
        }
        .report-container .title { 
            text-align: center; 
            font-size: calc(20px * var(--scale-factor)); 
            font-weight: 700; 
            color: #2c3e50; 
        }
        .report-container .subtitle { 
            text-align: center; 
            color: #6c757d; 
            margin-bottom: calc(10px * var(--scale-factor)); 
            font-size: calc(14px * var(--scale-factor)); 
        }
        .report-container table { 
            width: 100%; 
            border-collapse: collapse; 
            font-size: calc(12px * var(--scale-factor)); 
            margin: calc(8px * var(--scale-factor)) 0; 
        }
        .report-container th { 
            background: #2c3e50; 
            color: white; 
            padding: calc(5px * var(--scale-factor)) calc(6px * var(--scale-factor)); 
            border: 1px solid #2c3e50; 
        }
        .report-container td { 
            padding: calc(4px * var(--scale-factor)) calc(6px * var(--scale-factor)); 
            border: 1px solid #dee2e6; 
            text-align: center; 
        }
        .report-container .summary-box {
            padding: calc(10px * var(--scale-factor));
            background: #f8f9fa;
            border-radius: calc(4px * var(--scale-factor));
            border-right: calc(4px * var(--scale-factor)) solid #3498db;
            margin: calc(8px * var(--scale-factor)) 0;
        }
        .report-container .warning-box {
            padding: calc(10px * var(--scale-factor));
            background: #fdebd0;
            border-radius: calc(4px * var(--scale-factor));
            border-right: calc(4px * var(--scale-factor)) solid #f39c12;
            margin: calc(8px * var(--scale-factor)) 0;
        }
        .warning-tag {
            display: inline-block;
            padding: calc(1px * var(--scale-factor)) calc(10px * var(--scale-factor));
            border-radius: calc(10px * var(--scale-factor));
            font-size: calc(11px * var(--scale-factor));
            font-weight: 600;
        }
        .warning-tag.first { background: #fdebd0; color: #d68910; }
        .warning-tag.final { background: #fadbd8; color: #c0392b; }
        .warning-tag.expel { background: #d5d8dc; color: #2c3e50; }

        /* ===== الإشعارات ===== */
        .toast {
            position: fixed;
            bottom: calc(20px * var(--scale-factor));
            right: calc(20px * var(--scale-factor));
            padding: calc(10px * var(--scale-factor)) calc(18px * var(--scale-factor));
            border-radius: calc(6px * var(--scale-factor));
            color: white;
            font-weight: 600;
            font-size: calc(14px * var(--scale-factor));
            z-index: 9999;
            animation: slideIn 0.3s ease;
            box-shadow: 0 4px 12px rgba(0,0,0,0.2);
            max-width: calc(350px * var(--scale-factor));
        }
        @keyframes slideIn {
            from { transform: translateX(100px); opacity: 0; }
            to { transform: translateX(0); opacity: 1; }
        }
        .toast-success { background: #27ae60; }
        .toast-error { background: #e74c3c; }
        .toast-info { background: #3498db; }

        /* ===== ملفات الإدخال ===== */
        .file-input {
            display: block;
            width: 100%;
            padding: calc(8px * var(--scale-factor));
            border: 2px dashed #ced4da;
            border-radius: calc(4px * var(--scale-factor));
            background: #f8f9fa;
            cursor: pointer;
        }
        .sync-status { 
            margin-top: calc(8px * var(--scale-factor)); 
            padding: calc(8px * var(--scale-factor)); 
            border-radius: calc(4px * var(--scale-factor)); 
            display: none; 
        }
        .sync-status.success { display: block; background: #d5f5e3; color: #27ae60; border: 1px solid #27ae60; }
        .sync-status.error { display: block; background: #fadbd8; color: #e74c3c; border: 1px solid #e74c3c; }
        .sync-preview { 
            margin-top: calc(8px * var(--scale-factor)); 
            max-height: calc(120px * var(--scale-factor)); 
            overflow: auto; 
            font-size: calc(12px * var(--scale-factor)); 
        }
        .settings-group label {
            display: flex;
            align-items: center;
            gap: calc(8px * var(--scale-factor));
            padding: calc(4px * var(--scale-factor)) 0;
            cursor: pointer;
        }
        .settings-group input[type="checkbox"] { 
            width: calc(16px * var(--scale-factor)); 
            height: calc(16px * var(--scale-factor)); 
            accent-color: #3498db; 
        }
        .form-group {
            display: flex;
            flex-wrap: wrap;
            gap: calc(10px * var(--scale-factor));
            align-items: end;
            margin-bottom: calc(10px * var(--scale-factor));
        }
        .form-group label {
            font-weight: 600;
            font-size: calc(13px * var(--scale-factor));
            display: flex;
            flex-direction: column;
            gap: 2px;
        }
        .form-group input, .form-group select {
            padding: calc(5px * var(--scale-factor)) calc(8px * var(--scale-factor));
            border: 2px solid #ced4da;
            border-radius: calc(4px * var(--scale-factor));
            font-size: calc(13px * var(--scale-factor));
        }
        .form-group input:focus, .form-group select:focus {
            border-color: #3498db;
            outline: none;
        }
        .empty-state {
            text-align: center;
            padding: calc(30px * var(--scale-factor));
            color: #6c757d;
            font-size: calc(16px * var(--scale-factor));
        }
        .empty-state .icon {
            font-size: calc(48px * var(--scale-factor));
            display: block;
            margin-bottom: calc(10px * var(--scale-factor));
        }

        /* ===== طباعة ===== */
        @media print {
            .controls, .month-nav .nav-btn, .month-nav .btn,
            .actions .btn, .actions .saved, .header .header-info,
            .zoom-controls { display: none !important; }
            .modal { position: static; background: none; backdrop-filter: none; }
            .modal-content { box-shadow: none; border: 1px solid #ddd; }
            .modal-close { display: none !important; }
            .status-h, .status-g, .status-m, .status-a {
                -webkit-print-color-adjust: exact;
                print-color-adjust: exact;
            }
        }

        /* ===== التجاوب مع الشاشات ===== */
        @media (max-width: 600px) {
            body { padding: 5px; }
            .controls { flex-direction: column; align-items: stretch; }
            .controls > * { justify-content: center; }
            .month-nav { justify-content: center; }
            .stats { justify-content: center; }
            .actions { justify-content: center; }
            .table-wrapper table { 
                font-size: calc(10px * var(--scale-factor)); 
                min-width: calc(650px * var(--scale-factor));
            }
            .table-wrapper th, .table-wrapper td { 
                padding: calc(2px * var(--scale-factor)) calc(1px * var(--scale-factor)); 
            }
            .status-cell { 
                min-width: calc(20px * var(--scale-factor)); 
                height: calc(22px * var(--scale-factor)); 
                font-size: calc(11px * var(--scale-factor)); 
            }
            .zoom-controls {
                flex-wrap: wrap;
                justify-content: center;
            }
        }
    </style>
</head>
<body>

<div class="container">
    <!-- ===== الهيدر ===== -->
    <header class="header">
        <h1>📚 نظام إدارة الغيابات - التراكمي</h1>
        <div class="header-info">
            <span class="badge">📅 العام الدراسي 2026/2027</span>
            <span class="badge" style="background:#27ae60;">● متصل</span>
        </div>
    </header>

    <!-- ===== شريط التحكم ===== -->
    <div class="controls">
        <label for="classSelect">الصف:</label>
        <select id="classSelect">
            <option value="الرابع">الرابع</option>
            <option value="الخامس">الخامس</option>
            <option value="السادس">السادس</option>
        </select>

        <label for="sectionSelect">الشعبة:</label>
        <select id="sectionSelect">
            <option value="أ">أ</option>
            <option value="ب">ب</option>
            <option value="جـ">جـ</option>
            <option value="د">د</option>
            <option value="هـ">هـ</option>
        </select>

        <button class="btn btn-primary" onclick="loadData()">🔄 تحميل</button>
        <button class="btn btn-info" onclick="openSyncModal()">📂 مزامنة Excel</button>
        <button class="btn btn-warning" onclick="openStudentManager()">👤 إدارة الطلاب</button>

        <!-- ===== أزرار التحكم في التكبير ===== -->
        <div class="zoom-controls">
            <button class="zoom-btn" onclick="zoomOut()" title="تصغير">🔍−</button>
            <span class="zoom-level" id="zoomLevel">100%</span>
            <button class="zoom-btn" onclick="zoomIn()" title="تكبير">🔍+</button>
            <button class="zoom-reset" onclick="zoomReset()" title="إعادة تعيين الحجم">⟲</button>
        </div>
    </div>

    <!-- ===== التنقل بين الأشهر ===== -->
    <div class="month-nav">
        <button class="nav-btn" onclick="changeMonth(-1)" title="الشهر السابق">◀</button>
        <span class="month-title" id="monthTitle">تشرين الأول 2026</span>
        <button class="nav-btn" onclick="changeMonth(1)" title="الشهر التالي">▶</button>
        <button class="btn btn-sm btn-success" onclick="goToToday()">📅 اليوم</button>
        <span class="month-info" id="monthInfo"></span>
        <span style="font-size:calc(12px * var(--scale-factor));color:#8e44ad;margin-right:10px;" id="cumulativeInfo">📊 التراكمي: 0 غياب</span>
    </div>

    <!-- ===== الجدول ===== -->
    <div class="table-wrapper">
        <table id="attendanceTable">
            <thead id="tableHead"></thead>
            <tbody id="tableBody"></tbody>
        </table>
    </div>

    <!-- ===== الإحصائيات ===== -->
    <div class="stats" id="statsBar">
        <div class="stat"><span>👥 الإجمالي:</span> <span class="num" id="totalStudents">0</span></div>
        <div class="stat stat-present"><span>✅ حاضر:</span> <span class="num" id="presentCount">0</span></div>
        <div class="stat stat-absent"><span>❌ غائب:</span> <span class="num" id="absentCount">0</span></div>
        <div class="stat stat-excused"><span>📝 معذور:</span> <span class="num" id="excusedCount">0</span></div>
        <div class="stat stat-total"><span>📊 غيابات الشهر:</span> <span class="num" id="totalAbsences">0</span></div>
        <div class="stat" style="border-right-color:#8e44ad;"><span>📈 التراكمي:</span> <span class="num" id="cumulativeAbsences" style="color:#8e44ad;">0</span></div>
    </div>

    <!-- ===== شريط الإجراءات ===== -->
    <div class="actions">
        <button class="btn btn-success" onclick="saveAttendance()">💾 حفظ</button>
        <button class="btn btn-primary" onclick="openReportSettings()">📊 تقرير</button>
        <button class="btn btn-warning" onclick="exportToExcel()">📤 تصدير Excel</button>
        <button class="btn btn-danger" onclick="showWarnings()">⚠️ الإنذارات</button>
        <div class="spacer"></div>
        <span class="saved" id="lastSaved">آخر حفظ: --</span>
    </div>
</div>

<!-- ===== النوافذ المنبثقة ===== -->
<div id="warningsModal" class="modal">
    <div class="modal-content">
        <div class="modal-header">
            <h2>⚠️ تقرير الإنذارات التراكمي</h2>
            <span class="modal-close" onclick="closeModal('warningsModal')">&times;</span>
        </div>
        <div class="modal-body" id="warningsContent"></div>
    </div>
</div>

<div id="reportModal" class="modal">
    <div class="modal-content" style="max-width:95%;">
        <div class="modal-header">
            <h2>📊 تقرير الغيابات التراكمي</h2>
            <span class="modal-close" onclick="closeModal('reportModal')">&times;</span>
        </div>
        <div class="modal-body" id="reportContent" style="max-height:60vh;overflow:auto;"></div>
        <div class="modal-footer">
            <button class="btn btn-success" onclick="exportReportToExcel()">📤 تصدير</button>
            <button class="btn btn-info" onclick="printReportContent()">🖨️ طباعة</button>
        </div>
    </div>
</div>

<div id="syncModal" class="modal">
    <div class="modal-content">
        <div class="modal-header">
            <h2>🔄 مزامنة مع Excel</h2>
            <span class="modal-close" onclick="closeModal('syncModal')">&times;</span>
        </div>
        <div class="modal-body">
            <p>اختر ملف Excel الأساسي:</p>
            <input type="file" id="excelFileInput" accept=".xlsx,.xls" class="file-input">
            <div id="syncStatus" class="sync-status"></div>
            <div id="syncPreview" class="sync-preview"></div>
        </div>
        <div class="modal-footer">
            <button class="btn btn-primary" onclick="processExcelFile()">🔄 مزامنة</button>
            <button class="btn btn-secondary" onclick="closeModal('syncModal')">إلغاء</button>
        </div>
    </div>
</div>

<div id="reportSettingsModal" class="modal">
    <div class="modal-content">
        <div class="modal-header">
            <h2>⚙️ إعدادات التقرير</h2>
            <span class="modal-close" onclick="closeModal('reportSettingsModal')">&times;</span>
        </div>
        <div class="modal-body">
            <div class="settings-group">
                <label><input type="checkbox" id="incDetails" checked> تفاصيل الطلاب</label>
                <label><input type="checkbox" id="incStats" checked> إحصائيات الغياب</label>
                <label><input type="checkbox" id="incWarnings" checked> تقرير الإنذارات</label>
                <label><input type="checkbox" id="incSummary" checked> الملخص الشهري</label>
                <label><input type="checkbox" id="incCumulative" checked> 📈 الملخص التراكمي</label>
            </div>
        </div>
        <div class="modal-footer">
            <button class="btn btn-success" onclick="generateReport()">📊 إنشاء التقرير</button>
            <button class="btn btn-secondary" onclick="closeModal('reportSettingsModal')">إلغاء</button>
        </div>
    </div>
</div>

<!-- ===== نافذة إدارة الطلاب ===== -->
<div id="studentManagerModal" class="modal">
    <div class="modal-content" style="max-width:700px;">
        <div class="modal-header">
            <h2>👤 إدارة الطلاب</h2>
            <span class="modal-close" onclick="closeModal('studentManagerModal')">&times;</span>
        </div>
        <div class="modal-body" id="studentManagerContent">
            <div style="margin-bottom:15px;">
                <h4>➕ إضافة طالب جديد</h4>
                <div class="form-group">
                    <label>الاسم: <input type="text" id="newStudentName" placeholder="اسم الطالب"></label>
                    <label>الصف: 
                        <select id="newStudentClass">
                            <option value="الرابع">الرابع</option>
                            <option value="الخامس">الخامس</option>
                            <option value="السادس">السادس</option>
                        </select>
                    </label>
                    <label>الشعبة:
                        <select id="newStudentSection">
                            <option value="أ">أ</option>
                            <option value="ب">ب</option>
                            <option value="جـ">جـ</option>
                            <option value="د">د</option>
                            <option value="هـ">هـ</option>
                        </select>
                    </label>
                    <button class="btn btn-success" onclick="addStudent()">➕ إضافة</button>
                </div>
            </div>
            <hr style="margin:10px 0;">
            <div>
                <h4>📥 استيراد طلاب من Excel</h4>
                <input type="file" id="importStudentsFile" accept=".xlsx,.xls" class="file-input" style="margin-top:5px;">
                <button class="btn btn-primary" onclick="importStudentsFromExcel()" style="margin-top:8px;">📤 استيراد</button>
                <div id="importStatus" style="margin-top:5px;"></div>
            </div>
            <hr style="margin:10px 0;">
            <div>
                <h4>🗑️ حذف الطلاب</h4>
                <div style="display:flex;gap:8px;flex-wrap:wrap;">
                    <button class="btn btn-danger" onclick="deleteSelectedStudent()">🗑️ حذف طالب مختار</button>
                    <button class="btn btn-danger" onclick="deleteAllStudents()" style="background:#c0392b;">⚠️ حذف الكل</button>
                </div>
                <div style="margin-top:8px;">
                    <label>اختر طالباً للحذف:
                        <select id="deleteStudentSelect" style="padding:5px;border:2px solid #ced4da;border-radius:4px;min-width:200px;">
                            <option value="">-- اختر --</option>
                        </select>
                    </label>
                </div>
            </div>
            <hr style="margin:10px 0;">
            <div>
                <h4 id="studentListTitle">📋 قائمة الطلاب (0)</h4>
                <div id="studentList" style="max-height:200px;overflow:auto;border:1px solid #dee2e6;border-radius:4px;padding:5px;">
                    <table style="width:100%;border-collapse:collapse;font-size:12px;">
                        <thead><tr><th>#</th><th>الاسم</th><th>الصف</th><th>الشعبة</th></tr></thead>
                        <tbody id="studentListBody"></tbody>
                    </table>
                </div>
            </div>
        </div>
        <div class="modal-footer">
            <button class="btn btn-secondary" onclick="closeModal('studentManagerModal')">إغلاق</button>
        </div>
    </div>
</div>

<!-- ============================================================ -->
<script>
// ================================================================
// ===== التحكم في التكبير والتصغير =====
// ================================================================
let currentZoom = 1;
const MIN_ZOOM = 0.5;
const MAX_ZOOM = 2.0;
const ZOOM_STEP = 0.05;

function applyZoom() {
    const root = document.documentElement;
    root.style.setProperty('--scale-factor', currentZoom);
    document.getElementById('zoomLevel').textContent = Math.round(currentZoom * 100) + '%';
    localStorage.setItem('appZoom', currentZoom);
}

function zoomIn() {
    if (currentZoom < MAX_ZOOM) {
        currentZoom = Math.min(currentZoom + ZOOM_STEP, MAX_ZOOM);
        applyZoom();
    }
}

function zoomOut() {
    if (currentZoom > MIN_ZOOM) {
        currentZoom = Math.max(currentZoom - ZOOM_STEP, MIN_ZOOM);
        applyZoom();
    }
}

function zoomReset() {
    currentZoom = 1;
    applyZoom();
}

function loadZoomSetting() {
    const saved = localStorage.getItem('appZoom');
    if (saved) {
        const zoom = parseFloat(saved);
        if (zoom >= MIN_ZOOM && zoom <= MAX_ZOOM) {
            currentZoom = zoom;
            applyZoom();
        }
    }
}

// ================================================================
// ===== أسماء الأشهر باللغة العربية =====
// ================================================================
const MONTHS_AR = [
    'كانون الثاني', 'شباط', 'آذار', 'نيسان', 'أيار', 'حزيران',
    'تموز', 'آب', 'أيلول', 'تشرين الأول', 'تشرين الثاني', 'كانون الأول'
];

const WEEKDAYS_AR = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];

// ================================================================
// ===== البيانات العامة =====
// ================================================================
let data = {
    students: [],
    records: {},
    currentClass: 'الرابع',
    currentSection: 'أ',
    currentMonth: 10,
    currentYear: 2026,
    startMonth: 9,
    startYear: 2026
};

let isDirty = false;
let lastSave = null;
let isFirstLoad = true; // لمنع إعادة إنشاء البيانات الافتراضية

// ================================================================
// ===== التهيئة =====
// ================================================================
document.addEventListener('DOMContentLoaded', function() {
    loadZoomSetting();
    populateMonthSelect();

    document.getElementById('classSelect').addEventListener('change', function() {
        data.currentClass = this.value;
        loadData();
    });

    document.getElementById('sectionSelect').addEventListener('change', function() {
        data.currentSection = this.value;
        loadData();
    });

    document.addEventListener('keydown', function(e) {
        if (e.ctrlKey && e.key === 's') { e.preventDefault(); saveAttendance(); }
        if (e.key === 'F5') { e.preventDefault(); loadData(); }
        if (e.key === 'ArrowRight') { e.preventDefault(); changeMonth(1); }
        if (e.key === 'ArrowLeft') { e.preventDefault(); changeMonth(-1); }
        if (e.ctrlKey && e.key === '=') { e.preventDefault(); zoomIn(); }
        if (e.ctrlKey && e.key === '-') { e.preventDefault(); zoomOut(); }
        if (e.ctrlKey && e.key === '0') { e.preventDefault(); zoomReset(); }
    });

    loadData();

    setInterval(function() {
        if (isDirty) saveAttendance();
    }, 180000);
});

// ================================================================
// ===== ملء قائمة الأشهر =====
// ================================================================
function populateMonthSelect() {
    const controls = document.querySelector('.controls');
    const group = document.createElement('div');
    group.style.display = 'flex';
    group.style.alignItems = 'center';
    group.style.gap = '6px';

    const label = document.createElement('label');
    label.textContent = 'الشهر:';
    label.htmlFor = 'monthSelect';
    group.appendChild(label);

    const monthSelect = document.createElement('select');
    monthSelect.id = 'monthSelect';
    monthSelect.style.cssText = 'padding:5px 10px;border:2px solid #ced4da;border-radius:4px;font-size:13px;background:white;cursor:pointer;min-width:100px;';

    MONTHS_AR.forEach((m, i) => {
        const opt = document.createElement('option');
        opt.value = i + 1;
        opt.textContent = m;
        if (i + 1 === data.currentMonth) opt.selected = true;
        monthSelect.appendChild(opt);
    });

    monthSelect.addEventListener('change', function() {
        data.currentMonth = parseInt(this.value);
        loadData();
    });

    group.appendChild(monthSelect);

    const yearLabel = document.createElement('label');
    yearLabel.textContent = 'السنة:';
    group.appendChild(yearLabel);

    const yearSelect = document.createElement('select');
    yearSelect.id = 'yearSelect';
    yearSelect.style.cssText = 'padding:5px 10px;border:2px solid #ced4da;border-radius:4px;font-size:13px;background:white;cursor:pointer;';
    [2025, 2026, 2027].forEach(y => {
        const opt = document.createElement('option');
        opt.value = y;
        opt.textContent = y;
        if (y === data.currentYear) opt.selected = true;
        yearSelect.appendChild(opt);
    });

    yearSelect.addEventListener('change', function() {
        data.currentYear = parseInt(this.value);
        loadData();
    });

    group.appendChild(yearSelect);

    const loadBtn = controls.querySelector('.btn-primary');
    loadBtn.parentNode.insertBefore(group, loadBtn.nextSibling);
}

// ================================================================
// ===== دوال مساعدة =====
// ================================================================
function getMonthDays(month, year) {
    const days = [];
    const total = new Date(year, month, 0).getDate();
    for (let d = 1; d <= total; d++) {
        const wd = new Date(year, month - 1, d).getDay();
        if (wd !== 5 && wd !== 6) days.push(d);
    }
    return days;
}

function getWeekdayName(month, day, year) {
    return WEEKDAYS_AR[new Date(year, month - 1, day).getDay()];
}

function getMonthName(month) {
    return MONTHS_AR[month - 1] || '';
}

function getStatusClass(status) {
    const map = { 'ح': 'status-h', 'غ': 'status-g', 'م': 'status-m', 'ع': 'status-a' };
    return map[status] || 'status-h';
}

function getStatusDisplay(status) {
    const map = { 'ح': 'ح', 'غ': 'غ', 'م': 'م', 'ع': 'ع' };
    return map[status] || 'ح';
}

// ================================================================
// ===== حساب الغيابات التراكمية =====
// ================================================================
function getCumulativeAbsences(studentId, currentMonth, currentYear) {
    let total = 0;
    const key = data.currentClass + '_' + data.currentSection;
    const records = data.records[key] || {};
    const stRecords = records[studentId] || {};

    let m = data.startMonth;
    let y = data.startYear;

    while (true) {
        if (y > currentYear || (y === currentYear && m > currentMonth)) break;

        const days = getMonthDays(m, y);
        days.forEach(day => {
            const dk = y + '-' + String(m).padStart(2, '0') + '-' + String(day).padStart(2, '0');
            if (stRecords[dk] === 'غ') total++;
        });

        m++;
        if (m > 12) { m = 1; y++; }
    }

    return total;
}

// ================================================================
// ===== تحديد مستوى الإنذار =====
// ================================================================
function getWarningLevel(cumulativeAbsences) {
    if (cumulativeAbsences > 26) return { level: 'فصل بالغياب', class: 'warning-expel' };
    if (cumulativeAbsences > 19) return { level: 'إنذار نهائي', class: 'warning-final' };
    if (cumulativeAbsences > 8) return { level: 'إنذار أولي', class: 'warning-first' };
    return { level: 'لا يوجد', class: 'warning-none' };
}

// ================================================================
// ===== تحميل البيانات =====
// ================================================================
function loadData() {
    try {
        const saved = localStorage.getItem('attendanceData');
        if (saved) {
            const parsed = JSON.parse(saved);
            data.students = parsed.students || [];
            data.records = parsed.records || {};
            data.currentClass = parsed.currentClass || 'الرابع';
            data.currentSection = parsed.currentSection || 'أ';
            data.currentMonth = parsed.currentMonth || 10;
            data.currentYear = parsed.currentYear || 2026;
            data.startMonth = parsed.startMonth || 9;
            data.startYear = parsed.startYear || 2026;
        }

        // فقط إذا كانت هذه أول مرة يتم تحميل البيانات ولا يوجد بيانات محفوظة
        if (isFirstLoad && data.students.length === 0 && !saved) {
            generateDefaultData();
            isFirstLoad = false;
        } else if (data.students.length > 0) {
            isFirstLoad = false;
        }

        // إذا كان هناك طلاب، تأكد من وجود سجلات للشهر الحالي
        if (data.students.length > 0) {
            ensureMonthRecords(data.currentMonth, data.currentYear);
        }

        renderTable();
        updateStats();
        updateMonthDisplay();

        const days = getMonthDays(data.currentMonth, data.currentYear);
        document.getElementById('monthInfo').textContent = `أيام الدراسة: ${days.length} يوم`;

        const monthSelect = document.getElementById('monthSelect');
        if (monthSelect) monthSelect.value = data.currentMonth;

    } catch (e) {
        console.error('خطأ في التحميل:', e);
        showToast('حدث خطأ أثناء تحميل البيانات', 'error');
    }
}

// ================================================================
// ===== التأكد من وجود سجلات للشهر المطلوب =====
// ================================================================
function ensureMonthRecords(month, year) {
    const days = getMonthDays(month, year);

    data.students.forEach(st => {
        const key = st.class + '_' + st.section;
        if (!data.records[key]) data.records[key] = {};
        if (!data.records[key][st.id]) data.records[key][st.id] = {};

        days.forEach(day => {
            const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(day).padStart(2,'0');
            if (!data.records[key][st.id][dk]) {
                const r = Math.random();
                data.records[key][st.id][dk] = r < 0.05 ? 'غ' : r < 0.07 ? 'م' : 'ح';
            }
        });
    });
}

// ================================================================
// ===== إنشاء بيانات افتراضية =====
// ================================================================
function generateDefaultData() {
    const classes = ['الرابع', 'الخامس', 'السادس'];
    const sections = ['أ', 'ب', 'جـ', 'د', 'هـ'];
    const names = ['أحمد محمد', 'محمد علي', 'علي حسن', 'حسن حسين', 'حسين أحمد',
                   'فاطمة ناصر', 'نورة سعد', 'سارة خالد', 'ليلى عبدالله', 'ريم سليمان',
                   'خالد عمر', 'عبدالله فهد', 'سعود نايف', 'مشعل تركي', 'بندر سعد',
                   'هند محمد', 'منى علي', 'أمل حسن', 'سمية خالد', 'عبير سليمان'];

    let id = 1;
    for (let c = 0; c < classes.length; c++) {
        for (let s = 0; s < sections.length; s++) {
            const count = 8 + Math.floor(Math.random() * 4);
            for (let i = 0; i < count && id <= 200; i++) {
                const name = names[Math.floor(Math.random() * names.length)];
                data.students.push({
                    id: id++,
                    name: name + ' ' + (id % 10 + 1),
                    class: classes[c],
                    section: sections[s],
                    notes: Math.random() > 0.85 ? 'دور ثالث' : '',
                    type: Math.random() > 0.92 ? 'انتساب' : 'نظامي'
                });
            }
        }
    }

    for (let m = 1; m <= 12; m++) {
        ensureMonthRecords(m, data.currentYear);
    }

    saveToLocalStorage();
}

// ================================================================
// ===== عرض الجدول =====
// ================================================================
function renderTable() {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;

    const students = data.students.filter(s => s.class === cls && s.section === sec);
    const days = getMonthDays(month, year);
    const key = cls + '_' + sec;
    const records = data.records[key] || {};

    // رأس الجدول
    let thead = document.getElementById('tableHead');
    let html = '<tr><th>#</th><th>الطالب</th>';
    days.forEach(d => {
        const wd = getWeekdayName(month, d, year);
        html += `<th>${wd}<br>${d}</th>`;
    });
    html += '<th>غياب<br>الشهر</th>';
    html += '<th>📈 تراكمي</th>';
    html += '<th>الإنذار</th></tr>';
    thead.innerHTML = html;

    // جسم الجدول
    let tbody = document.getElementById('tableBody');
    
    if (students.length === 0) {
        tbody.innerHTML = `<tr><td colspan="${days.length + 4}" style="text-align:center;padding:30px;color:#6c757d;font-size:16px;">
            <span style="font-size:48px;display:block;">📭</span>
            لا يوجد طلاب في هذا الصف والشعبة
        </td></tr>`;
        // تحديث الإحصائيات إلى صفر
        document.getElementById('totalStudents').textContent = '0';
        document.getElementById('presentCount').textContent = '0';
        document.getElementById('absentCount').textContent = '0';
        document.getElementById('excusedCount').textContent = '0';
        document.getElementById('totalAbsences').textContent = '0';
        document.getElementById('cumulativeAbsences').textContent = '0';
        document.getElementById('cumulativeInfo').textContent = '📊 التراكمي: 0 غياب';
        return;
    }

    html = '';

    students.forEach((st, idx) => {
        const stRecords = records[st.id] || {};
        let monthlyAbsences = 0;
        const cumulative = getCumulativeAbsences(st.id, month, year);
        const warning = getWarningLevel(cumulative);

        html += `<tr${idx % 2 === 0 ? '' : ' style="background:#f8f9fa;"'}>`;
        html += `<td class="col-id">${st.id}</td>`;

        let name = st.name;
        if (st.notes) name += ` <span class="note">${st.notes}</span>`;
        if (st.type === 'انتساب') name += ` <span class="note" style="background:#8e44ad;">انتساب</span>`;
        html += `<td class="col-name">${name}</td>`;

        days.forEach(d => {
            const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
            let status = stRecords[dk] || 'ح';
            if (status === 'غ') monthlyAbsences++;

            html += `<td>
                <div class="status-cell ${getStatusClass(status)}"
                     data-student="${st.id}"
                     data-date="${dk}"
                     data-status="${status}"
                     onclick="toggleStatus(this)">
                    ${getStatusDisplay(status)}
                </div>
            </td>`;
        });

        html += `<td><strong>${monthlyAbsences}</strong></td>`;
        html += `<td><strong style="color:#8e44ad;">${cumulative}</strong></td>`;
        html += `<td class="warning-col ${warning.class}">${warning.level}</td>`;
        html += '</tr>';
    });

    tbody.innerHTML = html;

    updateCumulativeInfo();
}

// ================================================================
// ===== تحديث معلومات التراكمي =====
// ================================================================
function updateCumulativeInfo() {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const students = data.students.filter(s => s.class === cls && s.section === sec);

    let totalCumulative = 0;
    students.forEach(st => {
        totalCumulative += getCumulativeAbsences(st.id, data.currentMonth, data.currentYear);
    });

    document.getElementById('cumulativeInfo').textContent = `📊 التراكمي: ${totalCumulative} غياب`;
    document.getElementById('cumulativeAbsences').textContent = totalCumulative;
}

// ================================================================
// ===== تبديل حالة الحضور =====
// ================================================================
function toggleStatus(el) {
    const statuses = ['ح', 'غ', 'م', 'ع'];
    const displayMap = { 'ح': 'ح', 'غ': 'غ', 'م': 'م', 'ع': 'ع' };
    
    let currentDisplay = el.textContent.trim();
    let current = displayMap[currentDisplay] || 'ح';
    
    let nextIndex = (statuses.indexOf(current) + 1) % statuses.length;
    let newStatus = statuses[nextIndex];
    
    el.textContent = getStatusDisplay(newStatus);
    el.className = 'status-cell ' + getStatusClass(newStatus);
    el.dataset.status = newStatus;
    
    const stId = parseInt(el.dataset.student);
    const dateKey = el.dataset.date;
    const key = data.currentClass + '_' + data.currentSection;
    
    if (!data.records[key]) data.records[key] = {};
    if (!data.records[key][stId]) data.records[key][stId] = {};
    data.records[key][stId][dateKey] = newStatus;
    
    isDirty = true;
    
    updateStudentRow(stId);
    updateStats();
    updateCumulativeInfo();
}

// ================================================================
// ===== تحديث صف الطالب =====
// ================================================================
function updateStudentRow(studentId) {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;
    const days = getMonthDays(month, year);
    const key = cls + '_' + sec;
    const records = data.records[key] || {};
    const stRecords = records[studentId] || {};
    
    const rows = document.querySelectorAll('#tableBody tr');
    let targetRow = null;
    
    rows.forEach((row) => {
        const idCell = row.querySelector('.col-id');
        if (idCell && parseInt(idCell.textContent) === studentId) {
            targetRow = row;
        }
    });
    
    if (!targetRow) return;
    
    let monthlyAbsences = 0;
    const cumulative = getCumulativeAbsences(studentId, month, year);
    const warning = getWarningLevel(cumulative);
    
    const cells = targetRow.querySelectorAll('.status-cell');
    cells.forEach((cell, index) => {
        const day = days[index];
        if (day) {
            const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(day).padStart(2,'0');
            const status = stRecords[dk] || 'ح';
            if (status === 'غ') monthlyAbsences++;
            
            if (cell.dataset.status !== status) {
                cell.textContent = getStatusDisplay(status);
                cell.className = 'status-cell ' + getStatusClass(status);
                cell.dataset.status = status;
            }
        }
    });
    
    const monthlyCell = targetRow.querySelector('td:nth-last-child(3)');
    if (monthlyCell) {
        monthlyCell.innerHTML = `<strong>${monthlyAbsences}</strong>`;
    }
    
    const cumCell = targetRow.querySelector('td:nth-last-child(2)');
    if (cumCell) {
        cumCell.innerHTML = `<strong style="color:#8e44ad;">${cumulative}</strong>`;
    }
    
    const warningCell = targetRow.querySelector('td:last-child');
    if (warningCell) {
        warningCell.className = `warning-col ${warning.class}`;
        warningCell.textContent = warning.level;
    }
}

// ================================================================
// ===== تحديث الإحصائيات =====
// ================================================================
function updateStats() {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;
    const days = getMonthDays(month, year);

    const students = data.students.filter(s => s.class === cls && s.section === sec);
    const key = cls + '_' + sec;
    const records = data.records[key] || {};

    let present = 0, absent = 0, excused = 0, totalAbsences = 0;

    if (days.length > 0 && students.length > 0) {
        const lastDay = days[days.length - 1];
        const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(lastDay).padStart(2,'0');

        students.forEach(st => {
            const status = (records[st.id] || {})[dk] || 'ح';
            if (status === 'ح') present++;
            else if (status === 'غ') absent++;
            else if (status === 'م') excused++;
        });

        students.forEach(st => {
            const stRec = records[st.id] || {};
            days.forEach(d => {
                const dk2 = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
                if (stRec[dk2] === 'غ') totalAbsences++;
            });
        });
    }

    document.getElementById('totalStudents').textContent = students.length;
    document.getElementById('presentCount').textContent = present;
    document.getElementById('absentCount').textContent = absent;
    document.getElementById('excusedCount').textContent = excused;
    document.getElementById('totalAbsences').textContent = totalAbsences;
}

// ================================================================
// ===== تحديث عرض الشهر =====
// ================================================================
function updateMonthDisplay() {
    const m = data.currentMonth;
    const y = data.currentYear;
    const monthName = getMonthName(m);
    document.getElementById('monthTitle').textContent = monthName + ' ' + y;

    const monthSelect = document.getElementById('monthSelect');
    if (monthSelect) monthSelect.value = m;
}

// ================================================================
// ===== التنقل بين الأشهر =====
// ================================================================
function changeMonth(delta) {
    let m = data.currentMonth + delta;
    let y = data.currentYear;

    if (m > 12) { m = 1; y++; }
    if (m < 1) { m = 12; y--; }

    data.currentMonth = m;
    data.currentYear = y;

    if (data.students.length > 0) {
        ensureMonthRecords(m, y);
    }
    saveToLocalStorage();

    updateMonthDisplay();
    renderTable();
    updateStats();

    const days = getMonthDays(m, y);
    document.getElementById('monthInfo').textContent = `أيام الدراسة: ${days.length} يوم`;

    showToast('📅 ' + getMonthName(m) + ' ' + y, 'info');
}

function goToToday() {
    const now = new Date();
    const m = now.getMonth() + 1;
    const y = now.getFullYear();

    data.currentMonth = m;
    data.currentYear = y;

    if (data.students.length > 0) {
        ensureMonthRecords(m, y);
    }
    saveToLocalStorage();
    updateMonthDisplay();
    renderTable();
    updateStats();

    const days = getMonthDays(m, y);
    document.getElementById('monthInfo').textContent = `أيام الدراسة: ${days.length} يوم`;

    showToast('📅 ' + getMonthName(m) + ' ' + y, 'info');
}

// ================================================================
// ===== حفظ البيانات =====
// ================================================================
function saveAttendance() {
    try {
        saveToLocalStorage();
        isDirty = false;
        lastSave = new Date();
        document.getElementById('lastSaved').textContent = 'آخر حفظ: ' + lastSave.toLocaleTimeString();
        showToast('✅ تم حفظ البيانات', 'success');
    } catch (e) {
        showToast('❌ خطأ في الحفظ', 'error');
    }
}

function saveToLocalStorage() {
    localStorage.setItem('attendanceData', JSON.stringify(data));
}

// ================================================================
// ===== إدارة الطلاب =====
// ================================================================
function openStudentManager() {
    document.getElementById('studentManagerModal').style.display = 'block';
    refreshStudentList();
    refreshDeleteSelect();
}

function refreshStudentList() {
    const tbody = document.getElementById('studentListBody');
    const students = data.students;
    let html = '';
    if (students.length === 0) {
        html = `<tr><td colspan="4" style="text-align:center;padding:15px;color:#6c757d;">لا يوجد طلاب</td></tr>`;
    } else {
        students.forEach(st => {
            html += `<tr><td>${st.id}</td><td>${st.name}</td><td>${st.class}</td><td>${st.section}</td></tr>`;
        });
    }
    tbody.innerHTML = html;
    const title = document.getElementById('studentListTitle');
    if (title) title.textContent = `📋 قائمة الطلاب (${students.length})`;
}

function refreshDeleteSelect() {
    const select = document.getElementById('deleteStudentSelect');
    const currentVal = select.value;
    select.innerHTML = '<option value="">-- اختر --</option>';
    data.students.forEach(st => {
        const opt = document.createElement('option');
        opt.value = st.id;
        opt.textContent = `${st.id} - ${st.name} (${st.class} ${st.section})`;
        select.appendChild(opt);
    });
    if (currentVal) select.value = currentVal;
}

function addStudent() {
    const name = document.getElementById('newStudentName').value.trim();
    const cls = document.getElementById('newStudentClass').value;
    const sec = document.getElementById('newStudentSection').value;

    if (!name) {
        showToast('❌ يرجى إدخال اسم الطالب', 'error');
        return;
    }

    const maxId = data.students.reduce((max, s) => Math.max(max, s.id), 0);
    const newId = maxId + 1;

    data.students.push({
        id: newId,
        name: name,
        class: cls,
        section: sec,
        notes: '',
        type: 'نظامي'
    });

    // إنشاء سجلات للشهر الحالي للطالب الجديد
    const key = cls + '_' + sec;
    if (!data.records[key]) data.records[key] = {};
    data.records[key][newId] = {};

    const days = getMonthDays(data.currentMonth, data.currentYear);
    days.forEach(d => {
        const dk = data.currentYear + '-' + String(data.currentMonth).padStart(2,'0') + '-' + String(d).padStart(2,'0');
        data.records[key][newId][dk] = 'ح';
    });

    saveToLocalStorage();
    document.getElementById('newStudentName').value = '';
    refreshStudentList();
    refreshDeleteSelect();
    loadData();
    showToast(`✅ تم إضافة الطالب ${name}`, 'success');
}

function deleteSelectedStudent() {
    const select = document.getElementById('deleteStudentSelect');
    const id = parseInt(select.value);
    if (!id) {
        showToast('❌ يرجى اختيار طالب للحذف', 'error');
        return;
    }

    const student = data.students.find(s => s.id === id);
    if (!student) {
        showToast('❌ الطالب غير موجود', 'error');
        return;
    }

    if (!confirm(`هل أنت متأكد من حذف الطالب "${student.name}"؟`)) return;

    // حذف الطالب من البيانات
    data.students = data.students.filter(s => s.id !== id);
    
    // حذف سجلاته
    const key = student.class + '_' + student.section;
    if (data.records[key]) {
        delete data.records[key][id];
    }

    saveToLocalStorage();
    refreshStudentList();
    refreshDeleteSelect();
    loadData();
    showToast(`🗑️ تم حذف الطالب ${student.name}`, 'success');
}

function deleteAllStudents() {
    if (!confirm('⚠️ هل أنت متأكد من حذف جميع الطلاب؟ هذا الإجراء لا يمكن التراجع عنه!')) return;
    if (!confirm('تأكيد نهائي: حذف جميع الطلاب؟')) return;

    // مسح جميع الطلاب
    data.students = [];
    // مسح جميع السجلات
    data.records = {};
    
    // حفظ التغييرات
    saveToLocalStorage();
    
    // تحديث الواجهات
    refreshStudentList();
    refreshDeleteSelect();
    
    // تحديث الجدول الرئيسي
    renderTable();
    updateStats();
    
    // تحديث معلومات التراكمي
    document.getElementById('cumulativeInfo').textContent = '📊 التراكمي: 0 غياب';
    document.getElementById('cumulativeAbsences').textContent = '0';
    
    showToast('🗑️ تم حذف جميع الطلاب', 'success');
}

// ================================================================
// ===== استيراد طلاب من Excel =====
// ================================================================
function importStudentsFromExcel() {
    const fileInput = document.getElementById('importStudentsFile');
    const file = fileInput.files[0];
    const statusDiv = document.getElementById('importStatus');

    if (!file) {
        statusDiv.innerHTML = '<span style="color:#e74c3c;">❌ يرجى اختيار ملف Excel</span>';
        return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const json = XLSX.utils.sheet_to_json(sheet);

            let added = 0;
            json.forEach(row => {
                const name = (row['اسم الطالب'] || row['الاسم'] || row['Name'] || '').toString().trim();
                const cls = (row['الصف'] || row['Class'] || '').toString().trim() || 'الرابع';
                const sec = (row['الشعبة'] || row['Section'] || '').toString().trim() || 'أ';

                if (name) {
                    const maxId = data.students.reduce((max, s) => Math.max(max, s.id), 0);
                    const newId = maxId + 1;

                    data.students.push({
                        id: newId,
                        name: name,
                        class: cls,
                        section: sec,
                        notes: '',
                        type: 'نظامي'
                    });

                    // إنشاء سجلات للشهر الحالي
                    const key = cls + '_' + sec;
                    if (!data.records[key]) data.records[key] = {};
                    data.records[key][newId] = {};
                    const days = getMonthDays(data.currentMonth, data.currentYear);
                    days.forEach(d => {
                        const dk = data.currentYear + '-' + String(data.currentMonth).padStart(2,'0') + '-' + String(d).padStart(2,'0');
                        data.records[key][newId][dk] = 'ح';
                    });

                    added++;
                }
            });

            saveToLocalStorage();
            refreshStudentList();
            refreshDeleteSelect();
            loadData();
            statusDiv.innerHTML = `<span style="color:#27ae60;">✅ تم استيراد ${added} طالب</span>`;
            fileInput.value = '';
            showToast(`✅ تم استيراد ${added} طالب`, 'success');

        } catch (err) {
            statusDiv.innerHTML = `<span style="color:#e74c3c;">❌ خطأ: ${err.message}</span>`;
        }
    };
    reader.readAsArrayBuffer(file);
}

// ================================================================
// ===== المزامنة مع Excel (لبيانات الحضور) =====
// ================================================================
function openSyncModal() {
    document.getElementById('syncModal').style.display = 'block';
    document.getElementById('syncStatus').style.display = 'none';
    document.getElementById('syncPreview').innerHTML = '';
    document.getElementById('excelFileInput').value = '';
}

function processExcelFile() {
    const file = document.getElementById('excelFileInput').files[0];
    if (!file) {
        const st = document.getElementById('syncStatus');
        st.style.display = 'block';
        st.className = 'sync-status error';
        st.textContent = '❌ يرجى اختيار ملف Excel';
        return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const json = XLSX.utils.sheet_to_json(sheet);

            json.forEach(row => {
                const id = parseInt(row['ت'] || row['الرقم'] || row['ID'] || 0);
                const name = row['اسم الطالب'] || row['الاسم'] || row['Name'] || '';
                const cls = row['الصف'] || row['Class'] || '';
                const sec = row['الشعبة'] || row['Section'] || '';

                if (id > 0 && name) {
                    let existing = data.students.find(s => s.id === id);
                    if (existing) {
                        existing.name = name;
                        if (cls) existing.class = cls;
                        if (sec) existing.section = sec;
                    } else {
                        data.students.push({
                            id: id,
                            name: name,
                            class: cls || 'الرابع',
                            section: sec || 'أ',
                            notes: '',
                            type: 'نظامي'
                        });
                    }
                }
            });

            if (data.students.length > 0) {
                ensureMonthRecords(data.currentMonth, data.currentYear);
            }
            saveToLocalStorage();

            const st = document.getElementById('syncStatus');
            st.style.display = 'block';
            st.className = 'sync-status success';
            st.textContent = '✅ تمت المزامنة! (' + json.length + ' سجل)';

            let preview = '<h4 style="margin:8px 0;">معاينة:</h4><table style="width:100%;border-collapse:collapse;font-size:11px;">';
            if (json.length > 0) {
                const headers = Object.keys(json[0]);
                preview += '<tr style="background:#2c3e50;color:white;">';
                headers.slice(0, 5).forEach(h => {
                    preview += `<th style="padding:3px;border:1px solid #ddd;">${h}</th>`;
                });
                preview += '</tr>';
                json.slice(0, 5).forEach(row => {
                    preview += '<tr>';
                    Object.values(row).slice(0, 5).forEach(v => {
                        preview += `<td style="padding:3px;border:1px solid #ddd;">${v || ''}</td>`;
                    });
                    preview += '</tr>';
                });
                if (json.length > 5) {
                    preview += `<tr><td colspan="5" style="text-align:center;">... و ${json.length - 5} سجلات</td></tr>`;
                }
            }
            preview += '</table>';
            document.getElementById('syncPreview').innerHTML = preview;

            refreshStudentList();
            refreshDeleteSelect();
            loadData();

            setTimeout(() => {
                closeModal('syncModal');
            }, 1500);

        } catch (err) {
            const st = document.getElementById('syncStatus');
            st.style.display = 'block';
            st.className = 'sync-status error';
            st.textContent = '❌ خطأ: ' + err.message;
        }
    };
    reader.readAsArrayBuffer(file);
}

// ================================================================
// ===== التقارير =====
// ================================================================
function openReportSettings() {
    document.getElementById('reportSettingsModal').style.display = 'block';
}

function generateReport() {
    const incDetails = document.getElementById('incDetails').checked;
    const incStats = document.getElementById('incStats').checked;
    const incWarnings = document.getElementById('incWarnings').checked;
    const incSummary = document.getElementById('incSummary').checked;
    const incCumulative = document.getElementById('incCumulative').checked;

    const html = buildReport(incDetails, incStats, incWarnings, incSummary, incCumulative);
    document.getElementById('reportContent').innerHTML = html;
    closeModal('reportSettingsModal');
    document.getElementById('reportModal').style.display = 'block';
}

function buildReport(incDetails, incStats, incWarnings, incSummary, incCumulative) {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;
    const monthName = getMonthName(month);
    const days = getMonthDays(month, year);
    const students = data.students.filter(s => s.class === cls && s.section === sec);
    const key = cls + '_' + sec;
    const records = data.records[key] || {};

    let html = '<div class="report-container" id="reportContainer">';
    html += `<div class="title">📊 تقرير الغيابات التراكمي</div>`;
    html += `<div class="subtitle">${cls} - الشعبة ${sec} | ${monthName} ${year}</div>`;
    html += `<div class="subtitle">بداية السنة: ${getMonthName(data.startMonth)} ${data.startYear}</div>`;
    html += `<div class="subtitle">تاريخ التقرير: ${new Date().toLocaleDateString('ar-EG')}</div>`;

    if (students.length === 0) {
        html += `<div class="summary-box"><p style="text-align:center;color:#6c757d;">لا يوجد طلاب في هذا الصف والشعبة</p></div>`;
        html += '</div>';
        return html;
    }

    if (incSummary) {
        let totalAbs = 0, studentsWithAbs = 0;
        students.forEach(st => {
            const stRec = records[st.id] || {};
            let abs = 0;
            days.forEach(d => {
                const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
                if (stRec[dk] === 'غ') abs++;
            });
            if (abs > 0) { totalAbs += abs; studentsWithAbs++; }
        });

        html += `<div class="summary-box">
            <h4>📋 ملخص الغيابات الشهري</h4>
            <p>👥 إجمالي الطلاب: <strong>${students.length}</strong></p>
            <p>📊 غيابات هذا الشهر: <strong>${totalAbs}</strong></p>
            <p>👤 الطلاب المتغيبون: <strong>${studentsWithAbs}</strong></p>
            <p>📈 متوسط الغيابات: <strong>${(totalAbs / students.length || 0).toFixed(2)}</strong></p>
        </div>`;
    }

    if (incCumulative) {
        let totalCumulative = 0;
        students.forEach(st => {
            totalCumulative += getCumulativeAbsences(st.id, month, year);
        });

        html += `<div class="summary-box" style="border-right-color:#8e44ad;">
            <h4>📈 الملخص التراكمي (من ${getMonthName(data.startMonth)} ${data.startYear})</h4>
            <p>📊 إجمالي الغيابات التراكمية: <strong style="color:#8e44ad;">${totalCumulative}</strong></p>
            <p>📈 متوسط الغيابات التراكمي: <strong>${(totalCumulative / students.length || 0).toFixed(2)}</strong></p>
        </div>`;
    }

    if (incStats) {
        html += `<div class="summary-box" style="border-right-color:#27ae60;">
            <h4>📈 الغيابات اليومية</h4>
            <table>
                <tr><th>اليوم</th><th>التاريخ</th><th>الغائبين</th><th>النسبة</th></tr>`;
        days.forEach(d => {
            const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
            let count = 0;
            students.forEach(st => {
                if ((records[st.id] || {})[dk] === 'غ') count++;
            });
            const pct = ((count / students.length) * 100).toFixed(1);
            html += `<tr>
                <td>${getWeekdayName(month, d, year)}</td>
                <td>${d}/${String(month).padStart(2,'0')}</td>
                <td>${count}</td>
                <td>${pct}%</td>
            </tr>`;
        });
        html += '</table></div>';
    }

    if (incDetails) {
        html += `<h4 style="margin-top:12px;">👤 تفاصيل غيابات الطلاب</h4>
            <table>
                <tr><th>#</th><th>الطالب</th>`;
        days.forEach(d => html += `<th>${d}</th>`);
        html += `<th>الشهر</th><th>📈 تراكمي</th><th>الإنذار</th></tr>`;

        students.forEach(st => {
            const stRec = records[st.id] || {};
            let monthlyAbs = 0;
            const cumulative = getCumulativeAbsences(st.id, month, year);
            const warning = getWarningLevel(cumulative);

            html += `<tr><td>${st.id}</td><td style="text-align:right;">${st.name}</td>`;

            days.forEach(d => {
                const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
                const status = stRec[dk] || 'ح';
                const color = status === 'غ' ? '#e74c3c' : status === 'م' ? '#f39c12' : '#27ae60';
                if (status === 'غ') monthlyAbs++;
                html += `<td style="color:${color};">${getStatusDisplay(status)}</td>`;
            });

            const wc = cumulative > 26 ? '#2c3e50' : cumulative > 19 ? '#e74c3c' : cumulative > 8 ? '#f39c12' : '#27ae60';
            html += `<td><strong>${monthlyAbs}</strong></td>
                    <td><strong style="color:#8e44ad;">${cumulative}</strong></td>
                    <td style="color:${wc};font-weight:bold;">${warning.level}</td></tr>`;
        });
        html += '</table>';
    }

    if (incWarnings) {
        let first = [], final = [], expel = [];
        students.forEach(st => {
            const cumulative = getCumulativeAbsences(st.id, month, year);
            if (cumulative > 26) expel.push({...st, abs: cumulative});
            else if (cumulative > 19) final.push({...st, abs: cumulative});
            else if (cumulative > 8) first.push({...st, abs: cumulative});
        });

        html += `<div class="warning-box">
            <h4>⚠️ تقرير الإنذارات التراكمي</h4>
            <p><span class="warning-tag first">إنذار أولي</span>: ${first.length} طالب</p>
            <p><span class="warning-tag final">إنذار نهائي</span>: ${final.length} طالب</p>
            <p><span class="warning-tag expel">فصل بالغياب</span>: ${expel.length} طالب</p>`;

        if (first.length) {
            html += '<h5>الإنذار الأولي:</h5><ul>';
            first.forEach(s => html += `<li>${s.name} (${s.abs} غياب تراكمي)</li>`);
            html += '</ul>';
        }
        if (final.length) {
            html += '<h5>الإنذار النهائي:</h5><ul>';
            final.forEach(s => html += `<li>${s.name} (${s.abs} غياب تراكمي)</li>`);
            html += '</ul>';
        }
        if (expel.length) {
            html += '<h5>الفصل بالغياب:</h5><ul>';
            expel.forEach(s => html += `<li>${s.name} (${s.abs} غياب تراكمي)</li>`);
            html += '</ul>';
        }
        html += '</div>';
    }

    html += '</div>';
    return html;
}

// ================================================================
// ===== عرض الإنذارات التراكمية =====
// ================================================================
function showWarnings() {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;
    const monthName = getMonthName(month);
    const students = data.students.filter(s => s.class === cls && s.section === sec);

    let first = [], final = [], expel = [];

    students.forEach(st => {
        const cumulative = getCumulativeAbsences(st.id, month, year);
        if (cumulative > 26) expel.push({...st, abs: cumulative});
        else if (cumulative > 19) final.push({...st, abs: cumulative});
        else if (cumulative > 8) first.push({...st, abs: cumulative});
    });

    let html = '<div class="report-container">';
    html += `<div class="title">⚠️ تقرير الإنذارات التراكمي</div>`;
    html += `<div class="subtitle">${cls} - الشعبة ${sec} | ${monthName} ${year}</div>`;
    html += `<div class="subtitle">بداية التراكم: ${getMonthName(data.startMonth)} ${data.startYear}</div>`;

    if (students.length === 0) {
        html += `<div class="summary-box"><p style="text-align:center;color:#6c757d;">لا يوجد طلاب في هذا الصف والشعبة</p></div>`;
        html += '</div>';
        document.getElementById('warningsContent').innerHTML = html;
        document.getElementById('warningsModal').style.display = 'block';
        return;
    }

    const sections = [
        { title: '🟡 الإنذار الأولي (أكثر من 8 غيابات تراكمية)', data: first, color: '#d68910', border: '#f39c12' },
        { title: '🔴 الإنذار النهائي (أكثر من 19 غياباً تراكمياً)', data: final, color: '#c0392b', border: '#e74c3c' },
        { title: '⚫ الفصل بالغياب (أكثر من 26 غياباً تراكمياً)', data: expel, color: '#2c3e50', border: '#2c3e50' }
    ];

    sections.forEach(sec2 => {
        html += `<div class="summary-box" style="border-right-color:${sec2.border};">
            <h4 style="color:${sec2.color};">${sec2.title}</h4>`;
        if (sec2.data.length === 0) {
            html += '<p>لا يوجد طلاب في هذه الفئة</p>';
        } else {
            html += '<table><tr><th>#</th><th>الطالب</th><th>الغيابات التراكمية</th></tr>';
            sec2.data.forEach(s => {
                html += `<tr><td>${s.id}</td><td>${s.name}</td><td>${s.abs}</td></tr>`;
            });
            html += '</table>';
        }
        html += '</div>';
    });

    html += '</div>';
    document.getElementById('warningsContent').innerHTML = html;
    document.getElementById('warningsModal').style.display = 'block';
}

// ================================================================
// ===== تصدير Excel =====
// ================================================================
function exportToExcel() {
    const cls = data.currentClass;
    const sec = data.currentSection;
    const month = data.currentMonth;
    const year = data.currentYear;
    const monthName = getMonthName(month);
    const days = getMonthDays(month, year);
    const students = data.students.filter(s => s.class === cls && s.section === sec);
    const key = cls + '_' + sec;
    const records = data.records[key] || {};

    if (students.length === 0) {
        showToast('❌ لا يوجد طلاب للتصدير', 'error');
        return;
    }

    const rows = [];
    const header = ['#', 'الطالب'];
    days.forEach(d => header.push(getWeekdayName(month, d, year) + ' ' + d));
    header.push('غياب الشهر', 'التراكمي', 'الإنذار');
    rows.push(header);

    students.forEach(st => {
        const stRec = records[st.id] || {};
        const row = [st.id, st.name];
        let monthlyAbs = 0;
        days.forEach(d => {
            const dk = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
            const status = stRec[dk] || 'ح';
            row.push(status === 'ح' ? 'ح' : status === 'غ' ? 'غ' : status === 'م' ? 'م' : 'ع');
            if (status === 'غ') monthlyAbs++;
        });

        const cumulative = getCumulativeAbsences(st.id, month, year);
        const warning = getWarningLevel(cumulative);

        row.push(monthlyAbs);
        row.push(cumulative);
        row.push(warning.level);
        rows.push(row);
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [{wch:6}, {wch:20}, ...days.map(() => ({wch:7})), {wch:12}, {wch:10}, {wch:15}];
    XLSX.utils.book_append_sheet(wb, ws, 'الغيابات');

    XLSX.writeFile(wb, `غيابات_تراكمي_${cls}_${sec}_${monthName}_${year}.xlsx`);
    showToast('📤 تم تصدير Excel', 'success');
}

function exportReportToExcel() {
    const content = document.getElementById('reportContent');
    if (!content || content.innerHTML.trim() === '') {
        showToast('❌ لا يوجد تقرير للتصدير', 'error');
        return;
    }

    const tables = content.querySelectorAll('table');
    if (tables.length === 0) {
        showToast('❌ لا توجد جداول في التقرير', 'error');
        return;
    }

    const wb = XLSX.utils.book_new();
    tables.forEach((table, i) => {
        const ws = XLSX.utils.table_to_sheet(table);
        XLSX.utils.book_append_sheet(wb, ws, 'جدول_' + (i + 1));
    });

    const cls = data.currentClass;
    const sec = data.currentSection;
    XLSX.writeFile(wb, `تقرير_تراكمي_${cls}_${sec}.xlsx`);
    showToast('📤 تم تصدير التقرير', 'success');
}

function printReportContent() {
    const content = document.getElementById('reportContent');
    if (!content || content.innerHTML.trim() === '') {
        showToast('❌ لا يوجد تقرير للطباعة', 'error');
        return;
    }

    const win = window.open('', '_blank', 'width=800,height=600');
    win.document.write(`
        <html><head><title>تقرير الغيابات التراكمي</title>
        <style>
            body { font-family: 'Segoe UI', Arial, sans-serif; padding: 20px; direction: rtl; }
            table { width: 100%; border-collapse: collapse; }
            th, td { border: 1px solid #ddd; padding: 5px; text-align: center; }
            th { background: #2c3e50; color: white; }
            .summary-box { padding: 10px; background: #f8f9fa; border-radius: 4px; border-right: 4px solid #3498db; margin: 8px 0; }
            .warning-box { padding: 10px; background: #fdebd0; border-radius: 4px; border-right: 4px solid #f39c12; margin: 8px 0; }
            .title { text-align: center; font-size: 20px; font-weight: 700; }
            .subtitle { text-align: center; color: #6c757d; margin-bottom: 10px; }
        </style>
        </head>
        <body>
            ${content.innerHTML}
            <script>
                window.onload = function() { window.print(); window.close(); }
            <\/script>
        </body>
        </html>
    `);
    win.document.close();
}

// ================================================================
// ===== دوال مساعدة =====
// ================================================================
function closeModal(id) {
    document.getElementById(id).style.display = 'none';
}

function showToast(msg, type = 'info') {
    const el = document.createElement('div');
    el.className = 'toast toast-' + type;
    el.textContent = msg;
    document.body.appendChild(el);
    setTimeout(() => {
        el.style.opacity = '0';
        el.style.transition = 'opacity 0.5s';
        setTimeout(() => { if (el.parentNode) el.parentNode.removeChild(el); }, 500);
    }, 3000);
}
</script>

</body>
</html>
