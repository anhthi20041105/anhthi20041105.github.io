const FOLDERS = {
  vi: {
    invoices: {
      title: '01_Hoa_Don_Dau_Vao / 2026-12',
      files: [
        { name: '2026-12-03_HD00142_NCC_ThucPham_AnPhat.pdf', date: '03/12/2026' },
        { name: '2026-12-08_HD00219_DienLuc_TPHCM_ChiNhanhQ3.pdf', date: '08/12/2026' },
        { name: '2026-12-14_HD00305_NCC_VanPhongPham_ThienLong.pdf', date: '14/12/2026' },
        { name: '2026-12-18_BangKe_TongHop_HoaDon_Thang12.xlsx', date: '18/12/2026' }
      ]
    },
    contracts: {
      title: '02_Hop_Dong_Thue_Nha_Thau / 2026',
      files: [
        { name: '2026-06-01_HDThue_ChiNhanh_Q3_BanScanKyTen.pdf', date: '01/06/2026' },
        { name: '2026-09-15_HopDong_NhaThau_BaoTri_Dot2.pdf', date: '15/09/2026' },
        { name: '2026-11-20_BienBan_NghiemThu_ThietBi_Phong.pdf', date: '20/11/2026' },
        { name: '2026-12-10_LichTheoDoi_HanHopDong_Thang12.xlsx', date: '10/12/2026' }
      ]
    },
    payments: {
      title: '03_Ho_So_Thanh_Toan / 2026-12',
      files: [
        { name: '2026-12-05_DNTT_012_ThanhToan_TienThue_T12.pdf', date: '05/12/2026' },
        { name: '2026-12-11_DNTT_018_TamUng_ThuMua_VatTu.pdf', date: '11/12/2026' },
        { name: '2026-12-16_Unc_ChuyenKhoan_NganHang_DoiChieu.pdf', date: '16/12/2026' }
      ]
    },
    qa: {
      title: '04_Du_Lieu_Tho_Va_Doi_Chieu / Tuan_50',
      files: [
        { name: '2026-12-14_RawData_DonHang_Tuan50_ChuaXuLy.csv', date: '14/12/2026' },
        { name: '2026-12-15_CleanData_TongHop_TheoNgay_Tuan50.xlsx', date: '15/12/2026' },
        { name: '2026-12-19_Checklist_KiemTra_LoiChungTu.xlsx', date: '19/12/2026' }
      ]
    }
  },
  en: {
    invoices: {
      title: '01_Input_Invoices / 2026-12',
      files: [
        { name: '2026-12-03_INV00142_Vendor_AnPhat_Supplies.pdf', date: 'Dec 03, 2026' },
        { name: '2026-12-08_INV00219_Utility_Electricity_D3.pdf', date: 'Dec 08, 2026' },
        { name: '2026-12-14_INV00305_Stationery_ThienLong.pdf', date: 'Dec 14, 2026' },
        { name: '2026-12-18_Monthly_Invoice_Summary_Dec2026.xlsx', date: 'Dec 18, 2026' }
      ]
    },
    contracts: {
      title: '02_Lease_And_Contractor_Files / 2026',
      files: [
        { name: '2026-06-01_LeaseAgreement_District3_Signed.pdf', date: 'Jun 01, 2026' },
        { name: '2026-09-15_Contractor_Maintenance_Phase2.pdf', date: 'Sep 15, 2026' },
        { name: '2026-11-20_Handover_Inspection_Record.pdf', date: 'Nov 20, 2026' },
        { name: '2026-12-10_Contract_DueDate_Tracker.xlsx', date: 'Dec 10, 2026' }
      ]
    },
    payments: {
      title: '03_Payment_Vouchers / 2026-12',
      files: [
        { name: '2026-12-05_PR012_Monthly_Lease_Payment.pdf', date: 'Dec 05, 2026' },
        { name: '2026-12-11_PR018_Purchasing_Advance_Request.pdf', date: 'Dec 11, 2026' },
        { name: '2026-12-16_Bank_Transfer_Slip_Reconciled.pdf', date: 'Dec 16, 2026' }
      ]
    },
    qa: {
      title: '04_Raw_Data_And_Checks / Week_50',
      files: [
        { name: '2026-12-14_RawData_Orders_Week50_Export.csv', date: 'Dec 14, 2026' },
        { name: '2026-12-15_Cleaned_Daily_Summary_Week50.xlsx', date: 'Dec 15, 2026' },
        { name: '2026-12-19_Document_Verification_Checklist.xlsx', date: 'Dec 19, 2026' }
      ]
    }
  }
};

const EXCEL_ROWS = [
  { date: '03/12/2026', code: 'HD-00142', partner: 'NCC An Phát', groupVi: 'Vật tư vận hành', groupEn: 'Operating Supplies', amount: 4250000, status: 'ok' },
  { date: '05/12/2026', code: 'DNTT-012', partner: 'Chủ nhà Cơ sở Q.3', groupVi: 'Hợp đồng thuê', groupEn: 'Lease Contract', amount: 35000000, status: 'ok' },
  { date: '08/12/2026', code: 'HD-00219', partner: 'Điện lực TP.HCM', groupVi: 'Chi phí định kỳ', groupEn: 'Utilities', amount: 6840000, status: 'ok' },
  { date: '11/12/2026', code: 'DNTT-018', partner: 'Nhà thầu Bảo trì Minh Tâm', groupVi: 'Hồ sơ nhà thầu', groupEn: 'Contractor File', amount: 12500000, status: 'warn' },
  { date: '14/12/2026', code: 'HD-00305', partner: 'VPP Thiên Long', groupVi: 'Văn phòng phẩm', groupEn: 'Office Supplies', amount: 1890000, status: 'ok' },
  { date: '16/12/2026', code: 'HD-00340', partner: 'NCC Giặt ủi Sài Gòn', groupVi: 'Dịch vụ buồng phòng', groupEn: 'Housekeeping Service', amount: 5400000, status: 'warn' }
];

const I18N = {
  vi: {
    navAbout: 'Giới thiệu',
    navExp: 'Kinh nghiệm',
    navWork: 'Minh họa năng lực',
    navEdu: 'Học vấn',
    navContact: 'Liên hệ',
    downloadCv: 'Tải CV PDF',
    statusText: 'Sẵn sàng thực tập Kế toán – Tài chính (TP.HCM)',
    heroRole: 'Thực tập sinh Kế toán – Tài chính · Ngân hàng & Tài chính (ĐH Tôn Đức Thắng)',
    heroSummary: 'Tốt nghiệp loại Khá chuyên ngành Ngân hàng & Tài chính, định hướng phát triển trong môi trường kế toán – tài chính khách sạn và dịch vụ. Thế mạnh thực hành Microsoft Excel để nhập liệu, xử lý dữ liệu thô, sắp xếp hệ thống file – chứng từ theo ngày tháng gọn gàng và quản lý tiến độ công việc qua Google Calendar.',
    ctaShowcase: 'Xem minh họa quy trình',
    ctaCopyEmail: 'Sao chép Email',
    metaGrad: 'Tốt nghiệp:',
    metaGradVal: 'Loại Khá (06/2026)',
    metaLang: 'Tiếng Anh:',
    metaLangVal: 'Aptis ESOL',
    metaLoc: 'Khu vực:',
    metaLocVal: 'TP. Hồ Chí Minh',
    fact1Label: 'Học vấn',
    fact1Val: 'ĐH Tôn Đức Thắng',
    fact2Label: 'Xếp loại',
    fact2Val: 'Loại Khá',
    fact3Label: 'Thế mạnh chính',
    fact3Val: 'Excel & Hệ thống file',
    fact4Label: 'Quản lý lịch',
    fact4Val: 'Google Calendar',
    pillarsEyebrow: 'Giá trị mang lại cho vị trí Trainee',
    pillarsTitle: 'Chính xác với số liệu nhỏ, gọn gàng với từng bộ hồ sơ',
    pillarsDesc: 'Tập trung làm tốt nền tảng của một thực tập sinh: tiếp nhận nhanh, nhập liệu sạch, phân loại chứng từ rõ ngày tháng và không trễ hạn.',
    p1Title: 'Excel & Tổng hợp dữ liệu thô',
    p1Desc: 'Thành thạo Microsoft Excel, Word, PowerPoint (MOS) để nhập liệu, rà soát lỗi trùng/thiếu, chuẩn hóa bảng dữ liệu từ nguồn thô.',
    p2Title: 'Hệ thống file & Chứng từ theo ngày',
    p2Desc: 'Đặt tên tệp nhất quán, phân thư mục theo tháng/loại hồ sơ (hóa đơn, hợp đồng, phiếu thanh toán) giúp tra cứu lại trong vài giây.',
    p3Title: 'Quản lý thời gian & Google Calendar',
    p3Desc: 'Thói quen lên lịch tuần và cài nhắc hẹn tự động cho hạn chứng từ, đối chiếu và tổng hợp dữ liệu, hạn chế sót việc khi cao điểm.',
    expEyebrow: 'Kinh nghiệm & Dự án',
    expTitle: 'Quá trình làm việc và rèn luyện thực tế',
    tabAll: 'Tất cả (5)',
    tabWork: 'Kinh nghiệm làm việc (2)',
    tabProj: 'Dự án & Hoạt động (3)',
    showEyebrow: 'Minh họa năng lực thực hành',
    showTitle: 'Cách tôi tổ chức chứng từ, Excel và lịch làm việc',
    showDesc: 'Bấm chuyển giữa 3 tab bên dưới để xem trực tiếp quy chuẩn lưu file, bảng tổng hợp dữ liệu mẫu và lịch nhắc việc hằng tuần.',
    showNote: 'Lưu ý minh bạch: Đây là dữ liệu mẫu minh họa quy trình làm việc (không dùng số liệu nội bộ của bất kỳ doanh nghiệp nào).',
    showTab1: '1. Hệ thống thư mục & chứng từ',
    showTab2: '2. Bảng tổng hợp Excel',
    showTab3: '3. Lịch Google Calendar',
    f1: '01_Hoa_Don_Dau_Vao',
    f2: '02_Hop_Dong_Thue_Nha_Thau',
    f3: '03_Ho_So_Thanh_Toan',
    f4: '04_Du_Lieu_Tho_Va_Doi_Chieu',
    searchPh: 'Tìm theo mã, đối tác hoặc nhóm chi phí...',
    colDate: 'Ngày CT',
    colCode: 'Mã chứng từ',
    colPartner: 'Đối tác / NCC',
    colGroup: 'Phân loại',
    colAmount: 'Số tiền (VNĐ)',
    colStatus: 'Trạng thái',
    statusOk: 'Đã đối chiếu',
    statusWarn: 'Chờ bổ sung phiếu',
    eduEyebrow: 'Học vấn & Công cụ',
    eduTitle: 'Nền tảng chuyên môn và kỹ năng hỗ trợ',
    eduSchool: 'Đại học Tôn Đức Thắng',
    eduDegree: 'Cử nhân Ngân hàng và Tài chính · 09/2022 – 06/2026',
    eduRank: 'Xếp loại tốt nghiệp: Loại Khá',
    eduCourses: 'Môn học nền tảng: Quản lý tài chính, Phân tích đầu tư — hỗ trợ đọc hiểu số liệu và nghiệp vụ tài chính doanh nghiệp.',
    contactTitle: 'Sẵn sàng trao đổi cho vị trí Thực tập sinh Kế toán – Tài chính',
    contactDesc: 'Cảm ơn Anh/Chị đã dành thời gian xem hồ sơ. Rất mong có cơ hội phỏng vấn trực tiếp để trình bày rõ hơn về quá trình học tập và làm việc của em.',
    copyPhone: 'Sao chép SĐT',
    copiedEmail: 'Đã sao chép email: anhthi20041105@gmail.com',
    copiedPhone: 'Đã sao chép SĐT: (+84) 948 275 769'
  },
  en: {
    navAbout: 'About',
    navExp: 'Experience',
    navWork: 'Workflow Demo',
    navEdu: 'Education',
    navContact: 'Contact',
    downloadCv: 'Download CV (PDF)',
    statusText: 'Open for Accounting & Finance Trainee Roles (HCMC)',
    heroRole: 'Accounting & Finance Trainee · Banking & Finance Graduate (TDTU)',
    heroSummary: 'Banking & Finance graduate (Good standing) aiming to grow in hospitality and corporate accounting. Strong practical skills in Microsoft Excel for data entry, cleaning raw records, organizing date-indexed files and vouchers, and staying on schedule with Google Calendar.',
    ctaShowcase: 'View Workflow Demos',
    ctaCopyEmail: 'Copy Email',
    metaGrad: 'Standing:',
    metaGradVal: 'Good / Loại Khá (06/2026)',
    metaLang: 'English:',
    metaLangVal: 'Aptis ESOL',
    metaLoc: 'Location:',
    metaLocVal: 'Ho Chi Minh City, Vietnam',
    fact1Label: 'University',
    fact1Val: 'Ton Duc Thang Univ.',
    fact2Label: 'Classification',
    fact2Val: 'Good (Loại Khá)',
    fact3Label: 'Core Strength',
    fact3Val: 'Excel & File Systems',
    fact4Label: 'Scheduling',
    fact4Val: 'Google Calendar',
    pillarsEyebrow: 'What I Bring as a Trainee',
    pillarsTitle: 'Reliable with details, structured with every document',
    pillarsDesc: 'Focused on executing trainee fundamentals well: fast onboarding, accurate data entry, date-sorted filing, and zero missed deadlines.',
    p1Title: 'Excel & Raw Data Consolidation',
    p1Desc: 'Proficient in Microsoft Excel, Word, and PowerPoint (MOS) to enter, cross-check, and clean raw spreadsheets into clear summaries.',
    p2Title: 'Date-Indexed Filing System',
    p2Desc: 'Consistent file naming and folder structures by month and document type (invoices, leases, payment slips) for instant retrieval.',
    p3Title: 'Time Management & Google Calendar',
    p3Desc: 'Proactive weekly planning and automated reminders for invoice cutoffs, reconciliations, and recurring reporting deadlines.',
    expEyebrow: 'Experience & Projects',
    expTitle: 'Hands-on work and data organization background',
    tabAll: 'All (5)',
    tabWork: 'Work Experience (2)',
    tabProj: 'Projects & Volunteering (3)',
    showEyebrow: 'Practical Workflow Showcase',
    showTitle: 'How I structure files, Excel logs, and weekly reminders',
    showDesc: 'Switch across the 3 interactive tabs below to inspect a clean folder convention, a filterable Excel voucher log, and a weekly calendar routine.',
    showNote: 'Transparency note: Sample data only for workflow demonstration (no confidential company records are displayed).',
    showTab1: '1. Date-Indexed Filing Tree',
    showTab2: '2. Excel Voucher Summary',
    showTab3: '3. Google Calendar Plan',
    f1: '01_Input_Invoices',
    f2: '02_Lease_And_Contractor_Files',
    f3: '03_Payment_Vouchers',
    f4: '04_Raw_Data_And_Checks',
    searchPh: 'Filter by code, vendor, or category...',
    colDate: 'Date',
    colCode: 'Voucher Code',
    colPartner: 'Partner / Vendor',
    colGroup: 'Category',
    colAmount: 'Amount (VND)',
    colStatus: 'Status',
    statusOk: 'Reconciled',
    statusWarn: 'Pending Slip',
    eduEyebrow: 'Education & Toolkit',
    eduTitle: 'Academic foundation and daily work tools',
    eduSchool: 'Ton Duc Thang University',
    eduDegree: 'Bachelor of Banking and Finance · 09/2022 – 06/2026',
    eduRank: 'Graduation Classification: Good (Loại Khá)',
    eduCourses: 'Core coursework: Financial Management, Investment Analysis — supporting financial data literacy and corporate operations.',
    contactTitle: 'Open to interview for Accounting & Finance Trainee roles',
    contactDesc: 'Thank you for reviewing my portfolio. I would welcome the opportunity to discuss how my Excel, filing, and scheduling habits can support your finance team.',
    copyPhone: 'Copy Phone',
    copiedEmail: 'Copied email: anhthi20041105@gmail.com',
    copiedPhone: 'Copied phone: (+84) 948 275 769'
  }
};

let currentLang = 'vi';
let activeFolder = 'invoices';

function renderFolderPreview() {
  const folder = FOLDERS[currentLang][activeFolder];
  document.getElementById('folderTitle').textContent = folder.title;
  const container = document.getElementById('folderFiles');
  container.innerHTML = folder.files.map(f => `
    <div class="file-row">
      <span class="file-name">${f.name}</span>
      <span class="file-date">${f.date}</span>
    </div>
  `).join('');
}

function renderExcelTable() {
  const query = (document.getElementById('excelSearch').value || '').trim().toLowerCase();
  const tbody = document.getElementById('excelBody');
  const filtered = EXCEL_ROWS.filter(r => {
    const group = currentLang === 'vi' ? r.groupVi : r.groupEn;
    return (
      r.code.toLowerCase().includes(query) ||
      r.partner.toLowerCase().includes(query) ||
      group.toLowerCase().includes(query) ||
      r.date.includes(query)
    );
  });

  const totalAmount = filtered.reduce((sum, r) => sum + r.amount, 0);
  const okCount = filtered.filter(r => r.status === 'ok').length;

  tbody.innerHTML = filtered.map(r => {
    const group = currentLang === 'vi' ? r.groupVi : r.groupEn;
    const statusLabel = r.status === 'ok' ? I18N[currentLang].statusOk : I18N[currentLang].statusWarn;
    const badgeCls = r.status === 'ok' ? 'status-ok' : 'status-warn';
    return `
      <tr>
        <td>${r.date}</td>
        <td><strong>${r.code}</strong></td>
        <td>${r.partner}</td>
        <td>${group}</td>
        <td>${r.amount.toLocaleString('vi-VN')} đ</td>
        <td><span class="status-txt ${badgeCls}">${statusLabel}</span></td>
      </tr>
    `;
  }).join('');

  document.getElementById('excelStats').innerHTML = currentLang === 'vi'
    ? `<span>Số dòng: <strong>${filtered.length}</strong></span><span>Đã đối chiếu: <strong>${okCount}/${filtered.length}</strong></span><span>Tổng cộng: <strong>${totalAmount.toLocaleString('vi-VN')} đ</strong></span>`
    : `<span>Rows: <strong>${filtered.length}</strong></span><span>Reconciled: <strong>${okCount}/${filtered.length}</strong></span><span>Total: <strong>${totalAmount.toLocaleString('vi-VN')} VND</strong></span>`;
}

function applyLanguage(lang) {
  currentLang = lang;
  const dict = I18N[lang];
  document.documentElement.lang = lang;
  document.querySelectorAll('[data-i18n]').forEach(el => {
    const key = el.getAttribute('data-i18n');
    if (dict[key]) el.textContent = dict[key];
  });
  document.querySelectorAll('[data-i18n-ph]').forEach(el => {
    const key = el.getAttribute('data-i18n-ph');
    if (dict[key]) el.placeholder = dict[key];
  });
  document.querySelectorAll('[data-lang-block]').forEach(el => {
    el.style.display = el.getAttribute('data-lang-block') === lang ? '' : 'none';
  });
  document.getElementById('langToggle').textContent = lang === 'vi' ? 'EN' : 'VI';
  renderFolderPreview();
  renderExcelTable();
}

function showToast(msg) {
  const toast = document.getElementById('toast');
  toast.textContent = msg;
  toast.classList.add('show');
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(() => toast.classList.remove('show'), 2200);
}

function copyText(text, msgKey) {
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(() => showToast(I18N[currentLang][msgKey]));
  } else {
    showToast(text);
  }
}

document.addEventListener('DOMContentLoaded', () => {
  // Experience filter tabs
  document.querySelectorAll('[data-exp-filter]').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('[data-exp-filter]').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      const filter = btn.getAttribute('data-exp-filter');
      document.querySelectorAll('.exp-row').forEach(row => {
        const cat = row.getAttribute('data-cat');
        row.classList.toggle('hidden', filter !== 'all' && cat !== filter);
      });
    });
  });

  // Showcase tabs
  document.querySelectorAll('[data-show-tab]').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('[data-show-tab]').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      const target = btn.getAttribute('data-show-tab');
      document.querySelectorAll('.showcase-panel').forEach(panel => {
        panel.classList.toggle('active', panel.id === target);
      });
    });
  });

  // Folder tree clicks
  document.querySelectorAll('[data-folder]').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('[data-folder]').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      activeFolder = btn.getAttribute('data-folder');
      renderFolderPreview();
    });
  });

  // Excel live filter
  document.getElementById('excelSearch').addEventListener('input', renderExcelTable);

  // Language switcher
  document.getElementById('langToggle').addEventListener('click', () => {
    applyLanguage(currentLang === 'vi' ? 'en' : 'vi');
  });

  // Copy buttons
  document.getElementById('copyEmailHero').addEventListener('click', () => copyText('anhthi20041105@gmail.com', 'copiedEmail'));
  document.getElementById('copyEmailFooter').addEventListener('click', () => copyText('anhthi20041105@gmail.com', 'copiedEmail'));
  document.getElementById('copyPhoneFooter').addEventListener('click', () => copyText('0948275769', 'copiedPhone'));

  applyLanguage('vi');
});
