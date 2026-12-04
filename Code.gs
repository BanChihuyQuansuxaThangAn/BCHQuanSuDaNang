/**
 * HE THONG QUAN LY TINH HINH TU TUONG QUAN NHAN
 * GOOGLE APPS SCRIPT API - DUNG VOI INDEX.HTML TREN GITHUB PAGES
 * Thay TOAN BO noi dung tep Ma.gs cu bang ma nay.
 */

const CONFIG = {
  SPREADSHEET_ID: '1nbVSGPMXBUpU_WuAtaqraVsPFZaU17-R1h9ldqESyFQ',
  SHEETS: {
    QUAN_NHAN: 'QUAN_NHAN', KHAO_SAT: 'KHAO_SAT', CAU_HOI: 'CAU_HOI',
    TRA_LOI: 'TRA_LOI', TONG_HOP: 'TONG_HOP', TAI_KHOAN: 'TAI_KHOAN', CAI_DAT: 'CAI_DAT'
  }
};

const HEADERS = {
  QUAN_NHAN: ['MaQN','HoTen','NgaySinh','GioiTinh','CapBac','ChucVu','DonVi','TrungDoi','NgayNhapNgu','TrangThai','GhiChu','NgayTao','CapNhat','TieuDoi','DanToc','TonGiao','TrinhDo','QueQuan','TruQuan','SucKhoe','HoTenThanNhan','QuanHeThanNhan','NgheNghiepGiaDinh','DienThoaiGiaDinh','DiaChiGiaDinh'],
  KHAO_SAT: ['MaKhaoSat','TenKhaoSat','NoiDung','NgayBatDau','NgayKetThuc','TrangThai','NguoiTao','NgayTao'],
  CAU_HOI: ['MaCauHoi','MaKhaoSat','NhomCauHoi','NoiDungCauHoi','LoaiCauHoi','PhuongAn','ThuTu','TrangThai'],
  TRA_LOI: ['MaTraLoi','MaKhaoSat','MaQN','MaCauHoi','CauTraLoi','NoiDungKhac','ThoiGianTraLoi'],
  TONG_HOP: ['MaTongHop','ThoiGian','TongQuanNhan','SoThamGia','TyLeThamGia','SoOnDinh','SoBanKhoan','SoCanQuanTam','NhanXet','KienNghi','NguoiLap','NgayLap'],
  TAI_KHOAN: ['MaTaiKhoan','TenDangNhap','MatKhauHash','HoTen','VaiTro','MaQN','TrangThai','NgayTao','DangNhapCuoi'],
  CAI_DAT: ['MaCaiDat','TenCaiDat','GiaTri','MoTa','CapNhat']
};

/* 1. API JSONP: phuc vu Index.html tren GitHub Pages */
function doGet(e) {
  var p = e && e.parameter ? e.parameter : {};
  var action = String(p.action || '').trim();
  var result;
  try {
    switch (action) {
      case 'kiemTraKetNoi': result = kiemTraKetNoi(); break;
      case 'getDashboardData': result = getDashboardData(); break;
      case 'getDanhSachQuanNhan': result = getDanhSachQuanNhan(); break;
      case 'timKiemQuanNhan': result = timKiemQuanNhan(p.keyword || ''); break;
      case 'themQuanNhan': result = themQuanNhan(parseDataParam_(p.data)); break;
      case 'suaQuanNhan': result = suaQuanNhan(p.maQN, parseDataParam_(p.data)); break;
      case 'xoaQuanNhan': result = xoaQuanNhan(p.maQN); break;
      case 'getDanhSachKhaoSat': result = getDanhSachKhaoSat(); break;
      case 'taoKhaoSat': result = taoKhaoSat(parseDataParam_(p.data)); break;
      case 'taoKhaoSatDayDu': result = taoKhaoSatDayDu(parseDataParam_(p.data)); break;
      case 'getCauHoiTheoKhaoSat': result = getCauHoiTheoKhaoSat(p.maKhaoSat); break;
      case 'luuDanhGiaTuTuong': result = luuDanhGiaTuTuong(parseDataParam_(p.data)); break;
      case 'getKetQuaDanhGia': result = getKetQuaDanhGia(p.maQN || ''); break;
      default: throw new Error(action ? 'Action không được hỗ trợ: ' + action : 'Thiếu tham số action.');
    }
  } catch (err) {
    result = { success: false, message: err && err.message ? err.message : String(err) };
  }
  return taoPhanHoiAPI_(result, p.callback || '');
}

function taoPhanHoiAPI_(data, callback) {
  var json = JSON.stringify(data);
  if (callback) {
    if (!/^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(String(callback))) {
      return ContentService.createTextOutput(JSON.stringify({success:false,message:'Tên callback không hợp lệ.'}))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function parseDataParam_(raw) {
  if (raw === undefined || raw === null || raw === '') return {};
  if (typeof raw === 'object') return raw;
  try { return JSON.parse(raw); }
  catch (err) { throw new Error('Dữ liệu gửi lên không đúng định dạng JSON.'); }
}

/* 2. Ket noi va kiem tra cau truc Google Sheets */
function getDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss && CONFIG.SPREADSHEET_ID) ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  if (!ss) throw new Error('Không mở được Google Sheets. Kiểm tra Spreadsheet ID và quyền truy cập.');
  return ss;
}

function getSheet(sheetName) {
  var sh = getDB().getSheetByName(sheetName);
  if (!sh) throw new Error('Không tìm thấy trang tính: ' + sheetName + '. Hãy chạy hàm kiemTraHeThong().');
  return sh;
}

function kiemTraKetNoi() {
  var ss = getDB();
  return {
    success: true,
    spreadsheet: ss.getName(),
    spreadsheetId: ss.getId(),
    time: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss dd/MM/yyyy'),
    message: 'Kết nối Google Sheets thành công.'
  };
}

// Chay thu cong neu can tao cac sheet con thieu; khong xoa du lieu cu.
function kiemTraHeThong() {
  var ss = getDB(), result = [];
  Object.keys(HEADERS).forEach(function(key) {
    var name = CONFIG.SHEETS[key], sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    var headers = HEADERS[key];
    var current = sh.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    if (current.every(function(v) { return v === ''; })) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#07543e').setFontColor('#ffffff');
      result.push(name + ': Đã tạo tiêu đề');
    } else {
      // Tu dong bo sung cot moi o cuoi, giu nguyen du lieu cu.
      var existing = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
      var missing = headers.filter(function(h) { return existing.indexOf(h) === -1; });
      if (missing.length && headers.slice(0, existing.filter(String).length).every(function(h, i) { return existing[i] === h; })) {
        missing.forEach(function(h) { sh.getRange(1, sh.getLastColumn() + 1).setValue(h); });
        result.push(name + ': Đã bổ sung cột ' + missing.join(', '));
      } else {
        var mismatch = headers.some(function(h, i) { return existing[i] !== h; });
        result.push(mismatch ? name + ': Cần kiểm tra lại tiêu đề' : name + ': OK');
      }
    }
  });
  return result;
}

/* 3. Doc du lieu va tao ma */
function getAllData(sheetName) {
  var sh = getSheet(sheetName), last = sh.getLastRow();
  if (last < 2) return [];
  var key = Object.keys(CONFIG.SHEETS).filter(function(k) { return CONFIG.SHEETS[k] === sheetName; })[0];
  if (!key || !HEADERS[key]) throw new Error('Chưa khai báo cấu trúc cột cho sheet: ' + sheetName);
  var headers = HEADERS[key], values = sh.getRange(2, 1, last - 1, headers.length).getValues();
  return values.map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) {
      var v = row[i];
      if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      obj[h] = v;
    });
    return obj;
  });
}

function taoMa(prefix) {
  return prefix + Utilities.getUuid().replace(/-/g, '').substring(0, 10).toUpperCase();
}

/* 4. Quan ly quan nhan */
function getDanhSachQuanNhan() { return getAllData(CONFIG.SHEETS.QUAN_NHAN); }

function timKiemQuanNhan(keyword) {
  var data = getDanhSachQuanNhan(), q = String(keyword || '').trim().toLocaleLowerCase('vi');
  if (!q) return data;
  return data.filter(function(x) {
    return [x.MaQN,x.HoTen,x.CapBac,x.ChucVu,x.DonVi,x.TrungDoi].join(' ').toLocaleLowerCase('vi').indexOf(q) !== -1;
  });
}

function themQuanNhan(data) {
  data = data || {};
  if (!String(data.HoTen || '').trim()) throw new Error('Vui lòng nhập họ và tên quân nhân.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = getSheet(CONFIG.SHEETS.QUAN_NHAN), ma = taoMa('QN');
    sh.appendRow([ma,String(data.HoTen).trim(),data.NgaySinh||'',data.GioiTinh||'',data.CapBac||'',data.ChucVu||'',data.DonVi||'Đại đội 3, Tiểu đoàn 2',data.TrungDoi||'',data.NgayNhapNgu||'',data.TrangThai||'Đang công tác',data.GhiChu||'',new Date(),new Date(),data.TieuDoi||'',data.DanToc||'',data.TonGiao||'',data.TrinhDo||'',data.QueQuan||'',data.TruQuan||'',data.SucKhoe||'',data.HoTenThanNhan||'',data.QuanHeThanNhan||'',data.NgheNghiepGiaDinh||'',data.DienThoaiGiaDinh||'',data.DiaChiGiaDinh||'']);
    return {success:true,message:'Đã thêm quân nhân thành công.',MaQN:ma};
  } finally { lock.releaseLock(); }
}

function suaQuanNhan(maQN, data) {
  if (!maQN || !data) throw new Error('Thiếu thông tin quân nhân.');
  var sh = getSheet(CONFIG.SHEETS.QUAN_NHAN), values = sh.getDataRange().getValues();
  var fields = ['HoTen','NgaySinh','GioiTinh','CapBac','ChucVu','DonVi','TrungDoi','NgayNhapNgu','TrangThai','GhiChu','DanToc','TonGiao','TrinhDo','QueQuan','TruQuan','SucKhoe','HoTenThanNhan','QuanHeThanNhan','NgheNghiepGiaDinh','DienThoaiGiaDinh','DiaChiGiaDinh'];
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(maQN)) {
      var headerRow = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
      fields.concat(['TieuDoi']).forEach(function(field) { var col = headerRow.indexOf(field) + 1; if (col > 0 && data[field] !== undefined) sh.getRange(i + 1, col).setValue(data[field]); });
      var capNhatCol = headerRow.indexOf('CapNhat') + 1; if (capNhatCol > 0) sh.getRange(i + 1, capNhatCol).setValue(new Date());
      return {success:true,message:'Đã cập nhật quân nhân.'};
    }
  }
  throw new Error('Không tìm thấy quân nhân có mã: ' + maQN);
}

function xoaQuanNhan(maQN) {
  if (!maQN) throw new Error('Thiếu mã quân nhân.');
  var sh = getSheet(CONFIG.SHEETS.QUAN_NHAN), values = sh.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(maQN)) {
      sh.getRange(i + 1, 10).setValue('Đã ngừng công tác');
      sh.getRange(i + 1, 13).setValue(new Date());
      return {success:true,message:'Đã chuyển trạng thái quân nhân.'};
    }
  }
  throw new Error('Không tìm thấy quân nhân có mã: ' + maQN);
}

/* 5. Du lieu tong quan: tham gia, hoan thanh va tinh hinh tu tuong */
function getDashboardData() {
  var quanNhan = getDanhSachQuanNhan();
  var khaoSat = getAllData(CONFIG.SHEETS.KHAO_SAT);
  var cauHoi = getAllData(CONFIG.SHEETS.CAU_HOI);
  var traLoi = getAllData(CONFIG.SHEETS.TRA_LOI);
  var dangCongTac = quanNhan.filter(function(q) { return String(q.TrangThai || '').trim() === 'Đang công tác'; });

  // Xac dinh dot khao sat dang dien ra moi nhat.
  var active = khaoSat.filter(function(k) { return String(k.TrangThai || '').trim() === 'Đang diễn ra'; });
  active.sort(function(a,b) { return String(b.NgayBatDau || '').localeCompare(String(a.NgayBatDau || '')); });
  var latest = active.length ? active[0] : null;
  var surveyQuestions = latest ? cauHoi.filter(function(q) {
    return String(q.MaKhaoSat) === String(latest.MaKhaoSat) && String(q.TrangThai || 'Đang sử dụng').trim() !== 'Ngừng sử dụng';
  }) : [];

  var peopleById = {};
  dangCongTac.forEach(function(q) { peopleById[String(q.MaQN)] = true; });
  var questionById = {};
  surveyQuestions.forEach(function(q) { questionById[String(q.MaCauHoi)] = true; });

  // Dem nguoi tham gia va nguoi da hoan thanh du tat ca cau hoi.
  var participants = {}, answeredPairs = {}, answersByPerson = {};
  if (latest && surveyQuestions.length) traLoi.forEach(function(t) {
    var personId = String(t.MaQN || '');
    var questionId = String(t.MaCauHoi || '');
    if (String(t.MaKhaoSat) !== String(latest.MaKhaoSat) || !peopleById[personId] || !questionById[questionId]) return;
    participants[personId] = true;
    answeredPairs[personId + '|' + questionId] = true;
    if (!answersByPerson[personId]) answersByPerson[personId] = {};
    answersByPerson[personId][questionId] = true;
  });

  var total = dangCongTac.length;
  var joined = Object.keys(participants).length;
  var answered = Object.keys(answeredPairs).length;
  var expected = total * surveyQuestions.length;
  var completedPeople = 0;
  Object.keys(answersByPerson).forEach(function(id) {
    if (Object.keys(answersByPerson[id]).length >= surveyQuestions.length) completedPeople++;
  });
  var participationRate = total ? Math.round(joined / total * 1000) / 10 : 0;
  // Ty le hoan thanh la so quan nhan tra loi du / tong quan nhan can tham gia.
  var completionRate = total ? Math.round(completedPeople / total * 1000) / 10 : 0;

  // Lay lan danh gia moi nhat cua tung quan nhan, gop diem cac nhom trong cung ngay.
  var assessmentRows = [];
  try { assessmentRows = getKetQuaDanhGia(''); } catch (ignore) { assessmentRows = []; }
  var latestByPerson = {};
  assessmentRows.forEach(function(r) {
    var id = String(r.MaQN || '');
    if (!peopleById[id]) return;
    var day = String(r.NgayDanhGia || '').substring(0,10);
    if (!day) return;
    if (!latestByPerson[id] || day > latestByPerson[id].day) latestByPerson[id] = {day:day,total:0,count:0};
    if (day === latestByPerson[id].day) {
      latestByPerson[id].total += Number(r.Diem || 0);
      latestByPerson[id].count++;
    }
  });

  var assessed = 0;
  var danhSachDiemGanNhat = [];
  // Cac truong duoc giu nguyen de index.html hien tai khong bi loi.
  var distribution = {onDinh:0,banKhoan:0,canQuanTam:0,yeu:0};
  Object.keys(latestByPerson).forEach(function(id) {
    var x = latestByPerson[id];
    if (!x.count) return;
    assessed++;
    var average = x.total / x.count;
    var person = dangCongTac.filter(function(q){return String(q.MaQN)===id;})[0] || {};
    var level, category;
    if (average >= 8) {
      level = 'Ổn định'; category = 'onDinh';
    } else if (average >= 6.5) {
      level = 'Cơ bản ổn định'; category = 'banKhoan';
    } else if (average >= 5) {
      level = 'Còn băn khoăn'; category = 'canQuanTam';
    } else {
      level = 'Cần quan tâm'; category = 'yeu';
    }
    distribution[category]++;
    danhSachDiemGanNhat.push({
      MaQN:id,HoTen:person.HoTen||'',TrungDoi:person.TrungDoi||'',
      Diem:Math.round(average*100)/100,XepLoai:level,NgayDanhGia:x.day
    });
  });
  danhSachDiemGanNhat.sort(function(a,b){return String(a.HoTen).localeCompare(String(b.HoTen),'vi');});
  function percent(n){return assessed?Math.round(n/assessed*1000)/10:0;}
  var percentDistribution={
    onDinh:percent(distribution.onDinh),
    banKhoan:percent(distribution.banKhoan),
    canQuanTam:percent(distribution.canQuanTam),
    yeu:percent(distribution.yeu)
  };

  // Muc chung phai the hien nhom co muc do can quan tam cao nhat dang ton tai.
  var mucDoTuTuong = 'Chưa có dữ liệu';
  if (distribution.yeu > 0) mucDoTuTuong = 'Cần quan tâm';
  else if (distribution.canQuanTam > 0) mucDoTuTuong = 'Còn băn khoăn';
  else if (distribution.banKhoan > 0) mucDoTuTuong = 'Cơ bản ổn định';
  else if (distribution.onDinh > 0) mucDoTuTuong = 'Ổn định';

  var daySet={};
  assessmentRows.forEach(function(r){var day=String(r.NgayDanhGia||'').substring(0,10);if(day)daySet[day]=true;});
  var days=Object.keys(daySet).sort().reverse(), dayCurrent=days[0]||'', dayPrevious=days[1]||'';
  var groupScores={};
  assessmentRows.forEach(function(r){
    var day=String(r.NgayDanhGia||'').substring(0,10);
    if(day!==dayCurrent&&day!==dayPrevious)return;
    var group=String(r.NhomDanhGia||'Nhóm khác');
    if(!groupScores[group])groupScores[group]={cur:[],prev:[]};
    if(day===dayCurrent)groupScores[group].cur.push(Number(r.Diem||0));
    if(day===dayPrevious)groupScores[group].prev.push(Number(r.Diem||0));
  });
  var bieuDoNhom=Object.keys(groupScores).map(function(group){
    var x=groupScores[group],avg=function(a){return a.length?Math.round(a.reduce(function(s,v){return s+v;},0)/a.length*10)/10:0;};
    return {nhom:group,dotHienTai:avg(x.cur),dotTruoc:avg(x.prev)};
  }).sort(function(a,b){return a.nhom.localeCompare(b.nhom,'vi');});

  return {
    tongQuanNhan:total,soKhaoSat:khaoSat.length,soThamGia:joined,tyLeThamGia:participationRate,
    soCauDaTraLoi:answered,tongCauCanTraLoi:expected,tyLeHoanThanh:completionRate,
    soQuanNhanHoanThanh:completedPeople,tongQuanNhanCanHoanThanh:total,
    soDaDanhGia:assessed,soOnDinh:distribution.onDinh,soCanXemXet:assessed-distribution.onDinh,
    soCoBanOnDinh:distribution.banKhoan,soConBanKhoan:distribution.canQuanTam,soCanQuanTam:distribution.yeu,
    mucDoTuTuong:mucDoTuTuong,
    tyLeOnDinh:percent(distribution.onDinh),tyLeCoKetQua:total?Math.round(assessed/total*1000)/10:0,
    phanLoaiTuTuong:percentDistribution,danhSachDiemGanNhat:danhSachDiemGanNhat,
    bieuDoNhom:bieuDoNhom,dotGanNhat:dayCurrent||'Lần mới nhất',dotTruocDo:dayPrevious||'Lần trước',
    danhSachQuanNhan:dangCongTac.slice(0,10),khaoSatGanNhat:latest||null
  };
}

/* 6. Quan ly dot khao sat va cau hoi */
function getDanhSachKhaoSat() { return getAllData(CONFIG.SHEETS.KHAO_SAT); }

function taoKhaoSat(data) {
  data = data || {};
  if (!String(data.TenKhaoSat || '').trim()) throw new Error('Vui lòng nhập tên khảo sát.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = getSheet(CONFIG.SHEETS.KHAO_SAT), ma = taoMa('KS');
    sh.appendRow([ma,String(data.TenKhaoSat).trim(),data.NoiDung||'',data.NgayBatDau||'',data.NgayKetThuc||'',data.TrangThai||'Bản nháp',data.NguoiTao||'admin',new Date()]);
    return {success:true,MaKhaoSat:ma,message:'Tạo khảo sát thành công.'};
  } finally { lock.releaseLock(); }
}

// Tao dot khao sat va luu toan bo cau hoi vao dung 2 sheet hien co.
function taoKhaoSatDayDu(data) {
  data = data || {};
  if (!String(data.TenKhaoSat || '').trim()) throw new Error('Vui lòng nhập tên đợt khảo sát.');
  var questions = Array.isArray(data.CauHoi) ? data.CauHoi : [];
  if (!questions.length) throw new Error('Mẫu khảo sát chưa có câu hỏi.');
  questions.forEach(function(q, i) {
    if (!q || !String(q.NoiDungCauHoi || '').trim()) throw new Error('Câu hỏi thứ ' + (i + 1) + ' chưa có nội dung.');
  });
  if (data.NgayBatDau && data.NgayKetThuc && data.NgayKetThuc < data.NgayBatDau) throw new Error('Ngày kết thúc không được trước ngày bắt đầu.');

  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var shSurvey = null, shQuestion = null, surveyRow = 0, questionStart = 0, questionCount = 0;
  try {
    shSurvey = getSheet(CONFIG.SHEETS.KHAO_SAT);
    shQuestion = getSheet(CONFIG.SHEETS.CAU_HOI);
    var ma = taoMa('KS');
    var survey = [ma,String(data.TenKhaoSat).trim(),data.NoiDung||'',data.NgayBatDau||'',data.NgayKetThuc||'',data.TrangThai||'Bản nháp',data.NguoiTao||'admin',new Date()];
    surveyRow = shSurvey.getLastRow() + 1;
    shSurvey.getRange(surveyRow, 1, 1, survey.length).setValues([survey]);

    var rows = questions.map(function(q, i) {
      var options = Array.isArray(q.PhuongAn) ? q.PhuongAn : (q.PhuongAn ? [String(q.PhuongAn)] : []);
      return [taoMa('CH'),ma,q.NhomCauHoi||'Chung',String(q.NoiDungCauHoi).trim(),q.LoaiCauHoi||'Trắc nghiệm',JSON.stringify(options),Number(q.ThuTu||i+1),q.TrangThai||'Đang sử dụng'];
    });
    questionStart = shQuestion.getLastRow() + 1;
    shQuestion.getRange(questionStart, 1, rows.length, HEADERS.CAU_HOI.length).setValues(rows);
    questionCount = rows.length;
    return {success:true,MaKhaoSat:ma,SoCauHoi:questionCount,message:'Đã tạo khảo sát và lưu ' + questionCount + ' câu hỏi vào Google Sheets.'};
  } catch (err) {
    // Neu ghi cau hoi loi, hoan tac phan du lieu dot khao sat da tao.
    if (shQuestion && questionStart > 0 && questionCount > 0) {
      try { shQuestion.deleteRows(questionStart, questionCount); } catch (ignore1) {}
    }
    if (shSurvey && surveyRow > 1) {
      try { shSurvey.deleteRow(surveyRow); } catch (ignore2) {}
    }
    throw err;
  } finally { lock.releaseLock(); }
}

function getCauHoiTheoKhaoSat(maKhaoSat) {
  if (!maKhaoSat) throw new Error('Thiếu mã khảo sát.');
  return getAllData(CONFIG.SHEETS.CAU_HOI).filter(function(q) {
    return String(q.MaKhaoSat) === String(maKhaoSat);
  }).sort(function(a,b) { return Number(a.ThuTu || 0) - Number(b.ThuTu || 0); });
}

// Chay ham nay trong Apps Script de kiem tra ket noi va 7 sheet.
function kiemTraKetNoiVaCauTruc() {
  var result = {ketNoi:kiemTraKetNoi(),cauTruc:kiemTraHeThong()};
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}


/* DANH GIA TU TUONG THEO TUNG QUAN NHAN */
function getAssessmentSheet_() {
  var ss = getDB(), sh = ss.getSheetByName('KET_QUA_DANH_GIA');
  if (!sh) {
    sh = ss.insertSheet('KET_QUA_DANH_GIA');
    sh.getRange(1,1,1,9).setValues([[
      'MaDanhGia','MaQN','TenQuanNhan','NhomDanhGia','Diem','XepLoai',
      'NgayDanhGia','NguoiDanhGia','ChiTietJSON'
    ]]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,9).setFontWeight('bold').setBackground('#07543e').setFontColor('#ffffff');
  }
  return sh;
}

function luuDanhGiaTuTuong(data) {
  data = data || {};
  var maQN = String(data.MaQN || '').trim();
  var groups = Array.isArray(data.NhomDanhGia) ? data.NhomDanhGia : [];
  if (!maQN) throw new Error('Chưa chọn quân nhân.');
  if (!groups.length) throw new Error('Chưa chọn nhóm đánh giá.');
  var people = getDanhSachQuanNhan();
  var person = people.filter(function(x){ return String(x.MaQN) === maQN; })[0];
  if (!person) throw new Error('Không tìm thấy quân nhân trong danh sách.');
  var rows = [];
  var now = data.NgayDanhGia ? new Date(String(data.NgayDanhGia).substring(0,10) + 'T12:00:00') : new Date();
  if (isNaN(now.getTime())) throw new Error('Ngày đánh giá không hợp lệ.');
  groups.forEach(function(g) {
    var score = Number(g.Diem);
    var details = Array.isArray(g.ChiTiet) ? g.ChiTiet : [];
    if (!g.NhomDanhGia || details.length !== 10) throw new Error('Mỗi nhóm phải có đủ 10 câu trả lời.');
    if (!isFinite(score) || score < 0 || score > 10) throw new Error('Điểm đánh giá không hợp lệ.');
    var label = score >= 8 ? 'Tốt (dự kiến)' : (score >= 6.5 ? 'Khá (dự kiến)' : (score >= 5 ? 'Trung bình (dự kiến)' : 'Yếu (cần xem xét)'));
    rows.push([
      taoMa('DG'), maQN, String(person.HoTen || ''), String(g.NhomDanhGia),
      Math.round(score*100)/100, label, now, String(data.NguoiDanhGia || 'Admin'),
      JSON.stringify(details)
    ]);
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = getAssessmentSheet_();
    sh.getRange(sh.getLastRow()+1,1,rows.length,9).setValues(rows);
    return {success:true,message:'Đã lưu '+rows.length+' nhóm đánh giá cho quân nhân '+person.HoTen+'.',count:rows.length};
  } finally { lock.releaseLock(); }
}

function getKetQuaDanhGia(maQN) {
  var sh = getAssessmentSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2,1,last-1,9).getValues();
  var tz = Session.getScriptTimeZone();
  return values.filter(function(r){ return !maQN || String(r[1]) === String(maQN); }).map(function(r){
    return {
      MaDanhGia:r[0], MaQN:r[1], TenQuanNhan:r[2], NhomDanhGia:r[3],
      Diem:Number(r[4]), XepLoai:r[5],
      NgayDanhGia:r[6] instanceof Date ? Utilities.formatDate(r[6],tz,'yyyy-MM-dd HH:mm:ss') : r[6],
      NguoiDanhGia:r[7], ChiTiet:r[8]
    };
  });
}
