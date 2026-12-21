/**
 * KJST e-Attendance – แจ้งเตือนนักเรียนเวลาเรียนต่ำกว่าเกณฑ์ (หน้าเว็บเช็กชื่อ 3.3.0)
 *
 *  วางไฟล์นี้ในโปรเจกต์ Apps Script ที่ผูกกับไฟล์ E-Attendance (โปรเจกต์เดียวกับที่ตอบ classData / save)
 *  แล้วเพิ่มคำสั่ง 'lowAtt' ในตัวแยกคำสั่งของ doPost (หลังตรวจบัตรผ่าน session แล้ว) เช่น
 *
 *      else if (action === 'lowAtt') data = lowAttendance_(email, editable);
 *
 *  email    = อีเมลของบัตรผ่าน (ชีต _เซสชันเว็บเช็กชื่อ) ที่ตรวจแล้ว
 *  editable = ห้องที่บัญชีนี้บันทึกได้ (ค่าเดียวกับ init.editable) · ไม่มีให้ส่ง []
 *
 *  ใครเห็นห้องไหน (อ่านจากชีต _ผู้รับแจ้งเตือน คอลัมน์ A ห้อง/ระดับ · B บทบาท · C อีเมล)
 *    ครูที่ปรึกษา      → ห้องนั้น (เช่น ม.5/1)
 *    หัวหน้าระดับ      → ทุกห้องในระดับ (เช่น ม.5 → ม.5/1 … ม.5/6)
 *    สรุปทั้งโรงเรียน   → ทุกห้อง
 *    + ห้องที่บันทึกได้ (editable) ใช้แทนครูที่ปรึกษาในห้องที่ยังไม่มีชื่อในชีต
 *
 *  ส่งเฉพาะนักเรียนที่ "การมาเรียน" (คอลัมน์ D ของชีตห้อง) ต่ำกว่า 80% ให้ผู้มีสิทธิ์ห้องนั้นเท่านั้น
 *  ระดับสี: < 80 เหลือง · < 70 ส้ม · < 60 แดง (หน้าเว็บเป็นผู้แบ่งสีจาก pct)
 */
const LOW_MAX = 80;            // เกณฑ์สูงสุดที่ส่งรายชื่อ (ร้อยละ)
const LOW_CACHE_SEC = 300;     // เก็บผลรายห้องไว้ 5 นาที (หลังบันทึกเช็กชื่อ ตัวเลขจะอัปเดตภายใน 5 นาที)

function lowAttendance_(email, editable) {
  email = String(email || '').trim().toLowerCase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const classNames = ss.getSheets().map(s => s.getName()).filter(n => /^ม\.\d\/\d+$/.test(n));

  /* 1) ขอบเขตห้องตามบทบาท */
  const scope = {};          // cls -> บทบาท (เก็บบทบาทที่ใกล้ชิดที่สุด)
  const roles = [];
  const rank = { 'ครูที่ปรึกษา': 0, 'หัวหน้าระดับ': 1, 'สรุปทั้งโรงเรียน': 2 };
  const put = (cls, role) => { if (scope[cls] == null || rank[role] < rank[scope[cls]]) scope[cls] = role; };
  const rs = ss.getSheetByName('_ผู้รับแจ้งเตือน');
  if (rs && rs.getLastRow() > 1) {
    rs.getRange(2, 1, rs.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
      if (String(r[2]).trim().toLowerCase() !== email) return;
      const unit = String(r[0]).trim(), role = String(r[1]).trim();
      if (role === 'ครูที่ปรึกษา' && classNames.indexOf(unit) >= 0) put(unit, role);
      else if (role === 'หัวหน้าระดับ') classNames.filter(c => c.split('/')[0] === unit).forEach(c => put(c, role));
      else if (role === 'สรุปทั้งโรงเรียน') classNames.forEach(c => put(c, role));
      else return;
      roles.push({ unit: unit, role: role });
    });
  }
  (editable || []).forEach(c => { if (classNames.indexOf(c) >= 0) put(c, 'ครูที่ปรึกษา'); });

  /* 2) อ่านเปอร์เซ็นต์การมาเรียนรายห้อง (ใช้ cache) */
  const cache = CacheService.getScriptCache();
  const list = Object.keys(scope);
  const hit = list.length ? cache.getAll(list.map(c => 'low_' + c)) : {};
  const classes = list.map(cls => {
    let d = hit['low_' + cls] ? JSON.parse(hit['low_' + cls]) : null;
    if (!d) {
      d = lowOfClass_(ss.getSheetByName(cls));
      try { cache.put('low_' + cls, JSON.stringify(d), LOW_CACHE_SEC); } catch (x) {}
    }
    return { cls: cls, role: scope[cls], total: d.total, students: d.students };
  });
  const key = s => s.replace(/\D+/g, ' ').trim().split(' ').map(x => ('00' + x).slice(-2)).join('');
  classes.sort((a, b) => (rank[a.role] - rank[b.role]) || (key(a.cls) < key(b.cls) ? -1 : 1));

  return {
    at: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'),
    max: LOW_MAX, roles: roles, classes: classes
  };
}

/** นักเรียนในชีตห้องที่การมาเรียน < LOW_MAX · คอลัมน์ A ที่ · B เลขประจำตัว · C ชื่อ-สกุล · D การมาเรียน (เช่น 97.22%) */
function lowOfClass_(sh) {
  const out = { total: 0, students: [] };
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues().forEach(r => {
    const m = String(r[3]).trim().match(/^([\d.]+)\s*%$/); if (!m) return;
    out.total++;
    const pct = Number(m[1]);
    if (pct < LOW_MAX) out.students.push({ no: String(r[0]).trim(), id: String(r[1]).trim(), name: String(r[2]).trim(), pct: pct });
  });
  out.students.sort((a, b) => a.pct - b.pct);
  return out;
}

/** ทดสอบใน editor: Run > testLowAttendance (เปลี่ยนอีเมลได้) */
function testLowAttendance() {
  const d = lowAttendance_(Session.getActiveUser().getEmail(), []);
  Logger.log(JSON.stringify({ roles: d.roles, classes: d.classes.map(c => [c.cls, c.role, c.total, c.students.length]) }));
}
