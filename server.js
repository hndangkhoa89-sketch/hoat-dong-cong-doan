const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { Pool } = require('pg');
const XLSX = require('xlsx');
const pdfMake = require('pdfmake/build/pdfmake');
const pdfFonts = require('pdfmake/build/vfs_fonts');

if (pdfFonts?.pdfMake?.vfs) {
  pdfMake.vfs = pdfFonts.pdfMake.vfs;
} else if (pdfFonts?.vfs) {
  pdfMake.vfs = pdfFonts.vfs;
} else {
  pdfMake.vfs = pdfFonts;
}

const APP = {
  SESSION_SECONDS: Number(process.env.SESSION_SECONDS || 21600),
  ROLE_ADMIN: 'ADMIN',
  ROLE_LEADER: 'TOTRUONG',
  STATUS_OPEN: 'OPEN',
  STATUS_APPROVED: 'APPROVED'
};

const PORT = process.env.PORT || 3000;
const TZ = process.env.TZ || 'Asia/Ho_Chi_Minh';
const SESSION_SECRET = process.env.SESSION_SECRET || 'change-this-secret-in-railway';
const EXPORT_DIR = path.join(__dirname, 'exports');

fs.mkdirSync(EXPORT_DIR, { recursive: true });

const databaseUrl = process.env.DATABASE_URL || 'postgres://postgres:postgres@localhost:5432/congdoan';
const useSsl = process.env.PGSSL === 'true' || /sslmode=require/i.test(databaseUrl);
const pool = new Pool({
  connectionString: databaseUrl,
  ssl: useSsl ? { rejectUnauthorized: false } : false,
  max: 10
});

const app = express();
app.use(express.json({ limit: '5mb' }));
app.use(express.static(path.join(__dirname, 'public')));
app.use('/exports', express.static(EXPORT_DIR, {
  setHeaders(res) {
    res.setHeader('Cache-Control', 'no-store');
  }
}));

app.get('/health', (req, res) => res.json({ ok: true, service: 'congdoan-railway' }));

const handlers = {
  login,
  logout,
  getDashboardData,
  addActivity,
  setActivityApproval,
  getAttendance,
  saveAttendance,
  getGroupStatsForActivity,
  getTeacherManagementData,
  addTeacher,
  deleteTeacher,
  restoreTeacher,
  getParticipantList,
  exportStatsExcel,
  exportStatsMatrixPdf,
  exportParticipantPdf
};

app.post('/api/:name', async (req, res) => {
  const fn = handlers[req.params.name];
  if (!fn) return res.status(404).json({ ok: false, message: 'Không tìm thấy API: ' + req.params.name });

  try {
    const args = Array.isArray(req.body?.args) ? req.body.args : [];
    const data = await fn(...args);
    res.json(data === undefined ? { ok: true } : data);
  } catch (err) {
    console.error(err);
    res.status(400).json({ ok: false, message: err.message || String(err) });
  }
});

async function initDb() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS groups (
      ma_to TEXT PRIMARY KEY,
      ten_to TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS users (
      account TEXT PRIMARY KEY,
      ho_ten TEXT NOT NULL DEFAULT '',
      role TEXT NOT NULL DEFAULT '',
      ma_to TEXT REFERENCES groups(ma_to) ON UPDATE CASCADE ON DELETE SET NULL,
      pin TEXT NOT NULL DEFAULT '',
      active BOOLEAN NOT NULL DEFAULT TRUE
    );

    CREATE TABLE IF NOT EXISTS members (
      ma_dv TEXT PRIMARY KEY,
      ho_ten TEXT NOT NULL DEFAULT '',
      ma_to TEXT REFERENCES groups(ma_to) ON UPDATE CASCADE ON DELETE SET NULL,
      chuc_vu TEXT NOT NULL DEFAULT 'Đoàn viên',
      active BOOLEAN NOT NULL DEFAULT TRUE
    );

    CREATE TABLE IF NOT EXISTS activities (
      ma_hd TEXT PRIMARY KEY,
      ten_hoat_dong TEXT NOT NULL DEFAULT '',
      ngay DATE,
      ghi_chu TEXT,
      trang_thai TEXT NOT NULL DEFAULT 'OPEN',
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      approved_at TIMESTAMPTZ,
      approved_by TEXT
    );

    CREATE TABLE IF NOT EXISTS attendance (
      ma_hd TEXT REFERENCES activities(ma_hd) ON UPDATE CASCADE ON DELETE CASCADE,
      ma_dv TEXT REFERENCES members(ma_dv) ON UPDATE CASCADE ON DELETE CASCADE,
      tham_gia BOOLEAN NOT NULL DEFAULT FALSE,
      ghi_chu TEXT,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_by TEXT,
      PRIMARY KEY (ma_hd, ma_dv)
    );

    CREATE INDEX IF NOT EXISTS idx_users_ma_to ON users(ma_to);
    CREATE INDEX IF NOT EXISTS idx_members_ma_to ON members(ma_to);
    CREATE INDEX IF NOT EXISTS idx_attendance_ma_hd ON attendance(ma_hd);
    CREATE INDEX IF NOT EXISTS idx_attendance_ma_dv ON attendance(ma_dv);
  `);

  const count = await pool.query('SELECT COUNT(*)::int AS count FROM users');
  if (count.rows[0].count === 0) {
    await seedFromJson();
  }
}

async function seedFromJson() {
  const seedPath = path.join(__dirname, 'data', 'seed-data.json');
  const seed = JSON.parse(fs.readFileSync(seedPath, 'utf8'));
  const client = await pool.connect();

  try {
    await client.query('BEGIN');

    for (const g of seed.groups || []) {
      await client.query(`
        INSERT INTO groups(ma_to, ten_to)
        VALUES ($1, $2)
        ON CONFLICT (ma_to) DO UPDATE SET ten_to = EXCLUDED.ten_to
      `, [str(g.maTo), str(g.tenTo)]);
    }

    for (const u of seed.users || []) {
      await client.query(`
        INSERT INTO users(account, ho_ten, role, ma_to, pin, active)
        VALUES ($1, $2, $3, NULLIF($4, ''), $5, $6)
        ON CONFLICT (account) DO UPDATE SET
          ho_ten = EXCLUDED.ho_ten,
          role = EXCLUDED.role,
          ma_to = EXCLUDED.ma_to,
          pin = EXCLUDED.pin,
          active = EXCLUDED.active
      `, [str(u.account).toLowerCase(), str(u.hoTen), str(u.role).toUpperCase(), str(u.maTo), str(u.pin), toBool(u.active)]);
    }

    for (const m of seed.members || []) {
      await client.query(`
        INSERT INTO members(ma_dv, ho_ten, ma_to, chuc_vu, active)
        VALUES ($1, $2, NULLIF($3, ''), $4, $5)
        ON CONFLICT (ma_dv) DO UPDATE SET
          ho_ten = EXCLUDED.ho_ten,
          ma_to = EXCLUDED.ma_to,
          chuc_vu = EXCLUDED.chuc_vu,
          active = EXCLUDED.active
      `, [str(m.maDV), str(m.hoTen), str(m.maTo), str(m.chucVu) || 'Đoàn viên', toBool(m.active)]);
    }

    for (const a of seed.activities || []) {
      await client.query(`
        INSERT INTO activities(ma_hd, ten_hoat_dong, ngay, ghi_chu, trang_thai, created_at, approved_at, approved_by)
        VALUES ($1, $2, $3, $4, $5, COALESCE($6::timestamptz, NOW()), $7, $8)
        ON CONFLICT (ma_hd) DO UPDATE SET
          ten_hoat_dong = EXCLUDED.ten_hoat_dong,
          ngay = EXCLUDED.ngay,
          ghi_chu = EXCLUDED.ghi_chu,
          trang_thai = EXCLUDED.trang_thai,
          created_at = EXCLUDED.created_at,
          approved_at = EXCLUDED.approved_at,
          approved_by = EXCLUDED.approved_by
      `, [str(a.maHD).toUpperCase(), str(a.ten), dateOrNull(a.ngay), nullIfEmpty(a.ghiChu), str(a.trangThai) || APP.STATUS_OPEN, a.createdAt || null, a.approvedAt || null, nullIfEmpty(a.approvedBy)]);
    }

    for (const r of seed.attendance || []) {
      await client.query(`
        INSERT INTO attendance(ma_hd, ma_dv, tham_gia, ghi_chu, updated_at, updated_by)
        VALUES ($1, $2, $3, $4, COALESCE($5::timestamptz, NOW()), $6)
        ON CONFLICT (ma_hd, ma_dv) DO UPDATE SET
          tham_gia = EXCLUDED.tham_gia,
          ghi_chu = EXCLUDED.ghi_chu,
          updated_at = EXCLUDED.updated_at,
          updated_by = EXCLUDED.updated_by
      `, [str(r.maHD).toUpperCase(), str(r.maDV), toBool(r.thamGia), nullIfEmpty(r.ghiChu), r.updatedAt || null, nullIfEmpty(r.updatedBy)]);
    }

    await client.query('COMMIT');
    console.log('Seed dữ liệu từ Excel thành công.');
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

function createToken(session) {
  const payload = { ...session, exp: Date.now() + APP.SESSION_SECONDS * 1000 };
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(body).digest('base64url');
  return body + '.' + sig;
}

function readToken(token) {
  if (!token) throw new Error('Bạn chưa đăng nhập.');
  const [body, sig] = String(token).split('.');
  if (!body || !sig) throw new Error('Phiên đăng nhập không hợp lệ.');

  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(body).digest('base64url');
  const ok = sig.length === expected.length && crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(expected));
  if (!ok) throw new Error('Phiên đăng nhập không hợp lệ.');

  const payload = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
  if (!payload.exp || payload.exp < Date.now()) throw new Error('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  return payload;
}

function requireAdmin(session) {
  if (session.role !== APP.ROLE_ADMIN) throw new Error('Bạn không có quyền thực hiện thao tác này.');
}

async function login(account, pin) {
  const savedAccount = str(account).toLowerCase();
  const savedPin = str(pin);
  if (!savedAccount || !savedPin) return { ok: false, message: 'Vui lòng nhập tài khoản và PIN.' };

  const rs = await pool.query(`
    SELECT u.account, u.ho_ten, u.role, u.ma_to, g.ten_to
    FROM users u
    LEFT JOIN groups g ON g.ma_to = u.ma_to
    WHERE LOWER(u.account) = $1 AND u.pin = $2 AND u.active = TRUE
    LIMIT 1
  `, [savedAccount, savedPin]);

  if (!rs.rows.length) {
    return { ok: false, message: 'Tài khoản hoặc PIN không đúng, hoặc tài khoản đã bị khóa.' };
  }

  const u = rs.rows[0];
  const role = str(u.role).toUpperCase();
  if (![APP.ROLE_ADMIN, APP.ROLE_LEADER].includes(role)) {
    return { ok: false, message: 'Role không hợp lệ. Chỉ dùng ADMIN hoặc TOTRUONG.' };
  }
  if (role === APP.ROLE_LEADER && !str(u.ma_to)) {
    return { ok: false, message: 'Tài khoản tổ trưởng chưa được gán tổ công đoàn.' };
  }

  const session = {
    account: str(u.account).toLowerCase(),
    name: str(u.ho_ten),
    role,
    maTo: str(u.ma_to),
    tenTo: str(u.ten_to)
  };

  return { ok: true, token: createToken(session), user: session };
}

async function logout() {
  return true;
}

async function getDashboardData(token) {
  const session = readToken(token);
  const scopeMaTo = session.role === APP.ROLE_ADMIN ? '' : session.maTo;
  return {
    user: session,
    activities: await listActivities(),
    groups: await listGroups(),
    topStats: await computeActivityStats(scopeMaTo),
    matrix: await buildStatsMatrix(scopeMaTo)
  };
}

async function addActivity(token, data = {}) {
  const session = readToken(token);
  requireAdmin(session);

  let maHD = str(data.maHD).toUpperCase();
  const ten = str(data.ten);
  const ghiChu = str(data.ghiChu);
  const ngay = dateOrNull(data.ngay);

  if (!ten) throw new Error('Vui lòng nhập tên hoạt động.');
  if (!maHD) maHD = await autoActivityCode();

  await pool.query(`
    INSERT INTO activities(ma_hd, ten_hoat_dong, ngay, ghi_chu, trang_thai, created_at)
    VALUES ($1, $2, $3, $4, $5, NOW())
  `, [maHD, ten, ngay, ghiChu || null, APP.STATUS_OPEN]);

  return getDashboardData(token);
}

async function setActivityApproval(token, maHD, approved) {
  const session = readToken(token);
  requireAdmin(session);
  maHD = str(maHD).toUpperCase();

  const found = await getActivityByCode(maHD);
  if (!found) throw new Error('Không tìm thấy hoạt động: ' + maHD);

  if (approved) {
    await pool.query(`
      UPDATE activities SET trang_thai = $1, approved_at = NOW(), approved_by = $2 WHERE ma_hd = $3
    `, [APP.STATUS_APPROVED, session.account, maHD]);
  } else {
    await pool.query(`
      UPDATE activities SET trang_thai = $1, approved_at = NULL, approved_by = NULL WHERE ma_hd = $2
    `, [APP.STATUS_OPEN, maHD]);
  }

  return getDashboardData(token);
}

async function getAttendance(token, maHD, maTo) {
  const session = readToken(token);
  maHD = str(maHD).toUpperCase();

  const activity = await getActivityByCode(maHD);
  if (!activity) throw new Error('Không tìm thấy hoạt động.');

  let scopeMaTo = '';
  if (session.role === APP.ROLE_ADMIN) {
    scopeMaTo = str(maTo);
    if (scopeMaTo === 'ALL') scopeMaTo = '';
  } else {
    scopeMaTo = session.maTo;
  }

  const members = await getMembers(scopeMaTo, false);
  const attendanceMap = await attendanceMapByActivity(maHD);
  const rows = members.map(m => {
    const item = attendanceMap[m.maDV] || {};
    return {
      maDV: m.maDV,
      hoTen: m.hoTen,
      maTo: m.maTo,
      tenTo: m.tenTo,
      chucVu: m.chucVu,
      thamGia: toBool(item.ThamGia),
      ghiChu: str(item.GhiChu)
    };
  });
  const total = rows.length;
  const present = rows.filter(r => r.thamGia).length;

  return {
    activity,
    locked: activity.trangThai === APP.STATUS_APPROVED,
    rows,
    stats: { total, present, percent: total ? round2(present * 100 / total) : 0 }
  };
}

async function saveAttendance(token, maHD, rows = []) {
  const session = readToken(token);
  maHD = str(maHD).toUpperCase();
  rows = Array.isArray(rows) ? rows : [];

  const activity = await getActivityByCode(maHD);
  if (!activity) throw new Error('Không tìm thấy hoạt động.');
  if (activity.trangThai === APP.STATUS_APPROVED && session.role !== APP.ROLE_ADMIN) {
    throw new Error('Hoạt động này đã được admin duyệt. Tổ trưởng không thể sửa điểm danh.');
  }

  const scopeMaTo = session.role === APP.ROLE_ADMIN ? '' : session.maTo;
  const allowedMembers = new Set((await getMembers(scopeMaTo, false)).map(m => m.maDV));
  const client = await pool.connect();

  try {
    await client.query('BEGIN');
    for (const item of rows) {
      const maDV = str(item.maDV);
      if (!allowedMembers.has(maDV)) throw new Error('Bạn không có quyền chỉnh sửa giáo viên này.');
      await client.query(`
        INSERT INTO attendance(ma_hd, ma_dv, tham_gia, ghi_chu, updated_at, updated_by)
        VALUES ($1, $2, $3, $4, NOW(), $5)
        ON CONFLICT (ma_hd, ma_dv) DO UPDATE SET
          tham_gia = EXCLUDED.tham_gia,
          ghi_chu = EXCLUDED.ghi_chu,
          updated_at = EXCLUDED.updated_at,
          updated_by = EXCLUDED.updated_by
      `, [maHD, maDV, !!item.thamGia, str(item.ghiChu), session.account]);
    }
    await client.query('COMMIT');
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }

  return { ok: true, message: 'Đã lưu điểm danh thành công.', savedAt: formatDateTime(new Date()) };
}

async function getGroupStatsForActivity(token, maHD) {
  const session = readToken(token);
  maHD = str(maHD).toUpperCase();
  const activity = await getActivityByCode(maHD);
  if (!activity) throw new Error('Không tìm thấy hoạt động.');

  const scopeMaTo = session.role === APP.ROLE_ADMIN ? '' : session.maTo;
  const matrix = await buildStatsMatrix(scopeMaTo);
  const rows = matrix.rows.map(row => {
    const cell = row.cells.find(c => c.maHD === maHD) || { present: 0, percent: 0 };
    return { maTo: row.maTo, tenTo: row.tenTo, total: row.total, present: cell.present, percent: cell.percent };
  });
  return { activity, rows };
}

async function getTeacherManagementData(token) {
  const session = readToken(token);
  requireAdmin(session);
  return { groups: await listGroups(), teachers: await getMembers('', true) };
}

async function addTeacher(token, data = {}) {
  const session = readToken(token);
  requireAdmin(session);

  let maDV = str(data.maDV).toUpperCase();
  const hoTen = str(data.hoTen);
  const maTo = str(data.maTo);
  const chucVu = str(data.chucVu) || 'Đoàn viên';

  if (!hoTen) throw new Error('Vui lòng nhập họ tên giáo viên.');
  if (!maTo) throw new Error('Vui lòng chọn tổ công đoàn.');
  const group = (await listGroups()).find(g => g.maTo === maTo);
  if (!group) throw new Error('Tổ công đoàn không tồn tại.');
  if (!maDV) maDV = await autoTeacherCode();

  const existed = await pool.query('SELECT ma_dv, active FROM members WHERE UPPER(ma_dv)=UPPER($1)', [maDV]);
  if (existed.rows.length && existed.rows[0].active) throw new Error('Mã giáo viên đã tồn tại: ' + maDV);

  await pool.query(`
    INSERT INTO members(ma_dv, ho_ten, ma_to, chuc_vu, active)
    VALUES ($1, $2, $3, $4, TRUE)
    ON CONFLICT (ma_dv) DO UPDATE SET ho_ten = EXCLUDED.ho_ten, ma_to = EXCLUDED.ma_to, chuc_vu = EXCLUDED.chuc_vu, active = TRUE
  `, [maDV, hoTen, maTo, chucVu]);

  return getTeacherManagementData(token);
}

async function deleteTeacher(token, maDV) {
  const session = readToken(token);
  requireAdmin(session);
  maDV = str(maDV).toUpperCase();
  if (!maDV) throw new Error('Thiếu giáo viên cần xóa.');

  const rs = await pool.query('UPDATE members SET active = FALSE WHERE UPPER(ma_dv)=UPPER($1) RETURNING ma_dv', [maDV]);
  if (!rs.rows.length) throw new Error('Không tìm thấy giáo viên.');
  return getTeacherManagementData(token);
}

async function restoreTeacher(token, maDV) {
  const session = readToken(token);
  requireAdmin(session);
  maDV = str(maDV).toUpperCase();

  const rs = await pool.query('UPDATE members SET active = TRUE WHERE UPPER(ma_dv)=UPPER($1) RETURNING ma_dv', [maDV]);
  if (!rs.rows.length) throw new Error('Không tìm thấy giáo viên.');
  return getTeacherManagementData(token);
}

async function getParticipantList(token, maHD, maTo) {
  const session = readToken(token);
  requireAdmin(session);
  maHD = str(maHD).toUpperCase();
  maTo = str(maTo) || 'ALL';
  if (!maHD) throw new Error('Vui lòng chọn hoạt động.');

  const activity = await getActivityByCode(maHD);
  if (!activity) throw new Error('Không tìm thấy hoạt động.');

  const scopeMaTo = maTo === 'ALL' ? '' : maTo;
  const activeMembers = await getMembers(scopeMaTo, false);
  const allMembers = await getMembers(scopeMaTo, true);
  const memberMap = Object.fromEntries(allMembers.map(m => [m.maDV, m]));

  const rs = await pool.query(`
    SELECT ma_hd, ma_dv, tham_gia, ghi_chu, updated_at, updated_by
    FROM attendance WHERE UPPER(ma_hd)=UPPER($1) AND tham_gia = TRUE
  `, [maHD]);

  const rows = rs.rows.map(r => {
    const m = memberMap[r.ma_dv];
    if (!m) return null;
    return {
      maHD,
      maDV: m.maDV,
      hoTen: m.hoTen,
      maTo: m.maTo,
      tenTo: m.tenTo,
      chucVu: m.chucVu,
      active: m.active,
      ghiChu: str(r.ghi_chu),
      updatedAt: formatDateTime(r.updated_at),
      updatedBy: str(r.updated_by)
    };
  }).filter(Boolean).sort(sortByGroupThenName);

  const totalMembers = activeMembers.length;
  const totalPresent = rows.length;
  const percent = totalMembers ? round2(totalPresent * 100 / totalMembers) : 0;
  return { activity, maTo, totalMembers, totalPresent, percent, rows };
}

async function listActivities() {
  const rs = await pool.query(`
    SELECT ma_hd, ten_hoat_dong, ngay, ghi_chu, trang_thai, approved_at, approved_by, created_at
    FROM activities
    WHERE COALESCE(TRIM(ma_hd), '') <> ''
    ORDER BY ma_hd
  `);
  return rs.rows.map(a => ({
    maHD: str(a.ma_hd).toUpperCase(),
    ten: str(a.ten_hoat_dong),
    ngay: formatDate(a.ngay),
    ghiChu: str(a.ghi_chu),
    trangThai: str(a.trang_thai) || APP.STATUS_OPEN,
    approvedAt: formatDateTime(a.approved_at),
    approvedBy: str(a.approved_by),
    createdAt: formatDateTime(a.created_at)
  }));
}

async function listGroups() {
  const rs = await pool.query(`
    SELECT ma_to, ten_to FROM groups WHERE COALESCE(TRIM(ma_to), '') <> '' ORDER BY ten_to
  `);
  return rs.rows.map(g => ({ maTo: str(g.ma_to), tenTo: str(g.ten_to) }));
}

async function getMembers(scopeMaTo = '', includeInactive = false) {
  const params = [];
  const where = [];
  if (!includeInactive) where.push('m.active = TRUE');
  if (scopeMaTo) { params.push(scopeMaTo); where.push(`m.ma_to = $${params.length}`); }

  const rs = await pool.query(`
    SELECT m.ma_dv, m.ho_ten, m.ma_to, COALESCE(g.ten_to, m.ma_to, '') AS ten_to, m.chuc_vu, m.active
    FROM members m
    LEFT JOIN groups g ON g.ma_to = m.ma_to
    ${where.length ? 'WHERE ' + where.join(' AND ') : ''}
    ORDER BY COALESCE(g.ten_to, m.ma_to, ''), m.ho_ten
  `, params);

  return rs.rows.map(m => ({
    maDV: str(m.ma_dv),
    hoTen: str(m.ho_ten),
    maTo: str(m.ma_to),
    tenTo: str(m.ten_to),
    chucVu: str(m.chuc_vu),
    active: !!m.active
  }));
}

async function getActivityByCode(maHD) {
  maHD = str(maHD).toUpperCase();
  const activities = await listActivities();
  return activities.find(a => a.maHD === maHD) || null;
}

async function listAttendance() {
  const rs = await pool.query(`
    SELECT ma_hd, ma_dv, tham_gia, ghi_chu, updated_at, updated_by FROM attendance
  `);
  return rs.rows.map(r => ({
    MaHD: str(r.ma_hd).toUpperCase(),
    MaDV: str(r.ma_dv),
    ThamGia: !!r.tham_gia,
    GhiChu: str(r.ghi_chu),
    UpdatedAt: r.updated_at,
    UpdatedBy: str(r.updated_by)
  }));
}

async function attendanceMapByActivity(maHD) {
  maHD = str(maHD).toUpperCase();
  const rs = await pool.query(`
    SELECT ma_hd, ma_dv, tham_gia, ghi_chu, updated_at, updated_by
    FROM attendance WHERE UPPER(ma_hd)=UPPER($1)
  `, [maHD]);
  const map = {};
  for (const r of rs.rows) {
    map[str(r.ma_dv)] = {
      MaHD: str(r.ma_hd).toUpperCase(),
      MaDV: str(r.ma_dv),
      ThamGia: !!r.tham_gia,
      GhiChu: str(r.ghi_chu),
      UpdatedAt: r.updated_at,
      UpdatedBy: str(r.updated_by)
    };
  }
  return map;
}

async function computeActivityStats(scopeMaTo = '') {
  const activities = await listActivities();
  const members = await getMembers(scopeMaTo, false);
  const allowed = new Set(members.map(m => m.maDV));
  const total = members.length;
  const counters = Object.fromEntries(activities.map(a => [a.maHD, 0]));

  for (const r of await listAttendance()) {
    if (allowed.has(r.MaDV) && toBool(r.ThamGia)) {
      counters[r.MaHD] = (counters[r.MaHD] || 0) + 1;
    }
  }

  return activities.map(a => {
    const present = counters[a.maHD] || 0;
    return { ...a, total, present, percent: total ? round2(present * 100 / total) : 0 };
  });
}

async function buildStatsMatrix(scopeMaTo = '') {
  const activities = await listActivities();
  let groups = await listGroups();
  if (scopeMaTo) groups = groups.filter(g => g.maTo === scopeMaTo);

  const members = await getMembers(scopeMaTo, false);
  const membersByGroup = {};
  const memberToGroup = {};
  for (const g of groups) membersByGroup[g.maTo] = [];
  for (const m of members) {
    if (!membersByGroup[m.maTo]) membersByGroup[m.maTo] = [];
    membersByGroup[m.maTo].push(m);
    memberToGroup[m.maDV] = m.maTo;
  }

  const counters = {};
  for (const g of groups) {
    counters[g.maTo] = Object.fromEntries(activities.map(a => [a.maHD, 0]));
  }

  for (const r of await listAttendance()) {
    if (!toBool(r.ThamGia)) continue;
    const maTo = memberToGroup[r.MaDV];
    if (!maTo) continue;
    if (!counters[maTo]) counters[maTo] = {};
    counters[maTo][r.MaHD] = (counters[maTo][r.MaHD] || 0) + 1;
  }

  const rows = groups.map(g => {
    const total = (membersByGroup[g.maTo] || []).length;
    return {
      maTo: g.maTo,
      tenTo: g.tenTo,
      total,
      cells: activities.map(a => {
        const present = counters[g.maTo]?.[a.maHD] || 0;
        return { maHD: a.maHD, present, percent: total ? round2(present * 100 / total) : 0 };
      })
    };
  });

  return {
    activities: activities.map(a => ({ maHD: a.maHD, ten: a.ten, ngay: a.ngay, trangThai: a.trangThai })),
    rows
  };
}

async function autoActivityCode() {
  const acts = await listActivities();
  let max = 0;
  for (const a of acts) {
    const match = String(a.maHD).match(/^HD(\d+)$/i);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return 'HD' + (max + 1);
}

async function autoTeacherCode() {
  const rs = await pool.query('SELECT ma_dv FROM members');
  let max = 0;
  for (const r of rs.rows) {
    const match = String(r.ma_dv).match(/^GV(\d+)$/i);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return 'GV' + String(max + 1).padStart(3, '0');
}

async function exportStatsExcel(token) {
  const session = readToken(token);
  requireAdmin(session);
  const stamp = stampNow();
  const fileName = `Thong_ke_hoat_dong_cong_doan_${stamp}.xlsx`;
  const filePath = path.join(EXPORT_DIR, fileName);

  const matrix = await buildStatsMatrix('');
  const activityStats = await computeActivityStats('');
  const detailRows = await buildExportDetailRows();

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summaryMatrixAoa(matrix)), 'Tong_hop_theo_to');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(activitySummaryAoa(activityStats)), 'Tong_hop_hoat_dong');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(participantDetailAoa(detailRows)), 'Danh_sach_tham_gia');
  XLSX.writeFile(wb, filePath);

  return { ok: true, fileName, url: '/exports/' + encodeURIComponent(fileName), message: 'Đã tạo file Excel tổng hợp thành công.' };
}

async function exportStatsMatrixPdf(token) {
  const session = readToken(token);
  requireAdmin(session);
  const stamp = stampNow();
  const fileName = `Bang_tong_hop_so_luong_ty_le_theo_to_${stamp}.pdf`;
  const matrix = await buildStatsMatrix('');

  const header = ['Tổ công đoàn', 'Tổng GV'];
  for (const a of matrix.activities) {
    header.push(`${a.maHD}\nSL`, `${a.maHD}\nTỷ lệ`);
  }

  const body = [header];
  for (const row of matrix.rows) {
    const line = [row.tenTo, String(row.total)];
    for (const c of row.cells) line.push(String(c.present), formatPercent(c.percent));
    body.push(line);
  }

  const doc = {
    pageSize: 'A4',
    pageOrientation: 'landscape',
    pageMargins: [20, 24, 20, 24],
    defaultStyle: { font: 'Roboto', fontSize: 8 },
    content: [
      { text: 'BẢNG TỔNG HỢP SỐ LƯỢNG VÀ TỶ LỆ THAM GIA HOẠT ĐỘNG CÔNG ĐOÀN', style: 'title' },
      { text: 'Thời gian xuất báo cáo: ' + formatDateTime(new Date()), alignment: 'center', margin: [0, 0, 0, 8] },
      { text: 'Danh mục hoạt động', bold: true, margin: [0, 4, 0, 4] },
      {
        table: {
          widths: [45, '*', 55, 55],
          body: [['Mã HĐ', 'Tên hoạt động', 'Ngày', 'Trạng thái'], ...matrix.activities.map(a => [a.maHD, a.ten, a.ngay || '', statusText(a.trangThai)])]
        },
        layout: 'lightHorizontalLines',
        margin: [0, 0, 0, 10]
      },
      {
        table: { headerRows: 1, widths: ['*', 42, ...matrix.activities.flatMap(() => [34, 40])], body },
        layout: 'lightHorizontalLines'
      }
    ],
    styles: { title: { bold: true, fontSize: 12, alignment: 'center', margin: [0, 0, 0, 6] } }
  };

  const buffer = await createPdfBuffer(doc);
  fs.writeFileSync(path.join(EXPORT_DIR, fileName), buffer);
  return { ok: true, fileName, url: '/exports/' + encodeURIComponent(fileName), message: 'Đã tạo PDF bảng tổng hợp số lượng và tỷ lệ theo tổ.' };
}

async function exportParticipantPdf(token, maHD) {
  const session = readToken(token);
  requireAdmin(session);
  maHD = str(maHD).toUpperCase();
  if (!maHD) throw new Error('Vui lòng chọn hoạt động cần xuất PDF.');
  const activity = await getActivityByCode(maHD);
  if (!activity) throw new Error('Không tìm thấy hoạt động: ' + maHD);

  const reportData = await buildParticipantPdfData(maHD);
  const stamp = stampNow();
  const fileName = `Danh_sach_tham_gia_${safeFilePart(maHD)}_${stamp}.pdf`;

  const content = [
    { text: 'BÁO CÁO DANH SÁCH GIÁO VIÊN THAM GIA HOẠT ĐỘNG CÔNG ĐOÀN', style: 'title' },
    { text: `${activity.maHD} - ${activity.ten}`, style: 'subtitle' },
    { text: `Ngày hoạt động: ${activity.ngay || ''}` },
    { text: `Trạng thái: ${statusText(activity.trangThai)}` },
    { text: `Thời gian xuất báo cáo: ${formatDateTime(new Date())}`, margin: [0, 0, 0, 8] },
    { text: 'I. THỐNG KÊ THEO TỔ CÔNG ĐOÀN', style: 'section' },
    {
      table: {
        headerRows: 1,
        widths: [28, '*', 50, 55, 45],
        body: [
          ['STT', 'Tổ công đoàn', 'Tổng GV', 'Tham gia', 'Tỷ lệ'],
          ...reportData.groups.map((g, i) => [String(i + 1), g.tenTo, String(g.total), String(g.present), formatPercent(g.percent)])
        ]
      },
      layout: 'lightHorizontalLines',
      margin: [0, 0, 0, 10]
    },
    { text: 'II. DANH SÁCH GIÁO VIÊN THAM GIA THEO TỪNG TỔ', style: 'section' }
  ];

  reportData.groups.forEach((g, idx) => {
    content.push({ text: `${idx + 1}. ${g.tenTo} - Tham gia: ${g.present}/${g.total} (${formatPercent(g.percent)})`, bold: true, margin: [0, 6, 0, 3] });
    const rows = g.participants.length
      ? g.participants.map((p, i) => [String(i + 1), p.hoTen, p.chucVu, p.ghiChu || ''])
      : [['', 'Không có giáo viên tham gia', '', '']];
    content.push({
      table: { headerRows: 1, widths: [28, '*', 90, 120], body: [['STT', 'Tên giáo viên', 'Chức vụ', 'Ghi chú'], ...rows] },
      layout: 'lightHorizontalLines'
    });
  });

  content.push({ text: `Người xuất báo cáo: ${session.name} (${session.account})`, margin: [0, 12, 0, 16] });
  content.push({
    columns: [
      { text: 'NGƯỜI LẬP BẢNG\n(Ký, ghi rõ họ tên)\n\n\n', alignment: 'center', bold: true },
      { text: 'ĐẠI DIỆN CÔNG ĐOÀN\n(Ký, ghi rõ họ tên)\n\n\n', alignment: 'center', bold: true }
    ]
  });

  const doc = {
    pageSize: 'A4',
    pageMargins: [36, 36, 36, 36],
    defaultStyle: { font: 'Roboto', fontSize: 9 },
    content,
    styles: {
      title: { bold: true, fontSize: 12, alignment: 'center', margin: [0, 0, 0, 4] },
      subtitle: { bold: true, fontSize: 11, alignment: 'center', margin: [0, 0, 0, 8] },
      section: { bold: true, fontSize: 10, margin: [0, 6, 0, 5] }
    }
  };

  const buffer = await createPdfBuffer(doc);
  fs.writeFileSync(path.join(EXPORT_DIR, fileName), buffer);
  return { ok: true, fileName, url: '/exports/' + encodeURIComponent(fileName), message: 'Đã tạo PDF danh sách tham gia theo từng tổ.' };
}

async function buildExportDetailRows() {
  const activities = await listActivities();
  const groups = await listGroups();
  const groupMap = Object.fromEntries(groups.map(g => [g.maTo, g.tenTo]));
  const activeMembers = await getMembers('', false);
  const allMembers = await getMembers('', true);
  const memberMap = Object.fromEntries(allMembers.map(m => [m.maDV, m]));
  const groupTotals = {};
  for (const g of groups) groupTotals[g.maTo] = 0;
  for (const m of activeMembers) groupTotals[m.maTo] = (groupTotals[m.maTo] || 0) + 1;

  const attendanceRows = (await listAttendance()).filter(r => toBool(r.ThamGia));
  const counters = {};
  for (const r of attendanceRows) {
    const member = memberMap[r.MaDV];
    if (!member) continue;
    const key = r.MaHD + '||' + member.maTo;
    counters[key] = (counters[key] || 0) + 1;
  }

  const result = [];
  for (const activity of activities) {
    for (const r of attendanceRows.filter(x => x.MaHD === activity.maHD)) {
      const member = memberMap[r.MaDV];
      if (!member) continue;
      const totalInGroup = groupTotals[member.maTo] || 0;
      const presentInGroup = counters[activity.maHD + '||' + member.maTo] || 0;
      const percentInGroup = totalInGroup ? round2(presentInGroup * 100 / totalInGroup) : 0;
      result.push([
        activity.maHD,
        activity.ten,
        activity.ngay,
        statusText(activity.trangThai),
        groupMap[member.maTo] || member.maTo,
        totalInGroup,
        presentInGroup,
        formatPercent(percentInGroup),
        member.hoTen,
        member.chucVu,
        r.GhiChu,
        r.UpdatedBy,
        formatDateTime(r.UpdatedAt)
      ]);
    }
  }
  return result;
}

async function buildParticipantPdfData(maHD) {
  const groups = await listGroups();
  const activeMembers = await getMembers('', false);
  const attendanceMap = await attendanceMapByActivity(maHD);
  const membersByGroup = Object.fromEntries(groups.map(g => [g.maTo, []]));
  for (const m of activeMembers) {
    if (!membersByGroup[m.maTo]) membersByGroup[m.maTo] = [];
    membersByGroup[m.maTo].push(m);
  }

  const rows = groups.map(g => {
    const members = membersByGroup[g.maTo] || [];
    const participants = members.filter(m => toBool(attendanceMap[m.maDV]?.ThamGia)).map(m => ({
      hoTen: m.hoTen,
      chucVu: m.chucVu,
      ghiChu: str(attendanceMap[m.maDV]?.GhiChu)
    })).sort((a, b) => a.hoTen.localeCompare(b.hoTen, 'vi'));
    const total = members.length;
    const present = participants.length;
    const percent = total ? round2(present * 100 / total) : 0;
    return { maTo: g.maTo, tenTo: g.tenTo, total, present, percent, participants };
  });
  return { groups: rows };
}

function summaryMatrixAoa(matrix) {
  const header1 = ['Tổ công đoàn', 'Tổng giáo viên'];
  const header2 = ['', ''];
  matrix.activities.forEach(a => { header1.push(a.maHD, a.maHD); header2.push('Số tham gia', 'Tỷ lệ'); });
  const values = [header1, header2];
  matrix.rows.forEach(row => {
    const line = [row.tenTo, row.total];
    row.cells.forEach(c => line.push(c.present, formatPercent(c.percent)));
    values.push(line);
  });
  return values;
}

function activitySummaryAoa(activityStats) {
  const values = [['Mã hoạt động', 'Tên hoạt động', 'Ngày', 'Trạng thái', 'Tổng giáo viên', 'Số tham gia', 'Tỷ lệ']];
  activityStats.forEach(r => values.push([r.maHD, r.ten, r.ngay, statusText(r.trangThai), r.total, r.present, formatPercent(r.percent)]));
  return values;
}

function participantDetailAoa(rows) {
  const header = ['Mã hoạt động', 'Tên hoạt động', 'Ngày', 'Trạng thái', 'Tổ công đoàn', 'Tổng GV của tổ', 'Số GV tham gia trong tổ', 'Tỷ lệ của tổ', 'Tên giáo viên', 'Chức vụ', 'Ghi chú', 'Cập nhật bởi', 'Thời gian cập nhật'];
  return [header, ...rows];
}

function createPdfBuffer(docDefinition) {
  return new Promise((resolve, reject) => {
    try {
      const pdf = pdfMake.createPdf(docDefinition);
      pdf.getBuffer(buffer => resolve(Buffer.from(buffer)));
    } catch (err) {
      reject(err);
    }
  });
}

function str(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

function nullIfEmpty(value) {
  const v = str(value);
  return v ? v : null;
}

function toBool(value) {
  if (value === true) return true;
  if (value === false) return false;
  const s = str(value).toLowerCase();
  if (!s) return false;
  return ['true', '1', 'x', 'có', 'co', 'yes', 'y'].includes(s);
}

function dateOrNull(value) {
  const v = str(value);
  return v ? v : null;
}

function round2(value) {
  return Math.round(Number(value || 0) * 100) / 100;
}

function formatDate(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return new Intl.DateTimeFormat('sv-SE', { timeZone: TZ }).format(value);
  }
  return str(value).slice(0, 10);
}

function formatDateTime(value) {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(d.getTime())) return str(value);
  const parts = new Intl.DateTimeFormat('vi-VN', {
    timeZone: TZ,
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
    hour12: false
  }).formatToParts(d).reduce((acc, p) => { acc[p.type] = p.value; return acc; }, {});
  return `${parts.day}/${parts.month}/${parts.year} ${parts.hour}:${parts.minute}:${parts.second}`;
}

function formatPercent(value) {
  const n = Number(value || 0);
  return n.toLocaleString('vi-VN', { maximumFractionDigits: 2, minimumFractionDigits: 0 }) + '%';
}

function statusText(status) {
  return str(status).toUpperCase() === APP.STATUS_APPROVED ? 'Đã duyệt' : 'Đang mở';
}

function stampNow() {
  const d = new Date();
  const p = new Intl.DateTimeFormat('sv-SE', {
    timeZone: TZ,
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
    hour12: false
  }).formatToParts(d).reduce((acc, item) => { acc[item.type] = item.value; return acc; }, {});
  return `${p.year}${p.month}${p.day}_${p.hour}${p.minute}${p.second}`;
}

function safeFilePart(value) {
  return str(value).replace(/[\\/:*?"<>|\s]+/g, '_');
}

function sortByGroupThenName(a, b) {
  const byGroup = str(a.tenTo).localeCompare(str(b.tenTo), 'vi', { numeric: true });
  if (byGroup !== 0) return byGroup;
  return str(a.hoTen).localeCompare(str(b.hoTen), 'vi');
}

initDb()
  .then(() => {
    app.listen(PORT, () => console.log(`Cong doan app đang chạy tại cổng ${PORT}`));
  })
  .catch(err => {
    console.error('Không khởi động được ứng dụng:', err);
    process.exit(1);
  });
