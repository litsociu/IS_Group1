var SESSION_HOURS = 8, RESET_MINUTES = 30, ACTIVATE_DAYS = 7;
var LOG_SHEET = '_THAY_DOI';
var SYSTEM_ONLY = ['AUDIT_EVENT', 'USER_SESSION', 'ACCOUNT_TOKEN'];
var HIDDEN_COLS = { USER_ACCOUNT: ['password_hash'], USER_SESSION: ['token_hash'], ACCOUNT_TOKEN: ['token_hash'] };
var LOCKED_COLS = { USER_ACCOUNT: ['password_hash', 'login', 'failed_attempts', 'locked_until', 'password_changed_at', 'email_verified_at'] };

var A = function (s) { return s.split(' '); };
var WRITE_PERM = {
  DOCUMENT: A('REQ_CREATE ALLOC_APPROVE INBOUND PICK COUNT ADJ_APPROVE TRANSFER TRIP_PLAN CATALOG'),
  APPROVAL: A('ALLOC_APPROVE ADJ_APPROVE REQ_CREATE'),
  SUPPLY_REQUEST: A('REQ_CREATE ALLOC_APPROVE'), REQUEST_LINE: A('REQ_CREATE ALLOC_APPROVE'),
  ALLOCATION: A('ALLOC_APPROVE'), STOCK_HOLD: A('ALLOC_APPROVE PICK'), CROSS_DOCK_ASSIGNMENT: A('ALLOC_APPROVE'),
  PURCHASE_ORDER: A('INBOUND'), PO_LINE: A('INBOUND'), RECEIVING_APPOINTMENT: A('TRIP_PLAN INBOUND'),
  RECEIPT: A('INBOUND TRANSFER'), RECEIPT_LINE: A('INBOUND TRANSFER'), LOT: A('INBOUND'), QC_CHECK: A('INBOUND'),
  TASK: A('ALLOC_APPROVE INBOUND COUNT PUTAWAY PICK'), TASK_LINE: A('ALLOC_APPROVE INBOUND COUNT PUTAWAY PICK'),
  TASK_EXECUTION: A('PUTAWAY PICK COUNT'), TASK_EVENT: A('ALLOC_APPROVE PUTAWAY PICK COUNT'),
  STOCK_BUCKET: A('INBOUND PUTAWAY PICK ADJ_APPROVE'), STOCK_MOVE: A('INBOUND PUTAWAY PICK ADJ_APPROVE'),
  PICK_WAVE: A('ALLOC_APPROVE'), PICK_BATCH: A('ALLOC_APPROVE'), BATCH_REQUEST: A('ALLOC_APPROVE'),
  SHIPMENT: A('PICK TRANSFER'), SHIPMENT_LINE: A('PICK TRANSFER'), PACKAGE: A('PICK TRANSFER'), PACKAGE_LINE: A('PICK TRANSFER'),
  PACK_CHECK: A('PICK'), PACK_CHECK_LINE: A('PICK'),
  COUNT_SESSION: A('COUNT'), COUNT_LINE: A('COUNT'), COUNT_OBSERVATION: A('COUNT'), DISCREPANCY: A('COUNT INBOUND TRIP_EXEC TRANSFER'),
  ADJUSTMENT: A('ADJ_APPROVE'), ADJUSTMENT_LINE: A('ADJ_APPROVE'), WAIT_CASE: A('ADJ_APPROVE'),
  RETURN_ORDER: A('TRANSFER'), RETURN_LINE: A('TRANSFER'), RETURN_RESERVATION: A('TRANSFER ALLOC_APPROVE'),
  TRANSFER_ORDER: A('TRANSFER'), TRANSFER_LINE: A('TRANSFER'), TRANSFER_RESERVATION: A('TRANSFER ALLOC_APPROVE'),
  ROUTE_PLAN: A('TRIP_PLAN'), TRIP_PLAN_ASSIGNMENT: A('TRIP_PLAN'), TRIP_STOP_PLAN: A('TRIP_PLAN'), PLAN_SHIPMENT: A('TRIP_PLAN'),
  TRIP: A('TRIP_PLAN TRIP_EXEC'), TRIP_STOP: A('TRIP_PLAN TRIP_EXEC'),
  STOP_SHIPMENT: A('TRIP_EXEC REQ_CREATE'), DELIVERY_RECEIPT: A('TRIP_EXEC REQ_CREATE'), DELIVERY_LINE: A('TRIP_EXEC REQ_CREATE'),
  TRIP_EVENT: A('TRIP_EXEC'), TRIP_COST: A('COST'), COST_RECONCILIATION: A('COST'), COST_RECONCILIATION_LINE: A('COST'),
  VEHICLE: A('TRIP_PLAN'), DRIVER: A('TRIP_PLAN'), VEHICLE_SLOT: A('TRIP_PLAN'), DRIVER_SLOT: A('TRIP_PLAN'),
  FORECAST_OVERRIDE: A('FORECAST'), SCENARIO: A('FORECAST'), SCENARIO_DEMAND: A('FORECAST'), PROPOSAL: A('FORECAST'),
  REPLENISH_PROPOSAL_LINE: A('FORECAST'), SLOT_PROPOSAL_LINE: A('FORECAST'), BATCH_PROPOSAL_LINE: A('FORECAST'), SIMULATION_RUN: A('FORECAST'),
  REPLENISH_POLICY: A('FORECAST CATALOG'),
  PRODUCT: A('CATALOG'), PRODUCT_PRICE: A('CATALOG'), PRODUCT_UOM: A('CATALOG'), BOOK_DETAIL: A('CATALOG'), CATEGORY: A('CATALOG'), 'UNIT OF MEASURE': A('CATALOG'),
  KIT_COMPONENT: A('CATALOG'), ASSEMBLY_ORDER: A('CATALOG'), LOCATION: A('CATALOG'), LOCATION_LINK: A('CATALOG'), LAYOUT_VERSION: A('CATALOG'),
  LOCATION_REVISION: A('CATALOG'), PARTY: A('CATALOG'), PARTY_ROLE: A('CATALOG'), FACILITY: A('CATALOG'),
  ALERT: A('CONFIG ALLOC_APPROVE'), ALERT_ACTION: ['*'], ALERT_RECIPIENT: ['*'],
  CHAT_SESSION: A('AI_CHAT'), CHAT_MESSAGE: A('AI_CHAT'), CHAT_FEEDBACK: A('AI_CHAT'), TOOL_CALL: A('AI_CHAT'), CHAT_CITATION: A('AI_CHAT'),
  CONFIG_ENTRY: A('CONFIG'), KNOWLEDGE_DOCUMENT: A('CONFIG'), KNOWLEDGE_CHUNK: A('CONFIG'),
  USER_ACCOUNT: A('USER_ADMIN'), USER_SCOPE: A('USER_ADMIN'), ROLE: A('USER_ADMIN'), PERMISSION: A('USER_ADMIN'), ROLE_PERMISSION: A('USER_ADMIN'),
  EMAIL_CHANGE: A('USER_ADMIN')
};

var SCOPED_ROLES = ['NS'];
var SCOPE_COL = { DOCUMENT: 'facility_id', SUPPLY_REQUEST: 'branch_id', RETURN_ORDER: 'source_facility_id', TRANSFER_ORDER: 'source_facility_id',
  SALES_DAILY: 'branch_id', DEMAND_ACTUAL: 'branch_id', FORECAST_VALUE: 'branch_id', REPLENISH_POLICY: 'facility_id', ANALYSIS_BASKET: 'branch_id' };

var READ_DENY = {
  NS: A('PRODUCT_PRICE TRIP_COST COST_RECONCILIATION COST_RECONCILIATION_LINE AUDIT_EVENT INTEGRATION_MESSAGE CONFIG_ENTRY EMAIL_CHANGE AI_TEST_CASE AI_EVAL_RUN AI_EVAL_RESULT'),
  TX: A('PRODUCT_PRICE TRIP_COST COST_RECONCILIATION COST_RECONCILIATION_LINE AUDIT_EVENT INTEGRATION_MESSAGE CONFIG_ENTRY EMAIL_CHANGE AI_TEST_CASE AI_EVAL_RUN AI_EVAL_RESULT FORECAST_RUN FORECAST_VALUE PROPOSAL ' +
    'TASK TASK_LINE TASK_EXECUTION TASK_EVENT PICK_WAVE PICK_BATCH BATCH_REQUEST WAIT_CASE DISCREPANCY ALERT PURCHASE_ORDER PO_LINE RECEIPT RECEIPT_LINE RECEIVING_APPOINTMENT ' +
    'SALES_DAILY DEMAND_ACTUAL REPLENISH_POLICY TRANSFER_ORDER TRANSFER_LINE RETURN_ORDER RETURN_LINE COUNT_SESSION COUNT_LINE COUNT_OBSERVATION ADJUSTMENT ADJUSTMENT_LINE STOCK_HOLD'),
  NV: A('PRODUCT_PRICE TRIP_COST COST_RECONCILIATION COST_RECONCILIATION_LINE AUDIT_EVENT EMAIL_CHANGE AI_EVAL_RESULT'),
  DP: A('AUDIT_EVENT EMAIL_CHANGE')
};
var ONLY_CNTT_READ = ['USER_SESSION', 'ACCOUNT_TOKEN'];

var TX_ROW = { TRIP: ['trip_id', 'trips'], TRIP_STOP: ['trip_id', 'trips'], TRIP_EVENT: ['trip_id', 'trips'], TRIP_STOP_PLAN: ['trip_id', 'trips'], TRIP_PLAN_ASSIGNMENT: ['trip_id', 'trips'],
  STOP_SHIPMENT: ['trip_stop_id', 'stops'], SHIPMENT: ['shipment_id', 'ships'], SHIPMENT_LINE: ['shipment_id', 'ships'], PACKAGE: ['shipment_id', 'ships'], PACKAGE_LINE: ['shipment_id', 'ships'],
  PACK_CHECK: ['shipment_id', 'ships'], PACK_CHECK_LINE: ['shipment_id', 'ships'], DELIVERY_RECEIPT: ['shipment_id', 'ships'], DELIVERY_LINE: ['shipment_id', 'ships'], PLAN_SHIPMENT: ['shipment_id', 'ships'],
  SUPPLY_REQUEST: ['supply_request_id', 'reqs'], REQUEST_LINE: ['supply_request_id', 'reqs'], ALLOCATION: ['allocation_id', 'als'], DOCUMENT: ['document_id', 'docs'], DRIVER: ['driver_id', 'drv'] };
function txScope_(ses) {
  if (ses._tx) return ses._tx;
  var me = ses.user.user_id, S = { drv: {}, trips: {}, stops: {}, ships: {}, als: {}, rls: {}, reqs: {}, docs: {} };
  rows_('DRIVER').forEach(function (d) { if (d.user_id == me) S.drv[d.driver_id] = 1; });
  rows_('TRIP').forEach(function (t) { if (S.drv[t.driver_id]) S.trips[t.trip_id] = 1; });
  rows_('TRIP_STOP').forEach(function (x) { if (S.trips[x.trip_id]) S.stops[x.trip_stop_id] = 1; });
  rows_('STOP_SHIPMENT').forEach(function (x) { if (S.stops[x.trip_stop_id]) S.ships[x.shipment_id] = S.docs[x.shipment_id] = 1; });
  rows_('SHIPMENT_LINE').forEach(function (l) { if (S.ships[l.shipment_id] && l.allocation_id) S.als[l.allocation_id] = 1; });
  rows_('ALLOCATION').forEach(function (a) { if (S.als[a.allocation_id]) S.rls[a.request_line_id] = 1; });
  rows_('REQUEST_LINE').forEach(function (r) { if (S.rls[r.request_line_id]) S.reqs[r.supply_request_id] = S.docs[r.supply_request_id] = 1; });
  return (ses._tx = S);
}

var SELF_COLS = A('created_by_user_id requested_by_user_id actor_user_id actor_id posted_by counter_user_id checked_by_user_id confirmed_by_user_id recorded_by_user_id inspected_by_user_id inspector_user_id approved_by_user_id approved_by_user__id adjusted_by_user_id changed_by_user_id prepared_by_user_id planned_by_user_id scheduled_by_user_id');

var RC = null;
var TXU = null;
var TOUCH = {};
var PENDING = [];

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'JSON không hợp lệ' }); }
  return out_(handle_(req));
}
function doGet() { return out_({ ok: true, service: 'FAHASA Gia Định API', now: now_() }); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

var branchFilter_;
function handle_(req) {
  branchFilter_=null; BAL=null;
  RC = {}; PENDING = []; TXU = null; TOUCH = {};
  try {
    switch (req.action) {
      case 'ping': return { ok: true, now: now_() };
      case 'login': return locked_(function () { return login_(req.login, req.password); });
      case 'activate': return locked_(function () { return useToken_(req.code, 'ACTIVATE', req.password); });
      case 'reset_password': return locked_(function () { return useToken_(req.code, 'RESET_PASSWORD', req.password); });
      case 'verify_email': return locked_(function () { return useToken_(req.code, 'VERIFY_EMAIL'); });
      case 'request_reset': return locked_(function () { return requestReset_(req.login); });
    }
    if(['cmd','logout','change_password','request_email_change','issue_activation'].indexOf(req.action)>=0){
      return locked_(function(){
        var ses=session_(req.token);checkAccessStamp_(ses,req);
        switch(req.action){
          case 'cmd': var rr=runCmd_(ses,req.name,req.params||{});
            if(rr.ok&&!rr.replay&&req.pull&&req.pull.allow){
              var want={};rr.touched.concat(['AUDIT_EVENT','DOCUMENT'],req.pull.extra||[]).forEach(function(t){if(req.pull.allow.indexOf(t)>=0)want[t]=1});
              try{BAL=null;rr.pack=bulkPack_(ses,Object.keys(want))}catch(e){console.error(String(e))}
            }
            return rr;
          case 'logout':return logout_(ses);
          case 'change_password':return changePassword_(ses,req.old_password,req.password);
          case 'request_email_change':return requestEmailChange_(ses,req.new_email,req.reason);
          case 'issue_activation':return issueActivation_(ses,req.user_id);
        }
      });
    }
    if(req.action==='bulk'){
      var ses=session_(req.token);checkAccessStamp_(ses,req);
      var warn=false,cache=CacheService.getScriptCache();
      if(!cache.get('hold_chk')){
        var lk=LockService.getScriptLock();
        if(lk.tryLock(1500)){
          try{RC={};PENDING=[];TOUCH={};BAL=null;expireAndPublish_();cache.put('hold_chk','1',60)}
          catch(e){console.error(String(e));warn=true}
          finally{PENDING=[];try{SpreadsheetApp.flush()}finally{lk.releaseLock()}}
        }
      }
      RC={};TOUCH={};PENDING=[];BAL=null;
      var bk=bulkPack_(ses,req.tables);
      if(warn)bk.holdWarning=true;
      return bk;
    }
    var ses=session_(req.token);checkAccessStamp_(ses,req);
    switch (req.action) {
      case 'me': return { ok: true, user: ses.user, role: ses.role, permissions: ses.perms, facilities: ses.scope };
      case 'list': return list_(ses, req);
      case 'get': var one = list_(ses, { table: req.table, where: req.key, limit: 1 }).rows[0];
        if (!one) throw new Error('Không tìm thấy hoặc không có quyền xem'); return { ok: true, row: one };
      case 'changes':
        if(req.since!=null&&req.since!==''){var lastc=null;try{lastc=CacheService.getScriptCache().get('chg_last')}catch(e){}
          if(lastc!==null&&Number(req.since)>=Number(lastc))return{ok:true,now:Number(req.since),changes:[]}}
        var ch=changes_(req.since);if(ses.role==='NS')ch.changes=ch.changes.map(x=>({at:x.at,table:x.table,action:x.action}));return ch;
      case 'insert': case 'update': case 'batch': throw new Error('Chỉ cho phép ghi qua lệnh nghiệp vụ');
      default: throw new Error('action không hỗ trợ: ' + req.action);
    }
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  }
}

function bulkPack_(ses,tables){
  var cur=changes_(null).now;
  var bk=bulk_(ses,tables);
  if(ses.role==='NS'){try{bk.available=publicAvailability_()}catch(e){bk.errors.STOCK_MOVE=String(e.message)}}
  if(ses.role==='NS'||ses.role==='QLK'){
    try{var balances=branchBalances_();bk.branchFree={};Object.keys(balances).forEach(function(k){if(ses.role==='QLK'||ses.scope.indexOf(Number(k.split('|')[0]))>=0)bk.branchFree[k]=balances[k]})}
    catch(e){bk.branchWarning=true;console.error(String(e))}
  }
  bk.now=now_();bk.cursor=cur;return bk;
}
function locked_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Hệ thống đang bận, vui lòng thử lại');
  try { RC = {}; var r = fn(); flushLogs_(); return r; }
  finally { PENDING = []; try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}

function authNow_(){return fmt_(new Date())}
function login_(login, password) {
  if (!login || !password) throw new Error('Thiếu tên đăng nhập hoặc mật khẩu');
  var f = find_('USER_ACCOUNT', { login: login }, true);
  if (!f) throw new Error('Sai tên đăng nhập hoặc mật khẩu');
  var u = f.row;
  if (u.account_state === 'LOCKED' && (!u.locked_until || u.locked_until > authNow_())) throw new Error('Tài khoản đang bị khóa');
  if (u.account_state === 'PENDING_ACTIVATION') throw new Error('Tài khoản chưa kích hoạt – kiểm tra email kích hoạt');
  if (u.password_hash !== hashPw_(login, password)) {
    var fa = Number(u.failed_attempts || 0) + 1, ch = { failed_attempts: fa };
    if (fa >= 5) { ch.account_state = 'LOCKED'; ch.locked_until = fmt_(new Date(Date.now() + 15 * 60000)); }
    sysUpdate_('USER_ACCOUNT', f, ch);
    audit_(u.user_id, 'LOGIN', 'USER_ACCOUNT', login, fa >= 5 ? 'LOCKED' : 'FAILED');
    flushLogs_();
    throw new Error('Sai tên đăng nhập hoặc mật khẩu');
  }
  sysUpdate_('USER_ACCOUNT', f, { failed_attempts: 0, account_state: 'ACTIVE', locked_until: null });
  var token = newSecret_(), exp = fmt_(new Date(Date.now() + SESSION_HOURS * 3600000)), t = authNow_();
  sysInsert_('USER_SESSION', { user_id: u.user_id, token_hash: sha256_(token), created_at: t, last_seen_at: t, expires_at: exp, revoked_at: null });
  audit_(u.user_id, 'LOGIN', 'USER_ACCOUNT', login, 'SUCCESS');
  var role = find_('ROLE', { role_id: u.role_id }).row;
  return { ok: true, token: token, expires_at: exp, user: out1_('USER_ACCOUNT', u), role: role.code, permissions: perms_(u.role_id),
           facilities: scope_(u.user_id), must_change_password: Number(u.must_change_password) === 1 };
}

function session_(token) {
  if (!token) throw new Error('Chưa đăng nhập');
  var th=sha256_(token), sc=CacheService.getScriptCache(), hit=null;
  try{hit=sc.get('ses_'+th)}catch(e){}
  if(hit){try{var o=JSON.parse(hit);if(o.exp>authNow_())return o.ses}catch(e){}}
  var f = find_('USER_SESSION', { token_hash: th }, true);
  if (!f || !f.row.expires_at || f.row.revoked_at || f.row.expires_at <= authNow_()) throw new Error('Phiên đã hết hạn, vui lòng đăng nhập lại');
  var u = find_('USER_ACCOUNT', { user_id: f.row.user_id }).row;
  if (u.account_state !== 'ACTIVE') throw new Error('Tài khoản không còn hoạt động');
  var role = find_('ROLE', { role_id: u.role_id }).row;
  var ses = { user: out1_('USER_ACCOUNT', u), role: role.code, perms: perms_(u.role_id), scope: scope_(u.user_id), sessionKey: { user_session_id: f.row.user_session_id }, th: th };
  if(!f.row.last_seen_at || f.row.last_seen_at<fmt_(new Date(Date.now()-120000)))sheet_('USER_SESSION').getRange(f.row.__i, header_('USER_SESSION').indexOf('last_seen_at') + 1).setNumberFormat('@').setValue(authNow_());
  try{sc.put('ses_'+th,JSON.stringify({ses:ses,exp:f.row.expires_at}),60)}catch(e){}
  return ses;
}
function dropSessions_(userId, exceptKey) {
  rows_('USER_SESSION').forEach(function (s) {
    if (s.user_id == userId && !s.revoked_at && (!exceptKey || s.user_session_id != exceptKey.user_session_id))
    { sysUpdate_('USER_SESSION', { row: s }, { revoked_at: authNow_() }); CacheService.getScriptCache().remove('ses_' + s.token_hash); }
  });
}
function logout_(ses) {
  sysUpdate_('USER_SESSION', find_('USER_SESSION', ses.sessionKey), { revoked_at: authNow_() });
  CacheService.getScriptCache().remove('ses_' + ses.th);
  return { ok: true };
}
function changePassword_(ses, oldPw, newPw) {
  var f = find_('USER_ACCOUNT', { user_id: ses.user.user_id });
  if (f.row.password_hash !== hashPw_(f.row.login, oldPw || '')) throw new Error('Mật khẩu hiện tại không đúng');
  pwPolicy_(newPw);
  sysUpdate_('USER_ACCOUNT', f, { password_hash: hashPw_(f.row.login, newPw), password_changed_at: authNow_(), must_change_password: 0, row_version: Number(f.row.row_version || 0) + 1 });
  dropSessions_(ses.user.user_id, ses.sessionKey);
  audit_(ses.user.user_id, 'CHANGE_PASSWORD', 'USER_ACCOUNT', f.row.login, 'SUCCESS');
  return { ok: true };
}
function requestReset_(login) {
  var f = login && find_('USER_ACCOUNT', { login: login }, true);
  if (f && f.row.account_state !== 'PENDING_ACTIVATION') {
    var code = issueToken_(f.row.user_id, 'RESET_PASSWORD', null, RESET_MINUTES * 60000);
    mail_(f.row.recovery_email, 'Đặt lại mật khẩu – Kho Gia Định', 'Mã đặt lại mật khẩu (hiệu lực ' + RESET_MINUTES + ' phút):\n' + link_('dat-lai-mat-khau-', code));
    audit_(f.row.user_id, 'REQUEST_RESET', 'USER_ACCOUNT', login, 'SUCCESS');
  }
  return { ok: true, message: 'Nếu tài khoản tồn tại, email hướng dẫn đã được gửi tới địa chỉ khôi phục' };
}
function issueActivation_(ses, userId) {
  if (ses.perms.indexOf('USER_ADMIN') < 0) throw new Error('Không có quyền cấp tài khoản');
  var f = find_('USER_ACCOUNT', { user_id: userId });
  if (f.row.account_state !== 'PENDING_ACTIVATION') throw new Error('Tài khoản không ở trạng thái chờ kích hoạt');
  rows_('ACCOUNT_TOKEN').forEach(function (t) { if (t.user_id == userId && t.purpose === 'ACTIVATE' && !t.used_at && !t.revoked_at) sysUpdate_('ACCOUNT_TOKEN', { row: t }, { revoked_at: authNow_() }); });
  var code = issueToken_(userId, 'ACTIVATE', null, ACTIVATE_DAYS * 86400000);
  mail_(f.row.recovery_email, 'Kích hoạt tài khoản – Kho Gia Định', 'Tài khoản: ' + f.row.login + '\nKích hoạt tại: ' + link_('kich-hoat-', code));
  audit_(ses.user.user_id, 'INVITE_USER', 'USER_ACCOUNT', f.row.login, 'SUCCESS');
  return { ok: true };
}
function requestEmailChange_(ses, newEmail, reason) {
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(newEmail || '')) throw new Error('Email không hợp lệ');
  var u = find_('USER_ACCOUNT', { user_id: ses.user.user_id }).row;
  var ec = sysInsert_('EMAIL_CHANGE', { user_id: u.user_id, requested_by_user_id: u.user_id, approved_by_user_id: null, old_email: u.recovery_email,
    new_email: newEmail, reason: reason || 'Người dùng tự đổi', requested_at: authNow_(), verified_at: null, applied_at: null, status: 'PENDING_VERIFICATION' });
  var code = issueToken_(u.user_id, 'VERIFY_EMAIL', ec.email_change_id, 2 * 86400000);
  mail_(newEmail, 'Xác minh email mới – Kho Gia Định', 'Xác minh tại: ' + link_('xac-minh-email-', code));
  return { ok: true };
}
function useToken_(code, purpose, newPw) {
  var f = code && find_('ACCOUNT_TOKEN', { token_hash: sha256_(code) }, true);
  if (!f || !f.row.expires_at || f.row.purpose !== purpose || f.row.used_at || f.row.revoked_at || f.row.expires_at <= authNow_()) throw new Error('Liên kết không hợp lệ hoặc đã hết hạn');
  var uf = find_('USER_ACCOUNT', { user_id: f.row.user_id }), u = uf.row, t = authNow_(), ch = {};
  if (purpose === 'VERIFY_EMAIL') {
    var ef = find_('EMAIL_CHANGE', { email_change_id: f.row.email_change_id });
    sysUpdate_('EMAIL_CHANGE', ef, { verified_at: t, applied_at: t, status: 'APPLIED' });
    ch = { recovery_email: ef.row.new_email };
  } else {
    pwPolicy_(newPw);
    ch = { password_hash: hashPw_(u.login, newPw), password_changed_at: t, must_change_password: 0, failed_attempts: 0 };
    if (purpose === 'ACTIVATE') { ch.account_state = 'ACTIVE'; ch.email_verified_at = t; }
    if (purpose === 'RESET_PASSWORD' && u.account_state === 'LOCKED' && u.locked_until) { ch.account_state = 'ACTIVE'; ch.locked_until = null; }
    dropSessions_(u.user_id);
  }
  ch.row_version = Number(u.row_version || 0) + 1;
  sysUpdate_('USER_ACCOUNT', uf, ch);
  sysUpdate_('ACCOUNT_TOKEN', f, { used_at: t });
  audit_(u.user_id, purpose, 'USER_ACCOUNT', u.login, 'SUCCESS');
  return { ok: true, login: u.login };
}
function issueToken_(userId, purpose, ecId, ms) {
  var code = newSecret_();
  sysInsert_('ACCOUNT_TOKEN', { user_id: userId, email_change_id: ecId, purpose: purpose, token_hash: sha256_(code), created_at: authNow_(),
    expires_at: fmt_(new Date(Date.now() + ms)), used_at: null, revoked_at: null });
  return code;
}
function pwPolicy_(p) {
  if (!p || p.length < 8 || !/[A-Z]/.test(p) || !/[a-z]/.test(p) || !/\d/.test(p))
    throw new Error('Mật khẩu cần tối thiểu 8 ký tự, có chữ hoa, chữ thường và chữ số');
}
function hashPw_(login, pw) { return 'sha256$' + sha256_(login + ':' + pw); }
function link_(prefix, code) {
  var base = PropertiesService.getScriptProperties().getProperty('APP_URL');
  return base ? base.replace(/#.*$/, '') + '#' + prefix + code : 'Mã: ' + code;
}
function mail_(to, subject, body) {
  try { MailApp.sendEmail(to, subject, body); } catch (e) { console.warn('Không gửi được email tới ' + to + ': ' + e); }
}
function perms_(roleId) {
  var pm = {}; rows_('PERMISSION').forEach(function (p) { pm[p.permission_id] = p.code; });
  return rows_('ROLE_PERMISSION').filter(function (r) { return r.role_id == roleId; }).map(function (r) { return pm[r.permission_id]; });
}
function scope_(userId) { return rows_('USER_SCOPE').filter(function (s) { return s.user_id == userId; }).map(function (s) { return Number(s.facility_id); }); }

function canRead_(ses, t) {
  if(typeof t!=='string'||!Object.prototype.hasOwnProperty.call(SCHEMA,t))throw new Error('Bảng không hợp lệ');
  schema_(t);
  if (ONLY_CNTT_READ.indexOf(t) >= 0 && ses.role !== 'CNTT') throw new Error('Không có quyền xem ' + t);
  if ((READ_DENY[ses.role] || []).indexOf(t) >= 0) throw new Error('Vai trò ' + ses.role + ' không được xem ' + t);
}
function list_(ses, req) {
  var t = req.table; canRead_(ses, t);
  var w = req.where || {}, me = ses.user.user_id, admin = ses.role === 'QLK' || ses.role === 'CNTT';
  var rs = rows_(t).filter(function (r) {
    for (var k in w) if (String(r[k]) !== String(w[k])) return false;
    if(ses.role==='NS'&&!(branchFilter_||(branchFilter_=branchView_(ses)))(t,r))return false;
    if (ses.role === 'TX' && TX_ROW[t] && !txScope_(ses)[TX_ROW[t][1]][r[TX_ROW[t][0]]]) return false;
    if (!admin && (t === 'CHAT_SESSION' || t === 'CHAT_FEEDBACK') && r.user_id != me) return false;
    if (!admin && t === 'KNOWLEDGE_CHUNK' && r.access_role_id != ses.user.role_id) return false;
    return true;
  });
  var total = rs.length, off = Number(req.offset || 0), lim = Math.min(Number(req.limit || 2000), 5000);
  return { ok: true, total: total, rows: rs.slice(off, off + lim).map(function (r) {

    if (t === 'USER_ACCOUNT' && !admin && r.user_id != me) return { user_id: r.user_id, display_name: r.display_name, role_id: r.role_id };
    return out1_(t, r);
  }) };
}

function bulk_(ses, tables) {
  var out = {}, denied = [], errors = {}, total = {};
  (tables || []).forEach(function (t) {
    try { canRead_(ses, t); } catch (e) { denied.push(t); return; }
    try {
      var rows = [], off = 0, r;
      do { r = list_(ses, { table: t, limit: 5000, offset: off }); rows = rows.concat(r.rows); off += 5000; } while (off < r.total);
      out[t] = rows; total[t] = r.total;
    } catch (e) { errors[t] = String(e.message || e); }
  });
  return { ok: true, tables: out, denied: denied, errors: errors, total: total };
}

function changes_(since) {

  var sh = getDatabase_().getSheetByName(LOG_SHEET), all = [], n = sh ? sh.getLastRow() : 0, TAIL = 3000;
  if (n > 1 && (since == null || since === '')) return {ok:true,now:Number(sh.getRange(n,1).getValue())||0,changes:[]};
  if (n > 1) { var from = Math.max(2, n - TAIL + 1); all = sh.getRange(from, 1, n - from + 1, 5).getValues(); }
  var top = all.length ? Number(all[all.length - 1][0]) : 0;
  if (since == null || since === '') return { ok: true, now: top, changes: [] };
  var s = Number(since);
  if (s > top) return {ok:true,now:top,reload:true,changes:[]};
  if (n - 1 > TAIL && all.length && s < Number(all[0][0]) - 1) return { ok: true, now: top, reload: true, changes: [] };
  var list = all.filter(function (r) { return Number(r[0]) > s; }).slice(0, 500)
    .map(function (r) { return { at: Number(r[0]), table: r[1], action: r[2], key: JSON.parse(r[3]), by: r[4] }; });
  return { ok: true, now: list.length ? list[list.length - 1].at : s, more: list.length === 500, changes: list };
}

function write_(ses, req) {
  var ops = req.action === 'batch' ? req.ops : [req], undo = [];
  if (!ops || !ops.length || ops.length > 100) throw new Error('batch cần 1–100 thao tác');
  try {
    var res = ops.map(function (op) { return writeOne_(ses, op, undo); });
    return req.action === 'batch' ? { ok: true, results: res } : { ok: true, row: res[0] };
  } catch (err) {
    undo.reverse().forEach(function (f) { try { f(); } catch (e) { console.error('Hoàn tác lỗi: ' + e); } });
    PENDING = [];
    throw err;
  }
}
function writeOne_(ses, op, undo) {
  var t = op.table, sc = schema_(t);
  if (SYSTEM_ONLY.indexOf(t) >= 0) throw new Error('Bảng ' + t + ' chỉ hệ thống được ghi');
  var need = WRITE_PERM[t] || [];
  if (ses.role !== 'CNTT' && need.indexOf('*') < 0 && !need.some(function (p) { return ses.perms.indexOf(p) >= 0; }))
    throw new Error('Vai trò ' + ses.role + ' không được ghi bảng ' + t);
  var vals = op.action === 'insert' ? op.row : op.changes;
  if (!vals || typeof vals !== 'object') throw new Error('Thiếu dữ liệu ghi');
  Object.keys(vals).forEach(function (k) {
    if (header_(t).indexOf(k) < 0) throw new Error('Cột không có trong ERD: ' + t + '.' + k);
    if ((LOCKED_COLS[t] || []).indexOf(k) >= 0 && !(op.action === 'insert' && k === 'login')) throw new Error('Không sửa trực tiếp cột ' + k);
    if (SELF_COLS.indexOf(k) >= 0 && vals[k] != null && vals[k] !== '' && Number(vals[k]) !== Number(ses.user.user_id))
      throw new Error('Cột ' + k + ' phải là người đang đăng nhập');
  });
  if (op.action === 'insert') {
    var row = {}; header_(t).forEach(function (c) { row[c] = vals[c] === undefined ? null : vals[c]; });
    if (t === 'USER_ACCOUNT') { row.password_hash = '!'; row.account_state = 'PENDING_ACTIVATION'; row.failed_attempts = 0; row.must_change_password = 1; }
    if (header_(t).indexOf('row_version') >= 0 && row.row_version == null) row.row_version = 1;
    checkScope_(ses, t, row);
    var ins = sysInsert_(t, row);
    undo.push(function () { sheet_(t).deleteRow(ins.__i); });
    logChange_(t, 'insert', pick_(ins, sc.pk), ses, null, ins);
    return out1_(t, ins);
  }
  if (op.action === 'update') {
    var f = find_(t, op.key);
    checkScope_(ses, t, f.row);
    var ch = {}; for (var k in vals) if (sc.pk.indexOf(k) < 0) ch[k] = vals[k];
    REFD_()[t] && Object.keys(ch).forEach(function (k) { if (REFD_()[t].indexOf(k) >= 0) throw new Error('Cột ' + k + ' đang được bảng khác tham chiếu, không sửa được'); });
    if (header_(t).indexOf('row_version') >= 0) {
      if (op.row_version != null && Number(op.row_version) !== Number(f.row.row_version))
        throw new Error('Dữ liệu đã được người khác sửa (row_version ' + f.row.row_version + '), hãy tải lại');
      ch.row_version = Number(f.row.row_version || 0) + 1;
    }
    if (t === 'DOCUMENT') ch.updated_at = now_();
    var before = {}; for (var k2 in ch) before[k2] = f.row[k2];
    var merged = {}; for (var c in f.row) merged[c] = f.row[c]; for (var k3 in ch) merged[k3] = ch[k3];
    checkScope_(ses, t, merged);
    var upd = sysUpdate_(t, f, ch);
    undo.push(function () { writeCells_(t, upd.__i, before); });
    logChange_(t, 'update', op.key, ses, before, ch);
    return out1_(t, upd);
  }
  throw new Error('Thao tác ghi không hỗ trợ: ' + op.action);
}
function checkScope_(ses, t, row) {
  if (SCOPED_ROLES.indexOf(ses.role) < 0 || !SCOPE_COL[t]) return;
  var v = row[SCOPE_COL[t]];
  if (v != null && ses.scope.indexOf(Number(v)) < 0) throw new Error('Ngoài phạm vi chi nhánh được giao (' + t + '.' + SCOPE_COL[t] + '=' + v + ')');
}

function sysInsert_(t, row) {
  var sc = schema_(t);
  if (sc.pk.length === 1 && (row[sc.pk[0]] == null || row[sc.pk[0]] === '') && !isFkCol_(t, sc.pk[0])) row[sc.pk[0]] = nextId_(t, sc.pk[0]);
  var r = validate_(t, row, null);
  if (WB) {
    var w = WB[t] || (WB[t] = { base: sheet_(t).getLastRow() + 1, rs: [], done: false });
    r.__i = w.base + w.rs.length; w.rs.push(r); rows_(t).push(r);
    TOUCH[t] = 1;
    if (TXU) TXU.push(function () { if (w.done) sheet_(t).deleteRow(r.__i); else w.rs.splice(w.rs.indexOf(r), 1); var a0 = rows_(t); a0.splice(a0.indexOf(r), 1); });
    return r;
  }
  var h = header_(t), vals = h.map(function (c) { return r[c] == null ? '' : r[c]; });
  var sh = sheet_(t), i = sh.getLastRow() + 1, rg = sh.getRange(i, 1, 1, h.length);
  rg.setNumberFormats([vals.map(function (v) { return typeof v === 'string' ? '@' : '0.######'; })]).setValues([vals]);
  r.__i = i; rows_(t).push(r);
  TOUCH[t] = 1;
  if (TXU) TXU.push(function () { sheet_(t).deleteRow(i); var a = rows_(t); a.splice(a.indexOf(r), 1); });
  return r;
}
var WB = null;
function wbFlush_() {
  var B = WB; WB = null; if (!B) return;
  if (B.__u) wbUpd_(B.__u);
  Object.keys(B).forEach(function (t) {
    if (t === '__u') return;
    var w = B[t]; if (!w.rs.length) { w.done = true; return; }
    var h = header_(t), vals = w.rs.map(function (r) { return h.map(function (c) { return r[c] == null ? '' : r[c]; }); });
    sheet_(t).getRange(w.base, 1, vals.length, h.length).setNumberFormats(vals.map(function (v) { return v.map(function (x) { return typeof x === 'string' ? '@' : '0.######'; }); })).setValues(vals);
    w.done = true;
  });
}
function sysInsertMany_(t, rows) {
  if (WB || rows.length < 2) return rows.map(function (r) { return sysInsert_(t, r); });
  var sc = schema_(t), h = header_(t), auto = sc.pk.length === 1 && !isFkCol_(t, sc.pk[0]), id = auto ? nextId_(t, sc.pk[0]) : 0;
  var rs = rows.map(function (row) {
    if (auto && (row[sc.pk[0]] == null || row[sc.pk[0]] === '')) row[sc.pk[0]] = id++;
    return validate_(t, row, null);
  });
  var vals = rs.map(function (r) { return h.map(function (c) { return r[c] == null ? '' : r[c]; }); });
  var sh = sheet_(t), i = sh.getLastRow() + 1;
  sh.getRange(i, 1, vals.length, h.length).setNumberFormats(vals.map(function (v) { return v.map(function (x) { return typeof x === 'string' ? '@' : '0.######'; }); })).setValues(vals);
  var a = rows_(t); rs.forEach(function (r, k) { r.__i = i + k; a.push(r); });
  TOUCH[t] = 1;
  if (TXU) TXU.push(function () { for (var k = rs.length - 1; k >= 0; k--) sheet_(t).deleteRow(i + k); var b = rows_(t); rs.forEach(function (r) { b.splice(b.indexOf(r), 1); }); });
  return rs;
}
function sysUpdate_(t, f, ch) {
  var merged = {}; for (var c in f.row) if (c !== '__i') merged[c] = f.row[c]; for (var k in ch) merged[k] = ch[k];
  var r = validate_(t, merged, f.row);
  var clean = {}; for (var k2 in ch) clean[k2] = r[k2];
  var prev = {}, row0 = f.row; for (var k4 in clean) prev[k4] = row0[k4];
  if (TXU) TXU.push(function () { writeCells_(t, row0.__i, prev); for (var k5 in prev) row0[k5] = prev[k5]; });
  TOUCH[t] = 1;
  writeCells_(t, f.row.__i, clean);
  for (var k3 in clean) f.row[k3] = clean[k3];
  return f.row;
}
function writeCells_(t, i, ch) {
  var h = header_(t), cm = {};
  for (var k in ch) { var c = h.indexOf(k); if (c >= 0) cm[c] = ch[k] == null ? '' : ch[k]; }
  if (WB) {
    if (WB[t] && !WB[t].done && i >= WB[t].base) return;
    var U = WB.__u || (WB.__u = {}), ut = U[t] || (U[t] = {}), ur = ut[i] || (ut[i] = {});
    for (var c1 in cm) ur[c1] = cm[c1];
    return;
  }
  writeRun_(t, i, cm);
}
function writeRun_(t, i, cm) {
  var sh = sheet_(t), cs = Object.keys(cm).map(Number).sort(function (a, b) { return a - b; });
  for (var x = 0; x < cs.length;) {
    var y = x; while (y + 1 < cs.length && cs[y + 1] === cs[y] + 1) y++;
    var vs = cs.slice(x, y + 1).map(function (c) { return cm[c]; });
    sh.getRange(i, cs[x] + 1, 1, vs.length).setNumberFormats([vs.map(function (v) { return typeof v === 'string' ? '@' : '0.######'; })]).setValues([vs]);
    x = y + 1;
  }
}
function wbUpd_(U) {
  Object.keys(U).forEach(function (t) {
    var ut = U[t], rs = Object.keys(ut).map(Number); if (!rs.length) return;
    var cs = []; rs.forEach(function (r) { Object.keys(ut[r]).forEach(function (c) { cs.push(Number(c)); }); });
    var r0 = Math.min.apply(null, rs), r1 = Math.max.apply(null, rs), c0 = Math.min.apply(null, cs), c1 = Math.max.apply(null, cs);
    if (rs.length < 2 || (r1 - r0 + 1) * (c1 - c0 + 1) > 20000) { rs.forEach(function (r) { writeRun_(t, r, ut[r]); }); return; }
    var rg = sheet_(t).getRange(r0, c0 + 1, r1 - r0 + 1, c1 - c0 + 1), v = rg.getValues(), f = rg.getNumberFormats();
    rs.forEach(function (r) { Object.keys(ut[r]).forEach(function (c) { var x = ut[r][c]; v[r - r0][c - c0] = x; f[r - r0][c - c0] = typeof x === 'string' ? '@' : '0.######'; }); });
    rg.setNumberFormats(f).setValues(v);
  });
}

function validate_(t, row, old) {
  var sc = schema_(t), r = {}, errs = [];
  sc.cols.forEach(function (c) {
    var n = c[0], ty = c[1], nullable = c[2], v = row[n];
    if (v === '' || v === undefined) v = null;
    if (v == null) { if (!nullable) errs.push('thiếu ' + n); r[n] = null; return; }
    if (ty === 'BIGINT' || ty === 'INT' || ty === 'BIT') { v = Number(v); if (!isFinite(v) || Math.floor(v) !== v) errs.push(n + ' phải là số nguyên'); if (ty === 'BIT' && v !== 0 && v !== 1) errs.push(n + ' chỉ nhận 0/1'); }
    else if (ty === 'DECIMAL') { v = Number(v); if (!isFinite(v)) errs.push(n + ' phải là số'); }
    else if (ty === 'DATE') { v = String(v).slice(0, 10); if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) errs.push(n + ' phải dạng YYYY-MM-DD'); }
    else if (ty === 'DATETIME2') { v = String(v).replace('T', ' ').slice(0, 19); if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(v)) v += ':00'; if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(v)) errs.push(n + ' phải dạng YYYY-MM-DD HH:MM:SS'); }
    else v = String(v);
    r[n] = v;
  });
  if (errs.length) throw new Error(t + ': ' + errs.join('; '));
  CHECKS[t].forEach(function (c) { var ok; try { ok = c.fn(r); } catch (e) { ok = false; } if (!ok) errs.push('vi phạm CHECK ' + c.sql); });
  [sc.pk].concat(sc.uq).forEach(function (u) {
    if (u.some(function (c) { return r[c] == null; })) return;
    var dup = rows_(t).some(function (x) { return x !== old && u.every(function (c) { return String(x[c]) === String(r[c]); }); });
    if (dup) errs.push('trùng ' + u.join('+') + ' = ' + u.map(function (c) { return r[c]; }).join('/'));
  });
  sc.fk.forEach(function (f) {
    var cols = f[0], ref = f[1], rc = f[2];
    if (cols.some(function (c) { return r[c] == null; })) return;
    if (ref === t && old == null && cols.length === 1 && String(r[cols[0]]) === String(r[rc[0]])) return;
    var ok = rows_(ref).some(function (x) { return rc.every(function (c, i) { return String(x[c]) === String(r[cols[i]]); }); });
    if (!ok) errs.push('không có ' + ref + ' với (' + rc.join(',') + ') = (' + cols.map(function (c) { return r[c]; }).join(',') + ')');
  });
  if (!errs.length) errs = errs.concat(sameProduct_(t, r));
  if (errs.length) throw new Error(t + ': ' + errs.join('; '));
  return r;
}

function sameProduct_(t, r) {
  var one = function (tb, k, v) { var f = v == null ? null : find_(tb, (function () { var o = {}; o[k] = v; return o; })(), true); return f && f.row; };
  var pAlloc = function (id) { var a = one('ALLOCATION', 'allocation_id', id); var l = a && one('REQUEST_LINE', 'request_line_id', a.request_line_id); return l && l.product_id; };
  var pLot = function (id) { var l = one('LOT', 'lot_id', id); return l && l.product_id; };
  var pBucket = function (id) { var b = one('STOCK_BUCKET', 'stock_bucket_id', id); return b && pLot(b.lot_id); };
  var pRecLine = function (id) { var l = one('RECEIPT_LINE', 'receipt_line_id', id); return l && l.product_id; };
  var pRetLine = function (id) { var l = one('RETURN_LINE', 'return_line_id', id); return l && l.product_id; };
  var pTrLine = function (id) { var l = one('TRANSFER_LINE', 'transfer_line_id', id); return l && l.product_id; };
  var e = [], same = function (a, b, msg) { if (a != null && b != null && String(a) !== String(b)) e.push(msg + ' khác mã hàng (' + a + ' ≠ ' + b + ')'); };
  if (t === 'SHIPMENT_LINE') { same(pLot(r.lot_id), pAlloc(r.allocation_id), 'lô và phân bổ'); same(pLot(r.lot_id), pTrLine(r.transfer_line_id), 'lô và dòng điều chuyển'); same(pLot(r.lot_id), pRetLine(r.supplier_return_line_id), 'lô và dòng trả NCC'); }
  if (t === 'TASK_LINE') { same(pLot(r.lot_id), pAlloc(r.allocation_id), 'lô và phân bổ'); same(pLot(r.lot_id), pRecLine(r.receipt_line_id), 'lô và dòng nhập'); }
  if (t === 'STOCK_HOLD') same(pBucket(r.stock_bucket_id), pAlloc(r.allocation_id), 'ô giữ và phân bổ');
  if (t === 'TRANSFER_RESERVATION') same(pBucket(r.stock_bucket_id), pTrLine(r.transfer_line_id), 'ô giữ và dòng điều chuyển');
  if (t === 'RETURN_RESERVATION') same(pBucket(r.stock_bucket_id), pRetLine(r.return_line_id), 'ô giữ và dòng trả');
  if (t === 'CROSS_DOCK_ASSIGNMENT') same(pRecLine(r.receipt_line_id), pAlloc(r.allocation_id), 'dòng nhập và phân bổ');
  if (t === 'STOCK_MOVE' && r.from_bucket_id != null && r.to_bucket_id != null) same(pBucket(r.from_bucket_id), pBucket(r.to_bucket_id), 'ô đi và ô đến');
  return e;
}
function schema_(t) { if (!SCHEMA[t]) throw new Error('Không có bảng ' + t); return SCHEMA[t]; }
function isFkCol_(t, c) { return SCHEMA[t].fk.some(function (f) { return f[0].indexOf(c) >= 0; }); }
var _REFD = null;
function REFD_() {
  if (_REFD) return _REFD; _REFD = {};
  for (var t in SCHEMA) SCHEMA[t].fk.forEach(function (f) { f[2].forEach(function (c) { if (SCHEMA[f[1]].pk.indexOf(c) < 0) (_REFD[f[1]] = _REFD[f[1]] || []).push(c); }); });
  return _REFD;
}

function sheet_(t) {
  var sh = getDatabase_().getSheetByName(t);
  if (!sh) throw new Error('Thiếu trang tính ' + t);
  return sh;
}
function header_(t) { return SCHEMA[t].cols.map(function (c) { return c[0]; }); }
function rows_(t) {
  if (RC[t]) return RC[t];
  schema_(t);
  var sh = sheet_(t), all = sh.getDataRange().getValues(), h = (all[0] || []).map(String);
  var exp = header_(t);

  if(t==='DELIVERY_LINE'&&exp[0]==='delivery_receipt__id'&&h[0]==='delivery_receipt_id')h[0]=exp[0];
  if (h.slice(0, exp.length).join('|') !== exp.join('|')) throw new Error('Dòng tiêu đề trang ' + t + ' không khớp ERD');
  RC[t] = all.length < 2 ? [] : all.slice(1).map(function (v, i) {
    var o = { __i: i + 2 }; exp.forEach(function (c, j) { o[c] = v[j] instanceof Date ? fmt_(v[j]) : (v[j] === '' ? null : v[j]); }); return o;
  });
  return RC[t];
}
function find_(t, key, soft) {
  if (!key || !Object.keys(key).length) throw new Error('Thiếu khoá tìm kiếm');
  var rs = rows_(t);
  for (var i = 0; i < rs.length; i++) {
    var ok = true; for (var k in key) if (String(rs[i][k]) !== String(key[k])) { ok = false; break; }
    if (ok) return { row: rs[i] };
  }
  if (soft) return null;
  throw new Error('Không tìm thấy ' + t + ' ' + JSON.stringify(key));
}
function nextId_(t, col) { return rows_(t).reduce(function (m, r) { return Math.max(m, Number(r[col]) || 0); }, 0) + 1; }
function pick_(o, ks) { var r = {}; ks.forEach(function (k) { r[k] = o[k]; }); return r; }
function out1_(t, r) { if (!r) return r; var o = {}; for (var k in r) if (k !== '__i' && (HIDDEN_COLS[t] || []).indexOf(k) < 0) o[k] = r[k]; return o; }

function logChange_(t, action, key, ses, before, after) {
  PENDING.push({ kind: 'change', t: t, action: action, key: key, by: ses.user.login });
  audit_(ses.user.user_id, action.toUpperCase(), t, JSON.stringify(key), 'SUCCESS', before, after, t === 'DOCUMENT' ? key.document_id : (after && after.document_id));
}
function audit_(userId, action, kind, key, result, before, after, docId) {
  PENDING.push({ kind: 'audit', row: { actor_user_id: userId, document_id: docId || null, occurred_at: now_(), action: action, resource_kind: kind,
    resource_key: String(key).slice(0, 250), before_json: before ? JSON.stringify(before) : null, after_json: after ? JSON.stringify(out1_(kind, after)) : null, result: result } });
}
function flushLogs_() {
  var p = PENDING; PENDING = [];
  if (!p.length) return;
  var ss = getDatabase_(), lg = ss.getSheetByName(LOG_SHEET), ms = Date.now(), seq = 0;
  if (lg && lg.getLastRow() > 1) ms = Math.max(ms, Number(lg.getRange(lg.getLastRow(), 1).getValues()[0][0]) + 1);
  var aud = [], lines = [];
  p.forEach(function (x) {
    if (x.kind === 'audit') {
      if (x.row.document_id != null && !find_('DOCUMENT', { document_id: x.row.document_id }, true)) x.row.document_id = null;
      aud.push(x.row);
    } else lines.push([ms + seq++, x.t, x.action, JSON.stringify(x.key), x.by]);
  });
  if (aud.length) sysInsertMany_('AUDIT_EVENT', aud);
  if (lines.length) {
    if (!lg) { lg = ss.insertSheet(LOG_SHEET); lg.getRange(1, 1, 1, 5).setValues([['at_ms', 'table', 'action', 'key', 'by']]); lg.hideSheet(); }
    lg.getRange(lg.getLastRow() + 1, 1, lines.length, 5).setValues(lines);
    var cc = CacheService.getScriptCache();
    try { cc.put('chg_last', String(lines[lines.length - 1][0]), 21600); } catch (e) { try { cc.remove('chg_last'); } catch (x) {} }
  }
}

function newSecret_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function fmt_(d) { return Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss'); }

var SIM_OFF_ = null;
function simOff_() {
  if (SIM_OFF_ == null) { var v = PropertiesService.getScriptProperties().getProperty('SIM_OFFSET_MS'); SIM_OFF_ = v ? Number(v) || 0 : 0; }
  return SIM_OFF_;
}
function now_() { return fmt_(new Date(Date.now() + simOff_())); }
function datDongHoMoPhong() {
  var anchor=PropertiesService.getScriptProperties().getProperty('DATA_ANCHOR');
  if(anchor&&anchor!=='2026-11-29')throw new Error('Dữ liệu đã dời ngày. Hãy dùng giờ thật.');
  var start = Date.UTC(2026, 10, 29, 3, 45, 0);
  PropertiesService.getScriptProperties().setProperty('SIM_OFFSET_MS', String(start - Date.now())); SIM_OFF_ = null;
  console.log('Đồng hồ mô phỏng bắt đầu từ ' + now_());
}
function dungDongHoThat() { PropertiesService.getScriptProperties().deleteProperty('SIM_OFFSET_MS'); SIM_OFF_ = null; console.log('Dùng giờ thật: ' + now_()); }

function kiemTraCauTruc() {
  RC = {}; var bad = [], n = 0;
  Object.keys(SCHEMA).forEach(function (t) {
    try {
      rows_(t).forEach(function (r) { n++; try { var o = {}; for (var c in r) if (c !== '__i') o[c] = r[c]; validate_(t, o, r); } catch (e) { bad.push(String(e.message)); } });
    } catch (e) { bad.push(String(e.message)); }
  });
  Logger.log(bad.length ? 'LỖI (' + bad.length + '):\n' + bad.slice(0, 50).join('\n') : 'OK – ' + Object.keys(SCHEMA).length + ' bảng, ' + n + ' dòng hợp lệ theo ERD');
}

function doiMocDuLieuVeHomNay() {
  if(simOff_())throw new Error('Đang mô phỏng. Hãy chạy dungDongHoThat trước.');
  var props = PropertiesService.getScriptProperties();
  var anchor = props.getProperty('DATA_ANCHOR') || '2026-11-29';
  var a = new Date(anchor + 'T00:00:00Z'), today = new Date(Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd') + 'T00:00:00Z');
  var days = Math.floor((today - a) / 86400000 / 7) * 7;
  if(days>0 && a.getTime()+days*86400000===today.getTime() && authNow_().slice(11)<'10:45:00')days-=7;
  if (!days) { Logger.log('Dữ liệu đã ở tuần hiện tại'); return; }
  RC = {};
  Object.keys(SCHEMA).forEach(function (t) {
    if(['USER_SESSION','USER_ACCOUNT','ACCOUNT_TOKEN','EMAIL_CHANGE','AUDIT_EVENT'].indexOf(t)>=0)return;
    var sh = sheet_(t), n = sh.getLastRow() - 1; if (n < 1) return;
    SCHEMA[t].cols.forEach(function (c, j) {
      var rg = sh.getRange(2, j + 1, n, 1), v = rg.getValues();
      if (c[1] === 'NVARCHAR') {
        var changed = false;
        var tx = v.map(function (x) {
          if (typeof x[0] !== 'string' || !/\d{4}-\d{2}-\d{2}/.test(x[0])) return [x[0]];
          changed = true;
          return [x[0].replace(/(\d{4}-\d{2}-\d{2})/g, function (m) { var d = new Date(m + 'T00:00:00Z'); if (isNaN(d)) return m; d.setUTCDate(d.getUTCDate() + days); return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd'); })];
        });
        if (changed) rg.setNumberFormat('@').setValues(tx);
        return;
      }
      if (c[1] !== 'DATE' && c[1] !== 'DATETIME2') return;
      var out = v.map(function (x) {
        var s = x[0] instanceof Date ? fmt_(x[0]) : String(x[0]);
        if (!/^\d{4}-\d{2}-\d{2}/.test(s)) return [x[0]];
        var d = new Date(s.slice(0, 10) + 'T' + (s.length > 10 ? s.slice(11, 19) : '00:00:00') + 'Z');
        d.setUTCDate(d.getUTCDate() + days);
        return [Utilities.formatDate(d, 'UTC', c[1] === 'DATE' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss')];
      });
      rg.setNumberFormat('@').setValues(out);
    });
  });
  var na = new Date(a.getTime() + days * 86400000);
  props.setProperty('DATA_ANCHOR', Utilities.formatDate(na, 'UTC', 'yyyy-MM-dd'));
  Logger.log('Đã dời ' + days + ' ngày. "Hôm nay" của kịch bản giờ là ' + Utilities.formatDate(na, 'UTC', 'dd/MM/yyyy'));
}

var FAHASA_DB_ = null;
function getDatabase_(){
  if (!FAHASA_DB_) {
    var id = String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '').trim();
    FAHASA_DB_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
    if (!FAHASA_DB_) throw new Error('Hãy đặt SPREADSHEET_ID trong Script Properties của dự án.');
  }
  return FAHASA_DB_;
}
function testDatabaseConnection(){
  var ss = getDatabase_();
  Logger.log('Database: ' + ss.getName() + ' | ID: ' + ss.getId());
  ['PRODUCT','USER_ACCOUNT','DOCUMENT','STOCK_MOVE','DELIVERY_LINE'].forEach(function(t){
    Logger.log(t + ': ' + (ss.getSheetByName(t).getLastRow()-1));
  });
}

function branchView_(ses){
 var ids={},owns=function(id){return ses.scope.indexOf(Number(id))>=0};
 function mark(k,id){if(id!=null)(ids[k]||(ids[k]={}))[id]=true}
 function has(k,id){return id!=null && !!ids[k] && ids[k][id]===true}
 function each(t,f){rows_(t).forEach(f)}
 each('SUPPLY_REQUEST',r=>{if(owns(r.branch_id))mark('doc',r.supply_request_id)});
 each('REQUEST_LINE',r=>{if(has('doc',r.supply_request_id))mark('line',r.request_line_id)});
 each('TRANSFER_ORDER',r=>{if(owns(r.source_facility_id)||owns(r.destination_id))mark('doc',r.transfer_order_id)});
 each('TRANSFER_LINE',r=>{if(has('doc',r.transfer_id))mark('tl',r.transfer_line_id)});
 each('RETURN_ORDER',r=>{if(owns(r.source_facility_id))mark('doc',r.return_order_id)});
 each('SHIPMENT',r=>{if(owns(r.destination_id))mark('ship',r.shipment_id)});
 each('SHIPMENT_LINE',r=>{if(has('tl',r.transfer_line_id))mark('ship',r.shipment_id)});
 each('RECEIPT',r=>{if(has('doc',r.transfer_id)||has('doc',r.return_order_id))mark('doc',r.receipt_id)});
 each('TRIP_STOP',r=>{if(owns(r.facility_id)){mark('stop',r.trip_stop_id);mark('trip',r.trip_id)}});
 each('TRIP',r=>{if(has('trip',r.trip_id)){mark('driver',r.driver_id);mark('vehicle',r.vehicle_id)}});
 each('DELIVERY_RECEIPT',r=>{if(has('stop',r.stop_id)&&has('ship',r.shipment_id))mark('dr',r.delivery_receipt_id)});
 each('PACKAGE',r=>{if(has('ship',r.shipment_id))mark('pkg',r.package_id)});
 each('SHIPMENT_LINE',r=>{if(has('ship',r.shipment_id)){mark('sl',r.shipment_line_id);mark('lot',r.lot_id)}});
 var shared='PRODUCT CATEGORY PRODUCT_UOM BOOK_DETAIL FACILITY ROLE RULE_ITEM AFFINITY_RULE'.split(' ');
 var cols={DOCUMENT:'doc document_id',APPROVAL:'doc document_id',SUPPLY_REQUEST:'doc supply_request_id',REQUEST_LINE:'doc supply_request_id',ALLOCATION:'line request_line_id',TRANSFER_ORDER:'doc transfer_order_id',TRANSFER_LINE:'doc transfer_id',RETURN_ORDER:'doc return_order_id',RETURN_LINE:'doc return_order_id',RECEIPT:'doc receipt_id',RECEIPT_LINE:'doc receipt_id',SHIPMENT:'ship shipment_id',SHIPMENT_LINE:'ship shipment_id',PACKAGE:'ship shipment_id',TRIP_STOP:'stop trip_stop_id',TRIP:'trip trip_id',DRIVER:'driver driver_id',VEHICLE:'vehicle vehicle_id',DELIVERY_RECEIPT:'dr delivery_receipt_id',LOT:'lot lot_id'};
 return function(t,r){
  if(shared.indexOf(t)>=0)return true;
  if(t==='USER_SCOPE'||t==='USER_ACCOUNT'||t==='CHAT_SESSION'||t==='CHAT_FEEDBACK')return r.user_id==ses.user.user_id;
  if(t==='DOCUMENT'||t==='APPROVAL')return has('doc',r.document_id)||has('ship',r.document_id);
  if(t==='DELIVERY_LINE')return has('dr',r.delivery_receipt__id)&&has('sl',r.shipment_line_id);
  if(t==='PACKAGE_LINE')return has('pkg',r.package_id)&&has('sl',r.shipment_line_id);
  if(t==='STOP_SHIPMENT')return has('stop',r.trip_stop_id)&&has('ship',r.shipment_id);
  if(cols[t]){var x=cols[t].split(' ');return has(x[0],r[x[1]])}
  return !!SCOPE_COL[t]&&owns(r[SCOPE_COL[t]]);
 };
}
function publicAvailability_(){
 BAL=null;
 var out={},lots={},bins={},held={},b=bal_();
 rows_('LOT').forEach(r=>lots[r.lot_id]=r.product_id);
 rows_('LOCATION').forEach(r=>{if(r.kind==='BIN'&&r.facility_id==wh_().facility_id)bins[r.location_id]=true});
 rows_('STOCK_HOLD').forEach(r=>{if(r.status==='ACTIVE')held[r.stock_bucket_id]=(held[r.stock_bucket_id]||0)+Number(r.base_qty)-Number(r.consumed_qty)-Number(r.released_qty)});
 rows_('STOCK_BUCKET').forEach(r=>{var p=lots[r.lot_id],k=r.stock_bucket_id;if(p&&bins[r.location_id]&&r.condition==='GOOD')out[p]=(out[p]||0)+Math.max(0,(b[k]||0)-(held[k]||0))});
 return out;
}

function checkAccessStamp_(ses,req){
 if(!req.accessStamp)return;
 var stamp=JSON.stringify([ses.role,ses.scope.slice().sort(),ses.perms.slice().sort()]);
 if(stamp!==req.accessStamp)throw new Error('Phiên đã hết hạn do thay đổi quyền. Vui lòng đăng nhập lại.');
}
