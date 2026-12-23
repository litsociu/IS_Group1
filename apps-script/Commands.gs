var CMD = {};

function runCmd_(ses, name, p) {
  var c = typeof name==='string'&&Object.prototype.hasOwnProperty.call(CMD,name)&&CMD[name];
  if (!c) throw new Error('Lệnh không tồn tại: ' + name);

  if (c.perm && !c.perm.some(function (x) { return ses.perms.indexOf(x) >= 0; }))
    throw new Error('Vai trò của bạn không được thực hiện thao tác này');
  if (c.roles && c.roles.indexOf(ses.role) < 0) throw new Error('Vai trò của bạn không được thực hiện thao tác này');

  var rid = p && p._rid ? String(p._rid).slice(0, 64) : null, prev = rid ? ridGet_(rid) : null;
  if (prev) {
    if (prev.user != ses.user.user_id || prev.cmd !== name) throw new Error('Mã thao tác không hợp lệ');
    return { ok: true, result: prev.result, touched: prev.touched || [], replay: true };
  }
  BAL=null;expireAndPublish_();
  var released=Object.keys(TOUCH);
  TOUCH={}; PENDING=[]; TXU = []; WB = {};
  try {
    guardInput_(name,p,ses);
    BAL=null;
    var r = c.fn(ses, p) || {};
    wbFlush_();
    var msg = r.msg || name;
    Object.keys(TOUCH).forEach(function (t) { PENDING.push({ kind: 'change', t: t, action: 'cmd', key: { cmd: name }, by: ses.user.login }); });
    audit_(ses.user.user_id, name, 'COMMAND', r.code || '', 'SUCCESS', null, { msg: msg }, r.docId);
    flushLogs_();
    var touched = Array.from(new Set(released.concat(Object.keys(TOUCH))));
    SpreadsheetApp.flush();
    if (rid) ridPut_(rid, ses.user.user_id, name, r, touched);
    TXU = null;
    return { ok: true, result: r, touched: touched };
  } catch (err) {
    WB = null;
    var u = TXU || []; TXU = null; PENDING = [];
    var bad = 0;
    u.reverse().forEach(function (f) { try { f(); } catch (e) { bad++; console.error('Hoàn tác lỗi: ' + e); } });
    if (bad) { try { audit_(ses.user.user_id, name, 'COMMAND', '', 'ROLLBACK_INCOMPLETE', null, { error: String(err.message || err), failed_undo: bad }, null); flushLogs_(); } catch (e) {} }
    throw err;
  }
}

var RID_SHEET = '_REQ_LOG';
function ridSheet_() {
  var ss = getDatabase_(), sh = ss.getSheetByName(RID_SHEET);
  if (!sh) { sh = ss.insertSheet(RID_SHEET); sh.getRange(1, 1, 1, 5).setValues([['rid', 'user_id', 'cmd', 'at', 'result']]); sh.hideSheet(); }
  return sh;
}
function ridGet_(rid) {
  var sh = ridSheet_(), n = sh.getLastRow(); if (n < 2) return null;
  var from = Math.max(2, n - 1999), v = sh.getRange(from, 1, n - from + 1, 5).getValues();
  for (var i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === rid) { var o = JSON.parse(v[i][4] || '{}'); return { user: v[i][1], cmd: v[i][2], result: o.r || o, touched: o.t || [] }; }
  return null;
}
function ridPut_(rid, uid, cmd, r, touched) { ridSheet_().appendRow([rid, uid, cmd, now_(), JSON.stringify({ r: r, t: touched || [] })]); }

function q1_(t, key, msg) { var f = find_(t, key, true); if (!f && msg) throw new Error(msg); return f ? f.row : null; }
function all_(t, w) { return rows_(t).filter(function (r) { for (var k in w) if (String(r[k]) !== String(w[k])) return false; return true; }); }
function upd_(t, row, ch) { return sysUpdate_(t, { row: row }, ch); }
function ins_(t, row) { return sysInsert_(t, row); }
function addMin_(s, m) { var d = new Date(s.replace(' ', 'T') + 'Z'); d.setUTCMinutes(d.getUTCMinutes() + m); return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return now_().slice(0, 10); }
function prod_(sku) { return q1_('PRODUCT', { sku: sku }, 'Không có mã hàng ' + sku); }
function fac_(code) { return q1_('FACILITY', { code: code }, 'Không có điểm ' + code); }
function facById_(id) { return q1_('FACILITY', { facility_id: id }); }
function facByName_(name) { return q1_('FACILITY', { name: name }, 'Không có chi nhánh ' + name); }
function wh_() { return rows_('FACILITY').filter(function (f) { return f.kind === 'WAREHOUSE'; })[0]; }
function loc_(fac, code) { return q1_('LOCATION', { facility_id: fac, code: code }); }
function doc_(code) { return q1_('DOCUMENT', { code: code }, 'Không có chứng từ ' + code); }
function userByRole_(code) {
  var r = q1_('ROLE', { code: code });
  return r && rows_('USER_ACCOUNT').filter(function (u) { return u.role_id == r.role_id && u.account_state === 'ACTIVE'; })[0];
}
function myBranch_(ses) {
  var b = ses.scope.map(facById_).filter(function (f) { return f && f.kind === 'BRANCH'; })[0];
  if (!b) throw new Error('Tài khoản chưa được gán chi nhánh');
  return b;
}
function inScope_(ses, facId) {
  if (ses.role === 'QLK' || ses.role === 'CNTT') return;
  if (ses.scope.indexOf(Number(facId)) < 0) throw new Error('Chứng từ ngoài phạm vi chi nhánh của bạn');
}
function nextCode_(prefix, width) {
  var re = new RegExp('^' + prefix.replace(/[-]/g, '\\-') + '(\\d+)$'), n = 0;
  rows_('DOCUMENT').forEach(function (d) { var m = String(d.code).match(re); if (m) n = Math.max(n, Number(m[1])); });
  return prefix + ('000000' + (n + 1)).slice(-(width || String(n + 1).length));
}
function freeCode_(code, prefix) { return q1_('DOCUMENT', { code: code }) ? nextCode_(prefix, 4) : code; }
function newDoc_(ses, kind, code, facId, status, ext) {
  return ins_('DOCUMENT', { code: code, kind: kind, facility_id: facId, created_by_user_id: ses.user.user_id, created_at: now_(), status: status,
    version: 1, external_reference: ext || null, updated_at: null });
}
function setDoc_(d, status) { upd_('DOCUMENT', d, { status: status, updated_at: now_(), version: Number(d.version || 1) + 1 }); }
function approval_(ses, docId, action, reason) { ins_('APPROVAL', { document_id: docId, actor_id: ses.user.user_id, action: action, decided_at: now_(), reason: reason || null }); }
function key_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

var BAL = null;
function bal_() {
  if (BAL) return BAL;
  BAL = {};
  rows_('STOCK_MOVE').forEach(function (m) {
    if (m.from_bucket_id != null) BAL[m.from_bucket_id] = (BAL[m.from_bucket_id] || 0) - Number(m.base_qty);
    if (m.to_bucket_id != null) BAL[m.to_bucket_id] = (BAL[m.to_bucket_id] || 0) + Number(m.base_qty);
  });
  return BAL;
}
function held_(b) {
  return all_('STOCK_HOLD', { stock_bucket_id: b, status: 'ACTIVE' }).reduce(function (s, h) { return s + Number(h.base_qty) - Number(h.consumed_qty) - Number(h.released_qty); }, 0);
}
function bucket_(locId, lotId, cond) {
  var b = q1_('STOCK_BUCKET', { location_id: locId, lot_id: lotId, condition: cond || 'GOOD' });
  return b || ins_('STOCK_BUCKET', { location_id: locId, lot_id: lotId, condition: cond || 'GOOD' });
}
function move_(ses, docId, qty, from, to, ex) {
  qty = Number(qty); if (!(qty > 0)) return null;
  var B = bal_();
  if (from != null && (B[from] || 0) < qty) throw new Error('Không đủ tồn tại ô nguồn (còn ' + (B[from] || 0) + ', cần ' + qty + ')');
  var m = ins_('STOCK_MOVE', { document_id: docId, receipt_line_id: (ex || {}).rl || null, from_bucket_id: from, to_bucket_id: to, base_qty: qty,
    posted_by: ses.user.user_id, posted_at: now_(), idempotency_key: 'MV-' + key_(), task_execution_id: (ex || {}).te || null,
    shipment_line_id: (ex || {}).sl || null, adjustment_line_id: (ex || {}).al || null });
  if (from != null) B[from] = (B[from] || 0) - qty;
  if (to != null) B[to] = (B[to] || 0) + qty;
  return m;
}
function alloc_(requestLineId) {
  return all_('ALLOCATION', { request_line_id: requestLineId }).filter(function (a) { return a.status !== 'EXPIRED'; }).pop() || null;
}

function expireHolds_(ses) {
  var t = now_(), reqs = {}, byAl = {};
  rows_('STOCK_HOLD').filter(function (h) { return h.status === 'ACTIVE' && h.expires_at && String(h.expires_at) < t; })
    .forEach(function (h) { byAl[h.allocation_id] = 1; });

  Object.keys(byAl).forEach(function (alId) {
    var al = q1_('ALLOCATION', { allocation_id: alId }); if (!al || al.status === 'EXPIRED') return;
    var hs = all_('STOCK_HOLD', { allocation_id: alId }), act = hs.filter(function (h) { return h.status === 'ACTIVE'; });
    var busy = hs.some(function (h) {
      return Number(h.consumed_qty) > 0 || all_('TASK_LINE', { stock_hold_id: h.stock_hold_id }).some(function (tl) {
        var tk = q1_('TASK', { task_id: tl.task_id }); return tl.actual_qty != null || (tk && ['IN_PROGRESS', 'DONE'].indexOf(tk.status) >= 0); });
    }) || all_('CROSS_DOCK_ASSIGNMENT', { allocation_id: alId }).some(function (c) { return c.status === 'COMPLETED'; });

    if (busy || act.some(function(h){return !h.expires_at || String(h.expires_at)>=t;})) return;
    var rest = 0;
    act.forEach(function (h) {
      var r = Number(h.base_qty) - Number(h.consumed_qty) - Number(h.released_qty); rest += r;
      upd_('STOCK_HOLD', h, { status: 'EXPIRED', released_qty: Number(h.released_qty) + r });
      all_('TASK_LINE', { stock_hold_id: h.stock_hold_id }).forEach(function (tl) { var tk = q1_('TASK', { task_id: tl.task_id });
        if (tk && ['ASSIGNED', 'OPEN'].indexOf(tk.status) >= 0) upd_('TASK', tk, { status: 'CANCELLED', row_version: Number(tk.row_version || 1) + 1 }); });
    });
    upd_('ALLOCATION', al, { status: 'EXPIRED' });
    var rl = q1_('REQUEST_LINE', { request_line_id: al.request_line_id }); if (rl) reqs[rl.supply_request_id] = (reqs[rl.supply_request_id] || 0) + rest;
  });
  Object.keys(reqs).forEach(function (id) {
    var d = q1_('DOCUMENT', { document_id: id }); if (!d || d.status !== 'APPROVED') return;
    var live = all_('REQUEST_LINE', { supply_request_id: id }).some(function (l) { return alloc_(l.request_line_id); });
    if (live) return;
    setDoc_(d, 'SUBMITTED');
    ins_('APPROVAL', { document_id: d.document_id, actor_id: ses.user.user_id, action: 'HOLD_EXPIRED', decided_at: t, reason: 'Hết hạn giữ hàng 72 giờ, đã nhả ' + reqs[id] + ' đơn vị – cần duyệt lại' });
    ins_('ALERT', { document_id: d.document_id, stock_bucket_id: null, owner_user_id: userByRole_('QLK').user_id, trip_id: null, type: 'HOLD_EXPIRED', dedup_key: 'HOLD:' + d.code + ':' + t,
      severity: 'MEDIUM', opened_at: t, closed_at: null, status: 'OPEN', due_at: addMin_(t, 24 * 60), reason: d.code + ': hết hạn giữ hàng, đã trả ' + reqs[id] + ' đơn vị về tồn khả dụng – duyệt lại nếu còn cần', resolution: null });
  });
  return Object.keys(reqs).length;
}

function expireAndPublish_(){
  TXU=[];WB={};
  try{
    var n=expireHolds_({user:userByRole_('QLK'),role:'QLK',perms:[]});
    wbFlush_();
    Object.keys(TOUCH).forEach(function(t){
      PENDING.push({kind:'change',t:t,action:'cmd',key:{cmd:'expire_holds'},by:'he-thong'});
    });
    flushLogs_();
    if(TXU.length)SpreadsheetApp.flush();
    return {ok:true,requests:n};
  }catch(e){
    PENDING=[];WB=null;
    var undo=TXU; TXU=null;
    undo.reverse().forEach(function(f){try{f()}catch(err){console.error('Hoàn tác hết hạn: '+err)}});
    throw e;
  }finally{TXU=null;}
}
function xuLyHetHanGiuHang(){
  return locked_(function(){RC={}; PENDING=[]; TOUCH={};return expireAndPublish_()});
}
function binsOf_(productId) {
  var W = wh_(), B = bal_(), lots = {};
  all_('LOT', { product_id: productId }).forEach(function (l) { lots[l.lot_id] = l; });
  return rows_('STOCK_BUCKET').filter(function (b) {
    if (!lots[b.lot_id] || b.condition !== 'GOOD') return false;
    var l = q1_('LOCATION', { location_id: b.location_id }); return l && l.facility_id == W.facility_id && l.kind === 'BIN';
  }).map(function (b) { return { b: b, lot: lots[b.lot_id], qty: B[b.stock_bucket_id] || 0 }; });
}
function mainBin_(productId) {
  var c = binsOf_(productId).sort(function (a, b) { return b.qty - a.qty; })[0];
  if (c) return q1_('LOCATION', { location_id: c.b.location_id });
  throw new Error('Mã hàng chưa có vị trí chứa trong kho');
}

function uomOf_(productId) {
  var p = q1_('PRODUCT', { product_id: productId }) || {}, u = q1_('PRODUCT_UOM', { product_id: productId, uom_id: p.base_uom_id }) || {};
  return { kg: Number(u.weight_kg) || 0, m3: Number(u.volume_m3) || 0 };
}
function binLoads_() {
  var W = wh_(), B = bal_(), loc = {}, lot = {}, uom = {}, out = {};
  rows_('LOCATION').forEach(function (l) { if (l.facility_id == W.facility_id && l.kind === 'BIN' && Number(l.active) !== 0) { loc[l.location_id] = l; out[l.location_id] = { l: l, kg: 0, m3: 0, pids: {} }; } });
  rows_('LOT').forEach(function (l) { lot[l.lot_id] = l; });
  rows_('STOCK_BUCKET').forEach(function (b) {
    var o = out[b.location_id], q = B[b.stock_bucket_id] || 0, lt = lot[b.lot_id]; if (!o || !lt || q <= 0) return;
    var u = uom[lt.product_id] || (uom[lt.product_id] = uomOf_(lt.product_id));
    o.kg += q * u.kg; o.m3 += q * u.m3; o.pids[lt.product_id] = (o.pids[lt.product_id] || 0) + q;
  });
  return out;
}
function peakPlanCfg_() { var c = cfg_('kho.ke_hoach_cao_diem', null); return c && !c.off && c.res ? c : null; }
function fitUnits_(o, u) {
  var a = u.kg > 0 && Number(o.l.max_kg) > 0 ? (Number(o.l.max_kg) - o.kg) / u.kg : Infinity,
      b = u.m3 > 0 && Number(o.l.capacity_m3) > 0 ? (Number(o.l.capacity_m3) - o.m3) / u.m3 : Infinity;
  var n = Math.min(a, b); return n === Infinity ? Infinity : Math.max(0, Math.floor(n + 1e-9));
}
function rackKey_(code) { var m = String(code).match(/^([A-Z])(\d+)-(\d+)$/); return m ? { z: m[1], r: Number(m[2]), s: Number(m[3]) } : { z: String(code)[0], r: 99, s: 99 }; }

function putPlan_(productId, qty) {
  var main = mainBin_(productId), mk = rackKey_(main.code), u = uomOf_(productId), loads = binLoads_(), plan = peakPlanCfg_(), res = (plan && plan.res) || {};
  var sku = (q1_('PRODUCT', { product_id: productId }) || {}).sku, used = {}, parts = [], left = Number(qty);
  var mine = Object.keys(loads).map(function (k) { return loads[k]; }).filter(function (o) { return o.pids[productId] > 0 || o.l.location_id == main.location_id; })
    .sort(function (a, b) { return (b.l.location_id == main.location_id) - (a.l.location_id == main.location_id) || (b.pids[productId] || 0) - (a.pids[productId] || 0); });
  var resv = Object.keys(loads).map(function (k) { return loads[k]; }).filter(function (o) { return res[o.l.code] === sku; });
  var near = function (o) { var k = rackKey_(o.l.code); return Math.abs(k.r - mk.r) * 100 + Math.abs(k.s - mk.s); };
  var empty = Object.keys(loads).map(function (k) { return loads[k]; }).filter(function (o) {
    return rackKey_(o.l.code).z === mk.z && !Object.keys(o.pids).length && !res[o.l.code];
  }).sort(function (a, b) { return near(a) - near(b); });
  mine.concat(resv, empty).forEach(function (o) {
    if (left <= 0 || used[o.l.location_id]) return; used[o.l.location_id] = 1;
    if (Object.keys(o.pids).some(function (p) { return p != productId && o.pids[p] > 0; })) return;
    var n = Math.min(left, fitUnits_(o, u)); if (n > 0) { parts.push({ loc: o.l, q: n, why: o.pids[productId] > 0 || o.l.location_id == main.location_id ? 'own' : res[o.l.code] ? 'reserved' : 'empty' }); left -= n; }
  });
  if (left > 0) { var p0 = parts.filter(function (x) { return x.loc.location_id == main.location_id; })[0]; if (p0) p0.q += left; else parts.unshift({ loc: main, q: left, why: 'own' }); }
  return { parts: parts, over: left > 0 ? left : 0, zone: mk.z };
}
function putMsg_(sku, pp) {
  var t = pp.parts.map(function (x) { return x.loc.code + ' (' + x.q + (x.why === 'reserved' ? ', ô giữ mùa cao điểm' : x.why === 'empty' ? ', ô trống cùng dãy' : '') + ')'; }).join(', ');
  return ' · cất ' + sku + ' vào ' + t + (pp.over ? ' · CẢNH BÁO: dãy ' + pp.zone + ' hết chỗ, ' + pp.over + ' đơn vị vượt sức chứa ô chính – cần lập kế hoạch giữ ô' : '');
}
function oldestLot_(productId) {
  var l = all_('LOT', { product_id: productId }).sort(function (a, b) { return a.lot_id - b.lot_id; })[0];
  if (!l) throw new Error('Mã hàng chưa có lô nào');
  return l;
}
function staging_() { var W = wh_(); return rows_('LOCATION').filter(function (l) { return l.facility_id == W.facility_id && l.kind === 'STAGING'; })[0]; }
function kindLoc_(kind) { var W = wh_(); return rows_('LOCATION').filter(function (l) { return l.facility_id == W.facility_id && l.kind === kind; })[0]; }
function baseUom_(p) { return p.base_uom_id; }

CMD.create_request = { perm: ['REQ_CREATE'], fn: function (ses, p) {
  var br = myBranch_(ses), lines = (p.lines || []).filter(function (l) { return Number(l.q) > 0; });
  if (!lines.length) throw new Error('Yêu cầu cần ít nhất một mặt hàng');
  var seen = {}; lines.forEach(function (l) { if (seen[l.sku]) throw new Error('Mã ' + l.sku + ' bị lặp, hãy gộp số lượng'); seen[l.sku] = 1; });
  var code = nextCode_('YC-', 4), d = newDoc_(ses, 'SUPPLY_REQUEST', code, br.facility_id, 'SUBMITTED', p.note ? String(p.note).slice(0, 250) : null);
  ins_('SUPPLY_REQUEST', { supply_request_id: d.document_id, branch_id: br.facility_id, requested_by_user_id: ses.user.user_id,
    needed_at: p.needed || addMin_(now_(), 2 * 24 * 60), priority: Number(p.priority || 2) });
  lines.forEach(function (l, i) {
    var pr = prod_(l.sku);
    ins_('REQUEST_LINE', { supply_request_id: d.document_id, product_id: pr.product_id, uom_id: baseUom_(pr), requested_qty: Number(l.q), approved_qty: 0, line_no: i + 1, cancelled_qty: 0 });
  });
  return { code: code, docId: d.document_id, msg: br.name + ' gửi yêu cầu cấp hàng ' + code };
} };

CMD.cancel_request = { perm: ['REQ_CREATE'], fn: function (ses, p) {
  var d = doc_(p.code); inScope_(ses, d.facility_id);
  if (d.status !== 'SUBMITTED') throw new Error('Chỉ huỷ được yêu cầu đang chờ duyệt');
  setDoc_(d, 'CANCELLED');
  all_('REQUEST_LINE', { supply_request_id: d.document_id }).forEach(function (l) { upd_('REQUEST_LINE', l, { cancelled_qty: l.requested_qty }); });
  approval_(ses, d.document_id, 'CANCEL', p.reason || 'Chi nhánh huỷ yêu cầu');
  return { code: p.code, docId: d.document_id, msg: facById_(d.facility_id).name + ' huỷ yêu cầu ' + p.code };
} };

CMD.approve_request = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var d = doc_(p.code);
  if (d.status !== 'SUBMITTED') throw new Error('Yêu cầu không còn ở trạng thái chờ duyệt');
  var want = {}; (p.lines || []).forEach(function (l) { want[l.sku] = Math.max(0, Number(l.a) || 0); });
  var tot = 0, task = null;
  all_('REQUEST_LINE', { supply_request_id: d.document_id }).forEach(function (l) {
    var pr = q1_('PRODUCT', { product_id: l.product_id }), a = Math.min(want[pr.sku] || 0, Number(l.requested_qty));
    if(want[pr.sku]>Number(l.requested_qty))throw new Error('Số duyệt vượt số đề nghị');
    upd_('REQUEST_LINE', l, { approved_qty: a });
    if (!a) return;
    var al = ins_('ALLOCATION', { request_line_id: l.request_line_id, approved_by_user_id: ses.user.user_id, approved_at: now_(), base_qty: a, status: 'RESERVED' });
    var need = a;
    binsOf_(pr.product_id).sort(function (x, y) { return String(x.lot.received_at) < String(y.lot.received_at) ? -1 : String(x.lot.received_at) > String(y.lot.received_at) ? 1 : x.lot.lot_id - y.lot.lot_id; }).forEach(function (c) {
      if (!need) return;
      var free = c.qty - held_(c.b.stock_bucket_id), t = Math.min(need, free);
      if (t <= 0) return;
      var hd = ins_('STOCK_HOLD', { allocation_id: al.allocation_id, stock_bucket_id: c.b.stock_bucket_id, base_qty: t, status: 'ACTIVE',
        expires_at: addMin_(now_(), 72 * 60), consumed_qty: 0, released_qty: 0 });
      if (!task) task = ins_('TASK', { kind: 'PICK', assigned_to_user_id: null, pick_batch_id: null, due_at: addMin_(now_(), 24 * 60), document_id: d.document_id,
        status: 'ASSIGNED', approved_by_user__id: null, created_by_user_id: ses.user.user_id, created_at: now_(), row_version: 1 });
      ins_('TASK_LINE', { task_id: task.task_id, allocation_id: al.allocation_id, stock_hold_id: hd.stock_hold_id, lot_id: c.lot.lot_id,
        from_location_id: c.b.location_id, to_location_id: staging_().location_id, planned_qty: t, actual_qty: null, receipt_line_id: null,
        completed_at: null, transfer_reservation_id: null, return_reservation_id: null });
      need -= t;
    });
    if (need > 0 && xdInbound_(d.code, pr.sku) < need) throw new Error(pr.sku + ': chỉ còn khả dụng ' + (a - need) + ', không giữ được ' + a);

    tot += a;
  });
  if (!tot) throw new Error('Chưa duyệt số lượng nào – nếu không cấp, hãy dùng Từ chối');
  if (task) ins_('TASK_EVENT', { task_id: task.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'CREATED', note: 'Tạo từ phân bổ ' + p.code });
  setDoc_(d, 'APPROVED'); approval_(ses, d.document_id, 'APPROVE', null);
  var wv = assignWave_(ses, d, task);
  return { code: p.code, docId: d.document_id, dot: wv.dot, batch: wv.batch.pick_batch_id,
    msg: 'Quản lý kho duyệt phân bổ ' + p.code + ' và giữ ' + tot + ' đơn vị · xếp vào Đợt ' + wv.dot + (wv.day !== today_() ? ' ngày ' + wv.day.slice(8, 10) + '/' + wv.day.slice(5, 7) : '') + ', ' + batchCode_(wv.batch.pick_batch_id) };
} };

CMD.reject_request = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var d = doc_(p.code);
  if (d.status !== 'SUBMITTED') throw new Error('Yêu cầu không còn ở trạng thái chờ duyệt');
  if (!p.reason || !String(p.reason).trim()) throw new Error('Cần nhập lý do từ chối');
  setDoc_(d, 'REJECTED'); approval_(ses, d.document_id, 'REJECT', String(p.reason).trim());
  all_('REQUEST_LINE', { supply_request_id: d.document_id }).forEach(function (l) { upd_('REQUEST_LINE', l, { cancelled_qty: l.requested_qty }); });
  return { code: p.code, docId: d.document_id, msg: 'Quản lý kho từ chối ' + p.code + ': ' + p.reason };
} };

CMD.start_pick = { perm: ['PICK'], fn: function (ses, p) {
  var d = doc_(p.code); if (d.status !== 'APPROVED') return { code: p.code };
  setDoc_(d, 'PICKING');
  all_('TASK', { document_id: d.document_id, kind: 'PICK' }).forEach(function (t) {
    if (t.status === 'ASSIGNED') { upd_('TASK', t, { status: 'IN_PROGRESS', assigned_to_user_id: ses.user.user_id, row_version: Number(t.row_version) + 1 });
      ins_('TASK_EVENT', { task_id: t.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'STARTED', note: null }); }
  });
  return { code: p.code, docId: d.document_id, msg: 'Bắt đầu soạn ' + p.code };
} };

function newTrip_(ses, dest, shipments) { return newTripMulti_(ses, [{ fac: dest, ships: shipments }], {}); }
function newTripMulti_(ses, stops, opt) {
  opt = opt || {};
  var drv = rows_('DRIVER').filter(function (x) { return Number(x.active) === 1 && x.carrier_id == null; });
  var busy = {}; all_('TRIP', { status: 'IN_PROGRESS' }).forEach(function (t) { busy['d' + t.driver_id] = 1; busy['v' + t.vehicle_id] = 1; });
  var dr = drv.filter(function (x) { return !busy['d' + x.driver_id]; })[0] || drv[0];
  var vs = rows_('VEHICLE').filter(function (v) { return Number(v.active) === 1 && v.owner_kind === 'INTERNAL' && Number(v.max_kg) >= Number(opt.kg || 0); });
  if (opt.kg && !vs.length) throw new Error('Không có xe nội bộ chở được ' + Math.round(opt.kg) + ' kg – cần tách chuyến hoặc thuê xe');
  var free = vs.filter(function (v) { return !busy['v' + v.vehicle_id]; });
  var vh = free.filter(function (v) { return v.code === opt.prefer; })[0] || free[0] || vs[0];
  if (!dr || !vh) throw new Error('Chưa có tài xế hoặc xe nội bộ để lập chuyến');
  var gap = Number(dotCfg_().phut_giua_diem || 35), dp = userByRole_('DP') || ses.user, t0 = now_();
  var lastEta = addMin_(t0, 40 + gap * (stops.length - 1)), tEnd = addMin_(lastEta, 60) > addMin_(t0, 180) ? addMin_(lastEta, 60) : addMin_(t0, 180);
  var rp = ins_('ROUTE_PLAN', { parent_plan_id: null, scenario_id: null, planned_by_user_id: dp.user_id, approved_by_user_id: null, planning_date: today_(), version: 1,
    status: 'APPLIED', approved_at: null, decision_reason: opt.reason || 'Lập tự động khi xuất kho' });
  var tr = ins_('TRIP', { route_plan_id: rp.route_plan_id, driver_id: dr.driver_id, depot_id: wh_().facility_id, vehicle_id: vh.vehicle_id, planned_start_at: t0,
    actual_start_at: t0, actual_end_at: null, status: 'IN_PROGRESS', planned_end_at: tEnd });
  ins_('TRIP_PLAN_ASSIGNMENT', { route_plan_id: rp.route_plan_id, trip_id: tr.trip_id, driver_id: dr.driver_id, vehicle_id: vh.vehicle_id, effective_from: t0,
    effective_until: null, reason: null, planned_start_at: t0, planned_end_at: tEnd });
  stops.forEach(function (x, i) {
    var eta = addMin_(t0, 40 + gap * i);
    var st = ins_('TRIP_STOP', { trip_id: tr.trip_id, facility_id: x.fac, sequence_no: i + 1, window_start: addMin_(eta, -30), window_end: addMin_(eta, 60), eta: eta, arrived_at: null, departed_at: null });
    var sp = ins_('TRIP_STOP_PLAN', { route_plan_id: rp.route_plan_id, trip_id: tr.trip_id, facility_id: x.fac, actual_stop_id: st.trip_stop_id, sequence_no: i + 1,
      window_start: addMin_(eta, -30), window_end: addMin_(eta, 60), eta: eta });
    x.ships.forEach(function (sid) {
      ins_('PLAN_SHIPMENT', { route_plan_id: rp.route_plan_id, shipment_id: sid, planned_stop_id: sp.trip_stop_plan_id, unserved_reason: null });
      ins_('STOP_SHIPMENT', { trip_stop_id: st.trip_stop_id, shipment_id: sid, status: 'IN_TRANSIT', applied_plan_id: rp.route_plan_id });
    });
  });
  ins_('TRIP_EVENT', { trip_id: tr.trip_id, trip_stop_id: null, actor_user_id: ses.user.user_id, occurred_at: t0, event_type: 'DEPARTED', note: 'Rời kho', evidence_uri: null });
  return { trip: tr, driver: dr, vehicle: vh };
}

function pack_(ses, d, lines, ex) {
  var tot = lines.reduce(function (s, l) { return s + Number(l.qty); }, 0), n = Math.max(1, Math.floor(Number(ex.kien) || 1));
  if (n > tot) throw new Error('Số kiện (' + n + ') không được nhiều hơn số đơn vị hàng (' + tot + ')');

  var baseQ = Math.floor(tot / n), rem = tot % n, room = [], w = Math.max(2, String(n).length), pks = [];
  for (var i = 0; i < n; i++) room.push(baseQ + (i < rem ? 1 : 0));
  if (room.some(function (x) { return x <= 0; }) || room.reduce(function (a, x) { return a + x; }, 0) !== tot) throw new Error('Không chia được ' + tot + ' đơn vị thành ' + n + ' kiện');
  var base = 'PK-' + d.code.replace(/-/g, '') + '-' + (n > 1 ? '' : key_().slice(0, 4));
  for (var j = 0; j < n; j++) {
    var no = String(j + 1); while (no.length < w) no = '0' + no;
    pks.push(ins_('PACKAGE', { shipment_id: d.document_id, barcode: n > 1 ? base + no : base, weight_kg: Math.max(0.1, Math.round((ex.kg || 1) * room[j] / tot * 100) / 100),
      volume_m3: Math.max(0.001, Math.round((ex.m3 || 0.01) * room[j] / tot * 1000) / 1000), status: ex.status || 'DISPATCHED' }));
  }
  var pc = ins_('PACK_CHECK', { checked_by_user_id: ses.user.user_id, shipment_id: d.document_id, checked_at: now_(), result: 'PASS',
    note: (ex.note || '') + (n > 1 ? (ex.note ? ' · ' : '') + n + ' kiện' : '') || null });
  var k = 0;
  return lines.map(function (l) {
    var sl = ins_('SHIPMENT_LINE', { shipment_id: d.document_id, allocation_id: l.alloc || null, transfer_line_id: l.trl || null, supplier_return_line_id: l.srl || null, lot_id: l.lot, base_qty: l.qty });
    var left = Number(l.qty);
    while (left > 0) {
      while (room[k] === 0) k++;
      var x = Math.min(left, room[k]);
      ins_('PACKAGE_LINE', { package_id: pks[k].package_id, shipment_line_id: sl.shipment_line_id, base_qty: x, shipment_id: d.document_id });
      room[k] -= x; left -= x;
    }
    ins_('PACK_CHECK_LINE', { pack_check_id: pc.pack_check_id, shipment_line_id: sl.shipment_line_id, checked_qty: l.qty, result: 'OK', reason: null, shipment_id: d.document_id });
    return { sl: sl, l: l };
  });
}

function pickToStaging_(ses, d, pq, stg, note) {
  var out = [], tot = 0, kg = 0, m3 = 0;
  all_('REQUEST_LINE', { supply_request_id: d.document_id }).forEach(function (l) {
    var pr = q1_('PRODUCT', { product_id: l.product_id }), al = alloc_(l.request_line_id);
    if (!al) return;
    var left = Math.min(pq[pr.sku] || 0, Number(al.base_qty));
    all_('STOCK_HOLD', { allocation_id: al.allocation_id, status: 'ACTIVE' }).forEach(function (h) {
      var open = Number(h.base_qty) - Number(h.consumed_qty) - Number(h.released_qty), t = Math.min(left, open), b = q1_('STOCK_BUCKET', { stock_bucket_id: h.stock_bucket_id });
      var tl = q1_('TASK_LINE', { stock_hold_id: h.stock_hold_id });
      if (t > 0) {
        var te = ins_('TASK_EXECUTION', { task_line_id: tl.task_line_id, actor_user_id: ses.user.user_id, from_location_id: b.location_id, to_location_id: stg.location_id,
          actual_base_qty: t, scanned_at: now_(), result: t < open ? 'SHORT' : 'OK', reason: t < open ? 'Lấy thiếu so với số giữ' : null, idempotency_key: 'SCAN-' + key_() });
        move_(ses, d.document_id, t, b.stock_bucket_id, bucket_(stg.location_id, b.lot_id, 'GOOD').stock_bucket_id, { te: te.id });
        out.push({ lot: b.lot_id, qty: t, alloc: al.allocation_id, sku: pr.sku });
        var u = q1_('PRODUCT_UOM', { product_id: pr.product_id, uom_id: pr.base_uom_id }); kg += t * Number(u.weight_kg || 0); m3 += t * Number(u.volume_m3 || 0);
      }
      upd_('TASK_LINE', tl, { actual_qty: t, to_location_id: stg.location_id, completed_at: now_() });
      upd_('STOCK_HOLD', h, { consumed_qty: Number(h.consumed_qty) + t, released_qty: Number(h.released_qty) + (open - t), status: 'CONSUMED' });
      left -= t; tot += t;
    });
    all_('CROSS_DOCK_ASSIGNMENT', { allocation_id: al.allocation_id, status: 'COMPLETED' }).forEach(function (x) {
      var xl = q1_('TASK_LINE', { task_line_id: x.task_line_id }), q = Number(x.base_qty);
      out.push({ lot: xl.lot_id, qty: q, alloc: al.allocation_id, sku: pr.sku });
      var u = q1_('PRODUCT_UOM', { product_id: pr.product_id, uom_id: pr.base_uom_id }); kg += q * Number(u.weight_kg || 0); m3 += q * Number(u.volume_m3 || 0);
      if (Number(xl.to_location_id) !== Number(stg.location_id))
        move_(ses, d.document_id, q, bucket_(xl.to_location_id, xl.lot_id, 'GOOD').stock_bucket_id, bucket_(stg.location_id, xl.lot_id, 'GOOD').stock_bucket_id, {});
      upd_('CROSS_DOCK_ASSIGNMENT', x, { status: 'PACKED' }); tot += q;
    });
    upd_('ALLOCATION', al, { status: 'PICKED' });
  });
  if (!tot) throw new Error('Chưa lấy được hàng nào để xuất');
  all_('TASK', { document_id: d.document_id, kind: 'PICK' }).forEach(function (t) {
    upd_('TASK', t, { status: 'DONE', assigned_to_user_id: t.assigned_to_user_id || ses.user.user_id, row_version: Number(t.row_version) + 1 });
    ins_('TASK_EVENT', { task_id: t.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'COMPLETED', note: 'Đã lấy ' + tot + ' đơn vị' + (note || '') });
  });
  return { out: out, tot: tot, kg: Math.round(kg * 100) / 100 + 0.4, m3: Math.round(m3 * 1000) / 1000 + 0.01 };
}

CMD.ship_request = { perm: ['PICK'], fn: function (ses, p) {
  var d = doc_(p.code);
  if (['APPROVED', 'PICKING'].indexOf(d.status) < 0) throw new Error('Yêu cầu chưa được duyệt hoặc đã xuất');
  var sr = q1_('SUPPLY_REQUEST', { supply_request_id: d.document_id }), pq = {};
  (p.lines || []).forEach(function (l) { pq[l.sku] = Math.max(0, Number(l.pq) || 0); });
  var stg = stagingFor_(sr.branch_id), pk = pickToStaging_(ses, d, pq, stg), tot = pk.tot;
  var code = freeCode_('PX-' + p.code.slice(3), 'PX-'), sd = newDoc_(ses, 'SHIPMENT', code, wh_().facility_id, 'DISPATCHED', p.code);
  var sh = ins_('SHIPMENT', { shipment_id: sd.document_id, destination_id: sr.branch_id, packed_by_use_id: ses.user.user_id, dispatched_at: now_(), handover_at: now_(),
    handed_over_by_user_id: ses.user.user_id, accepted_by_user_id: null });
  var trip = newTrip_(ses, sr.branch_id, [sd.document_id]);
  upd_('SHIPMENT', sh, { accepted_by_user_id: trip.driver.user_id });
  pack_(ses, sd, pk.out, { kg: pk.kg, m3: pk.m3 }).forEach(function (x) {
    move_(ses, sd.document_id, x.l.qty, bucket_(stg.location_id, x.l.lot, 'GOOD').stock_bucket_id, null, { sl: x.sl.shipment_line_id });
  });
  setDoc_(d, 'IN_DELIVERY'); batchDone_(d.document_id);
  var tcode = 'CH-' + ('0' + trip.trip.trip_id).slice(-2);
  return { code: p.code, docId: d.document_id, shipment: code, trip: tcode, msg: 'Xuất kho ' + p.code + ' (' + tot + ' đơn vị) lên chuyến ' + tcode };
} };

CMD.confirm_receipt = { roles:['NS'], perm: ['REQ_CREATE'], fn: function (ses, p) {
  var d = doc_(p.code); inScope_(ses, d.facility_id);
  if (d.status !== 'IN_DELIVERY') throw new Error('Yêu cầu không ở trạng thái đang giao');
  var ships = {}, owner = userByRole_('QLK');
  all_('REQUEST_LINE', { supply_request_id: d.document_id }).forEach(function (l) {
    var al = alloc_(l.request_line_id); if (!al) return;
    var sku = q1_('PRODUCT', { product_id: l.product_id }).sku;
    all_('SHIPMENT_LINE', { allocation_id: al.allocation_id }).forEach(function (sl) {
      all_('PACKAGE_LINE', { shipment_line_id: sl.shipment_line_id }).forEach(function (pl) {
        (ships[sl.shipment_id] = ships[sl.shipment_id] || []).push({ sl: sl, pl: pl, sku: sku, q: Number(pl.base_qty) });
      });
    });
  });
  if (!Object.keys(ships).length) throw new Error('Không tìm thấy phiếu xuất của yêu cầu');
  var refuse = p.refuse && String(p.refuse.reason || '').trim();
  if (p.refuse && !refuse) throw new Error('Cần ghi lý do từ chối nhận');

  var inp = {}, key = function (pk, sl) { return pk + '|' + sl; }, n0 = function (v) { var x = Number(v); if (v === '' || v == null || !(x >= 0) || Math.floor(x) !== x) return NaN; return x; };
  if (!refuse) {
    (p.lines || []).forEach(function (l) {
      var k = key(l.package_id, l.shipment_line_id);
      if (inp[k]) throw new Error('Dòng kiện bị gửi trùng: kiện ' + l.package_id);
      inp[k] = { a: n0(l.accepted_qty), dm: n0(l.damaged_qty || 0), m: n0(l.missing_qty || 0) };
    });
    var known = {};
    Object.keys(ships).forEach(function (sid) { ships[sid].forEach(function (x) {
      var k = key(x.pl.package_id, x.sl.shipment_line_id), v = inp[k]; known[k] = 1;
      var pk = q1_('PACKAGE', { package_id: x.pl.package_id }) || {};
      if (!v) throw new Error('Chưa nhập số thực nhận cho kiện ' + (pk.barcode || x.pl.package_id) + ' (' + x.sku + ')');
      if (isNaN(v.a) || isNaN(v.dm) || isNaN(v.m)) throw new Error('Số lượng không hợp lệ ở kiện ' + (pk.barcode || x.pl.package_id));
      if (v.a + v.dm + v.m !== x.q) throw new Error('Kiện ' + (pk.barcode || x.pl.package_id) + ' (' + x.sku + '): nhận đạt + hỏng + thiếu phải bằng ' + x.q);
      x.v = v;
    }); });
    Object.keys(inp).forEach(function (k) { if (!known[k]) throw new Error('Dòng kiện không thuộc phiếu xuất của ' + p.code); });
  }
  var diff = 0, dmg = 0, miss = 0;
  Object.keys(ships).forEach(function (sid) {
    var ss = all_('STOP_SHIPMENT', { shipment_id: sid })[0];
    var dr = ins_('DELIVERY_RECEIPT', { stop_id: ss.trip_stop_id, confirmed_by_user_id: ses.user.user_id, confirmed_at: now_(), evidence_uri: p.evidence || null,
      recipient_name: ses.user.display_name, recipient_role: ses.role === 'NS' ? 'Cửa hàng trưởng' : 'Tài xế', receipt_kind: 'DESTINATION_RECEIPT',
      note: refuse ? 'TỪ CHỐI NHẬN: ' + refuse : (p.note || null), shipment_id: Number(sid), confirmation_key: 'XN-' + key_() });
    var pkSt = {}, sdiff = 0;
    ships[sid].forEach(function (x) {
      var v = refuse ? { a: 0, dm: 0, m: 0 } : x.v, rf = refuse ? x.q : 0;
      ins_('DELIVERY_LINE', { delivery_receipt__id: dr.delivery_receipt_id, package_id: x.pl.package_id, shipment_line_id: x.sl.shipment_line_id, accepted_qty: v.a,
        damaged_qty: v.dm, missing_qty: v.m, refused_qty: rf, note: refuse ? 'Từ chối nhận' : (v.m ? 'Thiếu ' + v.m : '') + (v.dm ? (v.m ? ', ' : '') + 'hỏng ' + v.dm : '') || null,
        shipment_id: Number(sid) });
      var k = x.pl.package_id, st = refuse ? 'REFUSED' : v.m === x.q ? 'MISSING' : 'DELIVERED';

      pkSt[k] = pkSt[k] == null ? st : (pkSt[k] === st ? st : (refuse ? 'REFUSED' : 'DELIVERED'));
      if (!refuse && (v.m || v.dm)) {
        sdiff += v.m + v.dm; miss += v.m; dmg += v.dm;
        var pk = q1_('PACKAGE', { package_id: k }) || {};
        ins_('DISCREPANCY', { owner_user_id: owner.user_id, count_line_id: null, document_id: Number(sid), receipt_line_id: null,
          reason: v.m === x.q ? 'Thiếu nguyên kiện khi giao' : v.m ? 'Nhận thiếu khi giao' : 'Hàng hỏng khi giao', status: 'OPEN', delivery_receipt_id: dr.delivery_receipt_id,
          description: 'Kiện ' + (pk.barcode || k) + ' · ' + x.sku + ' · lô ' + ((q1_('LOT', { lot_id: x.sl.lot_id }) || {}).lot_code || x.sl.lot_id) + ': đóng ' + x.q + ', nhận đạt ' + v.a +
            (v.dm ? ', hỏng ' + v.dm : '') + (v.m ? ', thiếu ' + v.m : ''), evidence_uri: p.evidence ? 'DELIVERY_RECEIPT:' + dr.delivery_receipt_id : null, resolved_at: null, resolution: null,
          delivery_package_id: k, task_line_id: null, delivery_shipment_line_id: x.sl.shipment_line_id });
      }
    });
    Object.keys(pkSt).forEach(function (k) { var pk = q1_('PACKAGE', { package_id: k }); if (pk) upd_('PACKAGE', pk, { status: pkSt[k] }); });
    diff += sdiff;
    setDoc_(q1_('DOCUMENT', { document_id: sid }), refuse ? 'REFUSED' : sdiff ? 'DELIVERED_WITH_DIFF' : 'DELIVERED');
    upd_('STOP_SHIPMENT', ss, { status: refuse ? 'REFUSED' : 'DELIVERED' });
    var st = q1_('TRIP_STOP', { trip_stop_id: ss.trip_stop_id });
    if (!st.arrived_at) upd_('TRIP_STOP', st, { arrived_at: now_(), departed_at: now_() });
    var tr = q1_('TRIP', { trip_id: st.trip_id });
    if (refuse) {
      ins_('TRIP_EVENT', { trip_id: tr.trip_id, trip_stop_id: st.trip_stop_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'DELIVERY_REFUSED',
        note: facById_(d.facility_id).name + ' từ chối nhận ' + q1_('DOCUMENT', { document_id: sid }).code + ': ' + refuse, evidence_uri: p.evidence ? 'DELIVERY_RECEIPT:' + dr.delivery_receipt_id : null });
      refuseReturn_(ses, d, Number(sid), ships[sid], refuse);
    }
    var open = all_('TRIP_STOP', { trip_id: tr.trip_id }).some(function (x) { return all_('STOP_SHIPMENT', { trip_stop_id: x.trip_stop_id }).some(function (y) { return ['DELIVERED', 'REFUSED'].indexOf(y.status) < 0; }); });
    if (!open && tr.status !== 'COMPLETED') {
      upd_('TRIP', tr, { status: 'COMPLETED', actual_end_at: now_() });
      ins_('TRIP_EVENT', { trip_id: tr.trip_id, trip_stop_id: st.trip_stop_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'DELIVERED', note: 'Hoàn tất các điểm giao', evidence_uri: null });
    }
  });
  setDoc_(d, refuse ? 'REFUSED' : diff ? 'RECEIVED_WITH_DIFF' : 'CLOSED');
  var nm = facById_(d.facility_id).name;
  return { code: p.code, docId: d.document_id, short: miss, damaged: dmg, refused: !!refuse,
    msg: refuse ? nm + ' từ chối nhận ' + p.code + ' – đã lập phiếu hàng trả để kho nhập lại'
      : nm + ' xác nhận nhận hàng ' + p.code + (miss ? ' (thiếu ' + miss + ')' : '') + (dmg ? ' (hỏng ' + dmg + ')' : '') };
} };

function refuseReturn_(ses, d, sid, lines, why) {
  var by = {}; lines.forEach(function (x) { (by[x.sl.shipment_line_id] = by[x.sl.shipment_line_id] || []).push(x); });
  var px = q1_('DOCUMENT', { document_id: sid }).code, codes = [];
  Object.keys(by).forEach(function (k) {
    var x0 = by[k][0], pr = prod_(x0.sku), q = by[k].reduce(function (s, x) { return s + x.q; }, 0);
    var code = nextCode_('TR-0', 2), rd = newDoc_(ses, 'RETURN_ORDER', code, d.facility_id, 'APPROVED', px);
    ins_('RETURN_ORDER', { return_order_id: rd.document_id, source_facility_id: d.facility_id, approved_by_user_id: ses.user.user_id, supplier_id: null, kind: 'BRANCH_RETURN',
      reason: 'Từ chối nhận ' + px + ': ' + why, supplier_result: null, supplier_responded_at: null, supplier_reference: null, decision_reason: 'Hàng bị từ chối khi giao, chở về kho' });
    ins_('RETURN_LINE', { product_id: pr.product_id, return_order_id: rd.document_id, original_package_id: x0.pl.package_id, uom_id: pr.base_uom_id, declared_qty: q,
      reason: 'Từ chối nhận: ' + why, approved_qty: q, original_shipment_line_id: x0.sl.shipment_line_id });
    codes.push(code);
  });
  ins_('ALERT', { document_id: sid, stock_bucket_id: null, owner_user_id: userByRole_('QLK').user_id, trip_id: null, type: 'DELIVERY_REFUSED', dedup_key: 'REFUSED:' + px,
    severity: 'HIGH', opened_at: now_(), closed_at: null, status: 'OPEN', due_at: addMin_(now_(), 24 * 60), reason: d.code + ': nhà sách từ chối nhận ' + px + ' – nhập lại theo ' + codes.join(', '), resolution: null });
  return codes;
}

function dotCfg_() {
  return cfg_('xuat.dot_soan', { dot: [{ so: 1, bat_dau: '08:00', ket_thuc: '10:00' }, { so: 2, bat_dau: '11:00', ket_thuc: '13:30' }, { so: 3, bat_dau: '14:00', ket_thuc: '16:30' }],
    lo_ma_toi_da: 40, lo_kg_toi_da: 300, lo_m3_toi_da: 1.5, tuyen: {}, khu_cho: {}, xe_tuyen: {}, phut_giua_diem: 35 });
}
function batchCode_(id) { return 'Lô L-' + ('000' + id).slice(-4); }
function routeOf_(facId) { var f = facById_(facId), T = dotCfg_().tuyen || {}; for (var k in T) if (f && T[k].indexOf(f.code) >= 0) return k; return 'Tuyến khác'; }
function stagingFor_(facId) {
  var f = facById_(facId), c = (dotCfg_().khu_cho || {})[f && f.code], W = wh_();
  return (c && loc_(W.facility_id, c)) || staging_();
}
function waveSlot_(prio, at) {
  var D = dotCfg_().dot, base = Number(prio) === 1 ? 1 : 2, day = at.slice(0, 10), hm = at.slice(11, 16);
  for (var i = 0; i < D.length; i++) if (D[i].so >= base && hm < D[i].ket_thuc) return { day: day, d: D[i] };
  return { day: addMin_(day + ' 00:00:00', 24 * 60).slice(0, 10), d: D.filter(function (x) { return x.so === base; })[0] || D[0] };
}
function reqLoad_(docId) {
  var sk = {}, kg = 0, m3 = 0;
  all_('TASK', { document_id: docId, kind: 'PICK' }).forEach(function (t) {
    all_('TASK_LINE', { task_id: t.task_id }).forEach(function (l) {
      var lot = q1_('LOT', { lot_id: l.lot_id }), pr = q1_('PRODUCT', { product_id: lot.product_id }), u = q1_('PRODUCT_UOM', { product_id: pr.product_id, uom_id: pr.base_uom_id }) || {};
      sk[pr.sku] = 1; kg += Number(l.planned_qty) * Number(u.weight_kg || 0); m3 += Number(l.planned_qty) * Number(u.volume_m3 || 0);
    });
  });
  return { sku: sk, kg: kg, m3: m3 };
}
function batchReqs_(bid) { return all_('BATCH_REQUEST', { pick_batch_id: bid }).map(function (x) { return Number(x.supply_request_id); }); }
function assignWave_(ses, d, task) {
  var sr = q1_('SUPPLY_REQUEST', { supply_request_id: d.document_id }), C = dotCfg_(), W = wh_();
  var slot = waveSlot_(sr.priority, now_()), st = slot.day + ' ' + slot.d.bat_dau + ':00';
  var wv = all_('PICK_WAVE', { facility_id: W.facility_id }).filter(function (w) { return String(w.starts_at) === st; })[0]
    || ins_('PICK_WAVE', { created_by_user_id: ses.user.user_id, facility_id: W.facility_id, starts_at: st, status: 'RELEASED' });
  if (wv.status === 'COMPLETED') upd_('PICK_WAVE', wv, { status: 'RELEASED' });
  var route = routeOf_(sr.branch_id), mine = reqLoad_(d.document_id);
  var pb = all_('PICK_BATCH', { pick_wave_id: wv.pick_wave_id, status: 'OPEN' }).filter(function (b) {
    var rs = batchReqs_(b.pick_batch_id); if (!rs.length) return false;
    if (routeOf_(q1_('SUPPLY_REQUEST', { supply_request_id: rs[0] }).branch_id) !== route) return false;
    var sk = {}, kg = mine.kg, m3 = mine.m3; Object.keys(mine.sku).forEach(function (k) { sk[k] = 1; });
    rs.forEach(function (r) { var x = reqLoad_(r); Object.keys(x.sku).forEach(function (k) { sk[k] = 1; }); kg += x.kg; m3 += x.m3; });
    return Object.keys(sk).length <= Number(C.lo_ma_toi_da || 40) && kg <= Number(b.max_kg || C.lo_kg_toi_da || 300) && m3 <= Number(b.max_m3 || C.lo_m3_toi_da || 1.5);
  })[0];
  if (!pb) pb = ins_('PICK_BATCH', { pick_wave_id: wv.pick_wave_id, max_kg: Number(C.lo_kg_toi_da || 300), max_m3: Number(C.lo_m3_toi_da || 1.5), status: 'OPEN',
    created_by_user_id: ses.user.user_id, created_at: now_() });
  ins_('BATCH_REQUEST', { supply_request_id: d.document_id, pick_batch_id: pb.pick_batch_id });
  if (task) upd_('TASK', q1_('TASK', { task_id: task.task_id }), { pick_batch_id: pb.pick_batch_id, due_at: slot.day + ' ' + slot.d.ket_thuc + ':00', row_version: Number(task.row_version || 1) + 1 });
  return { wave: wv, dot: slot.d.so, batch: pb, day: slot.day };
}
function batchDone_(docId) {
  all_('BATCH_REQUEST', { supply_request_id: docId }).forEach(function (br) {
    var b = q1_('PICK_BATCH', { pick_batch_id: br.pick_batch_id });
    if (!b || b.status === 'COMPLETED') return;
    var open = batchReqs_(b.pick_batch_id).some(function (r) { return ['APPROVED', 'PICKING'].indexOf(q1_('DOCUMENT', { document_id: r }).status) >= 0; });
    if (open) return;
    upd_('PICK_BATCH', b, { status: 'COMPLETED' });
    var w = q1_('PICK_WAVE', { pick_wave_id: b.pick_wave_id });
    if (w && !all_('PICK_BATCH', { pick_wave_id: w.pick_wave_id }).some(function (x) { return x.status !== 'COMPLETED'; })) upd_('PICK_WAVE', w, { status: 'COMPLETED' });
  });
}
function batch_(id) { return q1_('PICK_BATCH', { pick_batch_id: id }, 'Không có lô soạn ' + id); }

CMD.start_batch = { perm: ['PICK'], fn: function (ses, p) {
  var b = batch_(p.batch);
  if (b.status !== 'OPEN') throw new Error(batchCode_(b.pick_batch_id) + ' đã bắt đầu hoặc đã xong');
  upd_('PICK_BATCH', b, { status: 'IN_PROGRESS' });
  var n = 0;
  batchReqs_(b.pick_batch_id).forEach(function (rid) {
    var d = q1_('DOCUMENT', { document_id: rid });
    if (d.status === 'APPROVED') { setDoc_(d, 'PICKING'); n++; }
    all_('TASK', { document_id: rid, kind: 'PICK' }).forEach(function (t) {
      if (t.status !== 'ASSIGNED') return;
      upd_('TASK', t, { status: 'IN_PROGRESS', assigned_to_user_id: ses.role === 'NV' ? ses.user.user_id : (t.assigned_to_user_id || ses.user.user_id), row_version: Number(t.row_version) + 1 });
      ins_('TASK_EVENT', { task_id: t.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'STARTED', note: 'Bắt đầu ' + batchCode_(b.pick_batch_id) });
    });
  });
  return { batch: b.pick_batch_id, msg: 'Bắt đầu soạn ' + batchCode_(b.pick_batch_id) + ' (' + n + ' yêu cầu)' };
} };

CMD.assign_batch = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var b = batch_(p.batch), u = q1_('USER_ACCOUNT', { login: p.login }, 'Không có tài khoản ' + p.login), r = q1_('ROLE', { role_id: u.role_id });
  if (!r || r.code !== 'NV' || u.account_state !== 'ACTIVE') throw new Error('Chỉ phân công cho nhân viên kho đang hoạt động');
  if (b.status === 'COMPLETED') throw new Error('Lô đã xong');
  batchReqs_(b.pick_batch_id).forEach(function (rid) {
    all_('TASK', { document_id: rid, kind: 'PICK' }).forEach(function (t) {
      if (t.status === 'DONE') return;
      upd_('TASK', t, { assigned_to_user_id: u.user_id, row_version: Number(t.row_version) + 1 });
      ins_('TASK_EVENT', { task_id: t.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'ASSIGNED', note: 'Phân công ' + u.display_name });
    });
  });
  return { msg: 'Phân công ' + batchCode_(b.pick_batch_id) + ' cho ' + u.display_name };
} };

CMD.report_short = { perm: ['PICK'], fn: function (ses, p) {
  var b = batch_(p.batch); if (b.status === 'COMPLETED') throw new Error('Lô đã xong');
  var pr = prod_(p.sku), found = Math.max(0, Math.floor(Number(p.found) || 0)), lines = [];
  batchReqs_(b.pick_batch_id).forEach(function (rid) {
    all_('TASK', { document_id: rid, kind: 'PICK' }).forEach(function (t) {
      all_('TASK_LINE', { task_id: t.task_id }).forEach(function (l) {
        if (!l.completed_at && q1_('LOT', { lot_id: l.lot_id }).product_id == pr.product_id) lines.push({ l: l, rid: rid });
      });
    });
  });
  if (!lines.length) throw new Error(batchCode_(b.pick_batch_id) + ' không còn dòng ' + p.sku + ' chờ lấy');
  var need = lines.reduce(function (s, x) { return s + Number(x.l.planned_qty); }, 0);
  if (found >= need) throw new Error('Số tìm thấy đã đủ ' + need + ' – không cần báo thiếu');
  var owner = userByRole_('QLK') || ses.user, l0 = lines[0].l, bin = q1_('LOCATION', { location_id: l0.from_location_id });
  var bk = q1_('STOCK_BUCKET', { location_id: l0.from_location_id, lot_id: l0.lot_id, condition: 'GOOD' });
  var alt = binsOf_(pr.product_id).filter(function (c) { return c.b.location_id != l0.from_location_id && c.qty - held_(c.b.stock_bucket_id) > 0; })
    .map(function (c) { return q1_('LOCATION', { location_id: c.b.location_id }).code + ' (còn ' + (c.qty - held_(c.b.stock_bucket_id)) + ')'; });
  var desc = p.sku + ' tại ô ' + bin.code + ': cần ' + need + ', tìm thấy ' + found + (p.note ? ' · ' + String(p.note).slice(0, 200) : '');
  ins_('DISCREPANCY', { owner_user_id: owner.user_id, count_line_id: null, document_id: lines[0].rid, receipt_line_id: null, reason: 'Thiếu tại kệ khi soạn', status: 'OPEN',
    delivery_receipt_id: null, description: desc, evidence_uri: null, resolved_at: null, resolution: null, delivery_package_id: null, task_line_id: l0.task_line_id, delivery_shipment_line_id: null });
  ins_('ALERT', { document_id: lines[0].rid, stock_bucket_id: bk ? bk.stock_bucket_id : null, owner_user_id: owner.user_id, trip_id: null, type: 'PICK_SHORT',
    dedup_key: 'SHORT:' + key_(), severity: 'HIGH', opened_at: now_(), closed_at: null, status: 'OPEN', due_at: addMin_(now_(), 60),
    reason: desc + ' (' + batchCode_(b.pick_batch_id) + ')', resolution: null });
  return { short: need - found, alt: alt, msg: 'Đã báo thiếu ' + (need - found) + ' ' + p.sku + ' tại ô ' + bin.code + ' · Quản lý kho nhận cảnh báo' + (alt.length ? ' · còn hàng ở ' + alt.join(', ') : '') };
} };

CMD.stage_request = { perm: ['PICK'], fn: function (ses, p) {
  var d = doc_(p.code);
  if (['APPROVED', 'PICKING'].indexOf(d.status) < 0) throw new Error('Yêu cầu chưa được duyệt hoặc đã tập kết');
  var sr = q1_('SUPPLY_REQUEST', { supply_request_id: d.document_id }), pq = {};
  (p.lines || []).forEach(function (l) { pq[l.sku] = Math.max(0, Number(l.pq) || 0); });
  var stg = stagingFor_(sr.branch_id), pk = pickToStaging_(ses, d, pq, stg, ', tập kết ' + stg.code);
  var code = freeCode_('PX-' + p.code.slice(3), 'PX-'), sd = newDoc_(ses, 'SHIPMENT', code, wh_().facility_id, 'PACKED', p.code);
  ins_('SHIPMENT', { shipment_id: sd.document_id, destination_id: sr.branch_id, packed_by_use_id: ses.user.user_id, dispatched_at: null, handover_at: null,
    handed_over_by_user_id: null, accepted_by_user_id: null });
  var nl = (p.lines || []).length, sc = Math.min(nl, Math.max(0, Number(p.scanned) || 0));
  pack_(ses, sd, pk.out, { kg: pk.kg, m3: pk.m3, kien: p.kien, status: 'STAGED', note: 'Kiểm cuối ' + nl + ' dòng' + (sc ? ', ' + sc + ' dòng bằng quét mã' : '') + ' · khu chờ ' + stg.code });
  setDoc_(d, 'STAGED'); batchDone_(d.document_id);
  return { code: p.code, docId: d.document_id, shipment: code, msg: 'Kiểm cuối xong ' + p.code + ': ' + pk.tot + ' đơn vị, ' + Math.max(1, Math.floor(Number(p.kien) || 1)) + ' kiện ' + pk.kg + ' kg tại khu chờ ' + stg.code };
} };

CMD.dispatch_staged = { perm: ['PICK', 'TRIP_PLAN'], fn: function (ses, p) {
  var C = dotCfg_(), order = (C.tuyen || {})[p.route];
  if (!order) throw new Error('Không có tuyến ' + p.route);
  var only = p.stores && p.stores.length ? p.stores : null, by = {}, kg = 0, n = 0;
  rows_('DOCUMENT').filter(function (d) { return d.kind === 'SUPPLY_REQUEST' && d.status === 'STAGED'; }).forEach(function (d) {
    var sr = q1_('SUPPLY_REQUEST', { supply_request_id: d.document_id }), f = facById_(sr.branch_id);
    if (order.indexOf(f.code) < 0 || (only && only.indexOf(f.name) < 0 && only.indexOf(f.code) < 0)) return;
    var sd = rows_('DOCUMENT').filter(function (x) { return x.kind === 'SHIPMENT' && x.status === 'PACKED' && x.external_reference === d.code; })[0];
    if (!sd) throw new Error('Không tìm thấy phiếu xuất đã đóng kiện của ' + d.code);
    all_('PACKAGE', { shipment_id: sd.document_id }).forEach(function (k) { kg += Number(k.weight_kg || 0); });
    (by[f.code] = by[f.code] || { fac: f.facility_id, ships: [], docs: [] }).ships.push(sd.document_id); by[f.code].docs.push({ req: d, sd: sd });
    n++;
  });
  if (!n) throw new Error('Không có hàng tập kết chờ xe của ' + p.route);
  var stops = order.filter(function (c) { return by[c]; }).map(function (c) { return by[c]; });
  var t = newTripMulti_(ses, stops, { kg: kg, prefer: (C.xe_tuyen || {})[p.route], reason: 'Giao ' + p.route + ' từ khu chờ' });
  stops.forEach(function (st) {
    var stg = stagingFor_(st.fac);
    st.docs.forEach(function (x) {
      upd_('SHIPMENT', q1_('SHIPMENT', { shipment_id: x.sd.document_id }), { dispatched_at: now_(), handover_at: now_(), handed_over_by_user_id: ses.user.user_id, accepted_by_user_id: t.driver.user_id });
      all_('SHIPMENT_LINE', { shipment_id: x.sd.document_id }).forEach(function (sl) {
        move_(ses, x.sd.document_id, sl.base_qty, bucket_(stg.location_id, sl.lot_id, 'GOOD').stock_bucket_id, null, { sl: sl.shipment_line_id });
      });
      all_('PACKAGE', { shipment_id: x.sd.document_id }).forEach(function (k) { upd_('PACKAGE', k, { status: 'DISPATCHED' }); });
      setDoc_(x.sd, 'DISPATCHED'); setDoc_(x.req, 'IN_DELIVERY');
    });
  });
  var tcode = 'CH-' + ('0' + t.trip.trip_id).slice(-2);
  return { trip: tcode, vehicle: t.vehicle.code, msg: 'Giao ' + p.route + ' lên xe ' + t.vehicle.code + ' · chuyến ' + tcode + ': ' + stops.length + ' điểm, ' + n + ' kiện, ' + Math.round(kg) + ' kg' };
} };

CMD.receive_po = { perm: ['INBOUND'], fn: function (ses, p) {
  var d = doc_(p.code), po = q1_('PURCHASE_ORDER', { po_id: d.document_id }, 'Không phải đơn mua');
  if (d.status === 'CLOSED') throw new Error('Đơn mua đã nhận xong');
  var by = {}; (p.lines || []).forEach(function (l) { by[l.sku] = { g: Math.max(0, Number(l.g) || 0), d: Math.max(0, Number(l.d) || 0) }; });
  var ap = all_('RECEIVING_APPOINTMENT', { po_id: d.document_id }).filter(function (a) { return a.status !== 'COMPLETED' && a.status !== 'CANCELLED'; })[0];
  var code = freeCode_('PN-' + p.code.slice(3), 'PN-'), r = newDoc_(ses, 'RECEIPT', code, wh_().facility_id, 'POSTED', p.code);
  ins_('RECEIPT', { receipt_id: r.document_id, po_id: d.document_id, return_order_id: null, transfer_id: null, received_at: now_(), appointment_id: ap ? ap.receiving_appointment_id : null });
  if (ap) upd_('RECEIVING_APPOINTMENT', ap, { status: 'COMPLETED' });
  var dock = (ap && q1_('LOCATION', { location_id: ap.dock_location_id })) || kindLoc_('DOCK'), hold = kindLoc_('HOLD'), g = 0, dd = 0;
  var tk = ins_('TASK', { kind: 'PUTAWAY', assigned_to_user_id: ses.user.user_id, pick_batch_id: null, due_at: addMin_(now_(), 120), document_id: r.document_id,
    status: 'DONE', approved_by_user__id: null, created_by_user_id: ses.user.user_id, created_at: now_(), row_version: 1 });
  var xp = xdPlan_(d), xmsg = xp ? xp.why : '';
  all_('PO_LINE', { po_id: d.document_id }).forEach(function (pl, i) {
    var pr = q1_('PRODUCT', { product_id: pl.product_id }), v = by[pr.sku] || { g: 0, d: 0 }, act = v.g + v.d;
    if (!act) return;
    var bin = mainBin_(pr.product_id);
    var rl = ins_('RECEIPT_LINE', { receipt_id: r.document_id, po_line_id: pl.po_line_id, return_line_id: null, transfer_line_id: null, product_id: pr.product_id,
      uom_id: pl.uom_id, actual_qty: act, accepted_qty: v.g, rejected_qty: v.d, condition_note: v.d ? v.d + ' đơn vị lỗi, hỏng' : null,
      inspected_by_user_id: ses.user.user_id, inspected_at: now_(), source_po_id: d.document_id, source_return_id: null, source_transfer_id: null });
    var lot = ins_('LOT', { product_id: pr.product_id, receipt_line_id: rl.receipt_line_id, lot_code: code.replace(/-/g, '') + '-' + ('0' + (i + 1)).slice(-2) + '-' + key_().slice(0, 3),
      received_at: now_(), expiry_date: null });
    ins_('QC_CHECK', { lot_id: lot.lot_id, inspector_user_id: ses.user.user_id, checked_at: now_(), result: v.d ? 'PARTIAL' : 'PASS', checked_qty: act, evidence_uri: null });
    if (v.g) {
      var db = bucket_(dock.location_id, lot.lot_id, 'GOOD');
      move_(ses, r.document_id, v.g, null, db.stock_bucket_id, { rl: rl.receipt_line_id });

      var put = v.g;
      ((xp && xp.by[pr.sku]) || []).forEach(function (xpl) {
        var xq = Math.min(xpl.q, put); if (!(xq > 0)) return;
        put -= xq; var xp1 = xpl;
        xdOne_(ses, r, tk, d, dock, lot, rl, db, xp1, xq);
        xmsg += ' · chuyển thẳng ' + xq + ' ' + pr.sku + ' cho ' + xp1.req.code;
      });
      if (put !== v.g) xmsg += put ? ', cất ' + put : ', không phát sinh cất hàng';
      if (put > 0) {
        BAL = null; var pp = putPlan_(pr.product_id, put);
        pp.parts.forEach(function (pt) {
          var tl = ins_('TASK_LINE', { task_id: tk.task_id, allocation_id: null, stock_hold_id: null, lot_id: lot.lot_id, from_location_id: dock.location_id, to_location_id: pt.loc.location_id,
            planned_qty: pt.q, actual_qty: pt.q, receipt_line_id: rl.receipt_line_id, completed_at: now_(), transfer_reservation_id: null, return_reservation_id: null });
          var te = ins_('TASK_EXECUTION', { task_line_id: tl.task_line_id, actor_user_id: ses.user.user_id, from_location_id: dock.location_id, to_location_id: pt.loc.location_id,
            actual_base_qty: pt.q, scanned_at: now_(), result: pp.over && pt.loc.location_id == bin.location_id ? 'OVER_CAPACITY' : 'OK', reason: pp.over && pt.loc.location_id == bin.location_id ? 'Dãy hết ô trống' : null, idempotency_key: 'SCAN-' + key_() });
          move_(ses, r.document_id, pt.q, db.stock_bucket_id, bucket_(pt.loc.location_id, lot.lot_id, 'GOOD').stock_bucket_id, { te: te.id });
          BAL = null;
        });
        xmsg += putMsg_(pr.sku, pp);
      }
    }
    if (v.d) {
      move_(ses, r.document_id, v.d, null, bucket_(hold.location_id, lot.lot_id, 'DAMAGED').stock_bucket_id, { rl: rl.receipt_line_id });
      ins_('DISCREPANCY', { owner_user_id: (userByRole_('QLK') || ses.user).user_id, count_line_id: null, document_id: r.document_id, receipt_line_id: rl.receipt_line_id,
        reason: 'Hàng lỗi, hỏng khi kiểm nhận', status: 'OPEN', delivery_receipt_id: null, description: pr.sku + ': ' + v.d + ' đơn vị không đạt', evidence_uri: null,
        resolved_at: null, resolution: null, delivery_package_id: null, task_line_id: null, delivery_shipment_line_id: null });
    }
    g += v.g; dd += v.d;
  });
  if (!g && !dd) throw new Error('Chưa nhập số lượng nhận');
  ins_('TASK_EVENT', { task_id: tk.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'COMPLETED', note: 'Cất ' + g + ' đơn vị' });
  setDoc_(d, 'CLOSED');
  return { code: code, docId: r.document_id, msg: 'Kiểm nhận ' + p.code + ': ' + g + ' đạt, ' + dd + ' lỗi chờ xử lý' + xmsg };
} };

function xdOne_(ses, r, tk, d, dock, lot, rl, db, xp, xq) {
  var xt = ins_('TASK', { kind: 'CROSS_DOCK', assigned_to_user_id: ses.user.user_id, pick_batch_id: null, due_at: addMin_(now_(), 60), document_id: xp.req.document_id,
    status: 'DONE', approved_by_user__id: null, created_by_user_id: ses.user.user_id, created_at: now_(), row_version: 1 });
  var xtl = ins_('TASK_LINE', { task_id: xt.task_id, allocation_id: xp.al.allocation_id, stock_hold_id: null, lot_id: lot.lot_id, from_location_id: dock.location_id,
    to_location_id: xp.stg.location_id, planned_qty: xq, actual_qty: xq, receipt_line_id: rl.receipt_line_id, completed_at: now_(), transfer_reservation_id: null, return_reservation_id: null });
  var xte = ins_('TASK_EXECUTION', { task_line_id: xtl.task_line_id, actor_user_id: ses.user.user_id, from_location_id: dock.location_id, to_location_id: xp.stg.location_id,
    actual_base_qty: xq, scanned_at: now_(), result: 'OK', reason: 'Chuyển thẳng cho ' + xp.req.code, idempotency_key: 'SCAN-' + key_() });
  move_(ses, r.document_id, xq, db.stock_bucket_id, bucket_(xp.stg.location_id, lot.lot_id, 'GOOD').stock_bucket_id, { te: xte.id });
  ins_('TASK_EVENT', { task_id: xt.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'COMPLETED', note: 'Chuyển thẳng ' + xq + ' sang ' + xp.stg.code });
  ins_('CROSS_DOCK_ASSIGNMENT', { receipt_line_id: rl.receipt_line_id, allocation_id: xp.al.allocation_id, approved_by_user_id: xp.ap.actor_id, approved_at: xp.ap.decided_at,
    base_qty: xq, task_line_id: xtl.task_line_id, status: 'COMPLETED' });
}
function xdDecisions_(poDocId) {
  var last = {};
  all_('APPROVAL', { document_id: poDocId }).filter(function (a) { return a.action === 'XDOCK_APPROVE' || a.action === 'XDOCK_REJECT'; })
    .sort(function (a, b) { return a.decided_at < b.decided_at ? -1 : a.decided_at > b.decided_at ? 1 : a.approval_id - b.approval_id; })
    .forEach(function (a) { var i; try { i = JSON.parse(a.reason); } catch (e) { return; } if (i && i.req && i.sku) last[i.sku + '|' + i.req] = { ap: a, info: i }; });
  return Object.keys(last).map(function (k) { return last[k]; }).filter(function (x) { return x.ap.action === 'XDOCK_APPROVE'; });
}
function xdInbound_(reqCode, sku) {
  return rows_('DOCUMENT').filter(function (d) { return d.kind === 'PURCHASE_ORDER' && d.status !== 'CLOSED' && d.status !== 'CANCELLED'; }).reduce(function (s, d) {
    return s + xdDecisions_(d.document_id).filter(function (x) { return x.info.req === reqCode && x.info.sku === sku; })
      .reduce(function (t, x) { return t + (Number(x.info.q) || 0); }, 0);
  }, 0);
}

function xdPlan_(po) {
  var plans = {}, why = [];
  xdDecisions_(po.document_id).forEach(function (x) {
    var info = x.info, req = q1_('DOCUMENT', { code: info.req });
    if (!req || ['APPROVED', 'PICKING'].indexOf(req.status) < 0) { why.push(info.req + ' chưa được duyệt hoặc đã đóng'); return; }
    var rln = all_('REQUEST_LINE', { supply_request_id: req.document_id }).filter(function (l) { return q1_('PRODUCT', { product_id: l.product_id }).sku === info.sku; })[0];
    var al = rln && alloc_(rln.request_line_id);
    if (!al) { why.push(info.req + ' chưa có phân bổ ' + info.sku); return; }
    var held = all_('STOCK_HOLD', { allocation_id: al.allocation_id }).reduce(function (a, h) { return a + Number(h.base_qty) - Number(h.released_qty); }, 0);
    var done = all_('CROSS_DOCK_ASSIGNMENT', { allocation_id: al.allocation_id }).filter(function (c) { return c.status !== 'REJECTED'; })
      .reduce(function (a, c) { return a + Number(c.base_qty); }, 0);
    var q = Math.min(Number(info.q), Number(al.base_qty) - held - done);
    if (!(q > 0)) { why.push('nhu cầu ' + info.sku + ' của ' + info.req + ' đã được giữ đủ từ tồn kho'); return; }
    var sr = q1_('SUPPLY_REQUEST', { supply_request_id: req.document_id });
    (plans[info.sku] = plans[info.sku] || []).push({ sku: info.sku, q: q, req: req, al: al, ap: x.ap, sr: sr, stg: stagingFor_(sr.branch_id) });
  });
  Object.keys(plans).forEach(function (k) { plans[k].sort(function (a, b) { return Number(a.sr.priority) - Number(b.sr.priority) || (String(a.sr.needed_at) < String(b.sr.needed_at) ? -1 : 1); }); });
  return { by: plans, why: why.length ? ' · không chuyển thẳng: ' + why.join('; ') : '' };
}
CMD.xdock_decide = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var d = doc_(p.po);
  if (d.kind !== 'PURCHASE_ORDER') throw new Error(p.po + ' không phải đơn mua');
  if (['CLOSED', 'CANCELLED'].indexOf(d.status) >= 0) throw new Error('Đơn mua ' + p.po + ' đã nhận xong hoặc đã huỷ');
  var pr = prod_(p.sku), q = Number(p.q);
  var pl = all_('PO_LINE', { po_id: d.document_id }).filter(function (l) { return String(l.product_id) === String(pr.product_id); })[0];
  if (!pl) throw new Error('Đơn mua ' + p.po + ' không có mã ' + p.sku);
  var req = q1_('DOCUMENT', { code: p.req }, 'Không có yêu cầu ' + p.req);
  if (['SUBMITTED', 'APPROVED', 'PICKING'].indexOf(req.status) < 0) throw new Error(p.req + ' không còn hiệu lực để chuyển thẳng');
  var rl = all_('REQUEST_LINE', { supply_request_id: req.document_id }).filter(function (l) { return String(l.product_id) === String(pr.product_id); })[0];
  if (!rl) throw new Error(p.req + ' không xin mã ' + p.sku);
  if (p.ok) {
    if (!(q > 0) || Math.floor(q) !== q) throw new Error('Số lượng chuyển thẳng phải là số nguyên dương');
    if (q > Number(rl.requested_qty)) throw new Error('Không chuyển thẳng quá số nhà sách xin (' + rl.requested_qty + ')');
    var other = xdDecisions_(d.document_id).filter(function (x) { return x.info.sku === p.sku && x.info.req !== p.req; }).reduce(function (s, x) { return s + Number(x.info.q); }, 0);
    var poq = Number(pl.ordered_qty);
    if (other + q > poq) throw new Error('Tổng chuyển thẳng ' + p.sku + ' vượt số đặt trên ' + p.po + ' (' + poq + ', đã dành ' + other + ')');
  }
  approval_(ses, d.document_id, p.ok ? 'XDOCK_APPROVE' : 'XDOCK_REJECT', JSON.stringify({ req: p.req, sku: p.sku, q: q }));
  return { code: p.po, docId: d.document_id, msg: (p.ok ? 'Duyệt' : 'Không duyệt') + ' chuyển thẳng ' + q + ' ' + p.sku + ' cho ' + p.req };
} };

CMD.submit_count = { perm: ['COUNT'], fn: function (ses, p) {
  var d = doc_(p.code); if (d.status !== 'IN_PROGRESS') throw new Error('Đợt kiểm kê không ở trạng thái đang đếm');
  var cnt = {}; (p.lines || []).forEach(function (l) { if (l.c === '' || l.c == null) throw new Error('Vui lòng nhập đủ số đếm'); cnt[l.sku] = Math.max(0, Number(l.c)); });
  var bySku = {}, owner = userByRole_('QLK') || ses.user, ndiff = 0;
  all_('COUNT_LINE', { count_session_id: d.document_id }).forEach(function (cl) {
    var b = q1_('STOCK_BUCKET', { stock_bucket_id: cl.stock_bucket_id }), sku = q1_('PRODUCT', { product_id: q1_('LOT', { lot_id: b.lot_id }).product_id }).sku;
    (bySku[sku] = bySku[sku] || []).push(cl);
  });
  Object.keys(bySku).forEach(function (sku) {
    if (cnt[sku] == null) throw new Error('Thiếu số đếm cho ' + sku);
    var L = bySku[sku], sys = L.reduce(function (s, c) { return s + Number(c.system_qty_at_cutoff); }, 0), diff = cnt[sku] - sys;
    L.forEach(function (cl, i) {
      var v = Number(cl.system_qty_at_cutoff) + (i === L.length - 1 ? diff : 0); if (v < 0) throw new Error('Số đếm ' + sku + ' không hợp lệ');
      var n = all_('COUNT_OBSERVATION', { count_line_id: cl.count_line_id }).length;
      ins_('COUNT_OBSERVATION', { count_line_id: cl.count_line_id, counter_user_id: ses.user.user_id, attempt_no: n + 1, counted_qty: v, counted_at: now_() });
      if (i === L.length - 1 && diff !== 0) {
        ndiff++;
        ins_('DISCREPANCY', { owner_user_id: owner.user_id, count_line_id: cl.count_line_id, document_id: d.document_id, receipt_line_id: null,
          reason: 'Chênh lệch kiểm kê ' + d.code, status: 'OPEN', delivery_receipt_id: null, description: sku + ': đếm ' + cnt[sku] + ', hệ thống ' + sys,
          evidence_uri: null, resolved_at: null, resolution: null, delivery_package_id: null, task_line_id: null, delivery_shipment_line_id: null });
      }
    });
  });
  setDoc_(d, ndiff ? 'COUNTED' : 'CLOSED');
  all_('TASK', { document_id: d.document_id, kind: 'COUNT' }).forEach(function (t) { upd_('TASK', t, { status: 'DONE', row_version: Number(t.row_version) + 1 }); });
  return { code: p.code, docId: d.document_id, msg: 'Gửi kết quả kiểm kê ' + p.code + (ndiff ? ' (' + ndiff + ' mã chênh lệch)' : '') };
} };

CMD.approve_adjustment = { perm: ['ADJ_APPROVE'], fn: function (ses, p) {
  var ds = q1_('DISCREPANCY', { discrepancy_id: p.id }, 'Không có chênh lệch ' + p.id);
  if (ds.status !== 'OPEN' || !ds.count_line_id) throw new Error('Chênh lệch không ở trạng thái chờ duyệt');
  var cl = q1_('COUNT_LINE', { count_line_id: ds.count_line_id }), obs = all_('COUNT_OBSERVATION', { count_line_id: cl.count_line_id }).sort(function (a, b) { return b.attempt_no - a.attempt_no; })[0];
  if (obs.counter_user_id == ses.user.user_id) throw new Error('Người đếm không được tự duyệt điều chỉnh');
  var diff = Number(obs.counted_qty) - Number(cl.system_qty_at_cutoff), cs = q1_('DOCUMENT', { document_id: cl.count_session_id });
  var ad = newDoc_(ses, 'ADJUSTMENT', freeCode_('DC-' + cs.code.replace('-', ''), 'DC-KK'), wh_().facility_id, 'POSTED', cs.code);
  ins_('ADJUSTMENT', { adjustment_id: ad.document_id, approved_by_user_id: ses.user.user_id, discrepancy_id: ds.discrepancy_id, approved_at: now_() });
  var al = ins_('ADJUSTMENT_LINE', { adjustment_id: ad.document_id, bucket_id: cl.stock_bucket_id, signed_qty: diff });
  if (diff < 0) move_(ses, ad.document_id, -diff, cl.stock_bucket_id, null, { al: al.adjustment_line_id });
  else move_(ses, ad.document_id, diff, null, cl.stock_bucket_id, { al: al.adjustment_line_id });
  upd_('DISCREPANCY', ds, { status: 'RESOLVED', resolved_at: now_(), resolution: 'ADJUSTED' });
  if (!all_('DISCREPANCY', { document_id: cs.document_id, status: 'OPEN' }).length && cs.status === 'COUNTED') setDoc_(cs, 'CLOSED');
  var sku = q1_('PRODUCT', { product_id: q1_('LOT', { lot_id: q1_('STOCK_BUCKET', { stock_bucket_id: cl.stock_bucket_id }).lot_id }).product_id }).sku;
  return { code: ad.code, docId: ad.document_id, msg: 'Quản lý kho duyệt điều chỉnh ' + sku + ' ' + (diff > 0 ? '+' : '') + diff };
} };

CMD.create_count = { perm: ['ADJ_APPROVE'], fn: function (ses, p) {
  var W = wh_(), zone = q1_('LOCATION', { facility_id: W.facility_id, code: p.zone }, 'Không có khu ' + p.zone);
  var code = nextCode_('KK-', 2), d = newDoc_(ses, 'COUNT_SESSION', code, W.facility_id, 'IN_PROGRESS', zone.code);
  ins_('COUNT_SESSION', { count_session_id: d.document_id, cutoff_at: now_(), movement_policy: 'FREEZE_ZONE', blind_count: 1 });
  var B = bal_(), n = 0;
  rows_('STOCK_BUCKET').forEach(function (b) {
    var l = q1_('LOCATION', { location_id: b.location_id });
    if (!l || l.parent_location_id != zone.location_id || b.condition !== 'GOOD' || !(B[b.stock_bucket_id] > 0)) return;
    ins_('COUNT_LINE', { stock_bucket_id: b.stock_bucket_id, count_session_id: d.document_id, system_qty_at_cutoff: B[b.stock_bucket_id] }); n++;
  });
  if (!n) throw new Error('Khu ' + p.zone + ' không có hàng để kiểm');
  ins_('TASK', { kind: 'COUNT', assigned_to_user_id: null, pick_batch_id: null, due_at: addMin_(now_(), 8 * 60), document_id: d.document_id, status: 'ASSIGNED',
    approved_by_user__id: ses.user.user_id, created_by_user_id: ses.user.user_id, created_at: now_(), row_version: 1 });
  return { code: code, docId: d.document_id, msg: 'Mở đợt kiểm kê ' + code + ' khu ' + zone.code };
} };

function cfg_(key, def) {
  var v = all_('CONFIG_ENTRY', { key: key }).sort(function (a, b) { return b.version - a.version; })[0];
  try { return v ? JSON.parse(v.value_json) : def; } catch (e) { return def; }
}
CMD.report_incident = { perm: ['TRIP_EXEC', 'TRIP_PLAN'], fn: function (ses, p) {
  var tr = q1_('TRIP', { trip_id: p.trip }, 'Không có chuyến'), cap = Number(cfg_('alert.trip_cost_cap_vnd', 300000)), cost = Number(p.cost || 0), over = cost > cap;
  var ev = ins_('TRIP_EVENT', { trip_id: tr.trip_id, trip_stop_id: null, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'INCIDENT',
    note: JSON.stringify({ type: p.type, plan: p.plan, delay: Number(p.delay || 0), cost: cost, st: over ? 'WAIT' : 'APPLIED' }), evidence_uri: null });
  if (over) ins_('ALERT', { document_id: null, stock_bucket_id: null, owner_user_id: (userByRole_('QLK') || ses.user).user_id, trip_id: tr.trip_id, type: 'TRIP_COST_CAP',
    dedup_key: 'INC:' + ev.trip_event_id, severity: 'MEDIUM', opened_at: now_(), closed_at: null, status: 'OPEN', due_at: addMin_(now_(), 60),
    reason: p.type + ': ' + p.plan + ' · phát sinh ' + cost + 'đ', resolution: null });
  else if (cost > 0) ins_('TRIP_COST', { recorded_by_user_id: ses.user.user_id, trip_id: tr.trip_id, category: 'INCIDENT', value_kind: 'ESTIMATE', amount: cost, currency: 'VND',
    reference: 'SC-' + ev.trip_event_id, evidence_uri: null, recorded_at: now_() });
  return { code: 'CH-' + ('0' + tr.trip_id).slice(-2), over: over, msg: 'Sự cố chuyến CH-' + ('0' + tr.trip_id).slice(-2) + ': ' + p.type + (over ? ' · chờ Quản lý kho duyệt' : ' · đã áp dụng phương án') };
} };
CMD.decide_incident = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var ev = q1_('TRIP_EVENT', { trip_event_id: p.event }, 'Không có sự cố'), a = q1_('ALERT', { dedup_key: 'INC:' + ev.trip_event_id }, 'Sự cố không chờ duyệt');
  if (a.status !== 'OPEN') throw new Error('Sự cố đã được xử lý');
  var n = JSON.parse(ev.note); n.st = p.ok ? 'APPLIED' : 'REJECTED';
  upd_('TRIP_EVENT', ev, { note: JSON.stringify(n) });
  upd_('ALERT', a, { status: 'CLOSED', closed_at: now_(), resolution: p.ok ? 'Đã duyệt phương án' : 'Từ chối phương án' });
  ins_('ALERT_ACTION', { alert_id: a.alert_id, actor_user_id: ses.user.user_id, action: p.ok ? 'APPROVE' : 'REJECT', occurred_at: now_(), note: null, next_review_at: null });
  if (p.ok && n.cost > 0) ins_('TRIP_COST', { recorded_by_user_id: ses.user.user_id, trip_id: ev.trip_id, category: 'INCIDENT', value_kind: 'ESTIMATE', amount: n.cost, currency: 'VND',
    reference: 'SC-' + ev.trip_event_id, evidence_uri: null, recorded_at: now_() });
  return { msg: 'Quản lý kho ' + (p.ok ? 'duyệt' : 'từ chối') + ' phương án điều chỉnh chuyến CH-' + ('0' + ev.trip_id).slice(-2) };
} };

CMD.create_transfer = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var a = facByName_(p.from), b = facByName_(p.to), pr = prod_(p.sku), q = Number(p.q);
  if(a.kind!=='BRANCH'||b.kind!=='BRANCH')throw new Error('Chỉ điều chuyển giữa các nhà sách');
  checkBranch_(a.facility_id,pr.product_id,q,false);
  if (a.facility_id == b.facility_id) throw new Error('Nơi gửi và nơi nhận phải khác nhau');
  if (!(q > 0)) throw new Error('Số lượng phải lớn hơn 0');
  var code = nextCode_('DC-0', 3), d = newDoc_(ses, 'TRANSFER_ORDER', code, a.facility_id, 'APPROVED', null);
  ins_('TRANSFER_ORDER', { transfer_order_id: d.document_id, source_facility_id: a.facility_id, destination_id: b.facility_id, approved_by_user_id: ses.user.user_id });
  approval_(ses, d.document_id, 'APPROVE', null);
  var tl = ins_('TRANSFER_LINE', { transfer_id: d.document_id, product_id: pr.product_id, uom_id: pr.base_uom_id, quantity: q });
  var back = loc_(a.facility_id, 'KHO-NS') || rows_('LOCATION').filter(function (l) { return l.facility_id == a.facility_id; })[0];
  ins_('TRANSFER_RESERVATION', { transfer_line_id: tl.transfer_line_id, stock_bucket_id: bucket_(back.location_id, oldestLot_(pr.product_id).lot_id, 'GOOD').stock_bucket_id,
    base_qty: q, consumed_qty: 0, released_qty: 0, status: 'ACTIVE' });
  return { code: code, docId: d.document_id, msg: 'Quản lý kho lập lệnh điều chuyển ' + code + ': ' + q + ' ' + pr.name + ' từ ' + a.name + ' đến ' + b.name };
} };
CMD.ship_transfer = { perm: ['TRANSFER'], fn: function (ses, p) {
  var d = doc_(p.code), to = q1_('TRANSFER_ORDER', { transfer_order_id: d.document_id }); inScope_(ses, to.source_facility_id);
  if (d.status !== 'APPROVED') throw new Error('Lệnh không ở trạng thái chờ xuất');
  var tl = all_('TRANSFER_LINE', { transfer_id: d.document_id })[0], rs = q1_('TRANSFER_RESERVATION', { transfer_line_id: tl.transfer_line_id });
  checkBranch_(to.source_facility_id,tl.product_id,tl.quantity,false,d.document_id);
  var sd = newDoc_(ses, 'SHIPMENT', freeCode_('PX-' + p.code.slice(3), 'PX-'), to.source_facility_id, 'DISPATCHED', p.code);
  ins_('SHIPMENT', { shipment_id: sd.document_id, destination_id: to.destination_id, packed_by_use_id: ses.user.user_id, dispatched_at: now_(), handover_at: now_(),
    handed_over_by_user_id: ses.user.user_id, accepted_by_user_id: null });
  pack_(ses, sd, [{ lot: q1_('STOCK_BUCKET', { stock_bucket_id: rs.stock_bucket_id }).lot_id, qty: Number(tl.quantity), trl: tl.transfer_line_id }], {});
  upd_('TRANSFER_RESERVATION', rs, { consumed_qty: tl.quantity, status: 'CONSUMED' });
  setDoc_(d, 'IN_TRANSIT');
  return { code: p.code, docId: d.document_id, msg: facById_(to.source_facility_id).name + ' xuất ' + tl.quantity + ' theo lệnh ' + p.code };
} };
CMD.receive_transfer = { perm: ['TRANSFER'], fn: function (ses, p) {
  var d = doc_(p.code), to = q1_('TRANSFER_ORDER', { transfer_order_id: d.document_id }); inScope_(ses, to.destination_id);
  if (d.status !== 'IN_TRANSIT') throw new Error('Lệnh chưa được xuất');
  var tl = all_('TRANSFER_LINE', { transfer_id: d.document_id })[0], sl = q1_('SHIPMENT_LINE', { transfer_line_id: tl.transfer_line_id }), x = Number(sl.base_qty);
  var r = Math.max(0, Math.min(x, Number(p.r) || 0));
  if(Number(p.r)>x)throw new Error('Số nhận vượt số đã xuất');
  var rc = newDoc_(ses, 'RECEIPT', freeCode_('PN-' + p.code.slice(3), 'PN-'), to.destination_id, 'POSTED', p.code);
  ins_('RECEIPT', { receipt_id: rc.document_id, po_id: null, return_order_id: null, transfer_id: d.document_id, received_at: now_(), appointment_id: null });
  var rl = ins_('RECEIPT_LINE', { receipt_id: rc.document_id, po_line_id: null, return_line_id: null, transfer_line_id: tl.transfer_line_id, product_id: tl.product_id,
    uom_id: tl.uom_id, actual_qty: r, accepted_qty: r, rejected_qty: 0, condition_note: r < x ? 'Thiếu ' + (x - r) + ' so với phiếu' : null, inspected_by_user_id: ses.user.user_id,
    inspected_at: now_(), source_po_id: null, source_return_id: null, source_transfer_id: d.document_id });
  if (r < x) ins_('DISCREPANCY', { owner_user_id: (userByRole_('QLK') || ses.user).user_id, count_line_id: null, document_id: rc.document_id, receipt_line_id: rl.receipt_line_id,
    reason: 'Thiếu ' + (x - r) + ' so với phiếu điều chuyển', status: 'OPEN', delivery_receipt_id: null, description: facById_(to.destination_id).name + ' nhận ' + r + '/' + x,
    evidence_uri: null, resolved_at: null, resolution: null, delivery_package_id: null, task_line_id: null, delivery_shipment_line_id: null });
  setDoc_(q1_('DOCUMENT', { document_id: sl.shipment_id }), 'DELIVERED');
  all_('PACKAGE', { shipment_id: sl.shipment_id }).forEach(function (k) { upd_('PACKAGE', k, { status: 'DELIVERED' }); });
  setDoc_(d, r < x ? 'RECEIVED_WITH_DIFF' : 'CLOSED');
  return { code: p.code, docId: d.document_id, msg: facById_(to.destination_id).name + ' nhận ' + r + '/' + x + ' theo lệnh ' + p.code };
} };
CMD.create_return = { perm: ['REQ_CREATE'], fn: function (ses, p) {
  var br = myBranch_(ses), pr = prod_(p.sku), q = Number(p.q);
  if (!(q > 0)) throw new Error('Số lượng phải lớn hơn 0');
  if (!p.why || !String(p.why).trim()) throw new Error('Cần ghi lý do trả');
  checkBranch_(br.facility_id,pr.product_id,q,true);
  var code = nextCode_('TR-0', 2), d = newDoc_(ses, 'RETURN_ORDER', code, br.facility_id, 'SUBMITTED', null);
  ins_('RETURN_ORDER', { return_order_id: d.document_id, source_facility_id: br.facility_id, approved_by_user_id: null, supplier_id: null, kind: 'BRANCH_RETURN',
    reason: String(p.why).trim(), supplier_result: null, supplier_responded_at: null, supplier_reference: null, decision_reason: null });
  ins_('RETURN_LINE', { product_id: pr.product_id, return_order_id: d.document_id, original_package_id: null, uom_id: pr.base_uom_id, declared_qty: q, reason: String(p.why).trim(),
    approved_qty: null, original_shipment_line_id: null });
  return { code: code, docId: d.document_id, msg: br.name + ' gửi đề nghị trả hàng ' + code };
} };
CMD.decide_return = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var d = doc_(p.code), ro = q1_('RETURN_ORDER', { return_order_id: d.document_id });
  if (d.status !== 'SUBMITTED') throw new Error('Đề nghị không ở trạng thái chờ duyệt');
  if(p.ok)all_('RETURN_LINE',{return_order_id:d.document_id}).forEach(l=>{if(!l.original_shipment_line_id)checkBranch_(ro.source_facility_id,l.product_id,l.declared_qty,true,d.document_id)});
  var why = p.ok ? 'Đúng chính sách đổi trả' : (p.reason || 'Không đủ điều kiện trả theo quy tắc');
  upd_('RETURN_ORDER', ro, { approved_by_user_id: ses.user.user_id, decision_reason: why });
  all_('RETURN_LINE', { return_order_id: d.document_id }).forEach(function (l) { upd_('RETURN_LINE', l, { approved_qty: p.ok ? l.declared_qty : 0 }); });
  setDoc_(d, p.ok ? 'APPROVED' : 'REJECTED'); approval_(ses, d.document_id, p.ok ? 'APPROVE' : 'REJECT', why);
  return { code: p.code, docId: d.document_id, msg: 'Quản lý kho ' + (p.ok ? 'duyệt' : 'từ chối') + ' đề nghị trả ' + p.code };
} };

CMD.receive_return = { perm: ['INBOUND'], fn: function (ses, p) {
  var d = doc_(p.code); if (['APPROVED', 'PARTIALLY_RECEIVED'].indexOf(d.status) < 0) throw new Error('Đề nghị trả chưa được duyệt hoặc đã đóng');
  var rl0 = all_('RETURN_LINE', { return_order_id: d.document_id })[0], g = Math.max(0, Number(p.g) || 0), bd = Math.max(0, Number(p.bd) || 0);
  var appr = Number(rl0.approved_qty != null ? rl0.approved_qty : rl0.declared_qty);
  var got0 = all_('RECEIPT_LINE', { return_line_id: rl0.return_line_id }).reduce(function (s, x) { return s + Number(x.actual_qty); }, 0), left = appr - got0;
  if (!g && !bd && !p.close) throw new Error('Chưa nhập số lượng nhận');
  if(g+bd&&!rl0.original_shipment_line_id)checkBranch_(q1_('RETURN_ORDER',{return_order_id:d.document_id}).source_facility_id,rl0.product_id,g+bd,true,d.document_id);
  if (g + bd > left) throw new Error('Số nhận vượt số còn phải nhận (' + left + ' trong ' + appr + ' được duyệt trả)');
  var why = String(p.reason || '').trim();
  if (p.close && g + bd < left && !why) throw new Error('Kết thúc khi còn thiếu ' + (left - g - bd) + ' cần ghi lý do');
  var osl = rl0.original_shipment_line_id ? q1_('SHIPMENT_LINE', { shipment_line_id: rl0.original_shipment_line_id }) : null;
  var lot = osl ? q1_('LOT', { lot_id: osl.lot_id }) : oldestLot_(rl0.product_id), rc = null;
  if (g || bd) {
    rc = newDoc_(ses, 'RECEIPT', freeCode_('PN-R' + p.code.slice(3), 'PN-R'), wh_().facility_id, 'POSTED', p.code);
    ins_('RECEIPT', { receipt_id: rc.document_id, po_id: null, return_order_id: d.document_id, transfer_id: null, received_at: now_(), appointment_id: null });
    var rl = ins_('RECEIPT_LINE', { receipt_id: rc.document_id, po_line_id: null, return_line_id: rl0.return_line_id, transfer_line_id: null, product_id: rl0.product_id,
      uom_id: rl0.uom_id, actual_qty: g + bd, accepted_qty: g, rejected_qty: bd, condition_note: bd ? bd + ' lỗi chờ xử lý' : 'Còn tốt', inspected_by_user_id: ses.user.user_id,
      inspected_at: now_(), source_po_id: null, source_return_id: d.document_id, source_transfer_id: null });
    if (g) { BAL = null; putPlan_(rl0.product_id, g).parts.forEach(function (pt) { move_(ses, rc.document_id, pt.q, null, bucket_(pt.loc.location_id, lot.lot_id, 'GOOD').stock_bucket_id, { rl: rl.receipt_line_id }); BAL = null; }); }
    if (bd) move_(ses, rc.document_id, bd, null, bucket_(kindLoc_('HOLD').location_id, lot.lot_id, 'DAMAGED').stock_bucket_id, { rl: rl.receipt_line_id });
  }
  var rest = left - g - bd, st = rest === 0 ? 'CLOSED' : p.close ? 'CLOSED_WITH_DIFF' : 'PARTIALLY_RECEIVED';
  var lastRl = all_('RECEIPT_LINE', { return_line_id: rl0.return_line_id }).pop();
  if (st === 'CLOSED_WITH_DIFF' && !lastRl) throw new Error('Chưa nhận lần nào nên chưa thể kết thúc – nếu nhà sách không gửi hàng, hãy từ chối đề nghị trả');
  if (st === 'CLOSED_WITH_DIFF')
    ins_('DISCREPANCY', { owner_user_id: (userByRole_('QLK') || ses.user).user_id, count_line_id: null, document_id: d.document_id, receipt_line_id: lastRl.receipt_line_id,
      reason: 'Hàng trả về thiếu so với số được duyệt', status: 'OPEN', delivery_receipt_id: null, description: p.code + ': duyệt trả ' + appr + ', đã nhận ' + (appr - rest) + ', thiếu ' + rest + ' – ' + why,
      evidence_uri: null, resolved_at: null, resolution: null, delivery_package_id: null, task_line_id: null, delivery_shipment_line_id: null });
  setDoc_(d, st);
  return { code: p.code, docId: d.document_id, status: st, left: rest,
    msg: 'Kiểm nhận hàng trả ' + p.code + ': ' + g + ' đạt' + (bd ? ', ' + bd + ' lỗi chờ xử lý' : '') + (st === 'PARTIALLY_RECEIVED' ? ' · còn chờ ' + rest : st === 'CLOSED_WITH_DIFF' ? ' · kết thúc thiếu ' + rest + ', đã lập hồ sơ sai lệch' : '') };
} };

CMD.wait_decide = { perm: ['ADJ_APPROVE'], fn: function (ses, p) {
  var w = q1_('WAIT_CASE', { wait_case_id: p.id }, 'Không có hồ sơ hàng chờ');
  if(w.closed_at||w.status==='CLOSED')throw new Error('Hồ sơ đã đóng');
  if(typeof p.plan!=='string'||!p.plan.trim()||/^(undefined|null)$/i.test(p.plan.trim()))throw new Error('Cần chọn phương án xử lý');
  p.plan=p.plan.trim();
  upd_('WAIT_CASE', w, { resolution: String(p.plan).slice(0, 250), status: 'DECIDED', next_review_at: addMin_(now_(), 3 * 24 * 60) });
  return { msg: 'Quản lý kho chọn phương án cho ' + (String(w.action_note || '').match(/^HC-\d+/) || ['HC-' + w.wait_case_id])[0] + ': ' + p.plan };
} };
CMD.wait_create = { perm: ['ADJ_APPROVE', 'INBOUND', 'COUNT', 'PICK'], fn: function (ses, p) {
  var pr = prod_(p.sku), bin = mainBin_(pr.product_id), lot = oldestLot_(pr.product_id), n = 0;
  rows_('WAIT_CASE').forEach(function (w) { var m = String(w.action_note || '').match(/^HC-(\d+)/); if (m) n = Math.max(n, Number(m[1])); });
  var code = 'HC-' + (n + 1);
  ins_('WAIT_CASE', { owner_user_id: ses.user.user_id, stock_bucket_id: bucket_(bin.location_id, lot.lot_id, 'GOOD').stock_bucket_id, document_id: null, base_qty: Number(p.q),
    reason: p.why, entered_at: now_(), due_at: p.due || addMin_(now_(), 14 * 24 * 60), closed_at: null, resolution: null, status: 'OPEN',
    action_note: code + ': chờ quyết định của quản lý kho', next_review_at: null });
  return { code: code, msg: 'Ghi hàng chờ phát sinh ' + code };
} };

function latestRun_() { return rows_('FORECAST_RUN').sort(function (a, b) { return b.generated_at > a.generated_at ? 1 : -1; })[0]; }
CMD.forecast_adjust = { perm: ['FORECAST'], fn: function (ses, p) {
  var run = latestRun_(), pct = Number(p.p);
  if (!run) throw new Error('Chưa có lần chạy dự báo');
  if (!isFinite(pct) || Math.abs(pct) > 50) throw new Error('Mức điều chỉnh tối đa ±50%');
  if (!p.why || !String(p.why).trim()) throw new Error('Cần ghi lý do điều chỉnh');
  var sgk = {}; rows_('PRODUCT').forEach(function (x) { if (/^SGK-/.test(x.sku)) sgk[x.product_id] = 1; });
  var weeks = all_('FORECAST_VALUE', { forecast_run_id: run.forecast_run_id }).map(function (v) { return v.target_week; }).filter(function (w) { return w >= today_(); }).sort();
  var wk = weeks[0] || all_('FORECAST_VALUE', { forecast_run_id: run.forecast_run_id }).map(function (v) { return v.target_week; }).sort().pop(), n = 0;
  all_('FORECAST_VALUE', { forecast_run_id: run.forecast_run_id, target_week: wk }).forEach(function (v) {
    if (!sgk[v.product_id]) return;
    all_('FORECAST_OVERRIDE', { forecast_run_id: v.forecast_run_id, branch_id: v.branch_id, product_id: v.product_id, target_week: wk }).forEach(function (o) {
      if (!o.superseded_at) upd_('FORECAST_OVERRIDE', o, { superseded_at: now_() }); });
    ins_('FORECAST_OVERRIDE', { forecast_run_id: v.forecast_run_id, branch_id: v.branch_id, product_id: v.product_id, target_week: wk,
      adjusted_qty: Math.max(0, Math.round(Number(v.point_qty) * (1 + pct / 100) * 10) / 10), reason: '[' + (pct > 0 ? '+' : '') + pct + '%] ' + String(p.why).trim(),
      adjusted_by_user_id: ses.user.user_id, adjusted_at: now_(), superseded_at: null });
    n++;
  });
  return { msg: 'Điều chỉnh dự báo SGK ' + (pct > 0 ? '+' : '') + pct + '%: ' + p.why + ' (' + n + ' dòng, tuần ' + wk + ')' };
} };
CMD.forecast_send = { perm: ['FORECAST'], fn: function (ses, p) {
  var run = latestRun_(), W = wh_(), status = p.draft ? 'PROPOSED' : 'SENT_TO_PURCHASING', n = 0;
  var pr = ins_('PROPOSAL', { parent_proposal_id: null, scenario_id: null, created_by_user_id: ses.user.user_id, approved_by_user_id: p.draft ? null : ses.user.user_id,
    opt_run_id: null, source_forecast_run_id: run ? run.forecast_run_id : null, kind: 'REPLENISHMENT', status: status, created_at: now_(),
    decided_at: p.draft ? null : now_(), reason: p.reason || ('Kịch bản ' + (p.scenario || 'cơ sở')), sent_to_purchasing_at: p.draft ? null : now_(), purchasing_reference: null });
  (p.lines || []).forEach(function (l) {
    var x = prod_(l.sku), pol = all_('REPLENISH_POLICY', { facility_id: W.facility_id, product_id: x.product_id }).pop();
    ins_('REPLENISH_PROPOSAL_LINE', { facility_id: W.facility_id, proposal_id: pr.proposal_id, product_id: x.product_id, proposed_base_qty: Math.max(0, Number(l.q) || 0),
      target_date: today_(), request_line_id: null, gross_need_qty: Number(l.need || l.q || 0), available_qty: Number(l.avail || 0), inbound_due_qty: Number(l.inb || 0),
      safety_qty: pol ? pol.safety_qty : 0, lead_time_days: pol ? pol.lead_time_days : 5 });
    n++;
  });
  return { msg: (p.draft ? 'Trợ lý AI tạo đề xuất bổ sung ' : 'Gửi đề xuất nhập ròng cho Bộ phận mua hàng ') + n + ' mã' + (p.draft ? ', chờ Quản lý kho duyệt' : '') };
} };

CMD.catalog_update = { perm: ['CATALOG'], fn: function (ses, p) {
  var x = prod_(p.sku), ch = {}, msgs = [];
  if (p.name && p.name !== x.name) { ch.name = p.name; msgs.push('tên'); }
  if (p.grp) {
    var c = q1_('CATEGORY', { name: p.grp }) || ins_('CATEGORY', { parent_category_id: null, name: p.grp });
    if (c.category_id != x.category_id) { ch.category_id = c.category_id; msgs.push('nhóm'); }
  }
  if (Object.keys(ch).length) upd_('PRODUCT', x, ch);
  if (p.price != null && p.price !== '') {
    var np = Number(p.price); if (!(np > 0)) throw new Error('Giá bìa phải lớn hơn 0');
    var cur = all_('PRODUCT_PRICE', { product_id: x.product_id }).filter(function (r) { return !r.valid_until; })[0];
    if (!cur || Number(cur.list_price_vnd) !== np) {
      var pct = cur && cur.purchase_discount_pct != null && cur.purchase_discount_pct !== '' ? Number(cur.purchase_discount_pct) : null;
      var cost = pct != null ? Math.round(np * (100 - pct) / 100 / 100) * 100 : (cur && cur.cost_price_vnd ? Math.min(Number(cur.cost_price_vnd), np) : null);
      var row = { product_id: x.product_id, list_price_vnd: np, purchase_discount_pct: pct, cost_price_vnd: cost, cost_basis: cur ? cur.cost_basis : 'ESTIMATE',
        valid_from: today_(), valid_until: null, source: 'Cập nhật trên màn Danh mục', recorded_by_user_id: ses.user.user_id, recorded_at: now_() };
      if (cur && String(cur.valid_from).slice(0, 10) === today_()) upd_('PRODUCT_PRICE', cur, row);
      else { if (cur) upd_('PRODUCT_PRICE', cur, { valid_until: today_() }); ins_('PRODUCT_PRICE', row); }
      msgs.push('giá bìa ' + np.toLocaleString('vi-VN') + 'đ');
    }
  }
  var W = wh_();
  if (p.loc) {
    var cur = binsOf_(x.product_id).filter(function (c) { return c.qty > 0; }), code = String(p.loc).trim().toUpperCase();
    var to = loc_(W.facility_id, code);
    if (!to) {
      var z = loc_(W.facility_id, 'Z' + code[0]); if (!z || !/^[A-Z]\d+-\d+$/.test(code)) throw new Error('Vị trí ' + code + ' không hợp lệ (dạng A1-03, khu A–D)');
      to = ins_('LOCATION', { parent_location_id: z.location_id, facility_id: W.facility_id, code: code, kind: 'BIN', capacity_m3: 6, max_kg: 800, active: 1 });
    }
    var moving = cur.filter(function (c) { return c.b.location_id != to.location_id; });
    if (moving.length) {
      var d = newDoc_(ses, 'RELOCATION', nextCode_('CV-', 4), W.facility_id, 'POSTED', x.sku);
      moving.forEach(function (c) { move_(ses, d.document_id, c.qty - held_(c.b.stock_bucket_id), c.b.stock_bucket_id, bucket_(to.location_id, c.lot.lot_id, 'GOOD').stock_bucket_id); });
      msgs.push('vị trí → ' + code);
    }
  }
  if (p.min != null) {
    var pol = all_('REPLENISH_POLICY', { facility_id: W.facility_id, product_id: x.product_id }).filter(function (r) { return !r.valid_until; })[0];
    if (!pol || Number(pol.safety_qty) !== Number(p.min)) {
      if (pol && pol.valid_from === today_()) upd_('REPLENISH_POLICY', pol, { safety_qty: Number(p.min) });
      else {
        if (pol) upd_('REPLENISH_POLICY', pol, { valid_until: today_() });
        ins_('REPLENISH_POLICY', { facility_id: W.facility_id, product_id: x.product_id, valid_from: today_(), valid_until: null, lead_time_days: pol ? pol.lead_time_days : 5,
          safety_qty: Number(p.min), review_cycle_days: pol ? pol.review_cycle_days : 7 });
      }
      msgs.push('ngưỡng');
    }
  }
  if (p.tg != null) setCfg_(ses, 'stock.max.' + x.sku, Number(p.tg));
  return { msg: 'Cập nhật danh mục: ' + x.sku + (msgs.length ? ' (' + msgs.join(', ') + ')' : '') };
} };
function setCfg_(ses, key, val) {
  var cur = all_('CONFIG_ENTRY', { key: key }).sort(function (a, b) { return b.version - a.version; })[0];
  if (cur && cur.value_json === JSON.stringify(val)) return false;
  ins_('CONFIG_ENTRY', { key: key, version: cur ? Number(cur.version) + 1 : 1, value_json: JSON.stringify(val), changed_by_user_id: ses.user.user_id, changed_at: now_() });
  return true;
}

function affBaskets_(days) {
  var t0 = days > 0 ? fmt_(new Date(Date.parse(now_().replace(' ', 'T') + '+07:00') - days * 864e5)) : '', D = {}, B = {}, P = {};
  rows_('DOCUMENT').forEach(function (d) { if (d.kind === 'SUPPLY_REQUEST' && ['REJECTED', 'CANCELLED'].indexOf(d.status) < 0 && String(d.created_at) >= t0) D[d.document_id] = d; });
  rows_('REQUEST_LINE').forEach(function (l) { if (D[l.supply_request_id] && Number(l.requested_qty) > 0) (B[l.supply_request_id] = B[l.supply_request_id] || {})[l.product_id] = 1; });
  var ids = Object.keys(B), first = '', last = '';
  ids.forEach(function (k) { var c = String(D[k].created_at); if (!first || c < first) first = c; if (c > last) last = c; });
  return { baskets: ids.map(function (k) { return Object.keys(B[k]).map(Number); }), first: first, last: last };
}
function affRules_(bk, minSup, minConf, minLift) {
  var n = bk.length, c1 = {}, c2 = {}, out = [];
  bk.forEach(function (b) { b.forEach(function (x) { c1[x] = (c1[x] || 0) + 1; });
    for (var i = 0; i < b.length; i++) for (var j = 0; j < b.length; j++) if (i !== j) { var k = b[i] + '|' + b[j]; c2[k] = (c2[k] || 0) + 1; } });
  Object.keys(c2).forEach(function (k) {
    var ab = k.split('|').map(Number), nab = c2[k], sup = nab / n, conf = nab / c1[ab[0]], lift = conf / (c1[ab[1]] / n);
    if (sup >= minSup && conf >= minConf && lift >= minLift) out.push({ a: ab[0], b: ab[1], n: nab, sup: sup, conf: conf, lift: lift });
  });
  return out.sort(function (x, y) { return y.lift - x.lift || y.conf - x.conf || y.n - x.n; });
}
CMD.affinity_run = { perm: ['CATALOG'], fn: function (ses, p) {
  var days = whole_(p.days == null ? 90 : p.days, 0, 3650), minSup = Number(p.minSup), minConf = Number(p.minConf), minLift = Number(p.minLift);
  if (!(minSup >= 0.01 && minSup <= 1)) throw new Error('Support tối thiểu phải từ 1% đến 100%');
  if (!(minConf >= 0.05 && minConf <= 1)) throw new Error('Confidence tối thiểu phải từ 5% đến 100%');
  if (!(minLift >= 0 && minLift <= 20)) throw new Error('Lift tối thiểu phải từ 0 đến 20');
  var bk = affBaskets_(days), W = wh_();
  if (bk.baskets.length < 20) throw new Error('Chưa đủ dữ liệu: chỉ có ' + bk.baskets.length + ' yêu cầu cấp hàng trong khoảng đã chọn (cần ít nhất 20). Giữ nguyên luật cũ.');
  var all = affRules_(bk.baskets, minSup, minConf, minLift), keep = all.slice(0, 30);
  var dv = rows_('DATASET_VERSION').filter(function (v) { return v.kind === 'SALES_WEEKLY'; }).sort(function (a, b) { return b.dataset_version_id - a.dataset_version_id; })[0] || rows_('DATASET_VERSION')[0];
  var run = ins_('OPT_RUN', { model_version_id: null, created_by_user_id: ses.user.user_id, kind: 'AFFINITY', started_at: now_(), dataset_version_id: dv.dataset_version_id, facility_id: W.facility_id,
    baseline_method: 'Không có', parameters_json: JSON.stringify({ so_ngay: days, min_support: minSup, min_confidence: minConf, min_lift: minLift, nguon: 'REQUEST_LINE' }),
    metrics_json: JSON.stringify({ so_gio: bk.baskets.length, so_luat: keep.length, so_luat_dat_nguong: all.length, tu: bk.first.slice(0, 10), den: bk.last.slice(0, 10),
      so_tuan: Math.max(1, Math.round((Date.parse(bk.last.slice(0, 10)) - Date.parse(bk.first.slice(0, 10))) / 6048e5) || 1) }),
    completed_at: now_(), status: 'COMPLETED' });
  keep.forEach(function (r) {
    var ar = ins_('AFFINITY_RULE', { opt_run_id: run.opt_run_id, support: Math.round(r.sup * 1000) / 1000, confidence: Math.round(r.conf * 1000) / 1000, lift: Math.round(r.lift * 1000) / 1000 });
    ins_('RULE_ITEM', { affinity_rule_id: ar.affinity_rule_id, product_id: r.a, side: 'LHS' });
    ins_('RULE_ITEM', { affinity_rule_id: ar.affinity_rule_id, product_id: r.b, side: 'RHS' });
  });
  return { msg: 'Phân tích ' + bk.baskets.length + ' yêu cầu cấp hàng: ' + all.length + ' luật đạt ngưỡng, lưu ' + keep.length + ' luật mạnh nhất' };
} };
function latestAff_() {
  var run = rows_('OPT_RUN').filter(function (r) { return r.kind === 'AFFINITY' && r.status === 'COMPLETED'; }).sort(function (a, b) { return b.opt_run_id - a.opt_run_id; })[0];
  if (!run) return null;
  var items = {}; rows_('RULE_ITEM').forEach(function (i) { (items[i.affinity_rule_id] = items[i.affinity_rule_id] || []).push(i); });
  var m = {}; try { m = JSON.parse(run.metrics_json || '{}'); } catch (e) {}
  return { run: run, weeks: Number(m.so_tuan) || 12, baskets: Number(m.so_gio) || 0, rules: all_('AFFINITY_RULE', { opt_run_id: run.opt_run_id }).map(function (r) {
    var it = items[r.affinity_rule_id] || [], a = it.filter(function (x) { return x.side === 'LHS'; })[0], b = it.filter(function (x) { return x.side === 'RHS'; })[0];
    return a && b ? { a: Number(a.product_id), b: Number(b.product_id), sup: Number(r.support), conf: Number(r.confidence), lift: Number(r.lift) } : null; }).filter(Boolean) };
}
function locXY_() {
  var act = {}, xy = {};
  rows_('LAYOUT_VERSION').forEach(function (v) { if (v.status === 'ACTIVE') act[v.layout_version_id] = 1; });
  rows_('LOCATION_REVISION').forEach(function (r) { if (act[r.layout_version_id] && !xy[r.location_id]) xy[r.location_id] = { x: Number(r.x_m), y: Number(r.y_m) }; });
  rows_('LOCATION_REVISION').forEach(function (r) { if (!xy[r.location_id]) xy[r.location_id] = { x: Number(r.x_m), y: Number(r.y_m) }; });
  return xy;
}

CMD.slot_propose = { perm: ['CATALOG'], fn: function (ses, p) {
  var A = latestAff_(); if (!A || !A.rules.length) throw new Error('Chưa có luật kết hợp. Hãy chạy phân tích trước.');
  var maxMoves = whole_(p.maxMoves == null ? 3 : p.maxMoves, 1, 10), horizon = whole_(p.weeks == null ? 12 : p.weeks, 1, 52);
  var xy = locXY_(), loads = binLoads_(), res = (peakPlanCfg_() || {}).res || {}, binOf = {}, single = {}, codeOf = {};
  Object.keys(loads).forEach(function (k) { var o = loads[k], ps = Object.keys(o.pids).filter(function (x) { return o.pids[x] > 0; }); codeOf[k] = o.l.code;
    if (ps.length === 1) single[k] = Number(ps[0]); ps.forEach(function (pid) { var cur = binOf[pid]; if (!cur || o.pids[pid] > loads[cur].pids[pid]) binOf[pid] = k; }); });
  var multi = {}; Object.keys(loads).forEach(function (k) { Object.keys(loads[k].pids).forEach(function (pid) { if (loads[k].pids[pid] > 0 && binOf[pid] != k) multi[pid] = 1; }); });

  var W = {}; A.rules.forEach(function (r) { var k = Math.min(r.a, r.b) + '|' + Math.max(r.a, r.b); W[k] = Math.max(W[k] || 0, r.sup * A.baskets / A.weeks); });
  var pairs = Object.keys(W).map(function (k) { var ab = k.split('|').map(Number); return { a: ab[0], b: ab[1], w: W[k] }; });
  var zoneOf = function (loc) { return rackKey_(codeOf[loc]).z; }, d = function (l1, l2) { var a = xy[l1], b = xy[l2]; return a && b ? Math.abs(a.x - b.x) + Math.abs(a.y - b.y) : 0; };
  var place = {}; Object.keys(binOf).forEach(function (pid) { place[pid] = binOf[pid]; });
  var F = function (pl) { return pairs.reduce(function (s, q) { var la = pl[q.a], lb = pl[q.b]; return la && lb && zoneOf(la) === zoneOf(lb) ? s + q.w * d(la, lb) : s; }, 0); };
  var fits = function (loc, pid, qty) { var u = uomOf_(pid), o = loads[loc]; return (!u.kg || qty * u.kg <= Number(o.l.max_kg)) && (!u.m3 || qty * u.m3 <= Number(o.l.capacity_m3)); };
  var qtyOf = function (pid, loc) { return loads[loc].pids[pid] || 0; };
  var F0 = F(place), moved = {}, plan = [], used = 0;
  while (used < maxMoves) {
    var best = null, cur = F(place);
    pairs.forEach(function (q) {
      var la = place[q.a], lb = place[q.b]; if (!la || !lb || zoneOf(la) !== zoneOf(lb) || d(la, lb) <= 3) return;
      [[q.b, q.a], [q.a, q.b]].forEach(function (mv) {
        var m = mv[0], anchor = place[mv[1]], src = place[m]; if (moved[m] || multi[m] || single[src] !== m) return;
        Object.keys(loads).filter(function (t) { return t != src && zoneOf(t) === zoneOf(src) && d(anchor, t) < d(anchor, src) - 2 && (!res[codeOf[t]] || res[codeOf[t]] === String((q1_('PRODUCT', { product_id: m }) || {}).sku)); })
          .sort(function (x, y) { return d(anchor, x) - d(anchor, y); }).slice(0, 6).forEach(function (t) {
            var c = single[t], empty = !Object.keys(loads[t].pids).some(function (x) { return loads[t].pids[x] > 0; }), cost = 0, pl = {};
            if (!empty && (c == null || moved[c] || multi[c] || c == mv[1] || used + 2 > maxMoves)) return;
            if (!fits(t, m, qtyOf(m, src)) || (!empty && !fits(src, c, qtyOf(c, t)))) return;
            Object.keys(place).forEach(function (k) { pl[k] = place[k]; }); pl[m] = t; if (!empty) pl[c] = src;
            var gain = cur - F(pl), mvMin = 10 + Math.ceil(qtyOf(m, src) / 250) * 5 + (empty ? 0 : 10 + Math.ceil(qtyOf(c, t) / 250) * 5);
            var saved = gain * 2 * horizon / 60;
            if (saved > mvMin && (!best || saved - mvMin > best.net)) best = { net: saved - mvMin, m: m, src: src, t: t, c: empty ? null : c, gain: gain, mvMin: mvMin, pl: pl };
          });
      });
    });
    if (!best) break;
    place = best.pl; moved[best.m] = 1; if (best.c) moved[best.c] = 1; used += best.c ? 2 : 1; plan.push(best);
  }
  var F1 = F(place), Wh = wh_(), dv = rows_('DATASET_VERSION').sort(function (a, b) { return b.dataset_version_id - a.dataset_version_id; })[0];
  var run = ins_('OPT_RUN', { model_version_id: null, created_by_user_id: ses.user.user_id, kind: 'SLOTTING', started_at: now_(), dataset_version_id: dv.dataset_version_id, facility_id: Wh.facility_id,
    baseline_method: 'Vị trí hiện tại', parameters_json: JSON.stringify({ can_cu: 'Luật kết hợp lần chạy ' + A.run.opt_run_id, gioi_han_di_chuyen: maxMoves, so_tuan_tinh: horizon }),
    metrics_json: JSON.stringify({ quang_duong_cap_tuan_m: Math.round(F0 * 2), sau_bo_tri_m: Math.round(F1 * 2), so_lan_di_chuyen: used }), completed_at: now_(), status: 'COMPLETED' });
  var olds = rows_('PROPOSAL').filter(function (x) { return x.kind === 'SLOTTING' && x.status === 'PROPOSED'; });
  var pr = ins_('PROPOSAL', { parent_proposal_id: olds.length ? olds[olds.length - 1].proposal_id : null, scenario_id: null, created_by_user_id: ses.user.user_id, approved_by_user_id: null, kind: 'SLOTTING', opt_run_id: run.opt_run_id,
    status: plan.length ? 'PROPOSED' : 'KEEP_CURRENT', created_at: now_(), decided_at: plan.length ? null : now_(),
    reason: plan.length ? 'Theo luật kết hợp: đưa các mã hay được đặt cùng về gần nhau' : 'Giữ bố trí hiện tại: không có thay đổi nào tiết kiệm hơn công dời hàng trong ' + horizon + ' tuần',
    source_forecast_run_id: null, sent_to_purchasing_at: null, purchasing_reference: null });
  olds.forEach(function (x) { upd_('PROPOSAL', x, { status: 'SUPERSEDED', decided_at: now_(), reason: 'Thay bằng phương án PA-' + pr.proposal_id }); });
  var lines = 0, mvTot = 0;
  plan.forEach(function (b) {
    var per = b.c ? 2 : 1;
    [[b.m, b.src, b.t], b.c ? [b.c, b.t, b.src] : null].filter(Boolean).forEach(function (x) {
      var lots = binsOf_(x[0]).filter(function (c) { return c.b.location_id == x[1] && c.qty > 0; }), k = per * lots.length;
      lots.forEach(function (c) {
        ins_('SLOT_PROPOSAL_LINE', { proposal_id: pr.proposal_id, lot_id: c.lot.lot_id, source_location_id: Number(x[1]), target_location_id: Number(x[2]), base_qty: c.qty, task_id: null,
          estimated_move_minutes: Math.round(b.mvMin / k * 10) / 10, estimated_saved_minutes: Math.round(b.gain * 2 * horizon / 60 / k * 10) / 10 }); lines++; });
    });
    mvTot += b.mvMin;
  });
  ins_('SIMULATION_RUN', { scenario_id: null, route_plan_id: null, started_at: now_(), status: 'COMPLETED', fill_rate: null, peak_m3: null, transport_cost: null, waiting_m3_days: null,
    proposal_id: pr.proposal_id, baseline_method: 'Vị trí hiện tại', picking_distance_m: Math.round(F1 * 2 * horizon), relocation_minutes: mvTot, estimated_minutes: Math.round((F0 - F1) * 2 * horizon / 60),
    relocation_cost: null, baseline_metrics_json: JSON.stringify({ picking_distance_m: Math.round(F0 * 2 * horizon) }), assumptions_json: JSON.stringify({ toc_do_di_bo_m_giay: 1, so_tuan: horizon, cap_di_cung_moi_tuan: 'support × số yêu cầu / số tuần' }), currency: null });
  return { msg: plan.length ? 'Tạo phương án bố trí PA-' + pr.proposal_id + ': ' + used + ' lần dời, ' + lines + ' dòng lô' : 'Giữ bố trí hiện tại (đã lưu căn cứ PA-' + pr.proposal_id + ')' };
} };
CMD.slot_decide = { perm: ['CATALOG'], fn: function (ses, p) {
  var pr = q1_('PROPOSAL', { proposal_id: p.id }, 'Không có phương án');
  if (pr.kind !== 'SLOTTING' || pr.status !== 'PROPOSED') throw new Error('Phương án không ở trạng thái chờ duyệt');
  var L = all_('SLOT_PROPOSAL_LINE', { proposal_id: pr.proposal_id });
  if (!p.ok) { var why = String(p.reason || '').trim(); if (!why) throw new Error('Cần ghi lý do không duyệt');
    upd_('PROPOSAL', pr, { status: 'REJECTED', approved_by_user_id: ses.user.user_id, decided_at: now_(), reason: why.slice(0, 300) });
    return { msg: 'Không duyệt phương án PA-' + pr.proposal_id + ', giữ bố trí hiện tại' }; }
  if (!L.length) throw new Error('Phương án không có dòng dời hàng');
  var busy = rows_('PROPOSAL').filter(function (x) { return x.kind === 'SLOTTING' && x.status === 'APPROVED'; })[0];
  if (busy) throw new Error('Phương án PA-' + busy.proposal_id + ' đang dời hàng dở. Hoàn tất phương án đó trước khi duyệt phương án mới.');
  var W = wh_(), d = newDoc_(ses, 'RELOCATION', nextCode_('DO-', 4), W.facility_id, 'OPEN', 'PA-' + pr.proposal_id);
  var tk = ins_('TASK', { kind: 'RELOCATION', assigned_to_user_id: null, pick_batch_id: null, due_at: addMin_(now_(), 24 * 60), document_id: d.document_id, status: 'ASSIGNED',
    approved_by_user__id: ses.user.user_id, created_by_user_id: ses.user.user_id, created_at: now_(), row_version: 1 });
  L.forEach(function (l) {
    ins_('TASK_LINE', { task_id: tk.task_id, allocation_id: null, stock_hold_id: null, lot_id: l.lot_id, from_location_id: l.source_location_id, to_location_id: l.target_location_id,
      planned_qty: l.base_qty, actual_qty: null, receipt_line_id: null, completed_at: null, transfer_reservation_id: null, return_reservation_id: null });
    upd_('SLOT_PROPOSAL_LINE', l, { task_id: tk.task_id });
  });
  upd_('PROPOSAL', pr, { status: 'APPROVED', approved_by_user_id: ses.user.user_id, decided_at: now_() });
  approval_(ses, d.document_id, 'APPROVE', 'Duyệt phương án bố trí PA-' + pr.proposal_id);
  return { code: d.code, docId: d.document_id, msg: 'Duyệt phương án PA-' + pr.proposal_id + ': giao ' + L.length + ' việc dời hàng (' + d.code + ')' };
} };

CMD.slot_execute = { perm: ['PUTAWAY'], fn: function (ses, p) {
  var l = q1_('SLOT_PROPOSAL_LINE', { slot_proposal_line_id: p.line }, 'Không có dòng dời hàng'), pr = q1_('PROPOSAL', { proposal_id: l.proposal_id });
  if (!pr || pr.status !== 'APPROVED' || !l.task_id) throw new Error('Phương án chưa được duyệt hoặc đã hoàn tất');
  var tk = q1_('TASK', { task_id: l.task_id }), tl = all_('TASK_LINE', { task_id: tk.task_id }).filter(function (x) { return x.lot_id == l.lot_id && x.from_location_id == l.source_location_id && x.to_location_id == l.target_location_id; })[0];
  if (!tl) throw new Error('Không có nhiệm vụ dời hàng tương ứng');
  if (tl.completed_at) throw new Error('Dòng này đã dời xong');
  var to = q1_('LOCATION', { location_id: l.target_location_id }), from = q1_('LOCATION', { location_id: l.source_location_id });
  if (String(p.scan || '').trim().toUpperCase() !== String(to.code).toUpperCase()) throw new Error('Quét sai ô: cần đặt vào ' + to.code + ', vừa quét ' + (String(p.scan || '').trim() || '(trống)'));
  BAL = null; var sb = q1_('STOCK_BUCKET', { location_id: from.location_id, lot_id: l.lot_id, condition: 'GOOD' }), have = sb ? (bal_()[sb.stock_bucket_id] || 0) : 0, hold = sb ? held_(sb.stock_bucket_id) : 0;
  var done0 = Number(tl.actual_qty) || 0, need = Number(l.base_qty) - done0, q = Math.max(0, Math.min(need, have - hold));
  if (!q) throw new Error('Ô ' + from.code + ' không còn hàng tự do của lô này để dời' + (hold ? ' (' + hold + ' đang giữ cho yêu cầu)' : ''));
  var te = ins_('TASK_EXECUTION', { task_line_id: tl.task_line_id, actor_user_id: ses.user.user_id, from_location_id: from.location_id, to_location_id: to.location_id,
    actual_base_qty: q, scanned_at: now_(), result: 'OK', reason: null, idempotency_key: 'SCAN-' + key_() });
  move_(ses, tk.document_id, q, sb.stock_bucket_id, bucket_(to.location_id, l.lot_id, 'GOOD').stock_bucket_id, { te: te.id });
  upd_('TASK_LINE', tl, { actual_qty: done0 + q, completed_at: q >= need ? now_() : null });
  if (tk.status === 'ASSIGNED') upd_('TASK', tk, { status: 'IN_PROGRESS', assigned_to_user_id: ses.user.user_id });
  var left = all_('TASK_LINE', { task_id: tk.task_id }).filter(function (x) { return !x.completed_at; }).length;
  if (!left) {
    upd_('TASK', q1_('TASK', { task_id: tk.task_id }), { status: 'DONE' });
    setDoc_(q1_('DOCUMENT', { document_id: tk.document_id }), 'POSTED');
    upd_('PROPOSAL', pr, { status: 'EXECUTED' });
    ins_('TASK_EVENT', { task_id: tk.task_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'COMPLETED', note: 'Hoàn tất phương án bố trí PA-' + pr.proposal_id });
  }
  return { msg: 'Dời ' + q + ' đơn vị từ ' + from.code + ' sang ' + to.code + (q < need ? ' (còn ' + (need - q) + ' đang giữ cho yêu cầu, dời sau)' : '') + (left ? ' · còn ' + left + ' dòng' : ' · hoàn tất phương án PA-' + pr.proposal_id) };
} };

CMD.peak_plan_save = { perm: ['CATALOG'], fn: function (ses, p) {
  var res = p.res || {}, W = wh_(), loads = binLoads_(), byCode = {}, n = 0, skus = {};
  Object.keys(loads).forEach(function (k) { byCode[loads[k].l.code] = loads[k]; });
  if (typeof res !== 'object' || Array.isArray(res)) throw new Error('Danh sách ô giữ không hợp lệ');
  var codes = Object.keys(res); if (!codes.length) throw new Error('Kế hoạch chưa có ô nào cần giữ');
  if (codes.length > 64) throw new Error('Tối đa 64 ô giữ');
  codes.forEach(function (c) {
    var o = byCode[c], pr = prod_(String(res[c]));
    if (!o) throw new Error('Ô ' + c + ' không phải ô chứa hàng đang hoạt động của kho');
    if (Object.keys(o.pids).some(function (pid) { return pid != pr.product_id && o.pids[pid] > 0; })) throw new Error('Ô ' + c + ' đang chứa hàng khác, không giữ cho ' + pr.sku);
    var z = rackKey_(c).z, home = binsOf_(pr.product_id).filter(function (b) { return b.qty > 0; }).map(function (b) { return rackKey_(q1_('LOCATION', { location_id: b.b.location_id }).code).z; })[0];
    if (home && home !== z && !p.borrow) throw new Error('Ô ' + c + ' thuộc dãy ' + z + ', khác dãy của ' + pr.sku + ' (' + home + ')');
    skus[pr.sku] = 1; n++;
  });
  var season = String(p.label || p.season || 'Mùa cao điểm').slice(0, 80), wk = whole_(p.weeks == null ? 6 : p.weeks, 1, 26);
  var thr = Number(p.thr); if (!(thr >= 0.5 && thr <= 1)) throw new Error('Ngưỡng lấp đầy phải từ 50% đến 100%');
  var f = {}; if (p.f && typeof p.f === 'object') Object.keys(p.f).slice(0, 30).forEach(function (k) { var v = Number(p.f[k]); if (isFinite(v) && v >= 0 && v <= 10) f[String(k).slice(0, 40)] = v; });
  var res2 = {}; codes.forEach(function (c) { res2[c] = String(res[c]); });
  setCfg_(ses, 'kho.ke_hoach_cao_diem', { season: String(p.season || '').slice(0, 20), label: season, weeks: wk, thr: thr, f: f, res: res2, borrow: !!p.borrow,
    by: ses.user.display_name, at: now_() });
  return { msg: 'Áp dụng kế hoạch ' + season + ': giữ ' + n + ' ô cho ' + Object.keys(skus).length + ' mã hàng' };
} };
CMD.peak_plan_clear = { perm: ['CATALOG'], fn: function (ses, p) {
  if (!peakPlanCfg_()) throw new Error('Chưa có kế hoạch mùa cao điểm đang áp dụng');
  setCfg_(ses, 'kho.ke_hoach_cao_diem', { off: true, by: ses.user.display_name, at: now_() });
  return { msg: 'Kết thúc kế hoạch giữ ô mùa cao điểm' };
} };
CMD.rules_update = { perm: ['CONFIG'], fn: function (ses, p) {
  var m = { low: 'alert.low_stock.enabled', diff: 'alert.receipt_diff.enabled', excessDays: 'alert.excess_wait_days', costCap: 'alert.trip_cost_cap_vnd', countPct: 'alert.count_diff_pct' }, n = 0;
  Object.keys(m).forEach(function (k) { if (p[k] !== undefined && setCfg_(ses, m[k], typeof p[k] === 'boolean' ? p[k] : Number(p[k]))) n++; });
  return { msg: 'Cập nhật quy tắc nghiệp vụ (' + n + ' thay đổi)' };
} };
CMD.import_decide = { perm: ['CATALOG'], fn: function (ses, p) {
  var b = q1_('IMPORT_BATCH', { import_batch_id: p.id }, 'Không có lô nhập');
  if (b.status !== 'PENDING_REVIEW') throw new Error('Lô dữ liệu đã được xử lý');
  upd_('IMPORT_BATCH', b, { status: p.ok ? 'ACCEPTED' : 'RETURNED' });
  return { msg: (p.ok ? 'Chấp nhận nạp ' : 'Yêu cầu chuẩn bị lại dữ liệu ') + 'NDL-' + ('00' + b.import_batch_id).slice(-3) };
} };

var ROLE_OF = { qlk: 'QLK', ns: 'NS', nv: 'NV', dp: 'DP', tx: 'TX', it: 'CNTT' };
CMD.request_account = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  if (!p.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(p.email || '')) throw new Error('Cần họ tên và email hợp lệ');
  var it = userByRole_('CNTT') || ses.user;
  ins_('ALERT', { document_id: null, stock_bucket_id: null, owner_user_id: it.user_id, trip_id: null, type: 'ACCESS_REQUEST', dedup_key: 'ACC:' + key_(), severity: 'LOW',
    opened_at: now_(), closed_at: null, status: 'OPEN', due_at: addMin_(now_(), 24 * 60),
    reason: JSON.stringify({ name: p.name, email: p.email, role: ROLE_OF[p.role] || p.role, unit: p.unit, by: ses.user.login }), resolution: null });
  return { msg: 'Đề nghị cấp tài khoản cho ' + p.name };
} };
CMD.request_revoke = { perm: ['ALLOC_APPROVE'], fn: function (ses, p) {
  var u = q1_('USER_ACCOUNT', { login: p.login }, 'Không có tài khoản'), it = userByRole_('CNTT') || ses.user;
  if (u.user_id == ses.user.user_id) throw new Error('Không thể tự đề nghị thu hồi chính mình');
  ins_('ALERT', { document_id: null, stock_bucket_id: null, owner_user_id: it.user_id, trip_id: null, type: 'ACCESS_REVOKE', dedup_key: 'REV:' + key_(), severity: 'MEDIUM',
    opened_at: now_(), closed_at: null, status: 'OPEN', due_at: addMin_(now_(), 4 * 60), reason: JSON.stringify({ login: p.login, by: ses.user.login }), resolution: null });
  return { msg: 'Đề nghị thu hồi quyền của ' + p.login };
} };
CMD.it_create_user = { perm: ['USER_ADMIN'], fn: function (ses, p) {
  var a = q1_('ALERT', { alert_id: p.alert }, 'Không có đề nghị'), info = JSON.parse(a.reason), login = String(p.login || '').trim().toLowerCase();
  if (!/^[a-z][a-z0-9.]{2,30}$/.test(login)) throw new Error('Tên đăng nhập chỉ gồm chữ thường, số và dấu chấm');
  if (q1_('USER_ACCOUNT', { login: login })) throw new Error('Tên đăng nhập đã tồn tại');
  var role = q1_('ROLE', { code: info.role }, 'Vai trò không hợp lệ'), unit = q1_('FACILITY', { name: info.unit }) || wh_();
  var u = ins_('USER_ACCOUNT', { role_id: role.role_id, login: login, password_hash: '!', display_name: info.name, recovery_email: info.email, email_verified_at: null,
    account_state: 'PENDING_ACTIVATION', must_change_password: 1, failed_attempts: 0, locked_until: null, password_changed_at: null, row_version: 1 });
  ins_('USER_SCOPE', { user_id: u.user_id, facility_id: unit.facility_id, granted_by_user_id: ses.user.user_id, granted_at: now_() });
  upd_('ALERT', a, { status: 'CLOSED', closed_at: now_(), resolution: 'Đã tạo tài khoản ' + login });
  ins_('ALERT_ACTION', { alert_id: a.alert_id, actor_user_id: ses.user.user_id, action: 'CREATE_ACCOUNT', occurred_at: now_(), note: login, next_review_at: null });
  var code = issueToken_(u.user_id, 'ACTIVATE', null, ACTIVATE_DAYS * 86400000);
  mail_(info.email, 'Kích hoạt tài khoản – Kho Gia Định', 'Tài khoản: ' + login + '\nKích hoạt tại: ' + link_('kich-hoat-', code));
  return { msg: 'Tạo tài khoản ' + login + ' và gửi liên kết kích hoạt' };
} };
CMD.it_close_request = { perm: ['USER_ADMIN'], fn: function (ses, p) {
  var a = q1_('ALERT', { alert_id: p.alert }, 'Không có đề nghị');
  if (a.type === 'ACCESS_REVOKE' && p.ok) {
    var u = q1_('USER_ACCOUNT', { login: JSON.parse(a.reason).login });
    upd_('USER_ACCOUNT', u, { account_state: 'LOCKED', locked_until: null, row_version: Number(u.row_version) + 1 });
    dropSessions_(u.user_id);
  }
  upd_('ALERT', a, { status: 'CLOSED', closed_at: now_(), resolution: p.ok ? 'Đã xử lý' : ('Từ chối: ' + (p.reason || '')) });
  ins_('ALERT_ACTION', { alert_id: a.alert_id, actor_user_id: ses.user.user_id, action: p.ok ? 'APPROVE' : 'REJECT', occurred_at: now_(), note: p.reason || null, next_review_at: null });
  return { msg: (p.ok ? 'Xử lý ' : 'Từ chối ') + 'đề nghị ' + a.type };
} };
CMD.it_set_state = { perm: ['USER_ADMIN'], fn: function (ses, p) {
  var u = q1_('USER_ACCOUNT', { user_id: p.user_id }, 'Không có tài khoản');
  if (u.user_id == ses.user.user_id) throw new Error('Không tự khoá tài khoản của mình');
  if (p.state === 'LOCKED') { upd_('USER_ACCOUNT', u, { account_state: 'LOCKED', locked_until: null, row_version: Number(u.row_version) + 1 }); dropSessions_(u.user_id); }
  else if (p.state === 'ACTIVE') {
    if (u.password_hash === '!') throw new Error('Tài khoản chưa đặt mật khẩu – hãy gửi lại liên kết kích hoạt');
    upd_('USER_ACCOUNT', u, { account_state: 'ACTIVE', locked_until: null, failed_attempts: 0, row_version: Number(u.row_version) + 1 });
  } else throw new Error('Trạng thái không hợp lệ');
  return { msg: (p.state === 'LOCKED' ? 'Khoá ' : 'Mở khoá ') + 'tài khoản ' + u.login };
} };
CMD.it_resend = { perm: ['USER_ADMIN'], fn: function (ses, p) { issueActivation_(ses, p.user_id); return { msg: 'Gửi lại liên kết kích hoạt' }; } };

function myTrip_(ses, tripId) {
  var tr = q1_('TRIP', { trip_id: tripId }, 'Không có chuyến'), dr = q1_('DRIVER', { driver_id: tr.driver_id });
  if (ses.role === 'TX' && dr.user_id != ses.user.user_id) throw new Error('Chuyến không phải của bạn');
  return tr;
}
CMD.driver_arrive = { perm: ['TRIP_EXEC'], fn: function (ses, p) {
  var st = q1_('TRIP_STOP', { trip_stop_id: p.stop }, 'Không có điểm dừng'); myTrip_(ses, st.trip_id);
  if (st.arrived_at) throw new Error('Đã báo đến điểm này');
  upd_('TRIP_STOP', st, { arrived_at: now_() });
  ins_('TRIP_EVENT', { trip_id: st.trip_id, trip_stop_id: st.trip_stop_id, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'ARRIVED',
    note: 'Đến ' + facById_(st.facility_id).name, evidence_uri: p.evidence || null });
  return { msg: 'Chuyến CH-' + ('0' + st.trip_id).slice(-2) + ' đến ' + facById_(st.facility_id).name };
} };
CMD.driver_finish = { perm: ['TRIP_EXEC'], fn: function (ses, p) {
  var tr = myTrip_(ses, p.trip);
  if (tr.status === 'COMPLETED') throw new Error('Chuyến đã kết thúc');
  var open = all_('TRIP_STOP', { trip_id: tr.trip_id }).filter(function (s) { return all_('STOP_SHIPMENT', { trip_stop_id: s.trip_stop_id }).some(function (x) { return x.status !== 'DELIVERED'; }); });
  if (open.length) throw new Error('Còn điểm chưa được chi nhánh xác nhận nhận hàng');
  upd_('TRIP', tr, { status: 'COMPLETED', actual_end_at: now_() });
  ins_('TRIP_EVENT', { trip_id: tr.trip_id, trip_stop_id: null, actor_user_id: ses.user.user_id, occurred_at: now_(), event_type: 'RETURNED', note: 'Về kho', evidence_uri: null });
  return { msg: 'Kết thúc chuyến CH-' + ('0' + tr.trip_id).slice(-2) };
} };

CMD.chat_log = { perm: ['AI_CHAT'], fn: function (ses, p) {
  var av = rows_('ASSISTANT_VERSION').filter(function (a) { return a.status === 'ACTIVE'; })[0];
  if (!av) return {};
  var cs = all_('CHAT_SESSION', { user_id: ses.user.user_id }).filter(function (c) { return !c.closed_at && String(c.opened_at).slice(0, 10) === today_(); })[0]
    || ins_('CHAT_SESSION', { user_id: ses.user.user_id, assistant_version_id: av.assistant_version_id, opened_at: now_(), closed_at: null });
  ins_('CHAT_MESSAGE', { chat_session_id: cs.chat_session_id, role: 'user', content: String(p.q || '').slice(0, 4000), created_at: now_() });
  ins_('CHAT_MESSAGE', { chat_session_id: cs.chat_session_id, role: 'assistant', content: String(p.a || '').slice(0, 8000), created_at: now_() });
  return { msg: 'Hỏi trợ lý AI' };
} };

function whole_(v,min,max){
 if((typeof v!=='number'&&!(typeof v==='string'&&/^\d+$/.test(v)))||!Number.isSafeInteger(+v)||+v<min||+v>max)throw new Error('Cần nhập số nguyên từ '+min+' đến '+max);
 return +v;
}
function guardInput_(name,p,ses){
 var qty=function(v,min){return whole_(v,min,999999)};
 if(name==='create_request'){
  if(p.priority!==undefined)whole_(p.priority,1,2);
  if(p.needed!==undefined){
   var t=String(p.needed).replace('T',' ');
   if(t.length===10)t+=' 23:59:59';if(t.length===16)t+=':00';
   var d=new Date(t.replace(' ','T')+'+07:00');
   if(isNaN(d.getTime())||fmt_(d)!==t||t<=now_())throw new Error('Hạn cần hàng phải sau thời điểm hiện tại');
   p.needed=t;
  }
 }
 var fields={create_request:['q'],approve_request:['a'],ship_request:['pq'],stage_request:['pq'],receive_po:['g','d'],submit_count:['c']}[name];
 if(fields)(p.lines||[]).forEach(l=>fields.forEach(k=>qty(l[k]===undefined&&name==='receive_po'?0:l[k],name==='create_request'?1:0)));
 if(['create_return','create_transfer','wait_create'].includes(name))qty(p.q,1);
 if(name==='receive_return'){qty(p.g===undefined?0:p.g,0);qty(p.bd===undefined?0:p.bd,0)}
 if(name==='report_short')qty(p.found,0);

 if(p&&p.evidence!=null&&p.evidence!==''){if(typeof p.evidence!=='string'||p.evidence.length>40000||!/^data:image\/(png|jpeg);base64,[A-Za-z0-9+\/=]+$/.test(p.evidence))throw new Error('Chữ ký hoặc ảnh bằng chứng không hợp lệ (tối đa 40 KB)')}
 if(name==='confirm_receipt'&&ses.role==='NS'&&!p.evidence)throw new Error('Cửa hàng trưởng cần ký nhận trước khi xác nhận');
 if(name==='xdock_decide'&&p.ok)qty(p.q,1);
 if(name==='receive_transfer')qty(p.r,0);
 if(name==='report_incident'){
  myTrip_(ses,p.trip);
  whole_(p.cost===undefined?0:p.cost,0,Number.MAX_SAFE_INTEGER);
  whole_(p.delay===undefined?0:p.delay,0,999999);
 }
 if(name==='rules_update'){
  ['diff','low'].forEach(k=>{if(k in p&&typeof p[k]!=='boolean')throw new Error('Giá trị bật/tắt không hợp lệ')});
  if('costCap' in p)whole_(p.costCap,0,Number.MAX_SAFE_INTEGER);
  if('excessDays' in p)whole_(p.excessDays,1,999999);
  if('countPct' in p&&(!['string','number'].includes(typeof p.countPct)||!/^\d+(\.\d+)?$/.test(String(p.countPct))||+p.countPct>100))throw new Error('Tỷ lệ phải từ 0 đến 100%');
 }
}

function branchBalances_(skip){
 var m={},now=now_();
 function entry(f,p){var k=f+'|'+p;return m[k]||(m[k]={day:'',stock:0,net:0,held:0})}
 function index(t,k){var o={};rows_(t).forEach(x=>o[x[k]]=x);return o}
 var docs=index('DOCUMENT','document_id'),lot=index('LOT','lot_id'),ship=index('SHIPMENT','shipment_id'),sl=index('SHIPMENT_LINE','shipment_line_id'),dr=index('DELIVERY_RECEIPT','delivery_receipt_id'),to=index('TRANSFER_ORDER','transfer_order_id'),ro=index('RETURN_ORDER','return_order_id'),rc=index('RECEIPT','receipt_id'),rl=index('RETURN_LINE','return_line_id'),returned={};
 rows_('SALES_DAILY').forEach(x=>{var e=entry(x.branch_id,x.product_id),day=String(x.sales_date).slice(0,10);if(day>e.day&&day<now.slice(0,10)){e.day=day;e.stock=Number(x.closing_qty)}});
 function add(e,n,t){if(!t||t>now)return;e.net+=n;if(String(t).slice(0,10)>e.day)e.stock+=n}
 rows_('DELIVERY_LINE').forEach(x=>{
  var r=dr[x.delivery_receipt__id],l=sl[x.shipment_line_id];
  if(!r||r.receipt_kind!=='DESTINATION_RECEIPT'||!l||l.transfer_line_id||!l.allocation_id)return;
  add(entry(ship[l.shipment_id].destination_id,lot[l.lot_id].product_id),+x.accepted_qty,r.confirmed_at);
 });
 rows_('RECEIPT_LINE').forEach(x=>{
  var r=rc[x.receipt_id];if(!r)return;
  if(r.transfer_id)add(entry(to[r.transfer_id].destination_id,x.product_id),+x.accepted_qty,r.received_at);
  var l=rl[x.return_line_id];if(!l||l.original_shipment_line_id)return;
  var o=ro[l.return_order_id];if(!o||o.kind!=='BRANCH_RETURN')return;
  add(entry(o.source_facility_id,l.product_id),-Number(x.actual_qty),r.received_at);
  returned[l.return_line_id]=(returned[l.return_line_id]||0)+Number(x.actual_qty);
 });
 rows_('RETURN_LINE').forEach(l=>{
  var o=ro[l.return_order_id];if(!o||o.kind!=='BRANCH_RETURN'||l.original_shipment_line_id||l.return_order_id==skip)return;
  var st=docs[l.return_order_id].status;
  if(['SUBMITTED','APPROVED','PARTIALLY_RECEIVED'].includes(st))entry(o.source_facility_id,l.product_id).held+=Math.max(0,Number(st==='SUBMITTED'?l.declared_qty:l.approved_qty)-(returned[l.return_line_id]||0));
 });
 rows_('TRANSFER_LINE').forEach(l=>{
  var o=to[l.transfer_id];if(o&&l.transfer_id!=skip&&docs[l.transfer_id].status==='APPROVED')entry(o.source_facility_id,l.product_id).held+=Number(l.quantity);
 });
 rows_('SHIPMENT_LINE').forEach(l=>{
  if(!l.transfer_line_id)return;
  var s=ship[l.shipment_id];if(s&&docs[l.shipment_id].status!=='CANCELLED')add(entry(docs[l.shipment_id].facility_id,lot[l.lot_id].product_id),-Number(l.base_qty),s.dispatched_at);
 });
 Object.keys(m).forEach(k=>{var e=m[k];m[k]={free:Math.max(0,e.stock-e.held),back:Math.max(0,Math.min(e.stock,e.net)-e.held)}});
 return m;
}
function checkBranch_(f,p,q,back,skip){
 var e=branchBalances_(skip)[f+'|'+p],n=e?(back?e.back:e.free):0;
 if(!Number.isSafeInteger(+q)||+q<1||!Number.isSafeInteger(n)||q>n)throw new Error('Số lượng có thể '+(back?'trả':'điều chuyển')+' tối đa là '+n);
}
