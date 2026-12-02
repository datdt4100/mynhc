/* Attendance UI shared by the admin, the giám thị (operator) and the subject teacher (view only).
   Needs static/js/chuyencan.js (ChuyenCan) and Bootstrap's Modal.
   - ClassAtt.openModal({base, classId})      one class, week by week: roster + statuses (editable only when the server says so)
   - ClassDash.mount(root, {base})             weekly overview of all classes (marked / not marked, numbers); a row opens ClassAtt
   - StudentDash.mount(root, {base})           weekly overview of students (who was absent / late, per homeroom class, trend)
   - StudentAtt.openModal({base, id, name})    one student's own weekly "Chuyên cần" page
   `base` is the URL prefix: /admin/attendance, /op/attendance or /api/teacher/attendance. */
(function () {
  var ST = (window.ChuyenCan || {}).STATUS || {};
  var SHORT = {P: 'Có mặt', L: 'Muộn', E: 'Phép', A: 'K.phép'};
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]; }); }
  function fd(d) { var p = d.split('-'); return p[2] + '/' + p[1]; }
  function fdy(d) { var p = d.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  function addDays(week, n) { var d = new Date(week + 'T00:00:00'); d.setDate(d.getDate() + n); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
  function rate(r) { return r === null || r === undefined ? '<span style="color:#94A3B8">—</span>' : '<span class="ca-rate" style="background:' + (r >= 90 ? '#DCFCE7;color:#166534' : r >= 75 ? '#FEF3C7;color:#92400E' : '#FEE2E2;color:#B91C1C') + '">' + r + '%</span>'; }
  function toast(msg, type) { if (window.showToast) window.showToast(msg, type); else alert(msg); }

  var css = '.ca-bar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px}.ca-bar .ca-label{font-size:.86rem;font-weight:700;color:#0c4a6e;min-width:170px;text-align:center}' +
    '.ca-btn{border:1.5px solid #CBD5E1;background:#fff;color:#475569;border-radius:8px;padding:3px 10px;font-size:.78rem;cursor:pointer}.ca-btn:disabled{opacity:.45;cursor:not-allowed}.ca-btn.green{border-color:#86EFAC;color:#166534}' +
    '.ca-btn.solid{background:#0D9488;border-color:#0D9488;color:#fff;font-weight:700}' +
    '.ca-cards{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px}.ca-card{flex:1;min-width:118px;border-radius:12px;padding:9px 12px}.ca-card b{display:block;font-size:1.3rem;line-height:1.1}.ca-card span{font-size:.72rem;font-weight:700}.ca-card small{display:block;font-size:.66rem;color:#64748B}' +
    '.ca-h{font-weight:700;color:#0f766e;margin:14px 0 6px;font-size:.88rem}.ca-tbl{width:100%;border-collapse:collapse;font-size:.82rem}.ca-tbl th{color:#475569;font-size:.72rem;text-align:left;padding:6px 6px;border-bottom:2px solid #E2E8F0;white-space:nowrap;background:#F8FAFC}' +
    '.ca-tbl td{padding:6px;border-bottom:1px solid #F1F5F9;vertical-align:middle}.ca-tbl .c{text-align:center}.ca-tbl tr.ca-click{cursor:pointer}.ca-tbl tr.ca-click:hover{background:#F0FDFA}' +
    '.ca-rate{border-radius:10px;padding:1px 9px;font-size:.72rem;font-weight:700;white-space:nowrap}.ca-pill{display:inline-block;border-radius:10px;padding:1px 9px;font-size:.7rem;font-weight:700;white-space:nowrap}' +
    '.ca-st{border:1.5px solid #E2E8F0;background:#fff;color:#64748B;border-radius:8px;padding:3px 9px;font-size:.72rem;font-weight:700;cursor:pointer;white-space:nowrap}.ca-st:disabled{cursor:not-allowed}' +
    '.ca-st.on-P{background:#DCFCE7;border-color:#86EFAC;color:#166534}.ca-st.on-L{background:#FEF3C7;border-color:#FCD34D;color:#92400E}.ca-st.on-E{background:#DBEAFE;border-color:#93C5FD;color:#1E40AF}.ca-st.on-A{background:#FEE2E2;border-color:#FCA5A5;color:#B91C1C}' +
    '.ca-note{padding:8px 14px;font-size:.78rem;border-radius:10px;margin-bottom:10px}.ca-scroll{overflow-x:auto}.ca-filter{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px;align-items:flex-end}.ca-filter label{display:block;font-size:.64rem;font-weight:700;color:#64748B;text-transform:uppercase;margin-bottom:2px}' +
    '.ca-trend{display:flex;gap:8px;align-items:flex-end;height:96px}@media(max-width:575.98px){.ca-st{padding:3px 6px;font-size:.66rem}}';
  var styled = false;
  function addCss() { if (styled) return; var s = document.createElement('style'); s.textContent = css; document.head.appendChild(s); styled = true; }

  /* ───────── generic modal ───────── */
  function modal(id, title, sub) {
    var el = document.getElementById(id);
    if (!el) {
      el = document.createElement('div'); el.className = 'modal fade'; el.id = id; el.tabIndex = -1;
      el.innerHTML = '<div class="modal-dialog modal-dialog-centered modal-xl modal-dialog-scrollable"><div class="modal-content" style="border-radius:16px;overflow:hidden;">' +
        '<div class="modal-header" style="background:linear-gradient(135deg,#0F766E,#14B8A6);border:none;padding:14px 20px;"><div style="min-width:0;"><h5 class="modal-title fw-bold text-white mb-0" data-m="title"></h5>' +
        '<div data-m="sub" style="font-size:.78rem;color:rgba(255,255,255,.85);margin-top:2px;"></div></div><button type="button" class="btn-close btn-close-white ms-auto" data-bs-dismiss="modal"></button></div>' +
        '<div class="modal-body" data-m="body" style="min-height:220px;"></div></div></div>';
      document.body.appendChild(el);
    }
    el.querySelector('[data-m="title"]').textContent = title || '';
    el.querySelector('[data-m="sub"]').textContent = sub || '';
    var body = el.querySelector('[data-m="body"]'); body.innerHTML = '';
    return {el: el, body: body, show: function () { bootstrap.Modal.getOrCreateInstance(el).show(); }, setTitle: function (t, s) { el.querySelector('[data-m="title"]').textContent = t; el.querySelector('[data-m="sub"]').textContent = s || ''; }};
  }
  function weekBar(label, onPrev, onNext, onNow) {
    var d = document.createElement('div'); d.className = 'ca-bar';
    d.innerHTML = '<button class="ca-btn" data-a="p">‹</button><span class="ca-label" data-r="l">…</span><button class="ca-btn" data-a="n">›</button><button class="ca-btn green" data-a="now">Tuần này</button>';
    d.querySelector('[data-a=p]').onclick = onPrev; d.querySelector('[data-a=n]').onclick = onNext; d.querySelector('[data-a=now]').onclick = onNow;
    return d;
  }
  function setBar(bar, d) {
    bar.querySelector('[data-r=l]').textContent = 'Tuần ' + fd(d.week_start) + ' – ' + fd(d.week_end) + (d.is_current ? ' (tuần này)' : '');
    bar.querySelector('[data-a=n]').disabled = d.is_current; bar.querySelector('[data-a=p]').disabled = !d.has_prev;
  }
  function card(label, val, c, bg, sub) { return '<div class="ca-card" style="background:' + bg + ';color:' + c + '"><b>' + val + '</b><span>' + label + '</span>' + (sub ? '<small>' + sub + '</small>' : '') + '</div>'; }

  /* ───────── one class, week by week ───────── */
  function mountClass(root, o) {
    addCss();
    var week = null, state = null, dirty = false;
    root.innerHTML = '';
    var bar = weekBar('', function () { nav(-1); }, function () { nav(1); }, function () { go(null); });
    var note = document.createElement('div'), mark = document.createElement('div'), weeks = document.createElement('div');
    root.appendChild(bar); root.appendChild(note); root.appendChild(mark); root.appendChild(weeks);
    function nav(delta) { if (week) go(addDays(week, 7 * delta)); }
    function go(start) {
      if (dirty && !confirm('Bạn có thay đổi chưa lưu. Bỏ thay đổi và chuyển tuần?')) return;
      week = start; load();
    }
    function load() {
      mark.innerHTML = '<div style="text-align:center;color:#94A3B8;padding:24px">Đang tải…</div>';
      fetch(o.base + '/class/' + o.classId + '/week' + (week ? '?start=' + week : '')).then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error(d.error || '');
        state = d; week = d.week_start; dirty = false; setBar(bar, d);
        if (o.onTitle) o.onTitle(d.class_info.label, d.class_info.slot + (d.class_info.location ? ' · ' + d.class_info.location : ''));
        var role = d.role, ds = fdy(d.date) + ' (' + ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'][new Date(d.date + 'T00:00:00').getDay()] + ')';
        var msg, bg;
        if (d.future) { msg = '<i class="bi bi-calendar me-1"></i>Buổi học ngày <b>' + ds + '</b> chưa diễn ra.'; bg = '#F8FAFC;color:#64748B'; }
        else if (d.can_edit) { msg = '<i class="bi bi-pencil-square me-1"></i>Buổi học ngày <b>' + ds + '</b> — ' + (d.taken ? 'đã điểm danh bởi ' + esc(d.marked_by_label || '—') + ' lúc ' + esc((d.marked_at || '').slice(0, 16)) + '. ' : 'chưa điểm danh. Mặc định mọi học sinh <b>Có mặt</b>, chỉ cần đổi các em vắng / đi muộn rồi bấm Lưu. ') +
          (role === 'op_mark' ? 'Sửa được trong ' + d.edit_days + ' ngày.' : ''); bg = d.taken ? '#F0FDF4;color:#166534' : '#EFF6FF;color:#1E40AF'; }
        else if (role === 'op_mark') { msg = '<i class="bi bi-lock-fill me-1"></i>Buổi ngày <b>' + ds + '</b> đã quá ' + d.edit_days + ' ngày nên chỉ xem được. Cần sửa, hãy liên hệ quản trị viên.'; bg = '#FEF3C7;color:#92400E'; }
        else { msg = '<i class="bi bi-eye me-1"></i>Buổi học ngày <b>' + ds + '</b> — ' + (d.taken ? 'đã điểm danh bởi ' + esc(d.marked_by_label || '—') + '. ' : 'chưa được điểm danh. ') + 'Bạn chỉ có quyền <b>xem</b>; việc điểm danh do giám thị thực hiện.'; bg = '#F8FAFC;color:#475569'; }
        note.className = 'ca-note'; note.style.cssText = 'background:' + bg; note.innerHTML = msg;
        renderMark(); loadWeeks();
      }).catch(function (e) { mark.innerHTML = '<div style="color:#B91C1C;padding:12px">' + esc(e.message || 'Không thể tải buổi điểm danh.') + '</div>'; });
    }
    function counts() { var c = {P: 0, L: 0, E: 0, A: 0}; state.students.forEach(function (s) { c[s.status]++; }); return c; }
    function renderMark() {
      var d = state, edit = d.can_edit;
      if (!d.students.length) { mark.innerHTML = '<div style="text-align:center;color:#94A3B8;padding:20px">Lớp chưa có học sinh đăng ký.</div>'; return; }
      var show = d.taken || edit;      // a session that was never marked has nothing to show to view-only roles
      if (!show) { mark.innerHTML = ''; return; }
      var h = (edit ? '<div style="display:flex;gap:8px;align-items:center;margin-bottom:6px;flex-wrap:wrap;"><button class="ca-btn green" data-a="all"><i class="bi bi-check-all me-1"></i>Tất cả có mặt</button><span data-r="cnt" style="margin-left:auto"></span>' + (d.taken ? '<button class="ca-btn" data-a="del" style="border-color:#FCA5A5;color:#B91C1C"><i class="bi bi-trash me-1"></i>Xóa kết quả</button>' : '') + '<button class="ca-btn solid" data-a="save"><i class="bi bi-check2-circle me-1"></i>Lưu điểm danh</button></div>' : '<div data-r="cnt" style="margin-bottom:6px"></div>') +
        '<div class="ca-scroll"><table class="ca-tbl"><thead><tr><th style="width:36px">STT</th><th>Học sinh</th><th>Trạng thái</th><th>Ghi chú</th></tr></thead><tbody>' +
        d.students.map(function (s, i) {
          var x = ST[s.status] || {};
          return '<tr data-sid="' + s.student_id + '"><td style="color:#94A3B8">' + (i + 1) + '</td><td style="font-weight:600">' + esc(s.full_name) + '<div style="font-size:.66rem;color:#94A3B8;font-weight:400">' + esc(s.class_name) + (s.left ? ' · đã rời lớp' : '') + '</div></td><td style="white-space:nowrap">' +
            (edit ? Object.keys(SHORT).map(function (k) { return '<button class="ca-st ' + (s.status === k ? 'on-' + k : '') + '" data-st="' + k + '">' + SHORT[k] + '</button>'; }).join(' ')
                  : '<span class="ca-pill" style="background:' + x.bg + ';color:' + x.c + ';border:1px solid ' + x.bd + '">' + esc(x.l) + '</span>') +
            '</td><td>' + (edit ? '<input class="form-control form-control-sm" maxlength="200" value="' + esc(s.note) + '" placeholder="Ghi chú…" style="min-width:140px">' : '<span style="font-size:.78rem;color:#475569">' + esc(s.note) + '</span>') + '</td></tr>';
        }).join('') + '</tbody></table></div>';
      mark.innerHTML = h; cnt();
      if (edit) {
        mark.querySelector('[data-a=all]').onclick = function () { state.students.forEach(function (s) { s.status = 'P'; }); dirty = true; renderMark(); };
        mark.querySelector('[data-a=save]').onclick = save;
        var del = mark.querySelector('[data-a=del]'); if (del) del.onclick = remove;
        mark.querySelectorAll('tr[data-sid]').forEach(function (tr) {
          var sid = +tr.dataset.sid, st = state.students.filter(function (x) { return x.student_id === sid; })[0];
          tr.querySelectorAll('.ca-st').forEach(function (b) { b.onclick = function () { st.status = b.dataset.st; dirty = true; tr.querySelectorAll('.ca-st').forEach(function (z) { z.className = 'ca-st' + (z.dataset.st === st.status ? ' on-' + st.status : ''); }); cnt(); }; });
          tr.querySelector('input').oninput = function () { st.note = this.value; dirty = true; };
        });
      }
    }
    function cnt() {
      var c = counts(), el = mark.querySelector('[data-r=cnt]'); if (!el) return;
      el.innerHTML = Object.keys(SHORT).map(function (k) { var x = ST[k]; return '<span class="ca-pill" style="background:' + x.bg + ';color:' + x.c + ';border:1px solid ' + x.bd + ';margin-right:4px">' + SHORT[k] + ' ' + c[k] + '</span>'; }).join('');
    }
    function save() {
      var b = mark.querySelector('[data-a=save]'); b.disabled = true;
      fetch(o.base + '/class/' + o.classId + '/save', {method: 'POST', headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({date: state.date, records: state.students.map(function (s) { return {student_id: s.student_id, status: s.status, note: s.note}; })})})
        .then(function (r) { return r.json(); }).then(function (d) {
          if (!d.ok) { toast(d.error || 'Không lưu được.', 'error'); b.disabled = false; return; }
          dirty = false; toast(d.changed ? 'Đã lưu điểm danh (' + d.changed + ' thay đổi).' : 'Đã lưu, không có thay đổi mới.', 'success'); load(); if (o.onSaved) o.onSaved();
        }).catch(function () { toast('Lỗi kết nối, chưa lưu được.', 'error'); b.disabled = false; });
    }
    function remove() {
      var ask = window.showConfirm || function (t, m, ok) { if (confirm(t)) ok(); };
      ask('Xóa kết quả điểm danh?', 'Toàn bộ kết quả điểm danh của buổi <b>' + fdy(state.date) + '</b> sẽ bị xóa và buổi học trở về trạng thái <b>chưa điểm danh</b>. Thao tác này được ghi vào nhật ký.', function () {
        fetch(o.base + '/class/' + o.classId + '/delete', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({date: state.date})})
          .then(function (r) { return r.json(); }).then(function (d) {
            if (!d.ok) { toast(d.error || 'Không xóa được.', 'error'); return; }
            dirty = false; toast('Đã xóa kết quả điểm danh (' + d.deleted + ' học sinh).', 'success'); load(); if (o.onSaved) o.onSaved();
          }).catch(function () { toast('Lỗi kết nối, chưa xóa được.', 'error'); });
      }, {confirmText: 'Xóa kết quả'});
    }
    function loadWeeks() {
      fetch(o.base + '/class/' + o.classId + '/weeks?n=12').then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error();
        weeks.innerHTML = '<div class="ca-h"><i class="bi bi-bar-chart me-1"></i>Tổng hợp theo tuần của lớp</div><div class="ca-scroll"><table class="ca-tbl"><thead><tr><th>Tuần</th><th>Buổi học</th><th class="c">Có mặt</th><th class="c">Muộn</th><th class="c">Vắng phép</th><th class="c">Vắng KP</th><th class="c">Chuyên cần</th><th></th></tr></thead><tbody>' +
          d.weeks.slice().reverse().map(function (w) {
            var sel = w.week_start === week, status = w.future ? '<span style="color:#94A3B8">Chưa đến</span>' : w.taken ? '<span class="ca-pill" style="background:#DCFCE7;color:#166534">Đã điểm danh</span>' : '<span class="ca-pill" style="background:#FEF3C7;color:#92400E">Chưa điểm danh</span>';
            return '<tr style="' + (sel ? 'background:#F0FDFA' : '') + '"><td style="white-space:nowrap;font-weight:' + (sel ? 700 : 500) + '">' + fd(w.week_start) + ' – ' + fd(w.week_end) + (w.current ? ' <span class="ca-pill" style="background:#CCFBF1;color:#115E59">tuần này</span>' : '') + '</td><td>' + fdy(w.date) + ' ' + status + '</td>' +
              '<td class="c">' + (w.taken ? w.P : '—') + '</td><td class="c">' + (w.taken ? w.L : '—') + '</td><td class="c">' + (w.taken ? w.E : '—') + '</td><td class="c">' + (w.taken ? (w.A ? '<b style="color:#B91C1C">' + w.A + '</b>' : 0) : '—') + '</td><td class="c">' + rate(w.taken ? w.rate : null) + '</td>' +
              '<td style="text-align:right"><button class="ca-btn green" data-w="' + w.week_start + '" style="font-size:.7rem;padding:1px 9px">' + (w.editable && !w.future ? 'Xem / sửa' : 'Xem') + '</button></td></tr>';
          }).join('') + '</tbody></table></div>';
        weeks.querySelectorAll('button[data-w]').forEach(function (b) { b.onclick = function () { go(b.dataset.w); }; });
      }).catch(function () { weeks.innerHTML = ''; });
    }
    load();
    return {reload: load, isDirty: function () { return dirty; }};
  }

  function openClassModal(o) {
    addCss();
    var m = modal('caClassModal', 'Điểm danh lớp', '');
    var inst = mountClass(m.body, {base: o.base, classId: o.classId, onTitle: function (t, s) { m.setTitle(t, s); }, onSaved: o.onSaved});
    m.el.addEventListener('hide.bs.modal', function onHide(e) { if (inst.isDirty() && !confirm('Có thay đổi điểm danh chưa lưu. Đóng và bỏ thay đổi?')) e.preventDefault(); else m.el.removeEventListener('hide.bs.modal', onHide); });
    m.show();
  }

  /* ───────── weekly dashboard of all classes ───────── */
  function mountClassDash(root, o) {
    addCss();
    var week = null, q = {grade: '', subject: '', q: ''}, subjectsLoaded = false;
    root.innerHTML = '';
    var bar = weekBar('', function () { go(addDays(week, -7)); }, function () { go(addDays(week, 7)); }, function () { go(null); });
    var filt = document.createElement('div'), body = document.createElement('div');
    filt.className = 'ca-filter';
    filt.innerHTML = '<div><label>Khối</label><select class="form-select form-select-sm" data-f="grade"><option value="">Tất cả</option><option value="10">Khối 10</option><option value="11">Khối 11</option><option value="12">Khối 12</option></select></div>' +
      '<div><label>Môn học</label><select class="form-select form-select-sm" data-f="subject" style="max-width:170px"><option value="">Tất cả</option></select></div>' +
      '<div><label>Tìm giáo viên / môn</label><input class="form-control form-control-sm" data-f="q" placeholder="Tên giáo viên, môn…" style="width:190px"></div>';
    root.appendChild(bar); root.appendChild(filt); root.appendChild(body);
    filt.querySelectorAll('[data-f]').forEach(function (el) { el.onchange = el.oninput = function () { q[el.dataset.f] = el.value; clearTimeout(go.t); go.t = setTimeout(load, el.tagName === 'INPUT' ? 300 : 0); }; });
    function go(start) { week = start; load(); }
    function load() {
      var qs = new URLSearchParams(); if (week) qs.set('start', week); Object.keys(q).forEach(function (k) { if (q[k]) qs.set(k, q[k]); });
      fetch(o.base + '/dashboard/classes?' + qs.toString()).then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error(d.error || '');
        week = d.week_start; setBar(bar, d);
        if (!subjectsLoaded) { var sel = filt.querySelector('[data-f=subject]'); d.subjects.forEach(function (s) { var op = document.createElement('option'); op.value = s; op.textContent = s; sel.appendChild(op); }); subjectsLoaded = true; }
        var s = d.stats;
        body.innerHTML = '<div class="ca-cards">' + card('Lớp có học sinh', s.classes, '#0F766E', '#F0FDFA', s.future + ' lớp chưa đến buổi') +
          card('Đã điểm danh', s.marked + '/' + s.due, '#166534', '#F0FDF4', s.coverage === null ? '' : s.coverage + '% số buổi đã đến') + card('Chưa điểm danh', s.not_marked, s.not_marked ? '#B45309' : '#64748B', s.not_marked ? '#FFFBEB' : '#F8FAFC', 'buổi đã đến, cần điểm danh') +
          card('Chuyên cần chung', s.rate === null ? '—' : s.rate + '%', '#0F766E', '#F0FDFA', s.students_present + ' có mặt/muộn') + card('Vắng', s.absent, '#B91C1C', '#FEF2F2', s.E + ' có phép · ' + s.A + ' không phép') + card('Đi muộn', s.L, '#92400E', '#FFFBEB', '') + '</div>' +
          (d.rows.length ? '<div class="ca-scroll"><table class="ca-tbl"><thead><tr><th>Lớp học</th><th>Giờ học</th><th>Giáo viên</th><th class="c">Sĩ số</th><th>Buổi học</th><th class="c">Có mặt</th><th class="c">Muộn</th><th class="c">Vắng phép</th><th class="c">Vắng KP</th><th class="c">Chuyên cần</th></tr></thead><tbody>' +
          d.rows.map(function (r) {
            var status = r.future ? '<span style="color:#94A3B8">Chưa đến</span>' : r.taken ? '<span class="ca-pill" style="background:#DCFCE7;color:#166534">Đã điểm danh</span>' : '<span class="ca-pill" style="background:#FEF3C7;color:#92400E">Chưa điểm danh</span>';
            return '<tr class="ca-click" data-id="' + r.class_id + '" title="Bấm để ' + (r.editable ? 'xem / điểm danh' : 'xem') + '"><td style="font-weight:600">' + esc(r.label) + '</td><td style="white-space:nowrap;color:#475569">' + esc(r.slot) + '<div style="font-size:.66rem;color:#94A3B8">' + esc(r.location) + '</div></td><td>' + esc(r.teacher) + '</td><td class="c">' + r.students + '</td>' +
              '<td style="white-space:nowrap">' + fd(r.date) + ' ' + status + (r.marked_by ? '<div style="font-size:.64rem;color:#94A3B8">' + esc(r.marked_by) + '</div>' : '') + '</td>' +
              '<td class="c">' + (r.taken ? r.P : '—') + '</td><td class="c">' + (r.taken ? r.L : '—') + '</td><td class="c">' + (r.taken ? r.E : '—') + '</td><td class="c">' + (r.taken ? (r.A ? '<b style="color:#B91C1C">' + r.A + '</b>' : 0) : '—') + '</td><td class="c">' + rate(r.taken ? r.rate : null) + '</td></tr>';
          }).join('') + '</tbody></table></div>' : '<div style="text-align:center;color:#94A3B8;padding:30px">Không có lớp nào phù hợp.</div>');
        body.querySelectorAll('tr.ca-click').forEach(function (tr) { tr.onclick = function () { openClassModal({base: o.base, classId: +tr.dataset.id, onSaved: load}); }; });
      }).catch(function (e) { body.innerHTML = '<div style="color:#B91C1C;padding:12px">' + esc(e.message || 'Không thể tải dữ liệu.') + '</div>'; });
    }
    load();
    return {reload: load};
  }

  /* ───────── weekly dashboard of students ───────── */
  function openStudentModal(o) {
    addCss();
    var m = modal('caStudentModal', 'Chuyên cần — ' + (o.name || ''), 'Chuyên cần theo tuần, đúng như học sinh nhìn thấy');
    ChuyenCan.mount(m.body, {weekUrl: o.base + '/student/' + o.id + '/week', weeksUrl: o.base + '/student/' + o.id + '/weeks'});
    m.show();
  }
  function mountStudentDash(root, o) {
    addCss();
    var week = null, q = {grade: '', class_name: ''}, classesLoaded = false;
    root.innerHTML = '';
    var bar = weekBar('', function () { go(addDays(week, -7)); }, function () { go(addDays(week, 7)); }, function () { go(null); });
    var filt = document.createElement('div'), body = document.createElement('div');
    filt.className = 'ca-filter';
    filt.innerHTML = '<div><label>Khối</label><select class="form-select form-select-sm" data-f="grade"><option value="">Tất cả</option><option value="10">Khối 10</option><option value="11">Khối 11</option><option value="12">Khối 12</option></select></div>' +
      '<div><label>Lớp</label><select class="form-select form-select-sm" data-f="class_name" style="max-width:130px"><option value="">Tất cả</option></select></div>';
    root.appendChild(bar); root.appendChild(filt); root.appendChild(body);
    filt.querySelectorAll('[data-f]').forEach(function (el) { el.onchange = function () { q[el.dataset.f] = el.value; load(); }; });
    function go(start) { week = start; load(); }
    function load() {
      var qs = new URLSearchParams(); if (week) qs.set('start', week); Object.keys(q).forEach(function (k) { if (q[k]) qs.set(k, q[k]); });
      fetch(o.base + '/dashboard/students?' + qs.toString()).then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error(d.error || '');
        week = d.week_start; setBar(bar, d);
        if (!classesLoaded) { var sel = filt.querySelector('[data-f=class_name]'); d.classes.forEach(function (c) { var op = document.createElement('option'); op.value = c; op.textContent = c; sel.appendChild(op); }); classesLoaded = true; }
        var s = d.stats;
        var h = '<div class="ca-cards">' + card('Chuyên cần chung', s.rate === null ? '—' : s.rate + '%', '#0F766E', '#F0FDFA', s.students + ' học sinh · ' + s.with_registration + ' có đăng ký lớp') + card('Có mặt', s.P, '#166534', '#F0FDF4', 'lượt học') +
          card('Đi muộn', s.L, '#92400E', '#FFFBEB', s.students_late + ' học sinh') + card('Vắng có phép', s.E, '#1E40AF', '#EFF6FF', '') + card('Vắng không phép', s.A, '#B91C1C', '#FEF2F2', s.students_absent + ' học sinh có vắng') +
          card('Chưa điểm danh', s.pending, '#475569', '#F8FAFC', 'lượt học') + '</div>';
        h += '<div class="ca-h"><i class="bi bi-person-x me-1"></i>Học sinh vắng / đi muộn trong tuần <span style="font-weight:400;color:#94A3B8;font-size:.74rem">(' + d.attention_total + ' học sinh' + (d.attention_total > d.attention.length ? ', hiện ' + d.attention.length + ' em đầu' : '') + ')</span></div>';
        h += d.attention.length ? '<div class="ca-scroll"><table class="ca-tbl"><thead><tr><th>Học sinh</th><th>Lớp</th><th class="c">Có mặt</th><th class="c">Muộn</th><th class="c">Vắng phép</th><th class="c">Vắng KP</th><th class="c">Chuyên cần</th></tr></thead><tbody>' +
          d.attention.map(function (v) { return '<tr class="ca-click" data-id="' + v.student_id + '" data-name="' + esc(v.full_name) + '"><td style="font-weight:600;color:#0369A1">' + esc(v.full_name) + '</td><td>' + esc(v.class_name) + '</td><td class="c">' + v.P + '</td><td class="c">' + v.L + '</td><td class="c">' + v.E + '</td><td class="c">' + (v.A ? '<b style="color:#B91C1C">' + v.A + '</b>' : 0) + '</td><td class="c">' + rate(v.rate) + '</td></tr>'; }).join('') + '</tbody></table></div>' :
          '<div style="color:#64748B;font-size:.82rem;padding:6px 2px"><i class="bi bi-emoji-smile me-1"></i>Không có học sinh nào vắng hoặc đi muộn trong tuần này.</div>';
        h += '<div class="ca-h"><i class="bi bi-people me-1"></i>Theo lớp chủ nhiệm <span style="font-weight:400;color:#94A3B8;font-size:.74rem">(thấp nhất lên trước)</span></div>' +
          (d.by_class.length ? '<div class="ca-scroll"><table class="ca-tbl"><thead><tr><th>Lớp</th><th class="c">Học sinh</th><th class="c">Có mặt</th><th class="c">Muộn</th><th class="c">Vắng phép</th><th class="c">Vắng KP</th><th class="c">Chuyên cần</th></tr></thead><tbody>' +
          d.by_class.map(function (v) { return '<tr><td style="font-weight:600">' + esc(v.class_name || '—') + '</td><td class="c">' + v.n + '</td><td class="c">' + v.P + '</td><td class="c">' + v.L + '</td><td class="c">' + v.E + '</td><td class="c">' + (v.A ? '<b style="color:#B91C1C">' + v.A + '</b>' : 0) + '</td><td class="c">' + rate(v.rate) + '</td></tr>'; }).join('') + '</tbody></table></div>' : '<div style="color:#94A3B8;font-size:.82rem">Chưa có dữ liệu.</div>');
        h += '<div class="ca-h"><i class="bi bi-graph-up me-1"></i>Xu hướng ' + d.trend.length + ' tuần gần nhất</div><div class="ca-trend">' + d.trend.map(function (w) { var r = w.rate;
          return '<div style="flex:1;text-align:center;cursor:pointer" data-w="' + w.week_start + '" title="Tuần ' + fd(w.week_start) + ' – ' + fd(w.week_end) + ': ' + (r === null ? 'chưa có dữ liệu' : r + '% · vắng ' + w.absent + ', muộn ' + w.late) + '"><div style="font-size:.66rem;font-weight:700;color:#475569">' + (r === null ? '—' : r + '%') + '</div>' +
            '<div style="height:' + (r === null ? 4 : Math.max(6, r * 0.6)) + 'px;background:' + (r === null ? '#E2E8F0' : r >= 90 ? '#22C55E' : r >= 75 ? '#F59E0B' : '#EF4444') + ';border-radius:5px 5px 0 0;margin-top:2px;' + (w.week_start === d.week_start ? 'outline:2px solid #0F766E;' : '') + '"></div><div style="font-size:.62rem;color:#94A3B8;margin-top:2px">' + fd(w.week_start) + '</div></div>'; }).join('') + '</div>';
        body.innerHTML = h;
        body.querySelectorAll('tr.ca-click').forEach(function (tr) { tr.onclick = function () { openStudentModal({base: o.base, id: tr.dataset.id, name: tr.dataset.name}); }; });
        body.querySelectorAll('[data-w]').forEach(function (el) { el.onclick = function () { go(el.dataset.w); }; });
      }).catch(function (e) { body.innerHTML = '<div style="color:#B91C1C;padding:12px">' + esc(e.message || 'Không thể tải dữ liệu.') + '</div>'; });
    }
    load();
    return {reload: load};
  }


  /* ───────── aggregated (period) dashboard — admin only; scope 'class' or 'student' picks the sections ───────── */
  function mountSummary(root, o) {
    addCss();
    var scope = o.scope || 'class', weeks = 8, from = '', to = '', q = {grade: '', subject: ''}, subjectsLoaded = false;
    root.innerHTML = '';
    var bar = document.createElement('div'), filt = document.createElement('div'), body = document.createElement('div');
    bar.className = 'ca-bar'; filt.className = 'ca-filter';
    bar.innerHTML = [4, 8, 12, 26].map(function (w) { return '<button class="ca-btn" data-w="' + w + '">' + w + ' tuần</button>'; }).join('') +
      '<span style="font-size:.74rem;color:#64748B;margin-left:6px">hoặc</span><input type="date" class="form-control form-control-sm" data-r="from" style="width:140px"><span>–</span><input type="date" class="form-control form-control-sm" data-r="to" style="width:140px"><button class="ca-btn solid" data-r="go">Xem</button>';
    filt.innerHTML = '<div><label>Khối</label><select class="form-select form-select-sm" data-f="grade"><option value="">Tất cả</option><option value="10">Khối 10</option><option value="11">Khối 11</option><option value="12">Khối 12</option></select></div>' +
      '<div><label>Môn học</label><select class="form-select form-select-sm" data-f="subject" style="max-width:170px"><option value="">Tất cả</option></select></div>';
    root.appendChild(bar); root.appendChild(filt); root.appendChild(body);
    bar.querySelectorAll('[data-w]').forEach(function (b) { b.onclick = function () { weeks = +b.dataset.w; from = to = ''; load(); }; });
    bar.querySelector('[data-r=go]').onclick = function () { from = bar.querySelector('[data-r=from]').value; to = bar.querySelector('[data-r=to]').value; load(); };
    filt.querySelectorAll('[data-f]').forEach(function (el) { el.onchange = function () { q[el.dataset.f] = el.value; load(); }; });
    function tbl(head, rows) { return '<div class="ca-scroll"><table class="ca-tbl"><thead><tr>' + head.map(function (h) { return '<th' + (h[1] ? ' class="c"' : '') + '>' + h[0] + '</th>'; }).join('') + '</tr></thead><tbody>' + rows + '</tbody></table></div>'; }
    function empty(t) { return '<div style="color:#94A3B8;font-size:.8rem;padding:6px 2px">' + t + '</div>'; }
    function cov(v) { return v === null || v === undefined ? '—' : v + '%'; }
    function load() {
      var qs = new URLSearchParams(); if (from) qs.set('from', from); else { var t = new Date(); t.setDate(t.getDate() - 7 * (weeks - 1) - ((t.getDay() + 6) % 7)); qs.set('from', t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0')); }
      if (to) qs.set('to', to); Object.keys(q).forEach(function (k) { if (q[k]) qs.set(k, q[k]); });
      body.innerHTML = '<div style="text-align:center;color:#94A3B8;padding:30px">Đang tải…</div>';
      fetch(o.base + '/summary/data?' + qs.toString()).then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error(d.error || '');
        bar.querySelector('[data-r=from]').value = d.from; bar.querySelector('[data-r=to]').value = d.to;
        if (!subjectsLoaded) { var sel = filt.querySelector('[data-f=subject]'); d.subjects.forEach(function (x) { var op = document.createElement('option'); op.value = x; op.textContent = x; sel.appendChild(op); }); subjectsLoaded = true; }
        var s = d.stats, h = '<div style="font-size:.76rem;color:#64748B;margin-bottom:8px">Giai đoạn ' + fdy(d.from) + ' – ' + fdy(d.to) + '</div>';
        if (scope === 'student') {
          h += '<div class="ca-cards">' + card('Học sinh có điểm danh', s.students_marked, '#0F766E', '#F0FDFA') + card('Chuyên cần chung', s.rate === null ? '—' : s.rate + '%', '#166534', '#F0FDF4') +
            card('Học sinh từng vắng', s.students_absent, '#B91C1C', '#FEF2F2', 'tổng ' + s.absent + ' lượt vắng') + card('Vắng từ 3 buổi', s.students_3plus, s.students_3plus ? '#B91C1C' : '#64748B', s.students_3plus ? '#FEF2F2' : '#F8FAFC') + card('Đi muộn', s.L, '#92400E', '#FFFBEB') + '</div>';
        } else {
          h += '<div class="ca-cards">' + card('Lớp có học sinh', s.classes, '#0F766E', '#F0FDFA') + card('Đã điểm danh', s.marked + '/' + s.due, '#166534', '#F0FDF4', cov(s.coverage) + ' số buổi đã đến') +
            card('Chưa điểm danh', s.not_marked, s.not_marked ? '#B45309' : '#64748B', s.not_marked ? '#FFFBEB' : '#F8FAFC') + card('Chuyên cần chung', s.rate === null ? '—' : s.rate + '%', '#0F766E', '#F0FDFA') +
            card('Vắng', s.absent, '#B91C1C', '#FEF2F2', s.E + ' có phép · ' + s.A + ' không phép') + card('Đi muộn', s.L, '#92400E', '#FFFBEB') + '</div>';
        }
        var max = 100;
        h += '<div class="ca-h">Xu hướng theo tuần (chuyên cần %)</div><div class="ca-trend" style="height:110px">' + d.weeks.map(function (w) {
          var r = w.rate, hh = r === null ? 2 : Math.max(4, Math.round(r / max * 78)), c = r === null ? '#E2E8F0' : r >= 90 ? '#22C55E' : r >= 75 ? '#F59E0B' : '#EF4444';
          return '<div style="flex:1;min-width:34px;text-align:center" title="' + fd(w.week_start) + '–' + fd(w.week_end) + ': ' + (r === null ? 'chưa có dữ liệu' : r + '% · vắng ' + w.absent + ' · muộn ' + w.late + ' · điểm danh ' + w.marked + '/' + w.due) + '"><div style="font-size:.66rem;font-weight:700;color:#475569">' + (r === null ? '—' : r + '%') + '</div><div style="height:' + hh + 'px;background:' + c + ';border-radius:4px 4px 0 0;margin-top:2px"></div><div style="font-size:.62rem;color:#94A3B8;margin-top:2px">' + fd(w.week_start) + '</div></div>';
        }).join('') + '</div>';
        if (scope === 'class') {
          h += '<div class="ca-h">Theo khối</div>' + tbl([['Khối'], ['Buổi', 1], ['Đã điểm danh', 1], ['Có mặt', 1], ['Muộn', 1], ['Vắng CP', 1], ['Vắng KP', 1], ['Chuyên cần', 1]],
            d.by_grade.map(function (g) { return '<tr><td><b>Khối ' + g.grade + '</b></td><td class="c">' + g.due + '</td><td class="c">' + cov(g.coverage) + '</td><td class="c">' + g.P + '</td><td class="c">' + g.L + '</td><td class="c">' + g.E + '</td><td class="c">' + g.A + '</td><td class="c">' + rate(g.rate) + '</td></tr>'; }).join(''));
          h += '<div class="ca-h">Theo môn học</div>' + tbl([['Môn'], ['Buổi', 1], ['Đã điểm danh', 1], ['Muộn', 1], ['Vắng', 1], ['Chuyên cần', 1]],
            d.by_subject.map(function (g) { return '<tr><td>' + esc(g.subject) + '</td><td class="c">' + g.due + '</td><td class="c">' + cov(g.coverage) + '</td><td class="c">' + g.L + '</td><td class="c">' + (g.E + g.A) + '</td><td class="c">' + rate(g.rate) + '</td></tr>'; }).join(''));
          h += '<div class="ca-h">Lớp thiếu điểm danh nhiều nhất</div>' + (d.classes_not_marked.length ? tbl([['Lớp học'], ['Giờ học'], ['Giáo viên'], ['Thiếu', 1], ['Đã/Đến hạn', 1]],
            d.classes_not_marked.map(function (c) { return '<tr class="ca-click" data-cid="' + c.class_id + '"><td style="font-weight:600">' + esc(c.label) + '</td><td>' + esc(c.slot) + '</td><td>' + esc(c.teacher) + '</td><td class="c"><b style="color:#B45309">' + (c.due - c.marked) + '</b></td><td class="c">' + c.marked + '/' + c.due + '</td></tr>'; }).join('')) : empty('Tất cả buổi học đã đến hạn đều được điểm danh.'));
          h += '<div class="ca-h">Lớp có chuyên cần thấp (&lt; 90%)</div>' + (d.classes_low.length ? tbl([['Lớp học'], ['Giáo viên'], ['Muộn', 1], ['Vắng', 1], ['Chuyên cần', 1]],
            d.classes_low.map(function (c) { return '<tr class="ca-click" data-cid="' + c.class_id + '"><td style="font-weight:600">' + esc(c.label) + '</td><td>' + esc(c.teacher) + '</td><td class="c">' + c.L + '</td><td class="c">' + (c.E + c.A) + '</td><td class="c">' + rate(c.rate) + '</td></tr>'; }).join('')) : empty('Không có lớp nào dưới 90%.'));
          h += '<div class="ca-h">Người điểm danh</div>' + (d.markers.length ? tbl([['Người điểm danh'], ['Số buổi', 1]], d.markers.map(function (m) { return '<tr><td>' + esc(m.who) + '</td><td class="c">' + m.sessions + '</td></tr>'; }).join('')) : empty('Chưa có buổi nào được điểm danh.'));
        } else {
          var b = d.bands, tot = b.hi + b.mid + b.lo;
          h += '<div class="ca-h">Phân bố mức chuyên cần của học sinh</div><div class="ca-cards">' + card('≥ 90%', b.hi, '#166534', '#F0FDF4', tot ? Math.round(100 * b.hi / tot) + '% học sinh' : '') + card('75 – 89%', b.mid, '#92400E', '#FFFBEB', tot ? Math.round(100 * b.mid / tot) + '% học sinh' : '') + card('< 75%', b.lo, '#B91C1C', '#FEF2F2', tot ? Math.round(100 * b.lo / tot) + '% học sinh' : '') + '</div>';
          h += '<div class="ca-h">Học sinh cần chú ý' + (d.attention_total > d.attention.length ? ' (' + d.attention.length + '/' + d.attention_total + ' học sinh, nhiều vắng nhất)' : '') + '</div>' + (d.attention.length ? tbl([['Học sinh'], ['Lớp'], ['Có mặt', 1], ['Muộn', 1], ['Vắng CP', 1], ['Vắng KP', 1], ['Chuyên cần', 1]],
            d.attention.map(function (v) { return '<tr class="ca-click" data-sid="' + v.student_id + '" data-sn="' + esc(v.full_name) + '"><td style="font-weight:600">' + esc(v.full_name) + '</td><td>' + esc(v.class_name) + '</td><td class="c">' + v.P + '</td><td class="c">' + v.L + '</td><td class="c">' + v.E + '</td><td class="c">' + (v.A ? '<b style="color:#B91C1C">' + v.A + '</b>' : 0) + '</td><td class="c">' + rate(v.rate) + '</td></tr>'; }).join('')) : empty('Chưa có học sinh nào vắng hoặc đi muộn.'));
          h += '<div class="ca-h">Theo lớp chủ nhiệm</div>' + (d.by_home.length ? tbl([['Lớp'], ['Học sinh', 1], ['Có mặt', 1], ['Muộn', 1], ['Vắng', 1], ['Chuyên cần', 1]],
            d.by_home.map(function (g) { return '<tr><td><b>' + esc(g.class_name) + '</b></td><td class="c">' + g.n + '</td><td class="c">' + g.P + '</td><td class="c">' + g.L + '</td><td class="c">' + (g.E + g.A) + '</td><td class="c">' + rate(g.rate) + '</td></tr>'; }).join('')) : empty('Chưa có dữ liệu.'));
        }
        body.innerHTML = h;
        body.querySelectorAll('tr[data-cid]').forEach(function (tr) { tr.onclick = function () { openClassModal({base: o.base, classId: +tr.dataset.cid, onSaved: load}); }; });
        body.querySelectorAll('tr[data-sid]').forEach(function (tr) { tr.onclick = function () { openStudentModal({base: o.base, id: +tr.dataset.sid, name: tr.dataset.sn}); }; });
      }).catch(function (e) { body.innerHTML = '<div style="color:#B91C1C;padding:12px">' + esc(e.message || 'Không thể tải dữ liệu.') + '</div>'; });
    }
    load();
    return {reload: load};
  }

  /* two tabs in one container: "Theo tuần" (weekly) and "Tổng hợp" (aggregated) */
  function mountTabs(root, o) {
    addCss();
    root.innerHTML = '';
    var nav = document.createElement('div'), a = document.createElement('div'), b = document.createElement('div'), started = false;
    nav.className = 'ca-bar'; nav.style.borderBottom = '2px solid #E2E8F0'; nav.style.paddingBottom = '8px';
    nav.innerHTML = '<button class="ca-btn solid" data-t="w">Dashboard theo tuần</button><button class="ca-btn" data-t="s">Dashboard tổng hợp</button>';
    root.appendChild(nav); root.appendChild(a); root.appendChild(b); b.style.display = 'none';
    o.weekly(a);
    nav.querySelectorAll('[data-t]').forEach(function (btn) {
      btn.onclick = function () {
        var s = btn.dataset.t === 's';
        nav.querySelectorAll('[data-t]').forEach(function (x) { x.className = 'ca-btn' + (x === btn ? ' solid' : ''); });
        a.style.display = s ? 'none' : ''; b.style.display = s ? '' : 'none';
        if (s && !started) { started = true; mountSummary(b, {base: o.base, scope: o.scope}); }
      };
    });
  }

  window.ClassAtt = {mount: mountClass, openModal: openClassModal};
  window.ClassDash = {mount: mountClassDash};
  window.StudentDash = {mount: mountStudentDash};
  window.AttSummary = {mount: mountSummary, mountTabs: mountTabs};
  window.StudentAtt = {openModal: openStudentModal};
})();
