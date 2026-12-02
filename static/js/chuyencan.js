/* "Chuyên cần": a student's attendance week by week.
   One weekly timetable (each registered class sits in its slot and shows that date's attendance) plus a roll-up of the
   last weeks. Shared by the student page and by the homeroom teacher (GVCN) when looking at one student.
   Usage: ChuyenCan.mount(element, { weekUrl: '/student/attendance/week', weeksUrl: '/student/attendance/weeks', studentName: '' }) */
(function () {
  var ST = {
    P:       {l: 'C · Có đi học đúng giờ',          bg: '#DCFCE7', bd: '#22C55E', c: '#166534', i: 'check-circle-fill'},
    L:       {l: 'T · Trễ',         bg: '#FEF3C7', bd: '#F59E0B', c: '#92400E', i: 'clock-fill'},
    E:       {l: 'P · Vắng có phép',    bg: '#DBEAFE', bd: '#3B82F6', c: '#1E40AF', i: 'envelope-check-fill'},
    A:       {l: 'V · Vắng không phép', bg: '#FEE2E2', bd: '#EF4444', c: '#B91C1C', i: 'x-circle-fill'},
    pending: {l: 'Chưa điểm danh',  bg: '#F8FAFC', bd: '#CBD5E1', c: '#64748B', i: 'hourglass-split'},
    none:    {l: 'Không có trong danh sách', bg: '#F8FAFC', bd: '#E2E8F0', c: '#94A3B8', i: 'dash-circle'},
    future:  {l: 'Chưa đến',        bg: '#FFFFFF', bd: '#E2E8F0', c: '#CBD5E1', i: 'calendar'}
  };
  var DN = {2: 'Thứ Hai', 3: 'Thứ Ba', 4: 'Thứ Tư', 5: 'Thứ Năm', 6: 'Thứ Sáu', 7: 'Thứ Bảy'};
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]; }); }
  function fd(d) { var p = d.split('-'); return p[2] + '/' + p[1]; }

  var css = '.cc-bar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px}' +
    '.cc-bar .cc-label{font-size:.86rem;font-weight:700;color:#0c4a6e;min-width:170px;text-align:center}' +
    '.cc-btn{border:1.5px solid #CBD5E1;background:#fff;color:#475569;border-radius:8px;padding:3px 10px;font-size:.78rem;cursor:pointer}' +
    '.cc-btn:disabled{opacity:.45;cursor:not-allowed}.cc-btn.green{border-color:#86EFAC;color:#166534}' +
    '.cc-sum{margin-bottom:6px}.cc-chip{display:inline-block;border-radius:12px;padding:2px 10px;font-size:.76rem;font-weight:700;margin:0 6px 6px 0;border:1px solid}' +
    '.cc-scroll{overflow-x:auto}.cc-tbl{width:100%;min-width:720px;border-collapse:separate;border-spacing:0;table-layout:fixed;font-size:.8rem}' +
    '.cc-tbl th,.cc-tbl td{border:1px solid #F1F5F9;border-left:none;border-top:none;padding:4px;vertical-align:top}' +
    '.cc-tbl .cc-lab{width:60px;text-align:center;vertical-align:middle;font-size:.72rem;font-weight:700;color:#64748B;background:#FAFAFA}' +
    '.cc-tbl thead th{background:#F8FAFC;text-align:center;color:#0c4a6e;font-weight:700;padding:6px 4px;border-bottom:2px solid #E2E8F0}' +
    '.cc-tbl thead th small{display:block;font-size:.66rem;font-weight:600;opacity:.8}' +
    '.cc-tbl .cc-div td{font-size:.72rem;font-weight:800;padding:4px 8px}.cc-tbl .cc-div.m td{background:#FFF7ED;color:#C2410C}.cc-tbl .cc-div.a td{background:#EFF6FF;color:#1D4ED8}' +
    '.cc-cell{min-height:64px;padding:6px 8px;border-radius:0}.cc-sub{font-weight:700;color:#065f46;font-size:.78rem;line-height:1.25}' +
    '.cc-top{font-size:.64rem;color:#7C3AED;line-height:1.25}.cc-badge{display:inline-flex;align-items:center;gap:3px;background:#fff;border:1px solid;border-radius:10px;padding:1px 7px;font-size:.64rem;font-weight:800;line-height:1.4;margin-top:3px}' +
    '.cc-note{font-size:.62rem;color:#475569;margin-top:2px;line-height:1.25}.cc-leg{font-size:.72rem;color:#64748B;margin:6px 2px 10px}' +
    '.cc-h{font-weight:700;color:#0f766e;margin:12px 0 4px;font-size:.88rem}.cc-wk{width:100%;font-size:.8rem;border-collapse:collapse}.cc-wk th{color:#475569;font-size:.72rem;text-align:left;padding:6px 6px;border-bottom:2px solid #E2E8F0;white-space:nowrap}' +
    '.cc-wk td{padding:6px;border-bottom:1px solid #F1F5F9;white-space:nowrap}.cc-wk .c{text-align:center}.cc-rate{border-radius:10px;padding:1px 9px;font-size:.72rem;font-weight:700}';
  var styled = false;
  function addCss() { if (styled) return; var s = document.createElement('style'); s.textContent = css; document.head.appendChild(s); styled = true; }

  function mount(root, opts) {
    addCss();
    var week = null;
    root.innerHTML = '<div class="cc-bar"><button class="cc-btn" data-a="prev" title="Tuần trước">‹</button><span class="cc-label" data-r="label">…</span>' +
      '<button class="cc-btn" data-a="next" title="Tuần sau">›</button><button class="cc-btn green" data-a="now">Tuần này</button></div>' +
      '<div class="cc-sum" data-r="sum"></div><div class="cc-scroll" data-r="grid"><div style="text-align:center;color:#94A3B8;padding:24px">Đang tải…</div></div>' +
      '<div class="cc-leg" data-r="leg"></div><div class="cc-h"><i class="bi bi-bar-chart me-1"></i>Tổng hợp theo tuần</div><div class="cc-scroll" data-r="weeks"></div>';
    var $ = function (k) { return root.querySelector('[data-r="' + k + '"]'); };
    function go(start) { week = start; load(); }
    function move(delta) { if (!week) return; var d = new Date(week + 'T00:00:00'); d.setDate(d.getDate() + 7 * delta);
      go(d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0')); }
    root.querySelector('[data-a="prev"]').onclick = function () { move(-1); };
    root.querySelector('[data-a="next"]').onclick = function () { move(1); };
    root.querySelector('[data-a="now"]').onclick = function () { go(null); };

    function load() {
      fetch(opts.weekUrl + (week ? '?start=' + week : '')).then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error(d.error || '');
        week = d.week_start;
        $('label').textContent = 'Tuần ' + fd(d.week_start) + ' – ' + fd(d.week_end) + (d.is_current ? ' (tuần này)' : '');
        root.querySelector('[data-a="next"]').disabled = d.is_current; root.querySelector('[data-a="prev"]').disabled = !d.has_prev;
        var s = d.summary;
        function chip(k, n) { var x = ST[k]; return '<span class="cc-chip" style="background:' + x.bg + ';color:' + x.c + ';border-color:' + x.bd + ';"><i class="bi bi-' + x.i + ' me-1"></i>' + x.l + ' ' + n + '</span>'; }
        $('sum').innerHTML = chip('P', s.P) + chip('L', s.L) + chip('E', s.E) + chip('A', s.A) + chip('pending', s.pending) +
          '<span class="cc-chip" style="background:#0f766e;color:#fff;border-color:#0f766e;">Chuyên cần tuần: ' + (s.rate === null ? '—' : s.rate + '%') + '</span>';
        var map = {};
        d.cells.forEach(function (c) { c.periods.forEach(function (p, i) { map[c.day + '_' + c.session + '_' + p] = i === 0 ? {c: c, span: c.periods.length} : {skip: true}; }); });
        var ses = [{k: 'morning', l: 'Buổi Sáng', cl: 'm', ic: 'brightness-high'}, {k: 'afternoon', l: 'Buổi Chiều', cl: 'a', ic: 'sunset'}];
        var h = '<table class="cc-tbl"><colgroup><col style="width:60px">' + d.days.map(function () { return '<col>'; }).join('') + '</colgroup><thead><tr><th></th>' +
          d.days.map(function (x) { return '<th' + (x.today ? ' style="background:#CCFBF1;color:#115E59;"' : '') + '>' + DN[x.dow] + '<small>' + fd(x.date) + (x.today ? ' · hôm nay' : '') + '</small></th>'; }).join('') + '</tr></thead><tbody>';
        ses.forEach(function (se) {
          h += '<tr class="cc-div ' + se.cl + '"><td colspan="7"><i class="bi bi-' + se.ic + ' me-1"></i>' + se.l + '</td></tr>';
          for (var t = 1; t <= 5; t++) {
            h += '<tr><td class="cc-lab">Tiết ' + t + '</td>';
            d.days.forEach(function (day) {
              var m = map[day.dow + '_' + se.k + '_' + t];
              if (m && m.skip) return;
              if (!m) { h += '<td></td>'; return; }
              var c = m.c, x = ST[c.status];
              h += '<td rowspan="' + m.span + '" style="background:' + x.bg + ';border-left:3px solid ' + x.bd + ';" title="' + esc(c.subject + (c.chuyen_de ? ' · ' + c.chuyen_de : '') + ' · ' + x.l + (c.note ? ' — ' + c.note : '')) + '">' +
                '<div class="cc-cell"><div class="cc-sub">' + esc(c.subject) + '</div>' + (c.chuyen_de ? '<div class="cc-top">' + esc(c.chuyen_de) + '</div>' : '') +
                '<span class="cc-badge" style="border-color:' + x.bd + ';color:' + x.c + ';"><i class="bi bi-' + x.i + '"></i>' + x.l + '</span>' +
                (c.note ? '<div class="cc-note">' + esc(c.note) + '</div>' : '') + '</div></td>';
            });
            h += '</tr>';
          }
        });
        $('grid').innerHTML = h + '</tbody></table>';
        $('leg').textContent = !d.cells.length ? 'Chưa đăng ký lớp nào nên chưa có dữ liệu chuyên cần.' :
          'Mỗi ô là một lớp trong thời khóa biểu, màu theo kết quả điểm danh của ngày trong tuần. Chuyên cần = (có mặt + đi muộn) / số buổi đã điểm danh.';
        loadWeeks();
      }).catch(function (e) { $('grid').innerHTML = '<div style="color:#B91C1C;padding:12px">' + esc(e.message || 'Không thể tải chuyên cần.') + '</div>'; });
    }

    function loadWeeks() {
      fetch(opts.weeksUrl + '?n=12').then(function (r) { return r.json(); }).then(function (d) {
        if (!d.ok) throw new Error();
        $('weeks').innerHTML = '<table class="cc-wk"><thead><tr><th>Tuần</th><th class="c" title="Có đi học đúng giờ">C</th><th class="c" title="Trễ">T</th><th class="c" title="Vắng có phép">P</th><th class="c" title="Vắng không phép">V</th><th class="c">Chưa điểm danh</th><th class="c">Chuyên cần</th><th></th></tr></thead><tbody>' +
          d.weeks.slice().reverse().map(function (w) {
            var sel = w.week_start === week;
            var rate = w.rate === null ? '<span style="color:#94A3B8">—</span>' : '<span class="cc-rate" style="background:' + (w.rate >= 90 ? '#DCFCE7;color:#166534' : w.rate >= 75 ? '#FEF3C7;color:#92400E' : '#FEE2E2;color:#B91C1C') + '">' + w.rate + '%</span>';
            return '<tr style="' + (sel ? 'background:#F0FDFA;' : '') + '"><td style="font-weight:' + (sel ? 700 : 500) + '">' + fd(w.week_start) + ' – ' + fd(w.week_end) + (w.current ? ' <span class="cc-rate" style="background:#CCFBF1;color:#115E59">tuần này</span>' : '') + '</td>' +
              '<td class="c">' + w.P + '</td><td class="c">' + w.L + '</td><td class="c">' + w.E + '</td><td class="c">' + (w.A ? '<b style="color:#B91C1C">' + w.A + '</b>' : 0) + '</td><td class="c" style="color:#94A3B8">' + w.pending + '</td><td class="c">' + rate + '</td>' +
              '<td style="text-align:right"><button class="cc-btn green" data-week="' + w.week_start + '" style="font-size:.7rem;padding:1px 9px">Xem</button></td></tr>';
          }).join('') + '</tbody></table>';
        $('weeks').querySelectorAll('button[data-week]').forEach(function (b) { b.onclick = function () { go(b.dataset.week); root.scrollIntoView({behavior: 'smooth', block: 'start'}); }; });
      }).catch(function () { $('weeks').innerHTML = '<div style="color:#B91C1C;padding:8px">Không thể tải tổng hợp tuần.</div>'; });
    }
    load();
    return {reload: load, go: go};
  }
  window.ChuyenCan = {mount: mount, STATUS: ST};
})();
