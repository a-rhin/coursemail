/* ============================================================
   CourseMailer — Application Logic
   ============================================================ */

/* ── State ── */
var registrants    = [];
var columns        = [];
var sendLog        = [];
var currentPage    = 0;
var cancelRequested = false;
var PAGE_SIZE      = 8;
var pageTitles     = ['Upload List', 'Configure Email', 'Preview', 'Send'];

/*
 * COURSE COLUMN MAP
 * These are the 4 program columns in the Google Form Excel export.
 * Each holds a comma-separated list of individual course names.
 * Col 9  → GIS
 * Col 10 → Climate Change
 * Col 11 → Natural Resource
 * Col 12 → Disaster Risk  (has a long note appended to the header)
 */
var COURSE_COL_PATTERNS = [
  { match: 'geographic information systems',           label: 'Geographic Information Systems (GIS)' },
  { match: 'climate change',                           label: 'Climate Change, Gender Equity & Social Inclusion' },
  { match: 'natural resource',                         label: 'Natural Resource Governance, Policy & Innovation' },
  { match: 'disaster risk',                            label: 'Disaster Risk Reduction Science' },
];


/* ============================================================
   COLUMN DETECTION
   Identifies name, email, program-summary, course columns, etc.
   ============================================================ */
function detectCols(cols) {
  var info = { name: null, email: null, programSummary: null, courseCols: [], other: [] };

  cols.forEach(function (c) {
    var lo = c.toLowerCase();
    if      (!info.name  && (lo.includes('full name') || lo.includes('name')))   info.name  = c;
    else if (!info.email && lo.includes('email'))                                 info.email = c;
    else if (lo === 'certificate programs' || lo === 'certificate programs')      info.programSummary = c;
    else if (isCourseCol(lo))                                                     info.courseCols.push(c);
    else if (!lo.includes('timestamp') && !lo.includes('declaration'))            info.other.push(c);
  });

  return info;
}

function isCourseCol(lo) {
  return COURSE_COL_PATTERNS.some(function (p) { return lo.includes(p.match); });
}

function getCourseColLabel(colHeader) {
  var lo = colHeader.toLowerCase();
  var found = COURSE_COL_PATTERNS.find(function (p) { return lo.includes(p.match); });
  return found ? found.label : colHeader;
}


/* ============================================================
   COURSE HELPERS
   ============================================================ */

/* Returns total number of courses registered across all programs */
function countCourses(row, info) {
  var total = 0;
  info.courseCols.forEach(function (col) {
    var val = String(row[col] || '').trim();
    if (val && val.toLowerCase() !== 'none') {
      total += val.split(',').map(function (s) { return s.trim(); }).filter(Boolean).length;
    }
  });
  return total;
}

/* Returns a formatted multi-line string of all courses, grouped by program */
function buildCourseList(row, info) {
  var sections = [];

  info.courseCols.forEach(function (col) {
    var val = String(row[col] || '').trim();
    if (!val || val.toLowerCase() === 'none') return;

    var label   = getCourseColLabel(col);
    var courses = val.split(',').map(function (c) { return c.trim(); }).filter(Boolean);
    var lines   = courses.map(function (c, i) { return '  ' + (i + 1) + '. ' + c; }).join('\n');
    sections.push('[ ' + label + ' ]\n' + lines);
  });

  return sections.length ? sections.join('\n\n') : 'No courses selected';
}

/* Short one-line summary for the preview table */
function shortCoursePreview(row, info) {
  var all = [];
  info.courseCols.forEach(function (col) {
    var val = String(row[col] || '').trim();
    if (val && val.toLowerCase() !== 'none') {
      val.split(',').forEach(function (c) {
        var s = c.trim();
        if (s) all.push(s);
      });
    }
  });
  if (!all.length) return '—';
  var preview = all.slice(0, 2).join(', ');
  if (all.length > 2) preview += ' + ' + (all.length - 2) + ' more';
  return preview;
}


/* ============================================================
   FILE HANDLING
   ============================================================ */
function handleFile(e) {
  var file = e.target.files[0];
  if (!file) return;

  var ext    = file.name.split('.').pop().toLowerCase();
  var reader = new FileReader();

  if (ext === 'csv') {
    reader.onload = function (ev) {
      var r       = Papa.parse(ev.target.result, { header: true, skipEmptyLines: true });
      columns     = r.meta.fields;
      registrants = r.data;
      onDataLoaded();
    };
    reader.readAsText(file);
  } else {
    reader.onload = function (ev) {
      var wb   = XLSX.read(ev.target.result, { type: 'array' });
      var data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
      if (!data.length) return alert('No data found in file.');
      columns     = Object.keys(data[0]);
      registrants = data;
      onDataLoaded();
    };
    reader.readAsArrayBuffer(file);
  }
}

function onDataLoaded() {
  document.getElementById('dataPreview').style.display = 'block';
  document.getElementById('recordCount').textContent   = registrants.length + ' registrants loaded';
  currentPage = 0;
  renderTable();
  setupChips();
  setDefaultTemplate();
}


/* ============================================================
   LOAD SAMPLE DATA  (mirrors the real Excel structure)
   ============================================================ */
function loadSample() {
  columns = [
    'Full Name',
    'Email Address',
    'Phone Number (Whatsapp preferred)',
    'Occupation / Status',
    'CERTIFICATE PROGRAMS',
    'CERTIFICATE PROGRAM IN GEOGRAPHIC INFORMATION SYSTEMS (GIS)',
    'CERTIFICATE PROGRAM IN CLIMATE CHANGE, GENDER EQUITY AND SOCIAL INCLUSION',
    'CERTIFICATION PROGRAM IN NATURAL RESOURCE GOVERNANCE, POLICY AND INNOVATION',
    'CERTIFICATE PROGRAM IN DISASTER RISK REDUCTION SCIENCE',
  ];

  registrants = [
    {
      'Full Name': 'Isaac Osei Agyapong',
      'Email Address': 'agyapongosei7@gmail.com',
      'Phone Number (Whatsapp preferred)': '0246569160',
      'Occupation / Status': 'NSP',
      'CERTIFICATE PROGRAMS': 'GEOGRAPHIC INFORMATION SYSTEMS (GIS)',
      'CERTIFICATE PROGRAM IN GEOGRAPHIC INFORMATION SYSTEMS (GIS)': 'Fundamentals of Geographic Information Systems, Intermediate Geographic Information Systems, Advance Geographic Information Systems',
      'CERTIFICATE PROGRAM IN CLIMATE CHANGE, GENDER EQUITY AND SOCIAL INCLUSION': '',
      'CERTIFICATION PROGRAM IN NATURAL RESOURCE GOVERNANCE, POLICY AND INNOVATION': '',
      'CERTIFICATE PROGRAM IN DISASTER RISK REDUCTION SCIENCE': '',
    },
    {
      'Full Name': 'Eshun Fifii Isaac',
      'Email Address': 'isaaceshun1099@gmail.com',
      'Phone Number (Whatsapp preferred)': '0200275110',
      'Occupation / Status': 'Student',
      'CERTIFICATE PROGRAMS': 'GIS, CLIMATE CHANGE, NATURAL RESOURCE, DISASTER RISK',
      'CERTIFICATE PROGRAM IN GEOGRAPHIC INFORMATION SYSTEMS (GIS)': 'Intermediate Geographic Information Systems, Advance Geographic Information Systems, GeoIntelligence, Smart Land Use and Spatial Planning, Drone Piloting',
      'CERTIFICATE PROGRAM IN CLIMATE CHANGE, GENDER EQUITY AND SOCIAL INCLUSION': 'Strategies for GESI Sensitive Climate Change Policies and Programmes',
      'CERTIFICATION PROGRAM IN NATURAL RESOURCE GOVERNANCE, POLICY AND INNOVATION': 'Digital Tools, Innovation, and Sustainable Resource Futures',
      'CERTIFICATE PROGRAM IN DISASTER RISK REDUCTION SCIENCE': 'Disaster Prevention and Mitigation (Advance)',
    },
    {
      'Full Name': 'Egya Adofo Ansah-Gyateng',
      'Email Address': 'eadofo.ag@gmail.com',
      'Phone Number (Whatsapp preferred)': '0209876543',
      'Occupation / Status': 'Researcher',
      'CERTIFICATE PROGRAMS': 'GIS, CLIMATE CHANGE, NATURAL RESOURCE',
      'CERTIFICATE PROGRAM IN GEOGRAPHIC INFORMATION SYSTEMS (GIS)': 'Fundamentals of Geographic Information Systems, Intermediate Geographic Information Systems, Advance Geographic Information Systems, GeoIntelligence, Smart Land Use and Spatial Planning, Drone Piloting',
      'CERTIFICATE PROGRAM IN CLIMATE CHANGE, GENDER EQUITY AND SOCIAL INCLUSION': 'The Linkage between Climate Change, Gender and Social Inclusion, Impact of Climate Change on Key Developmental Issues in Africa, Strategies for GESI Sensitive Climate Change Policies and Programmes',
      'CERTIFICATION PROGRAM IN NATURAL RESOURCE GOVERNANCE, POLICY AND INNOVATION': 'Foundation of Natural Resource Governance & Policy, Galamsey, Environmental Degradation, and Resource Justice, Digital Tools, Innovation, and Sustainable Resource Futures',
      'CERTIFICATE PROGRAM IN DISASTER RISK REDUCTION SCIENCE': '',
    },
  ];

  onDataLoaded();
}


/* ============================================================
   TABLE RENDERING
   ============================================================ */
function renderTable() {
  var info   = detectCols(columns);
  var thead  = document.querySelector('#previewTable thead');
  var tbody  = document.querySelector('#previewTable tbody');

  // Show: Name | Email | Courses (count badge + preview)
  thead.innerHTML =
    '<tr>' +
    '<th>Full Name</th>' +
    '<th>Email</th>' +
    '<th>Courses Enrolled</th>' +
    '</tr>';

  var page = registrants.slice(currentPage * PAGE_SIZE, (currentPage + 1) * PAGE_SIZE);

  tbody.innerHTML = page.map(function (row) {
    var name    = esc(String(row[info.name  || 'Full Name']    || ''));
    var email   = esc(String(row[info.email || 'Email Address'] || ''));
    var count   = countCourses(row, info);
    var preview = esc(shortCoursePreview(row, info));

    return '<tr>' +
      '<td>' + name + '</td>' +
      '<td><span class="ec">' + email + '</span></td>' +
      '<td>' +
        '<span class="bdg bdg-g" style="margin-right:6px">' + count + ' course' + (count !== 1 ? 's' : '') + '</span>' +
        '<span style="font-size:11px;color:var(--t2)">' + preview + '</span>' +
      '</td>' +
      '</tr>';
  }).join('');

  renderPagination();
}

function renderPagination() {
  var total = Math.ceil(registrants.length / PAGE_SIZE);
  var el    = document.getElementById('pagination');
  if (total <= 1) { el.innerHTML = ''; return; }
  el.innerHTML =
    '<button class="pgb" onclick="changePage(-1)" ' + (currentPage === 0 ? 'disabled' : '') + '>Prev</button>' +
    '<span>Page ' + (currentPage + 1) + ' of ' + total + '</span>' +
    '<button class="pgb" onclick="changePage(1)" ' + (currentPage === total - 1 ? 'disabled' : '') + '>Next</button>';
}

function changePage(dir) {
  currentPage = Math.max(0, Math.min(Math.ceil(registrants.length / PAGE_SIZE) - 1, currentPage + dir));
  renderTable();
}


/* ============================================================
   TEMPLATE CHIPS & DEFAULT TEMPLATE
   ============================================================ */
function setupChips() {
  var info = detectCols(columns);

  // Fixed smart variables always shown first
  var chips = [
    { var: '{name}',         tip: 'Full name of registrant' },
    { var: '{course_list}',  tip: 'All courses grouped by program' },
    { var: '{course_count}', tip: 'Total number of courses' },
    { var: '{email}',        tip: 'Email address' },
  ];

  // Add any other simple columns (phone, occupation, org)
  info.other.forEach(function (col) {
    chips.push({ var: '{' + col + '}', tip: col });
  });

  document.getElementById('varChips').innerHTML = chips.map(function (c) {
    return '<div class="chip" title="' + c.tip + '" onclick="insertVar(\'' + c.var + '\')">' + c.var + '</div>';
  }).join('');
}

function insertVar(v) {
  var ta    = document.getElementById('emailBody');
  var start = ta.selectionStart;
  var end   = ta.selectionEnd;
  ta.value  = ta.value.slice(0, start) + v + ta.value.slice(end);
  ta.selectionStart = ta.selectionEnd = start + v.length;
  ta.focus();
}

function setDefaultTemplate() {
  document.getElementById('emailSubject').value =
    'Short Courses 2026 — Enrolment Confirmation';

  document.getElementById('emailBody').value =
    'Dear {name},\n\n' +
    'Thank you for registering for the Department of Geography Short Courses 2026 (1st Batch). ' +
    'We are pleased to confirm your enrolment in {course_count} course(s) as listed below.\n\n' +
    'YOUR REGISTERED COURSES\n' +
    '-------------------------------------------\n' +
    '{course_list}\n' +
    '-------------------------------------------\n\n' +
    'Please note that courses within each certificate programme are sequential — ' +
    'completion of each course is required before advancing to the next.\n\n' +
    'Further details regarding schedule, venue, and fees will be communicated shortly. ' +
    'If you have any questions in the meantime, please do not hesitate to reach out.\n\n' +
    'We look forward to having you with us.\n\n' +
    'Warm regards,\n' +
    'Department of Geography\n' +
    'University of Ghana';
}


/* ============================================================
   TEMPLATE FILLING
   Replaces {name}, {course_list}, {course_count}, {email},
   and any other {column_name} tokens.
   ============================================================ */
function fillTemplate(template, row) {
  var info        = detectCols(columns);
  var nameCol     = info.name  || columns[0];
  var emailCol    = info.email || columns[1];
  var courseList  = buildCourseList(row, info);
  var courseCount = countCourses(row, info);

  return template
    .replace(/\{name\}/gi,         String(row[nameCol]  || '').trim())
    .replace(/\{email\}/gi,        String(row[emailCol] || '').trim())
    .replace(/\{course_list\}/gi,  courseList)
    .replace(/\{course_count\}/gi, String(courseCount))
    .replace(/\{([^}]+)\}/g, function (_, key) {
      return row[key] !== undefined ? String(row[key]) : '{' + key + '}';
    });
}


/* ============================================================
   STEP NAVIGATION
   ============================================================ */
function goStep(n) {
  if (n > 0 && !registrants.length)
    return alert('Please upload your registrant list first.');
  if (n > 1 && !document.getElementById('emailBody').value.trim())
    return alert('Please write your email template first.');

  document.querySelectorAll('.stab').forEach(function (tab, i) {
    tab.classList.toggle('active', i === n);
    tab.classList.toggle('done',   i < n);
  });
  document.querySelectorAll('.panels > div').forEach(function (panel, i) {
    panel.classList.toggle('active', i === n);
  });
  document.querySelectorAll('.ni').forEach(function (ni) { ni.classList.remove('active'); });
  document.getElementById('pageTitle').textContent = pageTitles[n];

  if (n === 2) renderPreviewPanel();
  if (n === 3) setupSendPanel();
  window.scrollTo(0, 0);
}


/* ============================================================
   EMAIL PREVIEW
   ============================================================ */
function renderPreviewPanel() {
  var info     = detectCols(columns);
  var nameCol  = info.name || columns[0];

  document.getElementById('previewSelect').innerHTML = registrants.map(function (r, i) {
    var count = countCourses(r, info);
    return '<option value="' + i + '">' +
      esc(String(r[nameCol] || 'Row ' + (i + 1))) +
      '  (' + count + ' course' + (count !== 1 ? 's' : '') + ')' +
      '</option>';
  }).join('');

  renderPreview();
}

function renderPreview() {
  var i        = parseInt(document.getElementById('previewSelect').value);
  var row      = registrants[i];
  var info     = detectCols(columns);
  var emailCol = info.email || columns[1];
  var subject  = fillTemplate(document.getElementById('emailSubject').value, row);
  var body     = fillTemplate(document.getElementById('emailBody').value, row);

  document.getElementById('previewPane').innerHTML =
    '<div class="eph">' +
      '<div class="epf"><strong>To</strong><span>'    + esc(String(row[emailCol] || '')) + '</span></div>' +
      '<div class="epf"><strong>From</strong><span>'  +
        esc(document.getElementById('senderName').value || 'Sender') +
        ' &lt;' + esc(document.getElementById('senderEmail').value || 'your@gmail.com') + '&gt;' +
      '</span></div>' +
      '<div class="epf"><strong>Subject</strong><strong style="color:#1a1d27">' + esc(subject) + '</strong></div>' +
    '</div>' +
    '<div class="epb">' + esc(body) + '</div>';
}


/* ============================================================
   SEND PANEL
   ============================================================ */
function setupSendPanel() {
  ['sentCount', 'failCount'].forEach(function (id) {
    document.getElementById(id).textContent = 0;
  });
  document.getElementById('totalCount').textContent      = registrants.length;
  document.getElementById('sendTotal').textContent       = registrants.length;
  document.getElementById('successBanner').style.display = 'none';
  document.getElementById('logCard').style.display       = 'none';
  document.getElementById('progressWrap').style.display  = 'none';
  document.getElementById('sendBtn').disabled            = false;
  document.getElementById('cancelBtn').style.display     = 'none';
  document.getElementById('downloadLogBtn').disabled     = true;
  document.getElementById('sendLog').innerHTML           = '';
  sendLog = [];
}

async function startSending() {
  var senderEmail = document.getElementById('senderEmail').value;
  var appPassword = document.getElementById('smtpPass').value;
  if (!senderEmail) return alert('Please enter your Gmail address in Step 2.');
  if (!appPassword) return alert('Please enter your App Password in Step 2.');

  cancelRequested = false;
  document.getElementById('sendBtn').disabled            = true;
  document.getElementById('cancelBtn').style.display     = '';
  document.getElementById('progressWrap').style.display  = 'block';
  document.getElementById('logCard').style.display       = 'block';

  var info     = detectCols(columns);
  var emailCol = info.email || columns[1];
  var nameCol  = info.name  || columns[0];
  var sent = 0, failed = 0;

  for (var i = 0; i < registrants.length; i++) {
    if (cancelRequested) break;

    var row      = registrants[i];
    var subject  = fillTemplate(document.getElementById('emailSubject').value, row);
    var body     = fillTemplate(document.getElementById('emailBody').value, row);
    var time     = new Date().toLocaleTimeString();
    var ok       = false;

    try {
      var resp = await fetch('/api/send', {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
          to:          String(row[emailCol] || '').trim(),
          senderName:  document.getElementById('senderName').value,
          senderEmail: senderEmail,
          password:    appPassword,
          subject:     subject,
          body:        body,
          attachments: attachedFiles.map(function (f) {
            return { filename: f.filename, contentType: f.contentType, data: f.data };
          }),
        }),
      });
      var data = await resp.json();
      ok = data.success === true;
    } catch (err) { ok = false; }

    var count = countCourses(row, info);
    var name  = String(row[nameCol]  || '').trim();
    var email = String(row[emailCol] || '').trim();

    if (ok) {
      sent++;
      sendLog.push({ name: name, email: email, courses: count, status: 'Sent', time: time });
      addLogEntry(true, name, email, count, time);
    } else {
      failed++;
      sendLog.push({ name: name, email: email, courses: count, status: 'Failed', time: time });
      addLogEntry(false, name, email, count, time);
    }

    document.getElementById('sentCount').textContent = sent;
    document.getElementById('failCount').textContent = failed;
    var pct = Math.round(((i + 1) / registrants.length) * 100);
    document.getElementById('progFill').style.width = pct + '%';
    document.getElementById('progLbl').textContent  =
      'Sending ' + (i + 1) + ' of ' + registrants.length + ' — ' + pct + '% complete';

    await new Promise(function (r) { setTimeout(r, 300); });
  }

  document.getElementById('cancelBtn').style.display  = 'none';
  document.getElementById('downloadLogBtn').disabled  = false;
  if (!cancelRequested) {
    document.getElementById('successBanner').style.display = 'block';
    document.getElementById('progLbl').textContent = 'Complete — ' + sent + ' sent, ' + failed + ' failed';
  }
}

function cancelSend() { cancelRequested = true; }

function addLogEntry(ok, name, email, count, time) {
  var el = document.createElement('div');
  el.className = 'logitem';
  el.innerHTML =
    '<div class="ldotlog ' + (ok ? 'lok' : 'lfail') + '"></div>' +
    '<div class="lin">' +
      '<div class="lname">'  + esc(name)  + '</div>' +
      '<div class="lemail">' + esc(email) + ' — ' +
        (ok
          ? 'Sent (' + count + ' course' + (count !== 1 ? 's' : '') + ')'
          : 'Failed') +
      '</div>' +
    '</div>' +
    '<div class="ltime">' + time + '</div>';
  document.getElementById('sendLog').appendChild(el);
}


/* ============================================================
   DOWNLOAD LOG
   ============================================================ */
function downloadLog() {
  var rows = [['Name', 'Email', 'Courses', 'Status', 'Time']].concat(
    sendLog.map(function (l) { return [l.name, l.email, l.courses, l.status, l.time]; })
  );
  var csv = rows.map(function (r) {
    return r.map(function (v) { return '"' + String(v).replace(/"/g, '""') + '"'; }).join(',');
  }).join('\n');
  var a = document.createElement('a');
  a.href = 'data:text/csv,' + encodeURIComponent(csv);
  a.download = 'send_log.csv';
  a.click();
}


/* ============================================================
   UTILITIES
   ============================================================ */
function esc(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}


/* ============================================================
   DRAG & DROP
   ============================================================ */
var uploadZone = document.getElementById('uploadZone');

uploadZone.addEventListener('dragover',  function (e) { e.preventDefault(); uploadZone.classList.add('over'); });
uploadZone.addEventListener('dragleave', function ()  { uploadZone.classList.remove('over'); });
uploadZone.addEventListener('drop', function (e) {
  e.preventDefault();
  uploadZone.classList.remove('over');
  var file = e.dataTransfer.files[0];
  if (!file) return;
  var inp = document.getElementById('fileInput');
  var dt  = new DataTransfer();
  dt.items.add(file);
  inp.files = dt.files;
  handleFile({ target: inp });
});

/* ============================================================
   ATTACHMENTS
   ============================================================ */

var attachedFiles = [];

function handleAttachments(e) {
  var files = Array.from(e.target.files);
  addFiles(files);
  e.target.value = '';
}

function addFiles(files) {
  var ALLOWED = ['pdf','doc','docx','xls','xlsx','png','jpg','jpeg'];
  var MAX_TOTAL = 10 * 1024 * 1024;

  files.forEach(function (file) {
    var ext = file.name.split('.').pop().toLowerCase();
    if (!ALLOWED.includes(ext)) {
      alert(file.name + ' is not a supported file type.');
      return;
    }
    if (attachedFiles.find(function (f) { return f.filename === file.name; })) {
      alert(file.name + ' is already attached.');
      return;
    }

    var reader = new FileReader();
    reader.onload = function (ev) {
      var dataUrl  = ev.target.result;
      var base64   = dataUrl.split(',')[1];
      var mimeType = dataUrl.split(';')[0].replace('data:', '');

      attachedFiles.push({
        filename:    file.name,
        contentType: mimeType,
        data:        base64,
        size:        file.size,
      });

      var totalSize = attachedFiles.reduce(function (sum, f) { return sum + f.size; }, 0);
      if (totalSize > MAX_TOTAL) {
        attachedFiles.pop();
        alert('Total attachment size exceeds 10MB. Please remove a file first.');
        return;
      }

      renderAttachments();
    };
    reader.readAsDataURL(file);
  });
}

function removeAttachment(filename) {
  attachedFiles = attachedFiles.filter(function (f) { return f.filename !== filename; });
  renderAttachments();
}

function renderAttachments() {
  var list    = document.getElementById('attList');
  var counter = document.getElementById('attCount');

  if (!attachedFiles.length) {
    list.innerHTML      = '';
    counter.textContent = 'None';
    return;
  }

  counter.textContent = attachedFiles.length + ' file' + (attachedFiles.length !== 1 ? 's' : '');

  list.innerHTML = attachedFiles.map(function (f) {
    return '<div class="att-pill">' +
      '<div class="att-pill-ico ' + getFileIcoClass(f.filename) + '">' + getFileLabel(f.filename) + '</div>' +
      '<div class="att-pill-name">' + esc(f.filename) + '</div>' +
      '<div class="att-pill-size">' + formatSize(f.size) + '</div>' +
      '<div class="att-remove" onclick="removeAttachment(\'' + f.filename.replace(/'/g, "\\'") + '\')" title="Remove">' +
        '<svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>' +
      '</div>' +
    '</div>';
  }).join('');
}

function getFileIcoClass(filename) {
  var ext = filename.split('.').pop().toLowerCase();
  if (ext === 'pdf')                     return 'att-ico-pdf';
  if (ext === 'doc' || ext === 'docx')   return 'att-ico-word';
  if (ext === 'xls' || ext === 'xlsx')   return 'att-ico-xl';
  if (['png','jpg','jpeg'].includes(ext)) return 'att-ico-img';
  return 'att-ico-file';
}

function getFileLabel(filename) {
  var ext = filename.split('.').pop().toLowerCase();
  if (ext === 'pdf')  return 'PDF';
  if (ext === 'doc')  return 'DOC';
  if (ext === 'docx') return 'DOCX';
  if (ext === 'xls')  return 'XLS';
  if (ext === 'xlsx') return 'XLSX';
  if (ext === 'png')  return 'PNG';
  if (ext === 'jpg' || ext === 'jpeg') return 'JPG';
  return ext.toUpperCase();
}

function formatSize(bytes) {
  if (bytes < 1024)         return bytes + ' B';
  if (bytes < 1024 * 1024)  return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

var attZone = document.getElementById('attZone');

attZone.addEventListener('dragover', function (e) {
  e.preventDefault();
  attZone.classList.add('over');
});

attZone.addEventListener('dragleave', function () {
  attZone.classList.remove('over');
});

attZone.addEventListener('drop', function (e) {
  e.preventDefault();
  attZone.classList.remove('over');
  addFiles(Array.from(e.dataTransfer.files));
});