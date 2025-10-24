let workbookData = {};
let currentSection = null;

// Handle file upload
document.getElementById("fileInput").addEventListener("change", handleFile, false);

function showConfirmModal(title, message, okText = 'OK', cancelText = 'Cancel') {
  return new Promise(resolve => {
    const modal = document.getElementById('confirmModal');
    const titleEl = document.getElementById('confirmTitle');
    const msgEl = document.getElementById('confirmMessage');
    const btnOk = document.getElementById('confirmOk');
    const btnCancel = document.getElementById('confirmCancel');

    if (!modal || !btnOk || !btnCancel) {
      resolve(window.confirm(message));
      return;
    }

    titleEl.textContent = title;
    msgEl.textContent = message;
    btnOk.textContent = okText;
    btnCancel.textContent = cancelText;

    modal.setAttribute('aria-hidden', 'false');

    function cleanup(result) {
      modal.setAttribute('aria-hidden', 'true');
      btnOk.removeEventListener('click', onOk);
      btnCancel.removeEventListener('click', onCancel);
      resolve(result);
    }

    function onOk() { cleanup(true); }
    function onCancel() { cleanup(false); }

    btnOk.addEventListener('click', onOk);
    btnCancel.addEventListener('click', onCancel);

    // key handlers
    function keyHandler(e) {
      if (e.key === 'Escape') { cleanup(false); }
      if (e.key === 'Enter') { cleanup(true); }
    }
    document.addEventListener('keydown', keyHandler, { once: true });
  });
}

async function handleFile(event) {
  const file = event.target.files[0];
  if (!file) return;

  const hadData = Object.keys(workbookData || {}).length > 0;
  if (hadData) {
    const ok = await showConfirmModal('Load new workbook?', 'A workbook is already loaded. Load the new file and override current sections and saved attendance?', 'Load', 'Cancel');
    if (!ok) {
      event.target.value = '';
      return;
    }
    // Clear saved attendance for previous sections
    Object.keys(workbookData).forEach(key => localStorage.removeItem(key));
    workbookData = {};
    currentSection = null;
    const exportBtn = document.getElementById('exportBtn');
    if (exportBtn) exportBtn.disabled = true;
    const resetBtn = document.getElementById('resetBtn');
    if (resetBtn) resetBtn.disabled = true;
    const sectionSelect = document.getElementById('sectionSelect');
    if (sectionSelect) {
      sectionSelect.innerHTML = '<option value="">Select Section</option>';
      sectionSelect.disabled = true;
    }
  }

  const reader = new FileReader();
  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    workbookData = {};

    workbook.SheetNames.forEach(sheetName => {
      const sheet = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });
      workbookData[sheetName] = sheet.flat().filter(name => name);
    });

    populateSections(Object.keys(workbookData));
  };
  reader.readAsArrayBuffer(file);
}

function populateSections(sections) {
  const select = document.getElementById("sectionSelect");
  const grid = document.getElementById('seatGrid');
  select.innerHTML = '<option value="">Select Section</option>';
  sections.forEach(sec => {
    const opt = document.createElement("option");
    opt.value = sec;
    opt.textContent = sec;
    select.appendChild(opt);
  });
  select.disabled = false;

  // Ensure no seats are shown by default until the user picks a section
  if (grid) grid.innerHTML = '';
  const exportBtn = document.getElementById('exportBtn');
  if (exportBtn) exportBtn.disabled = true;
  const resetBtn = document.getElementById('resetBtn');
  if (resetBtn) resetBtn.disabled = true;
}

document.getElementById("sectionSelect").addEventListener("change", e => {
  currentSection = e.target.value;
  if (currentSection) {
    renderSeats(workbookData[currentSection]);
    document.getElementById("exportBtn").disabled = false;
    document.getElementById("resetBtn").disabled = false;
  }
});

// -----------------------------
// Main Rendering Logic
// -----------------------------
function renderSeats(students) {
  const grid = document.getElementById('seatGrid');
  if (!grid) return;
  grid.innerHTML = '';

  const perRow = 10; // 5 left + 5 right
  const perHalf = 5; // one side
  const baseRows = 6; // initial rows (6 * 10 = 60)

  const totalStudents = students.length;

  // Calculate additional halves needed beyond base capacity
  const baseCapacity = baseRows * perRow; // 60
  let additional = Math.max(0, totalStudents - baseCapacity);
  let halvesNeeded = Math.ceil(additional / perHalf);

  // Rows to add is halvesNeeded/2 rounded up (two halves make a full row)
  const rowsToAdd = Math.ceil(halvesNeeded / 2);
  const totalRows = baseRows + rowsToAdd;

  // Build seats array padded to fill all seat positions (excluding aisles)
  const totalPositions = totalRows * perRow; // number of student slots
  const seats = students.slice(0, totalPositions).map(name => ({ name, status: 'neutral' }));
  while (seats.length < totalPositions) seats.push({ name: '', status: 'neutral', blank: true });

  // Build matrix rows (top-down). Each row is array length 11 with aisle at index 5.
  const cols = 11;
  const matrix = [];
  for (let r = 0; r < totalRows; r++) {
    const row = new Array(cols).fill(null).map(() => ({ aisle: true }));
    // fill left half (cols 0..4)
    for (let c = 0; c < 5; c++) {
      const seatIndex = r * perRow + c; // left seats occupy first 5 in each perRow block
      const info = seats[seatIndex] || { name: '', status: 'neutral', blank: true };
      row[c] = info;
    }
    // aisle column at index 5
    row[5] = { aisle: true };
    // right half (cols 6..10)
    for (let c = 6; c < 11; c++) {
      const seatIndex = r * perRow + (c - 1); // map to the correct seat (skip aisle)
      const info = seats[seatIndex] || { name: '', status: 'neutral', blank: true };
      row[c] = info;
    }
    matrix.push(row);
  }

  // Render bottom-up: from last row to first, left-to-right in each row
  const renderOrder = [];
  for (let r = matrix.length - 1; r >= 0; r--) {
    for (let c = 0; c < cols; c++) {
      const cell = matrix[r][c];
      if (cell && cell.aisle) {
        renderOrder.push({ aisle: true });
      } else {
        renderOrder.push(cell);
      }
    }
  }

  createGrid(grid, renderOrder);

  const restored = loadLocalData();
  if (restored) restoreSeatState(restored);
}

function createGrid(container, seatData) {
  container.innerHTML = '';
  seatData.forEach((student, i) => {
    const seat = document.createElement('div');

    if (student && student.aisle) {
      seat.className = 'seat aisle';
      seat.textContent = '';
      seat.dataset.name = '';
      seat.style.opacity = '1';
      seat.style.pointerEvents = 'none';
      container.appendChild(seat);
      return;
    }

    const name = student && student.name ? student.name : '';
    const status = student && student.status ? student.status : 'neutral';

    seat.className = `seat ${status}`;
    seat.textContent = name;
    seat.dataset.name = name;
    seat.dataset.status = status;
    seat.dataset.index = i + 1;

    if (!name) {
      seat.style.opacity = '0.4';
      seat.style.pointerEvents = 'none';
    } else {
      seat.addEventListener('click', () => {
        toggleSeat(seat);
        saveLocalData();
      });
    }

    container.appendChild(seat);
  });
}

// -----------------------------
// Seat Toggle + Local Storage
// -----------------------------
function toggleSeat(seat) {
  const current = seat.dataset.status;
  let next;
  if (current === "neutral") next = "present";
  else if (current === "present") next = "absent";
  else next = "neutral";

  seat.dataset.status = next;
  seat.className = `seat ${next}`;
}

function saveLocalData() {
  const seats = Array.from(document.querySelectorAll('#seatGrid .seat'))
    .filter(seat => seat.dataset.name)
    .map(seat => ({ name: seat.dataset.name, status: seat.dataset.status }));
  localStorage.setItem(currentSection, JSON.stringify(seats));
}

function loadLocalData() {
  const saved = localStorage.getItem(currentSection);
  if (!saved) return null;
  return JSON.parse(saved);
}

function restoreSeatState(savedSeats) {
  const seatElements = document.querySelectorAll('#seatGrid .seat');
  savedSeats.forEach(saved => {
    const seat = Array.from(seatElements).find(s => s.dataset.name === saved.name);
    if (seat && saved.status !== 'neutral') {
      seat.dataset.status = saved.status;
      seat.className = `seat ${saved.status}`;
    }
  });
}

// -----------------------------
// Export & Reset
// -----------------------------
document.getElementById("exportBtn").addEventListener("click", exportToCSV);

function exportToCSV() {
  if (!currentSection) return;

  const seats = Array.from(document.querySelectorAll('#seatGrid .seat'))
    .filter(seat => seat.dataset.name)
    .map(seat => ({ Name: seat.dataset.name, Status: seat.dataset.status === 'present' ? 1 : seat.dataset.status === 'absent' ? 0 : '' }));

  const ws = XLSX.utils.json_to_sheet(seats);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, currentSection);

  const date = new Date();
  const dateStr = `${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}-${String(date.getFullYear()).slice(-2)}`;
  const filename = `${currentSection}_${dateStr}.csv`;

  XLSX.writeFile(wb, filename, { bookType: 'csv' });
}

document.getElementById("resetBtn").addEventListener("click", () => {
  const seats = document.querySelectorAll(".seat");
  seats.forEach(seat => {
    if (seat.dataset.name) {
      seat.dataset.status = "neutral";
      seat.className = "seat neutral";
    }
  });
  saveLocalData();
});
