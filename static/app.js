(function () {
  const yearRows = document.getElementById('year-rows');
  const roomRows = document.getElementById('room-rows');
  const addYear = document.getElementById('add-year');
  const addRoom = document.getElementById('add-room');

  function refreshRemoveButtons(container, selector) {
    const rows = container.querySelectorAll(selector);
    rows.forEach((row) => {
      const button = row.querySelector('.remove-row');
      if (button) button.disabled = rows.length <= 1;
    });
  }

  if (addYear && yearRows) {
    addYear.addEventListener('click', () => {
      const row = document.createElement('div');
      row.className = 'repeat-row year-row';
      row.innerHTML = `
        <div><label class="mini-label">Year / cohort</label><input type="text" name="year_name[]" placeholder="e.g. 3rd Year"></div>
        <div><label class="mini-label">Number of students</label><input type="number" min="0" name="year_count[]" value="0" placeholder="0"></div>
        <button type="button" class="remove-row" aria-label="Remove year">×</button>`;
      yearRows.appendChild(row);
      refreshRemoveButtons(yearRows, '.year-row');
      row.querySelector('input[type="text"]').focus();
    });
  }

  if (addRoom && roomRows) {
    addRoom.addEventListener('click', () => {
      const roomNumber = roomRows.querySelectorAll('.room-card').length + 1;
      const card = document.createElement('div');
      card.className = 'room-card';
      card.innerHTML = `
        <div class="room-card-top"><b>Room ${roomNumber}</b><button type="button" class="remove-row remove-room" aria-label="Remove room">×</button></div>
        <div class="room-grid-fields">
          <div class="span-two"><label class="mini-label">Room name</label><input type="text" name="room_name[]" value="Room ${roomNumber}" required></div>
          <div class="span-two"><label class="mini-label">Venue type</label><select name="room_type[]"><option value="hall">Hall · 1 student per table</option><option value="classroom">Classroom · up to 3 students per table</option></select></div>
          <div><label class="mini-label">Length</label><input type="number" name="room_length[]" min="0.1" step="0.1" value="30" required></div>
          <div><label class="mini-label">Breadth</label><input type="number" name="room_breadth[]" min="0.1" step="0.1" value="18" required></div>
          <div class="span-two"><label class="mini-label">Dimension unit</label><select name="room_unit[]"><option value="ft" selected>Feet (ft)</option><option value="m">Metres (m)</option></select></div>
        </div>`;
      roomRows.appendChild(card);
      refreshRemoveButtons(roomRows, '.room-card');
      card.querySelector('input[name="room_name[]"]').focus();
    });
  }

  document.addEventListener('click', (event) => {
    const button = event.target.closest('.remove-row');
    if (!button || button.disabled) return;
    const row = button.closest('.year-row, .room-card');
    if (row) {
      const parent = row.parentElement;
      const selector = row.classList.contains('year-row') ? '.year-row' : '.room-card';
      row.remove();
      refreshRemoveButtons(parent, selector);
      if (selector === '.room-card') {
        parent.querySelectorAll('.room-card-top b').forEach((label, index) => {
          label.textContent = `Room ${index + 1}`;
        });
      }
    }
  });


  const subjectNames = document.getElementById('subject_names');
  const subjectNameCount = document.getElementById('subject-name-count');
  if (subjectNames && subjectNameCount) {
    const updateSubjectCount = () => {
      const unique = new Set(subjectNames.value.split(/[\n,;]+/).map((name) => name.trim().toLowerCase()).filter(Boolean));
      subjectNameCount.textContent = String(unique.size);
    };
    subjectNames.addEventListener('input', updateSubjectCount);
    updateSubjectCount();
  }

  const startDate = document.getElementById('start_date');
  const endDate = document.getElementById('end_date');
  if (startDate && endDate) {
    startDate.addEventListener('change', () => {
      endDate.min = startDate.value;
      if (endDate.value && endDate.value < startDate.value) endDate.value = startDate.value;
    });
  }

  const studentFile = document.getElementById('student_file');
  if (studentFile) {
    studentFile.addEventListener('change', () => {
      const note = studentFile.closest('.upload-box').querySelector('.upload-note');
      if (studentFile.files.length) {
        note.textContent = `${studentFile.files[0].name} selected. This dataset will be used instead of the manual year counts.`;
      } else {
        note.innerHTML = 'Required columns: <b>name</b>, <b>year</b>. Student ID is optional.';
      }
    });
  }
})();
