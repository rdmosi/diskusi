const socket = io();
let myName = localStorage.getItem('diskusi-name') || '';
let currentRoom = 'umum';
let rooms = [];

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmtSize = (b) => (b < 1024 ? b + ' B' : b < 1048576 ? (b / 1024).toFixed(0) + ' KB' : (b / 1048576).toFixed(1) + ' MB');
const fmtTime = (t) => new Date(t).toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });

async function loadRooms() {
  rooms = await (await fetch('/api/rooms')).json();
  $('room-list').innerHTML = rooms.map((r) =>
    `<button class="room-item ${r.id === currentRoom ? 'active' : ''}" data-id="${r.id}"># ${esc(r.name)}</button>`
  ).join('');
  document.querySelectorAll('.room-item').forEach((b) =>
    b.addEventListener('click', () => switchRoom(b.dataset.id)));
}

async function loadMessages() {
  const list = await (await fetch(`/api/rooms/${currentRoom}/messages`)).json();
  $('messages').innerHTML = '';
  list.forEach(addMessage);
  scrollDown();
}

function switchRoom(id) {
  currentRoom = id;
  const room = rooms.find((r) => r.id === id);
  $('room-title').textContent = room ? room.name : '';
  loadRooms();
  loadMessages();
  socket.emit('join', id);
}

function addMessage(m) {
  const mine = m.name === myName;
  const div = document.createElement('div');
  div.className = 'msg' + (mine ? ' mine' : '');
  let fileHtml = '';
  if (m.file) {
    if (m.file.kind === 'image') {
      fileHtml = `<a href="${esc(m.file.url)}" target="_blank" rel="noopener"><img src="${esc(m.file.url)}" alt="${esc(m.file.originalName)}"></a>`;
    } else if (m.file.kind === 'video') {
      fileHtml = `<video src="${esc(m.file.url)}" controls preload="metadata"></video>`;
    } else {
      fileHtml = `<a class="doc" href="${esc(m.file.url)}" target="_blank" rel="noopener">📄 ${esc(m.file.originalName)} <span>(${fmtSize(m.file.size)})</span></a>`;
    }
  }
  div.innerHTML = `<div class="msg-name">${esc(m.name)} <span>${fmtTime(m.createdAt)}</span></div>`
    + (m.text ? `<div class="msg-text">${esc(m.text)}</div>` : '') + fileHtml;
  $('messages').appendChild(div);
}

function scrollDown() {
  const el = $('messages');
  el.scrollTop = el.scrollHeight;
}

function sendText() {
  const text = $('text-input').value.trim();
  if (!text) return;
  socket.emit('message', { name: myName, text });
  $('text-input').value = '';
}

socket.on('message', (m) => {
  if (m.room !== currentRoom) return;
  addMessage(m);
  scrollDown();
});
socket.on('online', (n) => {
  $('online-count').textContent = n > 0 ? `● ${n} online` : '';
});

$('send-btn').addEventListener('click', sendText);
$('text-input').addEventListener('keydown', (e) => { if (e.key === 'Enter') sendText(); });

$('file-input').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const form = new FormData();
  form.append('file', file);
  form.append('name', myName);
  $('upload-status').textContent = 'Mengunggah ' + file.name + '...';
  try {
    const res = await fetch(`/api/rooms/${currentRoom}/upload`, { method: 'POST', body: form });
    if (!res.ok) throw new Error((await res.json()).error || 'Gagal mengunggah.');
    $('upload-status').textContent = '';
  } catch (err) {
    $('upload-status').textContent = 'Gagal: ' + err.message;
  }
});

$('room-btn').addEventListener('click', async () => {
  const name = $('room-input').value.trim();
  if (!name) return;
  const res = await fetch('/api/rooms', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name }),
  });
  if (res.ok) {
    $('room-input').value = '';
    const room = await res.json();
    await loadRooms();
    switchRoom(room.id);
  }
});

$('join-btn').addEventListener('click', () => {
  const name = $('name-input').value.trim();
  if (!name) { $('name-input').focus(); return; }
  myName = name.slice(0, 30);
  localStorage.setItem('diskusi-name', myName);
  enterApp();
});

$('name-input').addEventListener('keydown', (e) => { if (e.key === 'Enter') $('join-btn').click(); });

function enterApp() {
  $('my-name').textContent = myName;
  $('join-screen').classList.add('hidden');
  $('app').classList.remove('hidden');
  loadRooms().then(() => {
    $('room-title').textContent = 'Umum';
    loadMessages();
    socket.emit('join', currentRoom);
  });
}

if (myName) {
  $('name-input').value = myName;
  enterApp();
} else {
  $('name-input').focus();
}
