// Ruang Diskusi — server sederhana: Express + Socket.IO.
// Tanpa login: pengunjung cukup isi nama. Pesan tersimpan di data/db.json,
// file upload tersimpan di public/uploads. Jalankan: npm install && npm start
const express = require('express');
const http = require('http');
const path = require('path');
const fs = require('fs');
const multer = require('multer');
const { Server } = require('socket.io');

const PORT = process.env.PORT || 3000;
const DATA_DIR = path.join(__dirname, 'data');
const DB_FILE = path.join(DATA_DIR, 'db.json');
const UPLOAD_DIR = path.join(__dirname, 'public', 'uploads');

fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(UPLOAD_DIR, { recursive: true });

// ---------- penyimpanan (JSON, cukup untuk komunitas kecil) ----------
function loadDb() {
  try {
    const db = JSON.parse(fs.readFileSync(DB_FILE, 'utf8'));
    if (db && Array.isArray(db.rooms) && Array.isArray(db.messages)) return db;
  } catch (_) { /* file belum ada / rusak -> mulai baru */ }
  return { rooms: [{ id: 'umum', name: 'Umum', createdAt: Date.now() }], messages: [] };
}
function saveDb() {
  fs.writeFileSync(DB_FILE, JSON.stringify(db, null, 2));
}
let db = loadDb();
let msgSeq = db.messages.reduce((m, x) => Math.max(m, x.seq || 0), 0);

function cleanName(name) {
  return String(name || '').trim().slice(0, 30) || 'Tamu';
}
function pushMessage(msg) {
  msg.seq = ++msgSeq;
  msg.createdAt = Date.now();
  db.messages.push(msg);
  if (db.messages.length > 2000) db.messages = db.messages.slice(-2000);
  saveDb();
  return msg;
}

// ---------- upload ----------
const ALLOWED = /\.(jpg|jpeg|png|gif|webp|mp4|webm|mov|pdf|doc|docx|xls|xlsx|ppt|pptx|txt|csv|zip)$/i;
const storage = multer.diskStorage({
  destination: UPLOAD_DIR,
  filename: (_req, file, cb) => {
    const safe = file.originalname.replace(/[^a-zA-Z0-9._-]+/g, '_').slice(-80);
    cb(null, Date.now() + '-' + safe);
  },
});
const upload = multer({
  storage,
  limits: { fileSize: 50 * 1024 * 1024 }, // 50 MB
  fileFilter: (_req, file, cb) => {
    cb(null, ALLOWED.test(file.originalname));
  },
});
function fileKind(filename) {
  if (/\.(jpg|jpeg|png|gif|webp)$/i.test(filename)) return 'image';
  if (/\.(mp4|webm|mov)$/i.test(filename)) return 'video';
  return 'doc';
}

// ---------- aplikasi ----------
const app = express();
const server = http.createServer(app);
const io = new Server(server);

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));
app.use('/uploads', express.static(UPLOAD_DIR));

app.get('/api/rooms', (_req, res) => res.json(db.rooms));

app.post('/api/rooms', (req, res) => {
  const name = String(req.body.name || '').trim().slice(0, 40);
  if (!name) return res.status(400).json({ error: 'Nama ruang wajib diisi.' });
  const room = { id: 'r' + Date.now().toString(36), name, createdAt: Date.now() };
  db.rooms.push(room);
  saveDb();
  res.status(201).json(room);
});

app.get('/api/rooms/:id/messages', (req, res) => {
  const list = db.messages.filter((m) => m.room === req.params.id).slice(-200);
  res.json(list);
});

// Upload file + langsung jadi pesan (nama + teks opsional ikut di form).
app.post('/api/rooms/:id/upload', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'File tidak didukung atau gagal diunggah.' });
  const room = db.rooms.find((r) => r.id === req.params.id);
  if (!room) return res.status(404).json({ error: 'Ruang tidak ditemukan.' });
  const msg = pushMessage({
    room: room.id,
    name: cleanName(req.body.name),
    text: String(req.body.text || '').slice(0, 1000),
    file: {
      url: '/uploads/' + req.file.filename,
      originalName: req.file.originalname,
      size: req.file.size,
      kind: fileKind(req.file.originalname),
    },
  });
  io.to(room.id).emit('message', msg);
  res.status(201).json(msg);
});

// ---------- realtime ----------
const usersByRoom = {}; // roomId -> Set(socket.id)
io.on('connection', (socket) => {
  let myRoom = null;

  socket.on('join', (roomId) => {
    const room = db.rooms.find((r) => r.id === roomId);
    if (!room) return;
    if (myRoom) socket.leave(myRoom);
    myRoom = room.id;
    socket.join(room.id);
    usersByRoom[room.id] = usersByRoom[room.id] || new Set();
    usersByRoom[room.id].add(socket.id);
    io.to(room.id).emit('online', usersByRoom[room.id].size);
  });

  socket.on('message', (data) => {
    if (!myRoom) return;
    const text = String((data && data.text) || '').trim().slice(0, 1000);
    if (!text) return;
    const msg = pushMessage({ room: myRoom, name: cleanName(data.name), text });
    io.to(myRoom).emit('message', msg);
  });

  socket.on('disconnect', () => {
    if (myRoom && usersByRoom[myRoom]) {
      usersByRoom[myRoom].delete(socket.id);
      io.to(myRoom).emit('online', usersByRoom[myRoom].size);
    }
  });
});

server.listen(PORT, () => {
  console.log('Ruang Diskusi jalan di http://localhost:' + PORT);
});
