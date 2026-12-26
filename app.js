import { initializeApp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js";
import { getFirestore, collection, doc, writeBatch } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "YOUR_API_KEY",
  authDomain: "YOUR_PROJECT.firebaseapp.com",
  projectId: "YOUR_PROJECT_ID",
  storageBucket: "YOUR_PROJECT.appspot.com",
  messagingSenderId: "YOUR_SENDER_ID",
  appId: "YOUR_APP_ID"
};

const db = getFirestore(initializeApp(firebaseConfig));

const fileInput = document.getElementById("excelFile");
const uploadBtn = document.getElementById("uploadBtn");
const statusEl = document.getElementById("status");
const previewBody = document.getElementById("previewBody");

let parsedRows = [];

function normalizeRow(r) {
  const district = String(r.district ?? r.District ?? "").trim();
  const day = Number(r.day ?? r.Day ?? 0);
  if (!district || !Number.isInteger(day) || day < 1) return null;

  return {
    id: `${district}_${day}`,
    district,
    districtBn: String(r.districtBn ?? r.district_bn ?? district).trim(),
    division: String(r.division ?? r.Division ?? "").trim(),
    day,
    gregorianDate: String(r.gregorianDate ?? r.date ?? "").trim(),
    hijriDate: String(r.hijriDate ?? "").trim(),
    sehri: String(r.sehri ?? "04:50").trim(),
    iftar: String(r.iftar ?? "18:05").trim()
  };
}

fileInput.addEventListener("change", async () => {
  const file = fileInput.files?.[0];
  parsedRows = [];
  previewBody.innerHTML = "";
  uploadBtn.disabled = true;

  if (!file) {
    statusEl.textContent = "ফাইল সিলেক্ট করুন...";
    return;
  }

  const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
  const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  parsedRows = raw.map(normalizeRow).filter(Boolean);

  parsedRows.slice(0, 15).forEach((row) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td>${row.id}</td><td>${row.districtBn} (${row.district})</td><td>${row.day}</td><td>${row.gregorianDate}</td><td>${row.sehri}</td><td>${row.iftar}</td>`;
    previewBody.appendChild(tr);
  });

  statusEl.textContent = `মোট ভ্যালিড রো: ${parsedRows.length}`;
  uploadBtn.disabled = parsedRows.length === 0;
});

uploadBtn.addEventListener("click", async () => {
  if (!parsedRows.length) return;
  uploadBtn.disabled = true;
  let uploaded = 0;

  try {
    for (let i = 0; i < parsedRows.length; i += 450) {
      const chunk = parsedRows.slice(i, i + 450);
      const batch = writeBatch(db);
      for (const item of chunk) {
        const { id, ...data } = item;
        batch.set(doc(collection(db, "ramadan_schedules"), id), data, { merge: true });
      }
      await batch.commit();
      uploaded += chunk.length;
      statusEl.textContent = `আপলোড হচ্ছে: ${uploaded} / ${parsedRows.length}`;
    }
    statusEl.textContent = `সম্পন্ন! মোট ${uploaded}টি রেকর্ড Firestore-এ আপলোড হয়েছে।`;
  } catch (err) {
    statusEl.textContent = `এরর: ${err.message}`;
  } finally {
    uploadBtn.disabled = false;
  }
});
