"use strict";
const $ = (id) => document.getElementById(id);
const drop = $("drop"), file = $("file"), button = $("download");
const maxMb = Number(document.querySelector("main").dataset.maxMb);
let current = null; // {id, name}

function show(text, { error = false, details = [], ready = false } = {}) {
  $("status").hidden = false;
  $("message").textContent = text;
  $("message").className = error ? "error" : "";
  $("details").replaceChildren(...details.map((d) => {
    const li = document.createElement("li");
    li.textContent = d;
    return li;
  }));
  button.hidden = !ready;
  button.disabled = false;
}

async function api(url, options) {
  let r;
  try {
    r = await fetch(url, options);
  } catch {
    throw Object.assign(new Error("Нет связи с сервером."), { offline: true });
  }
  if (!r.ok) {
    const body = await r.json().catch(() => ({}));
    throw new Error(body.error || (r.status === 429 ? "Слишком много запросов с вашего адреса. Подождите немного." : r.status === 413 ? `Файл больше ${maxMb} МБ.` : `Ошибка сервера (${r.status}).`));
  }
  return r;
}

const wait = (ms) => new Promise((ok) => setTimeout(ok, ms));

async function poll(id) {
  for (let lost = 0; ; await wait(1000)) {
    let s;
    try {
      s = await (await api(`jobs/${id}`)).json();
      lost = 0;
    } catch (e) {
      if (!e.offline || ++lost > 30) throw e;
      continue;
    }
    if (s.state === "queued") show(s.ahead ? `В очереди, перед вами файлов: ${s.ahead}.` : "В очереди.");
    else if (s.state === "running") show("Конвертирую формулы. Обычно это занимает меньше минуты.");
    else if (s.state === "error") throw new Error(s.error);
    else return s;
  }
}

function result(s) {
  const r = s.report, details = [];
  if (!r.total) return show("В документе нет формул Word: конвертировать нечего.");
  if (r.skipped.length) details.push("Остались формулами Word: " + r.skipped.map(([k, why]) => `№ ${k} (${why})`).join("; "));
  if (r.mismatched.length) details.push("Проверьте в MathType формулы № " + r.mismatched.join(", ") + ": знаки могли измениться.");
  details.push(...r.warnings);
  if (details.length) details.push("Номера — по порядку в документе: сначала основной текст, затем сноски.");
  show(`Готово. Сконвертировано формул: ${r.converted} из ${r.total}.`, { details, ready: true });
}

async function send(f) {
  if (!f || drop.classList.contains("busy")) return;
  current = null;
  if (!f.name.toLowerCase().endsWith(".docx")) return show("Нужен файл .docx. Файл .doc сначала сохраните в Word как .docx.", { error: true });
  if (f.size > maxMb * 2 ** 20) return show(`Файл больше ${maxMb} МБ.`, { error: true });
  drop.classList.add("busy");
  file.disabled = true;
  try {
    show(`Загружаю «${f.name}».`);
    const body = new FormData();
    body.append("file", f);
    const { id } = await (await api("jobs", { method: "POST", body })).json();
    const s = await poll(id);
    current = { id, name: s.name };
    result(s);
  } catch (e) {
    show(e.message, { error: true });
  } finally {
    drop.classList.remove("busy");
    file.disabled = false;
    file.value = "";
  }
}

button.addEventListener("click", async () => {
  button.disabled = true;
  try {
    const blob = await (await api(`jobs/${current.id}/file`, { method: "POST" })).blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = current.name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    show(`Файл «${current.name}» скачан и удалён с сервера.`);
  } catch (e) {
    show(e.message, { error: true });
  }
});

file.addEventListener("change", () => send(file.files[0]));
for (const t of ["dragover", "dragleave", "drop"]) {
  drop.addEventListener(t, (e) => {
    e.preventDefault();
    drop.classList.toggle("over", t === "dragover");
    if (t === "drop") send(e.dataTransfer.files[0]);
  });
}
