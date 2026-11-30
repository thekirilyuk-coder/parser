// Фоновый поток: здесь в браузере запускается Python (Pyodide) и конвертер PDF → Word.
// Ни один файл не уходит на сервер — всё считается на компьютере пользователя.

const PYODIDE_URL = "https://cdn.jsdelivr.net/pyodide/v0.29.5/full/";
importScripts(PYODIDE_URL + "pyodide.js");

const BASE = new URL("./", self.location.href).href;
const VERSION = new URL(self.location.href).searchParams.get("v") || Date.now();
const WHEELS = [
  "wheels/pymupdf-1.28.2-cp313-abi3-pyemscripten_2025_0_wasm32.whl",
  "wheels/python_docx-1.2.0-py3-none-any.whl",
].map((w) => new URL(w, BASE).href);
const PY_FILES = ["structured.py", "exact.py", "ooxml_order.py"];
const FONT_FILES = ["fonts/Inter-Regular.otf", "fonts/Inter-Medium.otf", "fonts/Inter-Bold.otf"];

const WORKER_VERSION = "5";   // должен совпадать с VERSION в index.html
const say = (type, data = {}) => self.postMessage({ type, workerVersion: WORKER_VERSION, ...data });

let ready = null;

async function init() {
  say("progress", { text: "Загружаю Python…", pct: 5 });
  const py = await loadPyodide({ indexURL: PYODIDE_URL });

  say("progress", { text: "Загружаю библиотеки…", pct: 30 });
  await py.loadPackage(["lxml", "fonttools", "typing-extensions"]);

  say("progress", { text: "Загружаю конвертер…", pct: 70 });
  await py.loadPackage(WHEELS);

  for (const f of PY_FILES) {
    const code = await (await fetch(new URL(f + "?v=" + VERSION, BASE), { cache: "no-cache" })).text();
    py.FS.writeFile("/home/pyodide/" + f, code);
  }
  py.FS.mkdirTree("/home/pyodide/fonts");
  for (const f of FONT_FILES) {
    const buf = new Uint8Array(await (await fetch(new URL(f + "?v=" + VERSION, BASE))).arrayBuffer());
    py.FS.writeFile("/home/pyodide/" + f, buf);
  }

  await py.runPythonAsync(`
import sys, logging
sys.path.insert(0, "/home/pyodide")
from structured import convert_structured
from exact import convert_exact
logging.getLogger().setLevel(logging.ERROR)

def convert(src, dst, password=None, mode="word"):
    if mode == "exact":
        return convert_exact(src, dst, password=password)
    return convert_structured(src, dst, password=password)
`);
  say("progress", { text: "Готово к работе", pct: 100 });
  return py;
}

self.onmessage = async (e) => {
  const { id, name, bytes, password, mode } = e.data;
  try {
    if (!ready) ready = init();
    const py = await ready;

    say("progress", { id, text: `Конвертирую «${name}»…`, pct: null });
    py.FS.writeFile("/tmp/in.pdf", new Uint8Array(bytes));
    const convert = py.globals.get("convert");
    convert("/tmp/in.pdf", "/tmp/out.docx", password || null, mode || "word");
    convert.destroy();

    const out = py.FS.readFile("/tmp/out.docx");
    py.FS.unlink("/tmp/in.pdf");
    py.FS.unlink("/tmp/out.docx");
    self.postMessage({ type: "done", id, bytes: out.buffer }, [out.buffer]);
  } catch (err) {
    if (String(err).includes("loadPyodide") || !ready) ready = null;
    let msg = String(err && err.message ? err.message : err);
    if (/password|encrypted/i.test(msg)) msg = "PDF защищён паролем — введите пароль и попробуйте снова.";
    else if (/FileDataError|cannot open|broken|format error/i.test(msg)) msg = "Файл повреждён или это не PDF.";
    else if (/не найден текст/i.test(msg)) msg = "В этом PDF нет текста — похоже, это скан. Попробуйте режим «Точная копия».";
    else msg = "Не удалось сконвертировать: " + msg.split("\n").filter(Boolean).slice(-1)[0];
    say("error", { id, text: msg });
  }
};

// Начинаем загрузку сразу, чтобы к моменту выбора файла всё было готово
say("progress", { text: "Подготовка…", pct: 0 });
ready = init().catch((err) => {
  ready = null;
  say("fatal", { text: "Не удалось загрузить конвертер. Проверьте интернет и обновите страницу. (" + err + ")" });
});
