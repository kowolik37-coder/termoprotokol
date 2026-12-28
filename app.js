(function () {
  "use strict";

  const APP_VERSION = "v2.1";
  const IMAGE_EXTS = new Set([".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"]);
  const DEFAULT_DOCX_NAME = "Protokol_termowizja.docx";
  const DEFAULT_CAPTION = ".................................................. - brak uwag.";

  // Stan aplikacji
  const state = {
    dirHandle: null,
    folderName: "",
    readOnlyFallback: false,
    allFiles: [], // { name, ext, handle, file, width, height, key, tag }
    selectedIndices: new Set(),
    lastClickedIndex: null,
    busy: false,
    deferredInstallPrompt: null,
  };

  // Elementy DOM
  const els = {
    compatBanner: document.getElementById("compatBanner"),
    btnInstall: document.getElementById("btnInstall"),
    btnReplayIntro: document.getElementById("btnReplayIntro"),
    versionBadge: document.getElementById("versionBadge"),
    splashOverlay: document.getElementById("splashOverlay"),
    splashVideo: document.getElementById("splashVideo"),
    btnSplashUnmute: document.getElementById("btnSplashUnmute"),
    btnSplashSkip: document.getElementById("btnSplashSkip"),
    folderDisplay: document.getElementById("folderDisplay"),
    btnChooseFolder: document.getElementById("btnChooseFolder"),
    btnRefresh: document.getElementById("btnRefresh"),
    fallbackFolderInput: document.getElementById("fallbackFolderInput"),
    btnSelectAll: document.getElementById("btnSelectAll"),
    btnClearSelection: document.getElementById("btnClearSelection"),
    btnRename: document.getElementById("btnRename"),
    btnResize: document.getElementById("btnResize"),
    btnGenerateDocx: document.getElementById("btnGenerateDocx"),
    countLabel: document.getElementById("countLabel"),
    fileListBox: document.getElementById("fileListBox"),
    detectedLabel: document.getElementById("detectedLabel"),
    btnDetectSize: document.getElementById("btnDetectSize"),
    widthInput: document.getElementById("widthInput"),
    heightInput: document.getElementById("heightInput"),
    keepAspectCheck: document.getElementById("keepAspectCheck"),
    docxNameInput: document.getElementById("docxNameInput"),
    captionInput: document.getElementById("captionInput"),
    progressWrap: document.getElementById("progressWrap"),
    progressBar: document.getElementById("progressBar"),
    progressText: document.getElementById("progressText"),
    logOutput: document.getElementById("logOutput"),
    btnClearLog: document.getElementById("btnClearLog"),
    modalBackdrop: document.getElementById("modalBackdrop"),
    modalTitle: document.getElementById("modalTitle"),
    modalBody: document.getElementById("modalBody"),
    modalPreview: document.getElementById("modalPreview"),
    modalActions: document.getElementById("modalActions"),
  };

  // ---------- Narzędzia nazw plików i sortowania ----------

  function getExt(filename) {
    const idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.slice(idx).toLowerCase() : "";
  }

  function getStem(filename) {
    const idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.slice(0, idx) : filename;
  }

  function naturalSortKey(filename) {
    return filename.split(/(\d+)/).map((part) => (/^\d+$/.test(part) ? Number(part) : part.toLowerCase()));
  }

  function compareNatural(aName, bName) {
    const aParts = naturalSortKey(aName);
    const bParts = naturalSortKey(bName);
    const len = Math.min(aParts.length, bParts.length);
    for (let i = 0; i < len; i++) {
      const av = aParts[i];
      const bv = bParts[i];
      if (av === bv) continue;
      const aNum = typeof av === "number";
      const bNum = typeof bv === "number";
      if (aNum && bNum) return av - bv;
      if (aNum !== bNum) return aNum ? -1 : 1;
      return av < bv ? -1 : 1;
    }
    return aParts.length - bParts.length;
  }

  /**
   * Zwraca { key, tag } dla nazw z kamer termowizyjnych (m.in. Bosch GTC / R800057X / R800057Y / GTC_0123_X).
   * Ignoruje wiodące zera, więc np. R800057X i R800057Y dostają ten sam klucz '800057' oraz tagi 'X' i 'Y'.
   */
  function extractGroupKeyAndTag(filename) {
    const stem = getStem(filename);
    const numMatch = stem.match(/\d+/);
    let key;
    if (numMatch) {
      key = numMatch[0].replace(/^0+/, "") || "0";
    } else {
      key = `__single_${stem}`;
    }

    const suffixMatch = stem.match(/\d+[_-]?([A-Za-z]+)$/);
    const tag = suffixMatch ? suffixMatch[1].toUpperCase() : "";
    return { key, tag };
  }

  function buildGroups(files) {
    const groups = [];
    const groupMap = new Map();
    for (const item of files) {
      const { key, tag } = extractGroupKeyAndTag(item.name);
      if (!groupMap.has(key)) {
        const entry = { key, items: [] };
        groupMap.set(key, entry);
        groups.push(entry);
      }
      groupMap.get(key).items.push({ item, tag });
    }
    return groups;
  }

  function randomHex(len = 6) {
    const bytes = new Uint8Array(Math.ceil(len / 2));
    crypto.getRandomValues(bytes);
    return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("").slice(0, len);
  }

  // ---------- Logi, pasek postępu i okna dialogowe ----------

  function log(message) {
    const now = new Date();
    const ts = now.toTimeString().slice(0, 8);
    els.logOutput.textContent += `[${ts}] ${message}\n`;
    els.logOutput.scrollTop = els.logOutput.scrollHeight;
  }

  function setBusy(busy, progressLabel = "") {
    state.busy = busy;
    const actionButtons = [
      els.btnChooseFolder,
      els.btnRefresh,
      els.btnSelectAll,
      els.btnClearSelection,
      els.btnRename,
      els.btnResize,
      els.btnGenerateDocx,
      els.btnDetectSize,
    ];
    for (const btn of actionButtons) {
      btn.disabled = busy;
    }
    if (busy) {
      els.progressWrap.classList.remove("hidden");
      els.progressText.textContent = progressLabel;
    } else {
      els.progressWrap.classList.add("hidden");
      els.progressBar.style.width = "0%";
      els.progressText.textContent = "";
    }
  }

  function setProgress(current, total, label = "") {
    const pct = total > 0 ? Math.min(100, Math.round((current / total) * 100)) : 0;
    els.progressBar.style.width = `${pct}%`;
    els.progressText.textContent = label ? `${label} (${current}/${total})` : `${pct}%`;
  }

  function showModal({ title, body, preview = "", buttons = [{ label: "OK", variant: "btn-blue", value: true }] }) {
    return new Promise((resolve) => {
      els.modalTitle.textContent = title;
      els.modalBody.textContent = body;
      if (preview) {
        els.modalPreview.textContent = preview;
        els.modalPreview.classList.remove("hidden");
      } else {
        els.modalPreview.textContent = "";
        els.modalPreview.classList.add("hidden");
      }

      els.modalActions.innerHTML = "";
      const close = (val) => {
        els.modalBackdrop.classList.add("hidden");
        document.removeEventListener("keydown", onKey);
        resolve(val);
      };

      const onKey = (e) => {
        if (e.key === "Escape") {
          close(false);
        }
      };
      document.addEventListener("keydown", onKey);

      for (const b of buttons) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `btn ${b.variant || "btn-neutral"}`;
        btn.textContent = b.label;
        btn.addEventListener("click", () => close(b.value));
        els.modalActions.appendChild(btn);
      }

      els.modalBackdrop.classList.remove("hidden");
    });
  }

  function showAlert(title, body) {
    return showModal({
      title,
      body,
      buttons: [{ label: "OK", variant: "btn-blue", value: true }],
    });
  }

  function showConfirm(title, body, preview = "", confirmLabel = "Potwierdź") {
    return showModal({
      title,
      body,
      preview,
      buttons: [
        { label: "Anuluj", variant: "btn-neutral", value: false },
        { label: confirmLabel, variant: "btn-blue", value: true },
      ],
    });
  }

  // ---------- Odczyt obrazów i wymiary ----------

  function loadImageFromBlob(blob) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        resolve(img);
      };
      img.onerror = (err) => {
        URL.revokeObjectURL(url);
        reject(new Error("Nie udało się zdekodować obrazu."));
      };
      img.src = url;
    });
  }

  async function getImageDimensions(file) {
    try {
      if (typeof createImageBitmap === "function") {
        const bmp = await createImageBitmap(file);
        const res = { width: bmp.width, height: bmp.height };
        bmp.close();
        return res;
      }
      const img = await loadImageFromBlob(file);
      return { width: img.naturalWidth, height: img.naturalHeight };
    } catch {
      return { width: 0, height: 0 };
    }
  }

  /**
   * Wysokiej jakości wieloetapowe skalowanie (odpowiednik LANCZOS dla dużego zmniejszania).
   */
  async function resizeImageBlob(file, newW, newH, ext) {
    const srcImg = await loadImageFromBlob(file);
    let curCanvas = document.createElement("canvas");
    curCanvas.width = srcImg.naturalWidth;
    curCanvas.height = srcImg.naturalHeight;
    let ctx = curCanvas.getContext("2d");
    ctx.drawImage(srcImg, 0, 0);

    // Wieloetapowe zmniejszanie po maksymalnie 50% daje znacznie ostrzejszy obraz
    while (curCanvas.width * 0.5 > newW && curCanvas.height * 0.5 > newH) {
      const stepW = Math.max(newW, Math.round(curCanvas.width * 0.5));
      const stepH = Math.max(newH, Math.round(curCanvas.height * 0.5));
      const nextCanvas = document.createElement("canvas");
      nextCanvas.width = stepW;
      nextCanvas.height = stepH;
      const nextCtx = nextCanvas.getContext("2d");
      nextCtx.imageSmoothingEnabled = true;
      nextCtx.imageSmoothingQuality = "high";
      nextCtx.drawImage(curCanvas, 0, 0, stepW, stepH);
      curCanvas = nextCanvas;
    }

    const finalCanvas = document.createElement("canvas");
    finalCanvas.width = newW;
    finalCanvas.height = newH;
    const finalCtx = finalCanvas.getContext("2d");
    finalCtx.imageSmoothingEnabled = true;
    finalCtx.imageSmoothingQuality = "high";
    finalCtx.drawImage(curCanvas, 0, 0, newW, newH);

    const isPng = ext === ".png";
    const mime = isPng ? "image/png" : "image/jpeg";
    const quality = isPng ? undefined : 0.9;

    const blob = await new Promise((resolve, reject) => {
      finalCanvas.toBlob(
        (b) => (b ? resolve(b) : reject(new Error("Błąd zapisu obrazu z canvas."))),
        mime,
        quality
      );
    });
    return blob;
  }

  /**
   * Przygotowuje bajty obrazu do osadzenia w .docx.
   * JPEG i PNG trafiają bezstratnie (oryginalne bajty); BMP/TIFF są konwertowane na PNG.
   */
  async function prepareImageForDocx(item) {
    const file = item.handle ? await item.handle.getFile() : item.file;
    let width = item.width;
    let height = item.height;
    if (!width || !height) {
      const dim = await getImageDimensions(file);
      width = dim.width;
      height = dim.height;
    }

    if (item.ext === ".jpg" || item.ext === ".jpeg" || item.ext === ".png") {
      const buf = await file.arrayBuffer();
      return {
        bytes: new Uint8Array(buf),
        ext: item.ext === ".png" ? "png" : "jpg",
        width,
        height,
        name: item.name,
      };
    }

    // Konwersja BMP/TIFF do PNG dla pełnej zgodności z Wordem
    const img = await loadImageFromBlob(file);
    const canvas = document.createElement("canvas");
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    canvas.getContext("2d").drawImage(img, 0, 0);
    const pngBlob = await new Promise((resolve, reject) => {
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error("Błąd konwersji obrazu do PNG."))), "image/png");
    });
    const buf = await pngBlob.arrayBuffer();
    return {
      bytes: new Uint8Array(buf),
      ext: "png",
      width: img.naturalWidth,
      height: img.naturalHeight,
      name: item.name,
    };
  }

  // ---------- Operacje na systemie plików (File System Access API) ----------

  async function ensureWritePermission(dirHandle) {
    if (!dirHandle) return false;
    const opts = { mode: "readwrite" };
    if ((await dirHandle.queryPermission(opts)) === "granted") return true;
    return (await dirHandle.requestPermission(opts)) === "granted";
  }

  /**
   * Bezpieczna zmiana nazwy pliku w folderze lokalnym.
   * Próbuje natywnego fileHandle.move(), a jeśli przeglądarka/system plików nie obsługuje move(),
   * wykonuje zweryfikowane kopiowanie (createWritable + weryfikacja rozmiaru) i dopiero potem usuwa oryginał.
   */
  async function safeRenameInDirectory(dirHandle, oldHandle, oldName, newName) {
    if (oldName === newName) return oldHandle;

    if (typeof oldHandle.move === "function") {
      try {
        await oldHandle.move(newName);
        return await dirHandle.getFileHandle(newName);
      } catch {
        // Przejście do uniwersalnego trybu kopia + weryfikacja + usunięcie
      }
    }

    const srcFile = await oldHandle.getFile();
    const data = await srcFile.arrayBuffer();
    const newHandle = await dirHandle.getFileHandle(newName, { create: true });
    const writable = await newHandle.createWritable();
    await writable.write(data);
    await writable.close();

    const writtenFile = await newHandle.getFile();
    if (writtenFile.size !== data.byteLength) {
      throw new Error(`Weryfikacja rozmiaru nie powiodła się dla ${newName}`);
    }

    await dirHandle.removeEntry(oldName);
    return newHandle;
  }

  function triggerBrowserDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // ---------- Renderowanie listy plików ----------

  function updateCountLabel() {
    const groupsCount = buildGroups(state.allFiles).length;
    els.countLabel.textContent = `Pliki w folderze: ${state.allFiles.length}  |  Zaznaczone: ${state.selectedIndices.size}  |  Ujęć (par): ${groupsCount}`;
  }

  function renderFileList() {
    els.fileListBox.innerHTML = "";

    if (!state.allFiles.length) {
      const empty = document.createElement("div");
      empty.className = "file-empty";
      empty.textContent = state.folderName
        ? "W wybranym folderze nie znaleziono obsługiwanych zdjęć (.jpg, .jpeg, .png, .bmp, .tif, .tiff)."
        : "Kliknij „Wybierz folder”, aby wczytać zdjęcia z kamery termowizyjnej.";
      els.fileListBox.appendChild(empty);
      updateCountLabel();
      return;
    }

    const frag = document.createDocumentFragment();
    state.allFiles.forEach((item, idx) => {
      const row = document.createElement("div");
      row.className = "file-row" + (state.selectedIndices.has(idx) ? " selected" : "");
      row.dataset.index = String(idx);

      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = state.selectedIndices.has(idx);
      cb.tabIndex = -1;

      const nameSpan = document.createElement("span");
      nameSpan.className = "file-name";
      nameSpan.textContent = item.name;
      nameSpan.title = item.name;

      const badge = document.createElement("span");
      if (item.tag === "X") {
        badge.className = "tag-badge tag-x";
        badge.textContent = "X · TERMO";
      } else if (item.tag === "Y") {
        badge.className = "tag-badge tag-y";
        badge.textContent = "Y · ZWYKŁE";
      } else if (item.tag) {
        badge.className = "tag-badge tag-other";
        badge.textContent = item.tag;
      } else {
        badge.className = "tag-badge tag-other";
        badge.textContent = "INNE";
      }

      const dimSpan = document.createElement("span");
      dimSpan.className = "file-dim";
      dimSpan.textContent = item.width && item.height ? `[${item.width}x${item.height}]` : "";

      row.appendChild(cb);
      row.appendChild(nameSpan);
      row.appendChild(badge);
      row.appendChild(dimSpan);

      row.addEventListener("click", (e) => handleRowClick(idx, e));
      frag.appendChild(row);
    });

    els.fileListBox.appendChild(frag);
    updateCountLabel();
  }

  function handleRowClick(idx, event) {
    if (event.shiftKey && state.lastClickedIndex !== null) {
      const start = Math.min(state.lastClickedIndex, idx);
      const end = Math.max(state.lastClickedIndex, idx);
      for (let i = start; i <= end; i++) {
        state.selectedIndices.add(i);
      }
    } else if (event.ctrlKey || event.metaKey || event.target.tagName === "INPUT") {
      if (state.selectedIndices.has(idx)) {
        state.selectedIndices.delete(idx);
      } else {
        state.selectedIndices.add(idx);
      }
      state.lastClickedIndex = idx;
    } else {
      if (state.selectedIndices.has(idx) && state.selectedIndices.size === 1) {
        state.selectedIndices.clear();
      } else {
        if (state.selectedIndices.has(idx)) {
          state.selectedIndices.delete(idx);
        } else {
          state.selectedIndices.add(idx);
        }
      }
      state.lastClickedIndex = idx;
    }

    syncSelectionClasses();
    updateCountLabel();
  }

  function syncSelectionClasses() {
    const rows = els.fileListBox.querySelectorAll(".file-row");
    rows.forEach((row) => {
      const i = Number(row.dataset.index);
      const isSel = state.selectedIndices.has(i);
      row.classList.toggle("selected", isSel);
      const cb = row.querySelector('input[type="checkbox"]');
      if (cb) cb.checked = isSel;
    });
  }

  function selectAll() {
    state.selectedIndices.clear();
    for (let i = 0; i < state.allFiles.length; i++) {
      state.selectedIndices.add(i);
    }
    syncSelectionClasses();
    updateCountLabel();
  }

  function clearSelection() {
    state.selectedIndices.clear();
    state.lastClickedIndex = null;
    syncSelectionClasses();
    updateCountLabel();
  }

  function getSelectedFiles() {
    return Array.from(state.selectedIndices)
      .sort((a, b) => a - b)
      .map((i) => state.allFiles[i])
      .filter(Boolean);
  }

  // ---------- Wczytywanie folderu ----------

  async function chooseFolder() {
    if (typeof window.showDirectoryPicker === "function") {
      try {
        const dirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
        state.dirHandle = dirHandle;
        state.folderName = dirHandle.name;
        state.readOnlyFallback = false;
        els.folderDisplay.value = dirHandle.name;
        await refreshFileList();
        await detectThermalSize(true);
      } catch (err) {
        if (err && err.name === "AbortError") return;
        log(`Błąd wyboru folderu: ${err.message || err}`);
        await showAlert("Błąd dostępu do folderu", `Nie udało się otworzyć folderu:\n${err.message || err}`);
      }
    } else {
      // Fallback dla przeglądarek bez File System Access API (tylko odczyt + generowanie DOCX)
      els.fallbackFolderInput.value = "";
      els.fallbackFolderInput.click();
    }
  }

  async function handleFallbackFolderInput(event) {
    const fileList = Array.from(event.target.files || []);
    if (!fileList.length) return;

    state.dirHandle = null;
    state.readOnlyFallback = true;
    const firstRel = fileList[0].webkitRelativePath || "Wybrany folder";
    state.folderName = firstRel.split("/")[0] || "Wybrany folder";
    els.folderDisplay.value = `${state.folderName} (tryb tylko do odczytu — użyj Chrome/Edge do edycji plików)`;

    setBusy(true, "Wczytywanie zdjęć...");
    try {
      const filtered = fileList.filter((f) => {
        // Bierzemy pliki tylko z głównego poziomu wybranego folderu
        const relParts = (f.webkitRelativePath || f.name).split("/");
        if (relParts.length > 2) return false;
        const ext = getExt(f.name);
        return IMAGE_EXTS.has(ext) && !f.name.startsWith("__tmp_");
      });
      filtered.sort((a, b) => compareNatural(a.name, b.name));

      const items = [];
      for (let i = 0; i < filtered.length; i++) {
        const f = filtered[i];
        setProgress(i + 1, filtered.length, "Odczyt wymiarów");
        const { width, height } = await getImageDimensions(f);
        const { key, tag } = extractGroupKeyAndTag(f.name);
        items.push({
          name: f.name,
          ext: getExt(f.name),
          handle: null,
          file: f,
          width,
          height,
          key,
          tag,
        });
      }

      state.allFiles = items;
      state.selectedIndices.clear();
      renderFileList();
      log(`Wczytano ${state.allFiles.length} zdjęć z folderu: ${state.folderName} (tryb tylko do odczytu)`);
      await detectThermalSize(true);
    } finally {
      setBusy(false);
    }
  }

  async function refreshFileList() {
    state.selectedIndices.clear();
    state.lastClickedIndex = null;

    if (!state.dirHandle) {
      renderFileList();
      return;
    }

    setBusy(true, "Wczytywanie listy zdjęć...");
    try {
      const rawEntries = [];
      for await (const [name, handle] of state.dirHandle.entries()) {
        if (handle.kind !== "file") continue;
        const ext = getExt(name);
        if (!IMAGE_EXTS.has(ext) || name.startsWith("__tmp_")) continue;
        rawEntries.push({ name, ext, handle });
      }

      rawEntries.sort((a, b) => compareNatural(a.name, b.name));

      const items = [];
      for (let i = 0; i < rawEntries.length; i++) {
        const entry = rawEntries[i];
        setProgress(i + 1, rawEntries.length, "Odczyt zdjęć");
        let width = 0;
        let height = 0;
        let fileObj = null;
        try {
          fileObj = await entry.handle.getFile();
          const dim = await getImageDimensions(fileObj);
          width = dim.width;
          height = dim.height;
        } catch {
          // Ignoruj uszkodzony plik — nadal pojawi się na liście
        }
        const { key, tag } = extractGroupKeyAndTag(entry.name);
        items.push({
          name: entry.name,
          ext: entry.ext,
          handle: entry.handle,
          file: fileObj,
          width,
          height,
          key,
          tag,
        });
      }

      state.allFiles = items;
      renderFileList();
      log(`Wczytano ${state.allFiles.length} zdjęć z folderu: ${state.folderName}`);
    } catch (err) {
      log(`Błąd odczytu folderu: ${err.message || err}`);
      await showAlert("Błąd odczytu", `Nie udało się odczytać folderu:\n${err.message || err}`);
    } finally {
      setBusy(false);
    }
  }

  // ---------- Wykrywanie rozdzielczości X ----------

  async function detectThermalSize(silent = false) {
    if (!state.allFiles.length) {
      if (!silent) {
        await showAlert("Brak plików", "Najpierw wybierz folder ze zdjęciami.");
      }
      return;
    }

    const thermalCandidates = state.allFiles.filter((p) => p.tag === "X");
    const sample = thermalCandidates.length ? thermalCandidates[0] : state.allFiles[0];

    try {
      let w = sample.width;
      let h = sample.height;
      if (!w || !h) {
        const f = sample.handle ? await sample.handle.getFile() : sample.file;
        const dim = await getImageDimensions(f);
        w = dim.width;
        h = dim.height;
      }

      if (!w || !h) {
        throw new Error("Nie udało się określić wymiarów obrazu.");
      }

      els.detectedLabel.textContent = `Wykryty rozmiar X (${sample.name}): ${w} x ${h} px`;
      els.widthInput.value = String(w);
      els.heightInput.value = String(h);
      if (!silent) {
        log(`Zasugerowano rozmiar ${w}x${h} px na podstawie pliku ${sample.name}.`);
      }
    } catch (err) {
      if (!silent) {
        await showAlert("Błąd odczytu", `Nie udało się odczytać rozmiaru z ${sample.name}:\n${err.message || err}`);
      }
    }
  }

  // ---------- 1. Numeracja ujęć (1..N) z zachowaniem X / Y ----------

  async function renameSequences() {
    if (!state.allFiles.length) {
      await showAlert("Brak plików", "Wybierz folder ze zdjęciami.");
      return;
    }
    if (!state.dirHandle) {
      await showAlert(
        "Wymagany Chrome lub Edge",
        "Zmiana nazw plików bezpośrednio w folderze wymaga przeglądarki Chrome lub Edge (File System Access API)."
      );
      return;
    }

    const allowed = await ensureWritePermission(state.dirHandle);
    if (!allowed) {
      await showAlert("Brak uprawnień", "Przeglądarka nie uzyskała zgody na zapis w wybranym folderze.");
      return;
    }

    const selected = getSelectedFiles();
    const targetFiles = (selected.length ? selected : state.allFiles)
      .slice()
      .sort((a, b) => compareNatural(a.name, b.name));

    const groups = buildGroups(targetFiles);
    if (!groups.length) return;

    // Przygotowanie podglądu zmian przed potwierdzeniem
    const planned = [];
    groups.forEach((grp, gIdx) => {
      const idx = gIdx + 1;
      grp.items.forEach(({ item, tag }, sIdx) => {
        const subIdx = sIdx + 1;
        const ext = item.ext;
        const finalTag = tag ? tag : grp.items.length > 1 ? String(subIdx) : "";
        const finalName = `${idx}${finalTag}${ext}`;
        planned.push({
          item,
          idx,
          subIdx,
          ext,
          finalTag,
          finalName,
        });
      });
    });

    const previewLines = planned.slice(0, 20).map((p) => `${p.item.name}  ->  ${p.finalName}`);
    if (planned.length > 20) {
      previewLines.push(`... oraz ${planned.length - 20} kolejnych plików`);
    }

    const confirmed = await showConfirm(
      "Potwierdzenie zmiany nazw",
      `Przemianować ${targetFiles.length} plików w ${groups.length} ujęciach na numerację od 1 do ${groups.length}?`,
      previewLines.join("\n"),
      "Zmień nazwy"
    );
    if (!confirmed) return;

    setBusy(true, "Zmiana nazw plików...");
    try {
      const totalSteps = planned.length * 2;
      let doneSteps = 0;

      // Etap 1: przeniesienie wszystkich plików na bezpieczne nazwy tymczasowe (__tmp_...)
      const tempPlan = [];
      for (const entry of planned) {
        const tmpName = `__tmp_${String(entry.idx).padStart(4, "0")}_${entry.subIdx}_${randomHex(6)}${entry.ext}`;
        const tmpHandle = await safeRenameInDirectory(
          state.dirHandle,
          entry.item.handle,
          entry.item.name,
          tmpName
        );
        tempPlan.push({
          origName: entry.item.name,
          tmpName,
          tmpHandle,
          finalName: entry.finalName,
        });
        doneSteps += 1;
        setProgress(doneSteps, totalSteps, "Etap 1/2 (nazwy tymczasowe)");
      }

      // Etap 2: przeniesienie na nazwy docelowe (1X.jpg, 1Y.jpg, ..., NX.jpg, NY.jpg)
      for (const item of tempPlan) {
        await safeRenameInDirectory(state.dirHandle, item.tmpHandle, item.tmpName, item.finalName);
        // Poprawka z audytu: logujemy PIERWOTNĄ nazwę pliku -> nową nazwę
        log(`Nazwa: ${item.origName} -> ${item.finalName}`);
        doneSteps += 1;
        setProgress(doneSteps, totalSteps, "Etap 2/2 (nazwy docelowe)");
      }

      setBusy(false);
      await refreshFileList();
      await showAlert("Gotowe", `Ponumerowano ${groups.length} ujęć (od 1 do ${groups.length}).`);
    } catch (err) {
      setBusy(false);
      await refreshFileList();
      log(`Błąd zmiany nazw: ${err.message || err}`);
      await showAlert("Błąd zmiany nazw", `Wystąpił błąd podczas zmiany nazw:\n${err.message || err}`);
    }
  }

  // ---------- 2. Zmiana rozmiaru zdjęć ----------

  async function resizeImages() {
    if (!state.allFiles.length) {
      await showAlert("Brak plików", "Wybierz folder ze zdjęciami.");
      return;
    }
    if (!state.dirHandle) {
      await showAlert(
        "Wymagany Chrome lub Edge",
        "Zmiana rozmiaru plików bezpośrednio w folderze wymaga przeglądarki Chrome lub Edge (File System Access API)."
      );
      return;
    }

    const wText = els.widthInput.value.trim();
    const hText = els.heightInput.value.trim();

    // Poprawka z audytu: odrzucamy 0 i wartości niepoprawne
    if (!/^\d+$/.test(wText) || Number(wText) < 1) {
      await showAlert("Niepoprawna szerokość", "Podaj poprawną szerokość w pikselach większą od 0 (np. 1280).");
      return;
    }
    const targetW = Number(wText);

    let targetH = null;
    if (hText !== "") {
      if (!/^\d+$/.test(hText) || Number(hText) < 1) {
        await showAlert("Niepoprawna wysokość", "Podaj poprawną wysokość w pikselach większą od 0 albo zostaw pole puste.");
        return;
      }
      targetH = Number(hText);
    }

    const modeInput = document.querySelector('input[name="targetMode"]:checked');
    const mode = modeInput ? modeInput.value : "only_y";

    let candidates;
    if (mode === "selected") {
      candidates = getSelectedFiles();
      if (!candidates.length) {
        await showAlert(
          "Brak zaznaczenia",
          "Zaznacz pliki na liście albo zmień tryb na 'Tylko zdjęcia Y' lub 'Wszystkie'."
        );
        return;
      }
    } else if (mode === "only_y") {
      candidates = state.allFiles.filter((p) => p.tag === "Y");
    } else {
      candidates = state.allFiles.slice();
    }

    if (!candidates.length) {
      await showAlert("Brak plików docelowych", "Nie znaleziono plików pasujących do wybranego trybu.");
      return;
    }

    const allowed = await ensureWritePermission(state.dirHandle);
    if (!allowed) {
      await showAlert("Brak uprawnień", "Przeglądarka nie uzyskała zgody na zapis w wybranym folderze.");
      return;
    }

    const keepAspect = els.keepAspectCheck.checked;
    let changed = 0;

    setBusy(true, "Skalowanie zdjęć...");
    try {
      for (let i = 0; i < candidates.length; i++) {
        const item = candidates[i];
        setProgress(i + 1, candidates.length, `Skalowanie: ${item.name}`);

        try {
          const srcFile = await item.handle.getFile();
          const { width: origW, height: origH } = await getImageDimensions(srcFile);
          if (!origW || !origH) {
            throw new Error("Nie można odczytać wymiarów obrazu.");
          }

          let newW;
          let newH;
          if (targetH !== null && !keepAspect) {
            newW = targetW;
            newH = targetH;
          } else {
            newW = targetW;
            newH = Math.max(1, Math.round(origH * (targetW / origW)));
          }

          if (origW === newW && origH === newH) {
            continue;
          }

          const resizedBlob = await resizeImageBlob(srcFile, newW, newH, item.ext);

          // Poprawka z audytu: createWritable() wykonuje atomową podmianę pliku przy close()
          const writable = await item.handle.createWritable();
          await writable.write(resizedBlob);
          await writable.close();

          changed += 1;
          log(`Rozmiar: ${item.name} (${origW}x${origH} -> ${newW}x${newH})`);
        } catch (err) {
          log(`Błąd skalowania ${item.name}: ${err.message || err}`);
        }
      }

      setBusy(false);
      await refreshFileList();
      await showAlert("Zmiana rozmiaru zakończona", `Zmieniono rozmiar w ${changed} plikach.`);
    } catch (err) {
      setBusy(false);
      await showAlert("Błąd skalowania", `Wystąpił błąd podczas skalowania:\n${err.message || err}`);
    }
  }

  // ---------- 3. Generowanie pliku DOCX ----------

  async function generateDocx() {
    if (!state.allFiles.length) {
      await showAlert("Brak plików", "Wybierz folder ze zdjęciami.");
      return;
    }

    const selected = getSelectedFiles();
    const sourceFiles = (selected.length ? selected : state.allFiles)
      .slice()
      .sort((a, b) => compareNatural(a.name, b.name));

    const groups = buildGroups(sourceFiles);
    if (!groups.length) {
      await showAlert("Brak par", "Nie znaleziono ujęć do wygenerowania protokołu.");
      return;
    }

    let docName = els.docxNameInput.value.trim() || DEFAULT_DOCX_NAME;
    if (!docName.toLowerCase().endsWith(".docx")) {
      docName += ".docx";
    }
    const captionText = els.captionInput.value.trim() || DEFAULT_CAPTION;

    setBusy(true, "Generowanie protokołu DOCX...");
    try {
      const pages = [];
      for (let i = 0; i < groups.length; i++) {
        const grp = groups[i];
        setProgress(i + 1, groups.length, `Przetwarzanie ujęcia ${i + 1}`);

        let yFile = null;
        let xFile = null;
        const others = [];

        for (const { item, tag } of grp.items) {
          if (tag === "Y" && yFile === null) {
            yFile = item;
          } else if (tag === "X" && xFile === null) {
            xFile = item;
          } else {
            others.push(item);
          }
        }

        if (yFile === null && others.length) yFile = others.shift();
        if (xFile === null && others.length) xFile = others.shift();

        const pageImages = [];
        for (const imgItem of [yFile, xFile]) {
          if (!imgItem) continue;
          const prepared = await prepareImageForDocx(imgItem);
          pageImages.push(prepared);
        }

        pages.push({ images: pageImages });
      }

      const docxBlob = window.DocxGenerator.buildProtocolDocx(pages, {
        captionText,
        targetWidthIn: 4.6,
      });

      if (state.dirHandle) {
        const allowed = await ensureWritePermission(state.dirHandle);
        if (allowed) {
          const outHandle = await state.dirHandle.getFileHandle(docName, { create: true });
          const writable = await outHandle.createWritable();
          await writable.write(docxBlob);
          await writable.close();

          log(`Wygenerowano plik DOCX: ${state.folderName}/${docName} (stron/ujęć: ${groups.length})`);
          setBusy(false);
          await showAlert("Sukces", `Utworzono protokół w folderze roboczym:\n${state.folderName}/${docName}\n(stron/ujęć: ${groups.length})`);
          return;
        }
      }

      // Fallback: pobranie pliku przez przeglądarkę
      triggerBrowserDownload(docxBlob, docName);
      log(`Pobrano plik DOCX: ${docName} (stron/ujęć: ${groups.length})`);
      setBusy(false);
      await showAlert("Sukces", `Wygenerowano i pobrano protokół:\n${docName}\n(stron/ujęć: ${groups.length})`);
    } catch (err) {
      setBusy(false);
      log(`Błąd DOCX: ${err.message || err}`);
      await showAlert("Błąd DOCX", `Nie udało się wygenerować pliku DOCX:\n${err.message || err}`);
    }
  }

  // ---------- PWA: instalacja i rejestracja Service Workera ----------

  function initPwa() {
    window.addEventListener("beforeinstallprompt", (e) => {
      e.preventDefault();
      state.deferredInstallPrompt = e;
      els.btnInstall.classList.remove("hidden");
    });

    window.addEventListener("appinstalled", () => {
      state.deferredInstallPrompt = null;
      els.btnInstall.classList.add("hidden");
      log("Aplikacja została zainstalowana na urządzeniu.");
    });

    els.btnInstall.addEventListener("click", async () => {
      if (!state.deferredInstallPrompt) return;
      state.deferredInstallPrompt.prompt();
      const { outcome } = await state.deferredInstallPrompt.userChoice;
      if (outcome === "accepted") {
        log("Rozpoczęto instalację aplikacji TermoProtokół.");
      }
      state.deferredInstallPrompt = null;
      els.btnInstall.classList.add("hidden");
    });

    if ("serviceWorker" in navigator && window.location.protocol !== "file:") {
      navigator.serviceWorker
        .register("./sw.js")
        .then((reg) => {
          reg.addEventListener("updatefound", () => {
            const nw = reg.installing;
            if (!nw) return;
            nw.addEventListener("statechange", () => {
              if (nw.state === "installed" && navigator.serviceWorker.controller) {
                log("Dostępna nowa wersja aplikacji z GitHub — odśwież okno, aby zaktualizować.");
              }
            });
          });
        })
        .catch(() => {
          // Brak rejestracji SW nie blokuje działania aplikacji
        });
    }
  }

  // ---------- Ekran startowy (Intro wideo) ----------

  let splashCloseTimer = null;
  let splashSafetyTimer = null;
  let splashClosed = false;

  function clearSplashTimers() {
    if (splashCloseTimer) {
      clearTimeout(splashCloseTimer);
      splashCloseTimer = null;
    }
    if (splashSafetyTimer) {
      clearTimeout(splashSafetyTimer);
      splashSafetyTimer = null;
    }
  }

  function closeSplash() {
    if (splashClosed || !els.splashOverlay) return;
    splashClosed = true;
    clearSplashTimers();

    if (els.splashVideo) {
      try {
        els.splashVideo.pause();
      } catch {
        // ignore
      }
    }

    els.splashOverlay.classList.add("splash-closing");
    splashCloseTimer = setTimeout(() => {
      els.splashOverlay.classList.add("hidden");
      els.splashOverlay.classList.remove("splash-closing");
    }, 560);
  }

  async function openSplash(userInitiated = false) {
    if (!els.splashOverlay || !els.splashVideo) return;
    clearSplashTimers();
    splashClosed = false;

    els.splashOverlay.classList.remove("hidden", "splash-closing");
    els.btnSplashUnmute.classList.add("hidden");

    const video = els.splashVideo;
    try {
      video.currentTime = 0;
    } catch {
      // ignore if metadata not yet loaded
    }

    // Zabezpieczenie na wypadek bardzo wolnego łącza lub problemu z kodekiem
    splashSafetyTimer = setTimeout(() => {
      closeSplash();
    }, 12000);

    try {
      video.muted = false;
      video.volume = 1;
      await video.play();
    } catch {
      // Przeglądarka zablokowała autoodtwarzanie z dźwiękiem — startujemy wyciszone i pokazujemy przycisk dźwięku
      if (!userInitiated) {
        try {
          video.muted = true;
          await video.play();
          els.btnSplashUnmute.classList.remove("hidden");
        } catch {
          // Jeśli wideo w ogóle nie może ruszyć, pokazujemy grafikę poster przez 2.2 s i płynnie wchodzimy do aplikacji
          clearSplashTimers();
          splashSafetyTimer = setTimeout(() => closeSplash(), 2200);
        }
      } else {
        clearSplashTimers();
        splashSafetyTimer = setTimeout(() => closeSplash(), 2200);
      }
    }
  }

  function initSplash() {
    if (!els.splashOverlay || !els.splashVideo) return;

    els.splashVideo.addEventListener("ended", () => {
      clearSplashTimers();
      splashSafetyTimer = setTimeout(() => closeSplash(), 240);
    });

    els.splashVideo.addEventListener("error", () => {
      clearSplashTimers();
      splashSafetyTimer = setTimeout(() => closeSplash(), 2200);
    });

    els.btnSplashSkip.addEventListener("click", (e) => {
      e.stopPropagation();
      closeSplash();
    });

    els.btnSplashUnmute.addEventListener("click", (e) => {
      e.stopPropagation();
      els.splashVideo.muted = false;
      els.splashVideo.volume = 1;
      els.btnSplashUnmute.classList.add("hidden");
    });

    // Kliknięcie poza oknem wideo zamyka splash
    els.splashOverlay.addEventListener("click", (e) => {
      if (e.target === els.splashOverlay) {
        closeSplash();
      }
    });

    document.addEventListener("keydown", (e) => {
      if (!splashClosed && !els.splashOverlay.classList.contains("hidden")) {
        if (e.key === "Escape" || e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          closeSplash();
        }
      }
    });

    if (els.btnReplayIntro) {
      els.btnReplayIntro.addEventListener("click", () => openSplash(true));
    }

    openSplash(false);
  }

  // ---------- Inicjalizacja ----------

  function init() {
    els.versionBadge.textContent = `${APP_VERSION} · Web/PWA`;

    if (typeof window.showDirectoryPicker !== "function") {
      els.compatBanner.classList.remove("hidden");
    }

    els.btnChooseFolder.addEventListener("click", chooseFolder);
    els.btnRefresh.addEventListener("click", refreshFileList);
    els.fallbackFolderInput.addEventListener("change", handleFallbackFolderInput);
    els.btnSelectAll.addEventListener("click", selectAll);
    els.btnClearSelection.addEventListener("click", clearSelection);
    els.btnRename.addEventListener("click", renameSequences);
    els.btnResize.addEventListener("click", resizeImages);
    els.btnGenerateDocx.addEventListener("click", generateDocx);
    els.btnDetectSize.addEventListener("click", () => detectThermalSize(false));
    els.btnClearLog.addEventListener("click", () => {
      els.logOutput.textContent = "";
    });

    renderFileList();
    initPwa();
    initSplash();
    log("TermoProtokół gotowy. Wybierz folder ze zdjęciami z kamery (X = termowizja, Y = widok zwykły).");
  }

  document.addEventListener("DOMContentLoaded", init);
})();
