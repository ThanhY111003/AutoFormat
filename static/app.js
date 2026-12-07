(() => {
  "use strict";

  const state = {
    inputMode: "docx", // "docx" | "text"
    selectedFile: null,
    settings: null,
    signers: [],
    lastResult: null,
  };

  const $ = (id) => document.getElementById(id);

  // ------------------------------------------------------------------
  // Toast & API Helpers
  // ------------------------------------------------------------------
  function showToast(message, type = "info") {
    const container = $("toastContainer");
    const toast = document.createElement("div");
    toast.className = `toast ${type}`;
    toast.textContent = message;
    container.appendChild(toast);
    setTimeout(() => {
      toast.remove();
    }, 3600);
  }

  async function apiJson(url, options = {}) {
    const resp = await fetch(url, options);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      throw new Error(data.detail || `Lỗi HTTP ${resp.status}`);
    }
    return data;
  }

  function formatFileSize(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  // ------------------------------------------------------------------
  // Tab Navigation
  // ------------------------------------------------------------------
  function switchTab(tabName) {
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      const active = btn.dataset.tab === tabName;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", active ? "true" : "false");
    });
    document.querySelectorAll(".tab-panel").forEach((panel) => {
      panel.classList.toggle("active", panel.id === `tab-${tabName}`);
    });
    if (tabName === "history") {
      loadHistory();
    }
  }

  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });

  // ------------------------------------------------------------------
  // Load Settings & Signers
  // ------------------------------------------------------------------
  async function loadSettings() {
    const data = await apiJson("/api/settings");
    state.settings = data;

    $("headerAgencyBadge").textContent = data.issuing_agency || "BCHQS Xã Phước Hải";
    $("governingAgencyInput").value = data.governing_agency || "";
    $("issuingAgencyInput").value = data.issuing_agency || "";
    $("locationNameInput").value = data.location_name || "";
    $("defaultFontSizeInput").value = String(data.default_font_size || 14);
    $("defaultRecipientsInput").value = data.default_recipients || "";

    // Đồng bộ sang Tab 1
    $("bodyFontSizeSelect").value = String(data.default_font_size || 14);
    $("recipientsOverrideInput").value = data.default_recipients || "";
  }

  async function loadSigners() {
    const signers = await apiJson("/api/signers");
    state.signers = signers;

    // Populate dropdown ở Tab 1
    const select = $("signerSelect");
    select.innerHTML = "";
    if (signers.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "Chưa có người ký (mặc định: CHỈ HUY TRƯỞNG)";
      select.appendChild(opt);
    } else {
      signers.forEach((s) => {
        const opt = document.createElement("option");
        opt.value = String(s.id);
        opt.textContent = `${s.position_title} — ${s.full_name}${s.is_default ? " (Mặc định)" : ""}`;
        if (s.is_default) opt.selected = true;
        select.appendChild(opt);
      });
    }

    // Populate bảng ở Tab 2
    const tbody = $("signersTableBody");
    tbody.innerHTML = "";
    if (signers.length === 0) {
      tbody.innerHTML = '<tr><td colspan="3" class="muted">Chưa có cán bộ ký nào được lưu.</td></tr>';
      return;
    }

    signers.forEach((s) => {
      const tr = document.createElement("tr");

      const tdPos = document.createElement("td");
      tdPos.textContent = s.position_title;
      if (s.is_default) {
        const badge = document.createElement("span");
        badge.className = "pill pill-primary";
        badge.style.marginLeft = "6px";
        badge.textContent = "Mặc định";
        tdPos.appendChild(badge);
      }

      const tdName = document.createElement("td");
      tdName.textContent = s.full_name;

      const tdAct = document.createElement("td");
      const wrap = document.createElement("div");
      wrap.className = "inline-actions";

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn btn-secondary btn-sm";
      editBtn.textContent = "Sửa";
      editBtn.addEventListener("click", () => startEditSigner(s));

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-text-danger btn-sm";
      delBtn.textContent = "Xóa";
      delBtn.addEventListener("click", () => removeSigner(s.id, s.full_name));

      wrap.appendChild(editBtn);
      wrap.appendChild(delBtn);
      tdAct.appendChild(wrap);

      tr.appendChild(tdPos);
      tr.appendChild(tdName);
      tr.appendChild(tdAct);
      tbody.appendChild(tr);
    });
  }

  // ------------------------------------------------------------------
  // Tab 1: Input Mode & File Drag/Drop
  // ------------------------------------------------------------------
  function setInputMode(mode) {
    state.inputMode = mode;
    $("modeDocxBtn").classList.toggle("active", mode === "docx");
    $("modeTextBtn").classList.toggle("active", mode === "text");
    $("docxInputPanel").classList.toggle("hidden", mode !== "docx");
    $("textInputPanel").classList.toggle("hidden", mode !== "text");
  }

  $("modeDocxBtn").addEventListener("click", () => setInputMode("docx"));
  $("modeTextBtn").addEventListener("click", () => setInputMode("text"));

  function setSelectedFile(file) {
    if (!file) {
      state.selectedFile = null;
      $("selectedFileBox").classList.add("hidden");
      $("docxFileInput").value = "";
      return;
    }
    if (!/\.(docx?|dotx)$/i.test(file.name)) {
      showToast("Vui lòng chọn tệp Word (.doc, .docx hoặc .dotx) cần chuẩn hóa.", "error");
      return;
    }
    state.selectedFile = file;
    $("selectedFileName").textContent = file.name;
    $("selectedFileSize").textContent = `(${formatFileSize(file.size)})`;
    $("selectedFileBox").classList.remove("hidden");
  }

  const dropZone = $("dropZone");
  $("browseFileBtn").addEventListener("click", (e) => {
    e.stopPropagation();
    $("docxFileInput").click();
  });
  dropZone.addEventListener("click", () => $("docxFileInput").click());
  $("docxFileInput").addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      setSelectedFile(e.target.files[0]);
    }
  });
  $("clearFileBtn").addEventListener("click", () => setSelectedFile(null));

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("drag-over");
  });
  dropZone.addEventListener("dragleave", () => {
    dropZone.classList.remove("drag-over");
  });
  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("drag-over");
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
      setSelectedFile(e.dataTransfer.files[0]);
    }
  });

  $("insertSampleTextBtn").addEventListener("click", () => {
    $("rawTextInput").value = [
      "BÁO CÁO",
      "Kết quả thực hiện nhiệm vụ công tác quân sự, quốc phòng địa phương tháng 11 năm 2026",
      "",
      "Căn cứ Kế hoạch công tác quân sự, quốc phòng năm 2026 của Ban Chỉ huy Quân sự xã Phước Hải;",
      "Căn cứ tình hình thực tế tại địa phương;",
      "",
      "I. KẾT QUẢ THỰC HIỆN NHIỆM VỤ",
      "1. Công tác trực sẵn sàng chiến đấu: Duy trì nghiêm chế độ trực chỉ huy, trực ban, trực sẵn sàng chiến đấu 24/24 giờ theo đúng quy định.",
      "2. Công tác xây dựng lực lượng – huấn luyện: Đã tổ chức rà soát, phúc tra nguồn công dân trong độ tuổi nghĩa vụ quân sự   năm 2027 bảo đảm chặt chẽ, đúng luật.",
      "",
      "II. PHƯƠNG HƯỚNG, NHIỆM VỤ THÁNG TỚI",
      "- Tiếp tục phối hợp với Công an xã tổ chức tuần tra kiểm soát giữ vững an ninh trật tự trên địa bàn.",
      "- Hoàn chỉnh hồ sơ tuyển chọn và gọi công dân nhập ngũ theo đúng tiến độ đề ra.",
    ].join("\n");
  });

  // ------------------------------------------------------------------
  // Tab 1: Submit Format
  // ------------------------------------------------------------------
  $("formatSubmitBtn").addEventListener("click", async () => {
    if (isImeComposing) {
      showToast("Hãy hoàn tất việc gõ tiếng Việt bằng Unikey/IME trước khi chuẩn hóa.", "info");
      return;
    }

    const btn = $("formatSubmitBtn");
    const formData = new FormData();

    if (state.inputMode === "docx") {
      if (!state.selectedFile) {
        showToast("Vui lòng chọn tệp .docx cần chuẩn hóa.", "error");
        return;
      }
      formData.append("file", state.selectedFile);
    } else {
      const txt = $("rawTextInput").value.trim();
      if (!txt) {
        showToast("Vui lòng dán nội dung văn bản thô cần chuẩn hóa.", "error");
        return;
      }
      formData.append("raw_text", txt);
    }

    formData.append("doc_type", $("docTypeSelect").value);
    formData.append("doc_number", $("docNumberInput").value.trim());
    formData.append("doc_date", $("docDateInput").value.trim());
    formData.append("auto_today", $("autoTodayCheckbox").checked ? "true" : "false");
    formData.append("signer_id", $("signerSelect").value);
    formData.append("body_font_size", $("bodyFontSizeSelect").value);
    formData.append("recipients_text", $("recipientsOverrideInput").value);

    btn.disabled = true;
    const prevLabel = btn.textContent;
    btn.textContent = "Đang xử lý chuẩn hóa...";

    try {
      const res = await apiJson("/api/format", {
        method: "POST",
        body: formData,
      });
      state.lastResult = res;
      renderResultCard(res);
      showToast("Đã chuẩn hóa văn bản thành công!", "success");
    } catch (err) {
      showToast(err.message || "Có lỗi khi chuẩn hóa văn bản.", "error");
    } finally {
      btn.disabled = false;
      btn.textContent = prevLabel;
    }
  });

  function renderResultCard(res) {
    $("resultFileName").textContent = res.output_filename;
    const summaryPart = res.summary ? ` • Trích yếu: ${res.summary}` : "";
    $("resultMeta").textContent = `${res.doc_type} (${res.doc_number}) • ${res.formatted_date}${summaryPart}`;
    $("downloadResultLink").href = `/api/history/${res.history_id}/download`;

    const ul = $("fixesList");
    ul.innerHTML = "";
    (res.fixes_applied || []).forEach((fix) => {
      const li = document.createElement("li");
      li.textContent = fix;
      ul.appendChild(li);
    });

    $("formatResultCard").classList.remove("hidden");
  }

  $("openResultFileBtn").addEventListener("click", async () => {
    if (!state.lastResult) return;
    try {
      await apiJson(`/api/history/${state.lastResult.history_id}/open-file`, { method: "POST" });
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  $("openResultFolderBtn").addEventListener("click", async () => {
    if (!state.lastResult) return;
    try {
      await apiJson(`/api/history/${state.lastResult.history_id}/open-folder`, { method: "POST" });
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // ------------------------------------------------------------------
  // Tab 2: Agency Settings & Signers CRUD
  // ------------------------------------------------------------------
  $("agencySettingsForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const payload = {
      governing_agency: $("governingAgencyInput").value.trim(),
      issuing_agency: $("issuingAgencyInput").value.trim(),
      location_name: $("locationNameInput").value.trim(),
      default_font_size: Number($("defaultFontSizeInput").value),
      default_recipients: $("defaultRecipientsInput").value.trim(),
    };
    try {
      await apiJson("/api/settings", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      await loadSettings();
      showToast("Đã lưu cấu hình cơ quan vào cơ sở dữ liệu cục bộ.", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  function startEditSigner(signer) {
    $("editingSignerId").value = String(signer.id);
    $("signerPositionInput").value = signer.position_title;
    $("signerNameInput").value = signer.full_name;
    $("signerDefaultCheckbox").checked = Boolean(signer.is_default);
    $("saveSignerBtn").textContent = "Cập nhật người ký";
    $("cancelEditSignerBtn").classList.remove("hidden");
  }

  function resetSignerForm() {
    $("editingSignerId").value = "";
    $("signerPositionInput").value = "";
    $("signerNameInput").value = "";
    $("signerDefaultCheckbox").checked = false;
    $("saveSignerBtn").textContent = "Thêm cán bộ ký";
    $("cancelEditSignerBtn").classList.add("hidden");
  }

  $("cancelEditSignerBtn").addEventListener("click", resetSignerForm);

  $("signerForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const editingId = $("editingSignerId").value.trim();
    const payload = {
      position_title: $("signerPositionInput").value.trim(),
      full_name: $("signerNameInput").value.trim(),
      is_default: $("signerDefaultCheckbox").checked,
    };

    try {
      if (editingId) {
        await apiJson(`/api/signers/${editingId}`, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        showToast("Đã cập nhật thông tin cán bộ ký.", "success");
      } else {
        await apiJson("/api/signers", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        showToast("Đã thêm cán bộ ký mới.", "success");
      }
      resetSignerForm();
      await loadSigners();
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  async function removeSigner(id, name) {
    if (!confirm(`Bạn có chắc muốn xóa cán bộ ký "${name}"?`)) return;
    try {
      await apiJson(`/api/signers/${id}`, { method: "DELETE" });
      await loadSigners();
      showToast("Đã xóa cán bộ ký.", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  }

  // ------------------------------------------------------------------
  // Tab 3: History
  // ------------------------------------------------------------------
  async function loadHistory() {
    const items = await apiJson("/api/history");
    const tbody = $("historyTableBody");
    tbody.innerHTML = "";

    if (items.length === 0) {
      tbody.innerHTML = '<tr><td colspan="5" class="muted">Chưa có văn bản nào được chuẩn hóa.</td></tr>';
      return;
    }

    items.forEach((item) => {
      const tr = document.createElement("tr");

      const tdTime = document.createElement("td");
      tdTime.textContent = item.created_at;

      const tdOrig = document.createElement("td");
      tdOrig.textContent = item.original_filename;

      const tdType = document.createElement("td");
      const pill = document.createElement("span");
      pill.className = "pill pill-primary";
      pill.textContent = item.doc_type || "VĂN BẢN";
      tdType.appendChild(pill);
      if (item.doc_number) {
        const sub = document.createElement("div");
        sub.className = "muted";
        sub.textContent = item.doc_number;
        tdType.appendChild(sub);
      }

      const tdOut = document.createElement("td");
      tdOut.textContent = item.output_filename;
      if (!item.file_exists) {
        const missing = document.createElement("div");
        missing.className = "muted";
        missing.style.color = "#b91c1c";
        missing.textContent = "(Tệp không còn trên ổ đĩa)";
        tdOut.appendChild(missing);
      }

      const tdAct = document.createElement("td");
      tdAct.className = "text-right";
      const wrap = document.createElement("div");
      wrap.className = "inline-actions";
      wrap.style.justifyContent = "flex-end";

      const openBtn = document.createElement("button");
      openBtn.type = "button";
      openBtn.className = "btn btn-primary btn-sm";
      openBtn.textContent = "Mở file";
      openBtn.disabled = !item.file_exists;
      openBtn.addEventListener("click", async () => {
        try {
          await apiJson(`/api/history/${item.id}/open-file`, { method: "POST" });
        } catch (err) {
          showToast(err.message, "error");
        }
      });

      const folderBtn = document.createElement("button");
      folderBtn.type = "button";
      folderBtn.className = "btn btn-secondary btn-sm";
      folderBtn.textContent = "Thư mục";
      folderBtn.disabled = !item.file_exists;
      folderBtn.addEventListener("click", async () => {
        try {
          await apiJson(`/api/history/${item.id}/open-folder`, { method: "POST" });
        } catch (err) {
          showToast(err.message, "error");
        }
      });

      const dlLink = document.createElement("a");
      dlLink.className = "btn btn-secondary btn-sm";
      dlLink.textContent = "Xuất lại";
      dlLink.href = `/api/history/${item.id}/download`;

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-text-danger btn-sm";
      delBtn.textContent = "Xóa";
      delBtn.addEventListener("click", async () => {
        if (!confirm(`Xóa bản ghi "${item.output_filename}"?`)) return;
        try {
          await apiJson(`/api/history/${item.id}`, { method: "DELETE" });
          await loadHistory();
          showToast("Đã xóa bản ghi lịch sử.", "success");
        } catch (err) {
          showToast(err.message, "error");
        }
      });

      wrap.appendChild(openBtn);
      wrap.appendChild(folderBtn);
      if (item.file_exists) wrap.appendChild(dlLink);
      wrap.appendChild(delBtn);
      tdAct.appendChild(wrap);

      tr.appendChild(tdTime);
      tr.appendChild(tdOrig);
      tr.appendChild(tdType);
      tr.appendChild(tdOut);
      tr.appendChild(tdAct);
      tbody.appendChild(tr);
    });
  }

  $("refreshHistoryBtn").addEventListener("click", loadHistory);
  $("openOutputsFolderBtn").addEventListener("click", async () => {
    try {
      await apiJson("/api/open-outputs-folder", { method: "POST" });
    } catch (err) {
      showToast(err.message, "error");
    }
  });
  $("clearHistoryBtn").addEventListener("click", async () => {
    if (!confirm("Xóa toàn bộ lịch sử và các file kết quả trong ./data/outputs/?")) return;
    try {
      await apiJson("/api/history", { method: "DELETE" });
      await loadHistory();
      showToast("Đã xóa toàn bộ lịch sử.", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // ------------------------------------------------------------------
  // Bootstrap
  // ------------------------------------------------------------------
  async function init() {
    try {
      await Promise.all([loadSettings(), loadSigners()]);
    } catch (err) {
      showToast(`Không thể tải dữ liệu khởi tạo: ${err.message}`, "error");
    }
  }

  init();

  const rawTextInput = $("rawTextInput");
  let isImeComposing = false;
  rawTextInput.addEventListener("compositionstart", () => { isImeComposing = true; });
  rawTextInput.addEventListener("compositionend", () => { isImeComposing = false; });
})();
