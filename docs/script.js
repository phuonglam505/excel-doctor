(() => {
  "use strict";

  // 1. Hero App View Switcher
  const VIEWS = {
    dashboard: {
      img: "images/showcase-dashboard.png",
      title: "Chẩn đoán OOXML & Tối ưu thông minh (Rust v5.0)",
      desc: "Đọc cấu trúc OOXML vào RAM, vẽ biểu đồ tỷ trọng dung lượng và xử lý song song đa nhân CPU."
    },
    utilities: {
      img: "images/showcase-utilities.png",
      title: "Tab 6 Tiện ích Excel toàn diện (1-Click)",
      desc: "Chọn file 1 lần duy nhất để tách sheet, trích xuất Media/OLE, hiện sheet ẩn sâu, chuyển công thức thành giá trị hoặc gộp Workbook."
    },
    wpf: {
      img: "images/showcase-wpf-win7.png",
      title: "Phiên bản .NET WPF v4.0 (Windows 7 / 8 / 10 / 11)",
      desc: "Chạy tốt trên cả Windows 7 SP1 & Windows 8 không cần cài thêm thư viện, hiển thị chữ ClearType PerMonitorV2 siêu nét."
    }
  };

  let currentView = "dashboard";
  const stageImg = document.getElementById("stageImg");
  const stageTitle = document.getElementById("stageTitle");
  const stageDesc = document.getElementById("stageDesc");

  document.querySelectorAll(".stage-tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      const key = tab.dataset.view;
      if (!VIEWS[key] || key === currentView) return;
      currentView = key;
      document.querySelectorAll(".stage-tab").forEach((t) => {
        const active = t.dataset.view === key;
        t.classList.toggle("active", active);
        t.setAttribute("aria-selected", String(active));
      });
      stageImg.classList.add("switching");
      setTimeout(() => {
        stageImg.src = VIEWS[key].img;
        stageImg.alt = VIEWS[key].title;
        stageTitle.textContent = VIEWS[key].title;
        stageDesc.textContent = VIEWS[key].desc;
        stageImg.classList.remove("switching");
      }, 130);
    });
  });

  // 2. Interactive 4 Smart Presets Explorer
  const PRESETS = {
    safe: {
      tag: "An toàn · Không chạm vào hình ảnh & Shapes",
      title: "Chỉ dọn rác kỹ thuật ẩn sâu trong cấu trúc XML",
      summary: "Lựa chọn lý tưởng khi bạn cần giữ nguyên 100% chất lượng ảnh gốc và mọi hình vẽ, nhưng muốn xử lý triệt để tình trạng mở chậm, cuộn giật và lỗi thừa định dạng.",
      after: "5.85 MB",
      save: "-20%",
      pct: 80,
      checks: [
        [true, "Xóa Phantom Objects ẩn (0×0)"],
        [true, "Cắt Ghost cells & Dimension thừa"],
        [true, "Dọn Styles rác (cellXfs) & #REF!"],
        [true, "Xóa printerSettings & calcChain"],
        [false, "Giữ nguyên ảnh gốc không nén"],
        [false, "Giữ nguyên Shapes & OLE nhúng"]
      ]
    },
    balanced: {
      tag: "Cân bằng · Khuyên dùng cho đa số báo cáo",
      title: "Nén ảnh thông minh 1600px (75% JPEG) & Dọn sạch rác OOXML",
      summary: "Tự động chuyển ảnh PNG/BMP/TIFF không trong suốt sang JPEG và bảo toàn 100% logo nền trong suốt (Alpha PNG), đồng thời cắt bỏ Ghost cells, Styles rác và Phantom Objects 0×0.",
      after: "1.15 MB",
      save: "-84%",
      pct: 16,
      checks: [
        [true, "Nén ảnh xuống 1600px (75% JPEG)"],
        [true, "Tự bảo toàn nền trong suốt PNG"],
        [true, "Xóa Phantom Objects 0×0 & Ghost cells"],
        [true, "Dọn Styles rác, #REF!, printerSettings"],
        [false, "Giữ nguyên Shapes & Charts"],
        [false, "Giữ nguyên OLE & Comments"]
      ]
    },
    max: {
      tag: "Siêu nhẹ · Giảm tối đa dung lượng gửi email / Zalo",
      title: "Nén ảnh mạnh 1024px (65%) & Gỡ Shapes, Form Controls, OLE",
      summary: "Giảm tới ~87% dung lượng file Excel báo cáo nặng trong chưa đầy 0.3 giây, dọn luôn CustomXML và đối tượng thừa nhưng vẫn giữ nguyên hình ảnh và biểu đồ (Charts).",
      after: "0.96 MB",
      save: "-86.9%",
      pct: 13,
      checks: [
        [true, "Nén ảnh mạnh 1024px (65% JPEG)"],
        [true, "Xóa Shapes / TextBox / Form Controls"],
        [true, "Xóa ActiveX, OLE & CustomXML"],
        [true, "Cắt Ghost cells & dọn Styles rác"],
        [false, "Vẫn giữ hình ảnh & biểu đồ (Charts)"],
        [false, "Vẫn giữ 100% công thức & dữ liệu"]
      ]
    },
    data: {
      tag: "Chỉ giữ bảng · Siêu gọn cho lưu trữ & xử lý dữ liệu",
      title: "Gỡ toàn bộ Drawings, Media, OLE & Comments",
      summary: "Biến file báo cáo nặng hàng chục MB thành bảng tính thuần dữ liệu và công thức nhẹ chỉ vài trăm KB, mở lên tức thì trên mọi máy tính.",
      after: "0.34 MB",
      save: "-95.3%",
      pct: 5,
      checks: [
        [true, "Gỡ toàn bộ hình ảnh & Drawings"],
        [true, "Gỡ toàn bộ OLE & Comments"],
        [true, "Cắt Ghost cells & Dimension thừa"],
        [true, "Dọn sạch Styles, #REF!, CustomXML"],
        [false, "Giữ 100% giá trị ô & công thức"],
        [false, "Không bao giờ ghi đè file gốc"]
      ]
    }
  };

  function renderPreset(key) {
    const p = PRESETS[key];
    if (!p) return;
    document.querySelectorAll(".preset-tab").forEach((b) => {
      const active = b.dataset.preset === key;
      b.classList.toggle("active", active);
      b.setAttribute("aria-selected", String(active));
    });
    document.getElementById("presetTag").textContent = p.tag;
    document.getElementById("presetTitle").textContent = p.title;
    document.getElementById("presetSummary").textContent = p.summary;
    document.getElementById("presetAfterSize").textContent = p.after;
    document.getElementById("presetSaveBadge").textContent = p.save;
    document.getElementById("presetBarAfter").style.width = `${p.pct}%`;

    const ul = document.getElementById("presetChecks");
    ul.innerHTML = p.checks
      .map(([on, text]) => `<li class="${on ? "" : "off"}">${on ? "✓" : "•"} ${text}</li>`)
      .join("");
  }

  document.querySelectorAll(".preset-tab").forEach((b) => {
    b.addEventListener("click", () => renderPreset(b.dataset.preset));
  });
  renderPreset("balanced");

  // 3. Lightbox
  const lightbox = document.getElementById("lightbox");
  const lightboxImg = document.getElementById("lightboxImg");
  const lightboxCaption = document.getElementById("lightboxCaption");

  function openLightbox(src, caption) {
    lightboxImg.src = src;
    lightboxImg.alt = caption;
    lightboxCaption.textContent = caption;
    lightbox.hidden = false;
    document.body.style.overflow = "hidden";
  }

  function closeLightbox() {
    lightbox.hidden = true;
    document.body.style.overflow = "";
  }

  document.getElementById("stageZoomBtn").addEventListener("click", () => {
    openLightbox(VIEWS[currentView].img, `${VIEWS[currentView].title} — ${VIEWS[currentView].desc}`);
  });
  stageImg.addEventListener("click", () => {
    openLightbox(VIEWS[currentView].img, `${VIEWS[currentView].title} — ${VIEWS[currentView].desc}`);
  });
  document.querySelectorAll(".gallery-card").forEach((fig) => {
    fig.addEventListener("click", () => openLightbox(fig.dataset.lightbox, fig.dataset.caption || ""));
  });
  document.getElementById("lightboxClose").addEventListener("click", closeLightbox);
  lightbox.addEventListener("click", (e) => { if (e.target === lightbox) closeLightbox(); });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !lightbox.hidden) closeLightbox(); });

  // 4. Mobile Menu
  const menuToggle = document.getElementById("menuToggle");
  const mobileMenu = document.getElementById("mobileMenu");
  menuToggle.addEventListener("click", () => {
    const open = !mobileMenu.hidden;
    mobileMenu.hidden = open;
    menuToggle.setAttribute("aria-expanded", String(!open));
  });
  mobileMenu.querySelectorAll("a").forEach((a) => {
    a.addEventListener("click", () => {
      mobileMenu.hidden = true;
      menuToggle.setAttribute("aria-expanded", "false");
    });
  });
})();
