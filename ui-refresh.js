/* Làm gọn khu "Tìm việc theo ngành nghề".
   Thêm nút thu gọn / mở rộng và tự thu gọn khi tìm kiếm,
   để danh sách việc làm nằm gần ô tìm kiếm hơn. */
(function () {
    "use strict";

    var section = document.getElementById("industries");
    if (!section) return;
    var grid = section.querySelector(".industry-grid");
    var heading = section.querySelector("h2");
    if (!grid || !heading) return;

    var searchPanel = document.getElementById("searchPanel");
    var searchButton = document.getElementById("searchButton");
    var keyword = document.getElementById("keywordSearch");
    var industryFilter = document.getElementById("industryFilter");
    var salaryFilter = document.getElementById("salaryFilter");

    // Đặt tiêu đề và nút thu gọn trên cùng một hàng
    var head = document.createElement("div");
    head.className = "industry-head";
    section.insertBefore(head, heading);
    head.appendChild(heading);

    grid.id = "industryGrid";
    var toggle = document.createElement("button");
    toggle.type = "button";
    toggle.className = "industry-toggle";
    toggle.setAttribute("aria-controls", "industryGrid");
    head.appendChild(toggle);

    function setCollapsed(collapsed) {
        section.classList.toggle("is-collapsed", collapsed);
        toggle.setAttribute("aria-expanded", String(!collapsed));
        toggle.textContent = collapsed ? "Mở rộng ngành nghề" : "Thu gọn";
    }

    toggle.addEventListener("click", function () {
        setCollapsed(!section.classList.contains("is-collapsed"));
    });

    // Trên điện thoại thu gọn sẵn; trên máy tính để mở (chỉ một hàng gọn)
    setCollapsed(window.matchMedia("(max-width: 900px)").matches);

    var scrollTimer = null;

    // Sau khi tìm kiếm / lọc: thu gọn ngành nghề và cuộn về ô tìm kiếm
    function focusOnResults() {
        setCollapsed(true);
        clearTimeout(scrollTimer);
        scrollTimer = setTimeout(function () {
            if (searchPanel) {
                searchPanel.scrollIntoView({ behavior: "smooth", block: "start" });
            }
        }, 60);
    }

    if (searchButton) {
        searchButton.addEventListener("click", focusOnResults);
    }
    if (keyword) {
        keyword.addEventListener("keydown", function (event) {
            if (event.key === "Enter") focusOnResults();
        });
    }
    if (salaryFilter) {
        salaryFilter.addEventListener("change", focusOnResults);
    }
    if (industryFilter) {
        industryFilter.addEventListener("change", focusOnResults);
    }
    section.querySelectorAll("[data-industry]").forEach(function (card) {
        card.addEventListener("click", focusOnResults);
    });
})();

/* =====================================================================
   Mục "Giới thiệu": không hiện trên trang.
   Chỉ hiện trong cửa sổ bật lên khi bấm nút "Giới thiệu" ở thanh điều hướng.
   ===================================================================== */
(function () {
    "use strict";

    var PHONE_DISPLAY = "0912 500 396";
    var PHONE_HREF = "tel:0912500396";
    var EMAIL = "tuanluongpham@gmail.com";

    var about = document.getElementById("about");
    if (!about) return;

    var backdrop = document.createElement("div");
    backdrop.className = "about-modal-backdrop";
    backdrop.hidden = true;

    var dialog = document.createElement("div");
    dialog.className = "about-modal";
    dialog.setAttribute("role", "dialog");
    dialog.setAttribute("aria-modal", "true");
    dialog.setAttribute("aria-labelledby", "aboutTitle");

    var closeButton = document.createElement("button");
    closeButton.type = "button";
    closeButton.className = "about-modal-close";
    closeButton.setAttribute("aria-label", "Đóng cửa sổ giới thiệu");
    closeButton.innerHTML = "&times;";

    dialog.appendChild(closeButton);
    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);

    // Đưa nội dung giới thiệu vào cửa sổ
    dialog.appendChild(about);

    // Thông tin liên hệ: điện thoại và email
    var contact = document.createElement("div");
    contact.className = "about-contact";
    var rows = [
        { icon: "☎", label: "Điện thoại", text: PHONE_DISPLAY, href: PHONE_HREF },
        { icon: "✉", label: "Email", text: EMAIL, href: EMAIL ? "mailto:" + EMAIL : "" },
    ];
    rows.forEach(function (row) {
        if (!row.text) return;
        var item = document.createElement("a");
        item.className = "about-contact-item";
        item.href = row.href;
        var icon = document.createElement("span");
        icon.className = "about-icon";
        icon.setAttribute("aria-hidden", "true");
        icon.textContent = row.icon;
        var text = document.createElement("span");
        text.className = "about-contact-text";
        var label = document.createElement("strong");
        label.textContent = row.label;
        var value = document.createElement("span");
        value.textContent = row.text;
        text.appendChild(label);
        text.appendChild(value);
        item.appendChild(icon);
        item.appendChild(text);
        contact.appendChild(item);
    });

    var cta = about.querySelector(".about-cta");
    if (cta && cta.parentNode) {
        cta.parentNode.insertBefore(contact, cta);
    } else {
        dialog.appendChild(contact);
    }

    var lastFocus = null;

    function openModal(event) {
        if (event) event.preventDefault();
        lastFocus = document.activeElement;
        backdrop.hidden = false;
        document.body.classList.add("about-modal-open");
        dialog.scrollTop = 0;
        closeButton.focus();
    }

    function closeModal() {
        if (backdrop.hidden) return;
        backdrop.hidden = true;
        document.body.classList.remove("about-modal-open");
        if (lastFocus && typeof lastFocus.focus === "function") {
            lastFocus.focus();
        }
        lastFocus = null;
    }

    document.querySelectorAll('a[href="#about"]').forEach(function (link) {
        link.addEventListener("click", openModal);
    });

    closeButton.addEventListener("click", closeModal);

    backdrop.addEventListener("click", function (event) {
        if (event.target === backdrop) closeModal();
    });

    document.addEventListener("keydown", function (event) {
        if (event.key === "Escape" || event.key === "Esc") closeModal();
    });

    // Nút trong cửa sổ giới thiệu: đổi "Tìm việc ngay" thành "Gửi phản hồi"
    if (cta) {
        var FEEDBACK_URL = "https://docs.google.com/forms/d/e/1FAIpQLScLptlwm4EdVJsAj2u7XMB4mtDKW_FicnZOJNmyE6ZGsCnLLw/viewform?usp=publish-editor";
        cta.textContent = "Gửi phản hồi";
        cta.href = FEEDBACK_URL;
        cta.target = "_blank";
        cta.rel = "noopener noreferrer";
    }

    // Mở sẵn cửa sổ nếu đường dẫn có #about
    if (window.location.hash === "#about") openModal();
})();

/* =====================================================================
   Nút nổi góc phải dưới: chuyển "Gửi phản hồi" thành "Về đầu trang".
   ===================================================================== */
(function () {
    "use strict";

    var oldButton = document.querySelector(".feedback-button");
    if (!oldButton) return;

    var topButton = document.createElement("button");
    topButton.type = "button";
    topButton.className = "feedback-button";
    topButton.setAttribute("aria-label", "Về đầu trang");
    topButton.textContent = "↑ Về đầu trang";
    topButton.style.cssText = "position: fixed; right: 16px; bottom: 16px; z-index: 9999; cursor: pointer;";

    topButton.addEventListener("click", function () {
        window.scrollTo({ top: 0, behavior: "smooth" });
    });

    oldButton.parentNode.replaceChild(topButton, oldButton);
})();

/* =====================================================================
   Ứng dụng (PWA): đăng ký service worker và thanh "Cài ứng dụng".
   Thanh chỉ hiện trên điện thoại, sau khi người dùng xem vài tin việc
   hoặc dùng khoảng 1 phút, và không hiện lại trong 7 ngày.
   ===================================================================== */
(function () {
    "use strict";

    // Đăng ký service worker để trình duyệt cho cài ứng dụng
    if ("serviceWorker" in navigator) {
        window.addEventListener("load", function () {
            navigator.serviceWorker.register("/sw.js").catch(function () {});
        });
    }

    // Đã cài rồi thì không hiện thanh
    var standalone =
        window.matchMedia("(display-mode: standalone)").matches ||
        window.navigator.standalone === true;
    if (standalone) return;

    var STORAGE_KEY = "vlhp247-install-banner";
    var COOLDOWN_MS = 7 * 24 * 60 * 60 * 1000;
    try {
        var last = localStorage.getItem(STORAGE_KEY);
        if (last && Date.now() - Number(last) < COOLDOWN_MS) return;
    } catch (e) {}

    var isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent || "");
    var VIEW_KEY = "vlhp247-job-views";
    var deferredPrompt = null;
    var intentReached = false;
    var jobViews = 0;
    var visibleSeconds = 0;

    // Đếm số tin việc đã xem trong phiên (mỗi tin mở ở một trang riêng)
    try {
        jobViews = Number(sessionStorage.getItem(VIEW_KEY)) || 0;
        if (jobViews >= 2) intentReached = true;
    } catch (e) {}

    // Kiểu dáng cho thanh cài đặt và chỗ dịch chuyển nút "Về đầu trang"
    var style = document.createElement("style");
    style.textContent = `
.install-banner {
    position: fixed;
    left: 12px;
    right: 12px;
    bottom: 12px;
    z-index: 9998;
    display: none;
    align-items: center;
    gap: 12px;
    padding: 12px 12px 12px 16px;
    background: #102F2B;
    color: #fff;
    border: 1px solid #23835F;
    border-radius: 16px;
    box-shadow: 0 12px 28px rgba(16, 47, 43, .34);
    font-family: "Be Vietnam Pro", Arial, sans-serif;
}
.install-banner.is-open { display: flex; }
@media (min-width: 821px) {
    .install-banner { display: none !important; }
}
.install-banner-text {
    flex: 1;
    min-width: 0;
    font-size: 12.5px;
    line-height: 1.45;
}
.install-banner-text strong {
    display: block;
    margin-bottom: 2px;
    font-size: 13.5px;
    font-weight: 700;
}
.install-banner-text span { color: #C9E3DB; font-size: 12px; }
.install-banner-actions {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-shrink: 0;
}
.install-banner-install {
    height: 36px;
    padding: 0 14px;
    border: 0;
    border-radius: 999px;
    background: #A5DED2;
    color: #102F2B;
    font-family: inherit;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
}
.install-banner-close {
    width: 34px;
    height: 34px;
    border: 0;
    border-radius: 999px;
    background: rgba(255, 255, 255, .12);
    color: #fff;
    font-size: 18px;
    line-height: 1;
    cursor: pointer;
}
body.install-banner-open footer { padding-bottom: 140px !important; }
body.install-banner-open .feedback-button {
    bottom: calc(var(--install-banner-height, 76px) + 28px) !important;
}
`;
    document.head.appendChild(style);

    var banner = document.createElement("div");
    banner.className = "install-banner";
    banner.setAttribute("role", "region");
    banner.setAttribute("aria-label", "Cài ứng dụng");

    var text = document.createElement("div");
    text.className = "install-banner-text";
    var title = document.createElement("strong");
    title.textContent = "Cài ứng dụng Việc Làm Hải Phòng 247";
    var desc = document.createElement("span");
    desc.textContent = isIOS
        ? "Bấm nút Chia sẻ rồi chọn “Thêm vào MH chính”."
        : "Mở nhanh trên màn hình chính, tìm việc tiện hơn.";
    text.appendChild(title);
    text.appendChild(desc);

    var actions = document.createElement("div");
    actions.className = "install-banner-actions";

    var installButton = null;
    if (!isIOS) {
        installButton = document.createElement("button");
        installButton.type = "button";
        installButton.className = "install-banner-install";
        installButton.textContent = "Cài đặt";
        actions.appendChild(installButton);
    }

    var closeButton = document.createElement("button");
    closeButton.type = "button";
    closeButton.className = "install-banner-close";
    closeButton.setAttribute("aria-label", "Đóng thông báo cài ứng dụng");
    closeButton.innerHTML = "&times;";
    actions.appendChild(closeButton);

    banner.appendChild(text);
    banner.appendChild(actions);
    document.body.appendChild(banner);

    function rememberDismiss() {
        try {
            localStorage.setItem(STORAGE_KEY, String(Date.now()));
        } catch (e) {}
    }

    function hideBanner() {
        banner.classList.remove("is-open");
        document.body.classList.remove("install-banner-open");
    }

    function closeBanner() {
        hideBanner();
        rememberDismiss();
    }

    // Đẩy nút "Về đầu trang" lên trên thanh cài đặt
    function updateSpace() {
        document.body.style.setProperty("--install-banner-height", banner.offsetHeight + "px");
    }

    // Chỉ hiện trên điện thoại / màn hình nhỏ
    function isMobile() {
        return window.matchMedia("(max-width: 820px)").matches;
    }

    window.addEventListener("resize", function () {
        if (!banner.classList.contains("is-open")) return;
        if (!isMobile()) {
            hideBanner();
            return;
        }
        updateSpace();
    });

    function maybeShow() {
        if (!intentReached) return;
        if (!deferredPrompt && !isIOS) return;
        if (!isMobile()) return;
        if (banner.classList.contains("is-open")) return;
        banner.classList.add("is-open");
        document.body.classList.add("install-banner-open");
        updateSpace();
    }

    // Ý định cài: xem từ 2 tin việc hoặc dùng trang khoảng 1 phút
    document.addEventListener(
        "click",
        function (event) {
            var target = event.target;
            if (!target || !target.closest) return;
            if (!target.closest(".job-detail-link")) return;
            jobViews += 1;
            try {
                sessionStorage.setItem(VIEW_KEY, String(jobViews));
            } catch (e) {}
            if (jobViews >= 2) {
                intentReached = true;
                maybeShow();
            }
        },
        true
    );

    var timer = setInterval(function () {
        if (document.visibilityState !== "visible") return;
        visibleSeconds += 1;
        if (visibleSeconds >= 60) {
            clearInterval(timer);
            intentReached = true;
            maybeShow();
        }
    }, 1000);

    window.addEventListener("beforeinstallprompt", function (event) {
        event.preventDefault();
        deferredPrompt = event;
        maybeShow();
    });

    window.addEventListener("appinstalled", function () {
        hideBanner();
        rememberDismiss();
    });

    if (installButton) {
        installButton.addEventListener("click", function () {
            if (!deferredPrompt) return;
            deferredPrompt.prompt();
            deferredPrompt.userChoice
                .then(function (choice) {
                    deferredPrompt = null;
                    if (choice && choice.outcome === "accepted") {
                        hideBanner();
                    } else {
                        closeBanner();
                    }
                })
                .catch(function () {
                    closeBanner();
                });
        });
    }

    closeButton.addEventListener("click", closeBanner);
})();
