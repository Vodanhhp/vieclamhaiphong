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
