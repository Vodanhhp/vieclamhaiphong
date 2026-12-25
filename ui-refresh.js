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
