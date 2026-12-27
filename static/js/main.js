/* Al-Rahim Management System — lightweight interactions.
   All added JavaScript stays in this single file. */
(function () {
    "use strict";
function initLoginAvatar() {
    const avatar = document.querySelector(".login-avatar");

    if (!avatar) return;

    const pupils = avatar.querySelectorAll(".avatar-pupil");

    const reducedMotion = window.matchMedia(
        "(prefers-reduced-motion: reduce)"
    ).matches;
    if (reducedMotion || !pupils.length) return;

    document.addEventListener("pointermove", function (event) {

        const rect = avatar.getBoundingClientRect();
        const centerX = rect.left + rect.width / 2;
        const centerY = rect.top + 35;
        const dx = event.clientX - centerX;
        const dy = event.clientY - centerY;
        const angle = Math.atan2(dy, dx);
        const distance = Math.min(
            1,
            Math.hypot(dx, dy) / 200
        );
        const x = Math.cos(angle) * 2 * distance;
        const y = Math.sin(angle) * 2 * distance;
        pupils.forEach(function (pupil) {
            pupil.style.setProperty(
                "--look-x",
                x.toFixed(2) + "px"
            );
            pupil.style.setProperty(
                "--look-y",
                y.toFixed(2) + "px"
            );
        });
    }, { passive: true });
}
    function initDashboardWelcome() {
        var welcome = document.querySelector(".dashboard-welcome");
        if (!welcome) return;

        var nameEl = welcome.querySelector(".welcome-name");
        if (nameEl) {
            var fullName = nameEl.textContent.trim();
            var reducedMotion = window.matchMedia(
                "(prefers-reduced-motion: reduce)"
            ).matches;

            if (fullName && !reducedMotion) {
                nameEl.setAttribute("aria-label", fullName);
                nameEl.textContent = "";

                var chars = Array.from(fullName);
                chars.forEach(function (ch, index) {
                    var span = document.createElement("span");
                    span.className = ch === " " ? "name-char is-space" : "name-char";
                    span.style.setProperty("--char-index", index);
                    span.setAttribute("aria-hidden", "true");
                    span.textContent = ch === " " ? "\u00A0" : ch;
                    nameEl.appendChild(span);
                });

                var totalDelay = (chars.length * 100) + 540;
                nameEl.style.setProperty("--name-total-delay", totalDelay + "ms");
            }
        }

        welcome.setAttribute("data-welcome-ready", "true");
    }
    document.addEventListener("DOMContentLoaded", function () {
        initLoginAvatar();
        initDashboardWelcome();
});
}());