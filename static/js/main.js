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
                var letterIndex = 0;
                chars.forEach(function (ch) {
                    var span = document.createElement("span");
                    span.className = ch === " " ? "name-char is-space" : "name-char";
                    span.setAttribute("aria-hidden", "true");

                    if (ch === " ") {
                        span.textContent = "\u00A0";
                    } else {
                        span.style.setProperty("--char-index", letterIndex);
                        var glyph = document.createElement("span");
                        glyph.className = "name-glyph";
                        glyph.textContent = ch;
                        span.appendChild(glyph);
                        letterIndex += 1;
                    }

                    nameEl.appendChild(span);
                });

                var patchDuration = 300;
                var patchStagger = 75;
                var glyphStagger = 65;
                var glyphDuration = 420;
                var patchEnd = patchDuration + Math.max(0, letterIndex - 1) * patchStagger;
                var revealDelay = patchEnd + 100;
                var totalDelay = revealDelay + Math.max(0, letterIndex - 1) * glyphStagger + glyphDuration + 100;
                nameEl.style.setProperty("--letters-reveal-delay", revealDelay + "ms");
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