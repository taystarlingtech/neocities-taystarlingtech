(function () {
  "use strict";

  var reduceMotion = window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  function setupMobileNav() {
    var toggle = document.querySelector(".nav-toggle");
    var nav = document.querySelector(".site-nav");
    if (!toggle || !nav) return;

    toggle.addEventListener("click", function () {
      var expanded = toggle.getAttribute("aria-expanded") === "true";
      toggle.setAttribute("aria-expanded", String(!expanded));
      nav.classList.toggle("is-open", !expanded);
    });

    nav.querySelectorAll("a").forEach(function (link) {
      link.addEventListener("click", function () {
        toggle.setAttribute("aria-expanded", "false");
        nav.classList.remove("is-open");
      });
    });

    document.addEventListener("keydown", function (event) {
      if (event.key === "Escape" && nav.classList.contains("is-open")) {
        toggle.setAttribute("aria-expanded", "false");
        nav.classList.remove("is-open");
        toggle.focus();
      }
    });
  }

  function revealOnScroll() {
    var nodes = document.querySelectorAll(".reveal");
    if (!nodes.length) return;

    if (reduceMotion || !("IntersectionObserver" in window)) {
      nodes.forEach(function (node) {
        node.classList.add("is-visible");
      });
      return;
    }

    var observer = new IntersectionObserver(
      function (entries) {
        entries.forEach(function (entry) {
          if (entry.isIntersecting) {
            entry.target.classList.add("is-visible");
            observer.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.08, rootMargin: "0px 0px -4% 0px" }
    );

    nodes.forEach(function (node) {
      observer.observe(node);
    });
  }

  function markExternalLinks() {
    document.querySelectorAll('a[href^="http"]').forEach(function (link) {
      try {
        var url = new URL(link.href);
        if (url.hostname !== window.location.hostname) {
          if (!link.hasAttribute("target")) {
            link.setAttribute("target", "_blank");
          }
          if (!link.hasAttribute("rel")) {
            link.setAttribute("rel", "noopener noreferrer");
          }
        }
      } catch (err) {
        /* ignore invalid URLs */
      }
    });
  }

  function hydrateProtectedEmail() {
    document.querySelectorAll("[data-email-user][data-email-domain]").forEach(function (el) {
      var user = el.getAttribute("data-email-user");
      var domain = el.getAttribute("data-email-domain");
      if (!user || !domain) return;
      var addr = user + "@" + domain;
      var link = document.createElement("a");
      link.href = "mailto:" + addr;
      link.textContent = addr;
      el.textContent = "";
      el.appendChild(link);
    });
  }

  function hydrateProtectedPhone() {
    document.querySelectorAll("[data-phone-parts]").forEach(function (el) {
      var raw = el.getAttribute("data-phone-parts");
      if (!raw) return;
      var digits = raw.replace(/\D/g, "");
      if (digits.length !== 10) return;
      var formatted = digits.slice(0, 3) + "-" + digits.slice(3, 6) + "-" + digits.slice(6);
      var link = document.createElement("a");
      link.href = "tel:+1" + digits;
      link.textContent = formatted;
      el.textContent = "";
      el.appendChild(link);
    });
  }

  function setupClickToPlayEmbeds() {
    document.querySelectorAll(".game-container[data-embed-src]").forEach(function (container) {
      var button = container.querySelector(".game-play-btn");
      if (!button) return;

      button.addEventListener("click", function () {
        if (container.classList.contains("is-playing")) return;

        var iframe = document.createElement("iframe");
        iframe.src = container.getAttribute("data-embed-src");
        iframe.title = container.getAttribute("data-embed-title") || "Playable embed";
        iframe.setAttribute("allow", "fullscreen; encrypted-media");
        iframe.setAttribute("allowfullscreen", "");
        iframe.setAttribute("loading", "lazy");
        iframe.width = "100%";
        iframe.height = "100%";

        container.innerHTML = "";
        container.classList.add("is-playing");
        container.appendChild(iframe);
      });
    });
  }

  document.addEventListener("DOMContentLoaded", function () {
    setupMobileNav();
    revealOnScroll();
    markExternalLinks();
    hydrateProtectedEmail();
    hydrateProtectedPhone();
    setupClickToPlayEmbeds();
  });
})();
