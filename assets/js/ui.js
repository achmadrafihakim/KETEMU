/**
 * KETEMU — UI Helpers, Output Escaping, Toast & Navigation State
 * Lokasi: /assets/js/ui.js
 */

const KetemuUI = {
  escapeHTML(str) {
    if (str === null || str === undefined) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  },

  toast(message, type = "success") {
    let container = document.getElementById("ketemu-toast-container");
    if (!container) {
      container = document.createElement("div");
      container.id = "ketemu-toast-container";
      container.className = "toast-container";
      document.body.appendChild(container);
    }

    const el = document.createElement("div");
    el.className = `toast ${type}`;
    const icon = type === "success" ? "fa-circle-check" : "fa-circle-exclamation";
    el.innerHTML = `<i class="fa-solid ${icon}" style="margin-top:3px;"></i><div>${this.escapeHTML(message)}</div>`;
    container.appendChild(el);

    setTimeout(() => {
      el.style.opacity = "0";
      setTimeout(() => el.remove(), 250);
    }, 4200);
  },

  getCategoryName(catId) {
    if (typeof KETEMU_CONFIG === "undefined") return "Barang lainnya";
    const found = KETEMU_CONFIG.CATEGORIES.find(c => c.id === catId);
    return found ? found.name : "Barang lainnya";
  },

  getPathPrefix() {
    const p = window.location.pathname || "";
    return (
      p.includes("/user/") ||
      p.includes("/admin/") ||
      p.includes("/officer/") ||
      p.includes("\\user\\") ||
      p.includes("\\admin\\") ||
      p.includes("\\officer\\")
    ) ? "../" : "";
  },

  getDashboardUrl(role) {
    const prefix = this.getPathPrefix();
    const r = String(role || "USER").toUpperCase();
    if (r === "ADMIN") return `${prefix}admin/dashboard.html`;
    if (r === "PETUGAS" || r === "OFFICER") return `${prefix}officer/dashboard.html`;
    return `${prefix}user/dashboard.html`;
  },

  setMobileDrawerState(isOpen) {
    const btn = document.getElementById("mobileMenuBtn");
    const drawer = document.getElementById("mobileDrawer");
    if (!btn || !drawer) return;

    const openBool = Boolean(isOpen);
    drawer.classList.toggle("open", openBool);
    drawer.style.display = openBool ? "flex" : "none";
    btn.setAttribute("aria-expanded", String(openBool));

    const icon = btn.querySelector("i");
    if (icon) {
      icon.className = openBool ? "fa-solid fa-xmark" : "fa-solid fa-bars";
      icon.style.pointerEvents = "none";
    }
  },

  _isGuestAuthElement(el) {
    if (!el || !el.matches || !el.matches("a, button")) return false;
    if (el.hasAttribute("data-ketemu-mobile-dash") || el.hasAttribute("data-ketemu-mobile-logout")) {
      return false;
    }
    const href = String(el.getAttribute("href") || "").trim().toLowerCase();
    const txt = String(el.textContent || "").trim().toLowerCase();
    return (
      href.endsWith("login.html") ||
      href.endsWith("/login.html") ||
      href.endsWith("register.html") ||
      href.endsWith("/register.html") ||
      txt === "masuk" ||
      txt === "daftar" ||
      txt === "daftar sekarang"
    );
  },

  _ensureGuestAuthGroup(drawer, prefix) {
    let authGroup = drawer.querySelector("#mobileAuthSection");
    if (!authGroup) {
      authGroup = document.createElement("div");
      authGroup.id = "mobileAuthSection";
      authGroup.className = "mobile-auth-group";
      drawer.appendChild(authGroup);
    }

    const existingLogin = authGroup.querySelector("a[href*='login.html']");
    const existingRegister = authGroup.querySelector("a[href*='register.html']");

    if (!existingLogin) {
      const loginA = document.createElement("a");
      loginA.href = `${prefix}login.html`;
      loginA.className = "btn btn-outline";
      loginA.textContent = "Masuk";
      authGroup.appendChild(loginA);
    }

    if (!existingRegister) {
      const regA = document.createElement("a");
      regA.href = `${prefix}register.html`;
      regA.className = "btn btn-primary";
      regA.textContent = "Daftar Sekarang";
      authGroup.appendChild(regA);
    }

    authGroup.style.display = "flex";
    authGroup.querySelectorAll("a, button").forEach(el => {
      el.style.display = "flex";
    });
  },

  syncMobileDrawerAuth(user, isLoggedIn) {
    const drawer = document.getElementById("mobileDrawer");
    if (!drawer) return;

    const prefix = this.getPathPrefix();
    const dashUrl = this.getDashboardUrl(user && user.role);
    const firstName = user && user.full_name
      ? String(user.full_name).trim().split(" ")[0]
      : "User";

    let dashLink = drawer.querySelector("a[data-ketemu-mobile-dash='1']");
    let logoutBtn = drawer.querySelector("button[data-ketemu-mobile-logout='1']");

    if (isLoggedIn) {
      // Hapus semua elemen Masuk / Daftar di drawer
      drawer.querySelectorAll("a, button").forEach(el => {
        if (this._isGuestAuthElement(el)) {
          el.remove();
        }
      });

      const authGroup = drawer.querySelector("#mobileAuthSection");
      if (authGroup) {
        authGroup.remove();
      }

      if (!dashLink) {
        dashLink = document.createElement("a");
        dashLink.setAttribute("data-ketemu-mobile-dash", "1");
        drawer.appendChild(dashLink);
      }
      dashLink.href = dashUrl;
      dashLink.innerHTML = `<i class="fa-solid fa-gauge-high" style="margin-right:8px;"></i> Dashboard (${this.escapeHTML(firstName)})`;
      dashLink.style.display = "block";

      if (!logoutBtn) {
        logoutBtn = document.createElement("button");
        logoutBtn.type = "button";
        logoutBtn.setAttribute("data-ketemu-mobile-logout", "1");
        logoutBtn.className = "btn btn-outline btn-sm";
        logoutBtn.style.marginTop = "6px";
        logoutBtn.style.width = "100%";
        logoutBtn.innerHTML = `<i class="fa-solid fa-right-from-bracket" style="margin-right:6px;"></i> Keluar`;
        logoutBtn.addEventListener("click", async () => {
          try {
            if (typeof KetemuAPI !== "undefined" && typeof KetemuAPI.request === "function") {
              await KetemuAPI.request("logoutUser");
            }
          } catch (e) {}
          if (typeof KetemuAPI !== "undefined" && typeof KetemuAPI.clearSession === "function") {
            KetemuAPI.clearSession();
          }
          window.location.href = `${prefix}index.html`;
        });
        drawer.appendChild(logoutBtn);
      }
      logoutBtn.style.display = "inline-flex";
    } else {
      if (dashLink) dashLink.remove();
      if (logoutBtn) logoutBtn.remove();
      this._ensureGuestAuthGroup(drawer, prefix);
    }
  },

  initNavbar() {
    const mobileBtn = document.getElementById("mobileMenuBtn");
    const mobileDrawer = document.getElementById("mobileDrawer");

    if (mobileBtn && mobileDrawer && !mobileBtn.dataset.ketemuBound) {
      mobileBtn.dataset.ketemuBound = "1";
      mobileBtn.addEventListener("click", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const isOpen = mobileDrawer.classList.contains("open") || mobileDrawer.style.display === "flex";
        this.setMobileDrawerState(!isOpen);
      });

      mobileDrawer.querySelectorAll("a").forEach(link => {
        link.addEventListener("click", () => {
          this.setMobileDrawerState(false);
        });
      });

      document.addEventListener("click", (e) => {
        const isOpen = mobileDrawer.classList.contains("open") || mobileDrawer.style.display === "flex";
        if (!isOpen) return;
        if (e.target.closest("#mobileMenuBtn") || e.target.closest("#mobileDrawer")) return;
        this.setMobileDrawerState(false);
      }, true);

      window.addEventListener("resize", () => {
        if (window.innerWidth > 1080) {
          this.setMobileDrawerState(false);
        }
      });
    }

    const token = (typeof KetemuAPI !== "undefined" && typeof KetemuAPI.getToken === "function")
      ? String(KetemuAPI.getToken() || "").trim()
      : "";
    const user = (typeof KetemuAPI !== "undefined" && typeof KetemuAPI.getCachedUser === "function")
      ? KetemuAPI.getCachedUser()
      : null;
    const isLoggedIn = Boolean(token || (user && (user.email || user.id || user.user_id || user.role)));

    const navActions = document.getElementById("navActions");
    if (user && navActions) {
      const prefix = this.getPathPrefix();
      const dashUrl = this.getDashboardUrl(user.role);

      navActions.innerHTML = `
        <a href="${dashUrl}" class="btn btn-outline btn-sm"><i class="fa-solid fa-grid-2"></i> Dashboard (${this.escapeHTML(String(user.full_name || "User").split(" ")[0])})</a>
        <button id="btnNavLogout" type="button" class="btn btn-primary btn-sm">Keluar</button>
      `;

      const logoutBtn = document.getElementById("btnNavLogout");
      if (logoutBtn) {
        logoutBtn.addEventListener("click", async () => {
          try { await KetemuAPI.request("logoutUser"); } catch (e) {}
          KetemuAPI.clearSession();
          window.location.href = `${prefix}index.html`;
        });
      }
    }

    this.syncMobileDrawerAuth(user, isLoggedIn);
  }
};

document.addEventListener("DOMContentLoaded", () => {
  KetemuUI.initNavbar();
});