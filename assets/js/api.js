const KetemuAPI = {
  getToken() {
    return sessionStorage.getItem(KETEMU_CONFIG.SESSION_STORAGE_KEY) || "";
  },

  setSession(token, userProfile) {
    sessionStorage.setItem(KETEMU_CONFIG.SESSION_STORAGE_KEY, token);
    if (userProfile) {
      sessionStorage.setItem(KETEMU_CONFIG.USER_CACHE_KEY, JSON.stringify(userProfile));
    }
  },

  clearSession() {
    sessionStorage.removeItem(KETEMU_CONFIG.SESSION_STORAGE_KEY);
    sessionStorage.removeItem(KETEMU_CONFIG.USER_CACHE_KEY);
  },

  getCachedUser() {
    try {
      const raw = sessionStorage.getItem(KETEMU_CONFIG.USER_CACHE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (e) {
      return null;
    }
  },

  isConfigured() {
    return KETEMU_CONFIG.API_BASE_URL && !KETEMU_CONFIG.API_BASE_URL.includes("YOUR_DEPLOYMENT_ID_HERE");
  },

  async request(action, payload = {}) {
    if (!this.isConfigured()) {
      throw new Error("URL Google Apps Script belum diatur di config/config.js.");
    }
const PROTECTED_ACTIONS = new Set([
  "createLostReport",
  "createFoundReport",
  "sendChatMessage",
  "getChatThreads",
  "getChatMessages",
  "deleteChatThread",
  "deleteChatMessage",
  "getDashboardData",
  "createClaim",
  "submitClaim"
]);
    const body = JSON.stringify({
      action: action,
      token: this.getToken(),
      ...payload
    });
if (PROTECTED_ACTIONS.has(action) && !this.getToken()) {
  this.clearSession();
  throw new Error("Sesi login tidak ditemukan. Silakan masuk ulang.");
}
    const response = await fetch(KETEMU_CONFIG.API_BASE_URL, {
      method: "POST",
      mode: "cors",
      redirect: "follow",
      headers: {
        "Content-Type": "text/plain;charset=utf-8"
      },
      body: body
    });

    if (!response.ok) {
      throw new Error("Gagal terhubung ke server KETEMU (HTTP " + response.status + ").");
    }

    const result = await response.json();
    if (!result.success) {
      if (result.message && result.message.includes("Sesi")) {
        this.clearSession();
      }
      throw new Error(result.message || "Permintaan gagal diproses.");
    }

    return result.data;
  }
};