(function (w) {
  "use strict";

  function qs(id) {
    return document.getElementById(id);
  }

  function apiCall(action, params, method) {
    var m = (method || "GET").toUpperCase();
    var query = new URLSearchParams();
    query.set("action", action);

    var options = {
      method: m,
      credentials: "same-origin",
      headers: {}
    };

    if (m === "POST") {
      var body = new URLSearchParams();
      if (params) {
        Object.keys(params).forEach(function (k) {
          if (params[k] !== undefined && params[k] !== null) {
            body.set(k, String(params[k]));
          }
        });
      }
      options.headers["Content-Type"] = "application/x-www-form-urlencoded; charset=UTF-8";
      options.body = body.toString();
    } else if (params) {
      Object.keys(params).forEach(function (k) {
        if (params[k] !== undefined && params[k] !== null && params[k] !== "") {
          query.set(k, String(params[k]));
        }
      });
    }

    return fetch("Api/DataHandler.ashx?" + query.toString(), options)
      .then(function (res) {
        if (res.status === 401 && !/Login\.aspx/i.test(w.location.pathname)) {
          w.location.href = "Login.aspx";
          return Promise.reject(new Error("Unauthorized"));
        }
        return res.json();
      });
  }

  function fmtNum(val) {
    var n = Number(val || 0);
    return n.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function esc(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function setStatus(id, msg, isErr) {
    var el = qs(id);
    if (!el) return;
    el.textContent = msg || "";
    el.className = "status-bar " + (isErr ? "status-err" : "status-ok");
  }

  function logout() {
    apiCall("logout", null, "POST").finally(function () {
      w.location.href = "Login.aspx";
    });
  }

  w.DRSRT = {
    qs: qs,
    api: apiCall,
    fmt: fmtNum,
    esc: esc,
    status: setStatus,
    logout: logout
  };
})(window);
