<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="Login.aspx.cs" Inherits="DRSRT.Web.Login" EnableViewState="false" %>
<!DOCTYPE html>
<html lang="en">
<head runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>Login - DRSRT Enterprise</title>
    <link rel="stylesheet" href="Content/app.css" />
    <script src="Scripts/app.js"></script>
</head>
<body>
    <div class="login-wrap">
        <div class="card">
            <h2 style="margin-top:0;color:var(--accent)">DRSRT Sign In</h2>
            <form id="loginForm" onsubmit="return doLogin(event);">
                <div class="field" style="margin-bottom:12px;">
                    <label for="txtUser">User ID</label>
                    <input id="txtUser" type="text" required autocomplete="username" />
                </div>
                <div class="field" style="margin-bottom:14px;">
                    <label for="txtPass">Password</label>
                    <input id="txtPass" type="password" required autocomplete="current-password" />
                </div>
                <button type="submit" class="btn" style="width:100%;">Sign In</button>
                <div id="loginStatus" class="status-bar"></div>
            </form>
        </div>
    </div>
    <script>
        function doLogin(e) {
            e.preventDefault();
            DRSRT.status("loginStatus", "Authenticating...", false);
            DRSRT.api("login", {
                userId: DRSRT.qs("txtUser").value,
                password: DRSRT.qs("txtPass").value
            }, "POST").then(function (r) {
                if (r && r.Success) {
                    window.location.href = "Default.aspx";
                } else {
                    DRSRT.status("loginStatus", (r && r.Message) || "Login failed.", true);
                }
            }).catch(function (err) {
                DRSRT.status("loginStatus", err.message || "Network error.", true);
            });
            return false;
        }
    </script>
</body>
</html>
