import { createApp } from "vue";
import App from "./App.vue";
import "./styles/tokens.css";
import "./styles/app.css";
import "./styles/print.css";

const app = createApp(App);

// Last-resort error boundary: surface unexpected errors instead of a
// silently blank window. App.vue also captures component errors as toasts.
app.config.errorHandler = (err, _instance, info) => {
  console.error("[LiteOffice]", info, err);
  const el = document.getElementById("app");
  if (el && el.childElementCount === 0) {
    el.innerHTML =
      '<div style="padding:32px;font-family:sans-serif;line-height:1.7">' +
      "<h2>LiteOffice 启动出错</h2><p>请重启应用；若反复出现，请记录下面的信息反馈。</p>" +
      `<pre style="white-space:pre-wrap;color:#b91c1c">${String(
        err instanceof Error ? err.message : err
      ).replace(/</g, "&lt;")}</pre></div>`;
  }
};

app.mount("#app");
