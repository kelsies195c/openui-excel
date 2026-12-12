const app = document.getElementById("app");

function boot(): void {
  if (app) app.textContent = "OpenUI for Excel";
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(() => boot());
} else {
  boot();
}
