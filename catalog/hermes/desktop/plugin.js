var OfficeHermesCard = (() => {
  var __defProp = Object.defineProperty;
  var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
  var __getOwnPropNames = Object.getOwnPropertyNames;
  var __hasOwnProp = Object.prototype.hasOwnProperty;
  var __export = (target, all) => {
    for (var name in all)
      __defProp(target, name, { get: all[name], enumerable: true });
  };
  var __copyProps = (to, from, except, desc) => {
    if (from && typeof from === "object" || typeof from === "function") {
      for (let key of __getOwnPropNames(from))
        if (!__hasOwnProp.call(to, key) && key !== except)
          __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
    }
    return to;
  };
  var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

  // catalog/hermes/desktop/card.mjs
  var card_exports = {};
  __export(card_exports, {
    fileCard: () => fileCard
  });

  // packages/workspace/delivery-preview.mjs
  async function paintPreview(root, d) {
    const letters = (n) => n > 26 ? letters(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + (n - 1) % 26) : String.fromCharCode(64 + n);
    function sheet(d2) {
      const table = document.createElement("table"), cols = Math.max(4, ...d2.rows.map((r) => r.length));
      const header = table.createTHead().insertRow();
      for (let i = 0; i <= cols; i++) {
        const cell = document.createElement("th");
        cell.textContent = i ? letters((d2.firstColumn || 1) + i - 1) : "";
        header.append(cell);
      }
      const body = table.createTBody(), values = new Map(d2.rows.map((r, i) => [d2.rowNumbers?.[i] || i + 1, r])), first = d2.rowNumbers?.[0] || 1;
      for (let i = first; i < first + 12; i++) {
        const row = body.insertRow(), y = document.createElement("th");
        y.textContent = i;
        row.append(y);
        for (let j = 0; j < cols; j++) row.insertCell().textContent = values.get(i)?.[j] || "";
      }
      root.replaceChildren(table);
    }
    async function paint(raw, presentation) {
      const img = new Image();
      img.src = "data:image/png;base64," + raw;
      await img.decode();
      const canvas = document.createElement("canvas");
      canvas.width = img.width;
      canvas.height = img.height;
      const ctx = canvas.getContext("2d", { willReadFrequently: true });
      ctx.drawImage(img, 0, 0);
      const pixels = ctx.getImageData(0, 0, img.width, img.height).data;
      let left = img.width, top = img.height, right = -1, bottom = -1;
      for (let y = 0; y < img.height; y++) {
        for (let x = 0; x < img.width; x++) {
          if (pixels[(y * img.width + x) * 4 + 3] >= 250) {
            left = Math.min(left, x);
            right = Math.max(right, x);
            top = Math.min(top, y);
            bottom = Math.max(bottom, y);
          }
        }
      }
      if (right < left) throw Error();
      const page = document.createElement("canvas");
      page.width = right - left + 1;
      page.height = bottom - top + 1;
      page.getContext("2d").drawImage(canvas, left, top, page.width, page.height, 0, 0, page.width, page.height);
      if (presentation) page.className = "slides";
      root.replaceChildren(page);
    }
    if (d.thumbnail) return paint(d.thumbnail, false);
    if (d.rows) return sheet(d);
    if (d.slides?.[0]?.png) return paint(d.slides[0].png, true);
    if (d.title || d.slides?.[0]?.text) {
      const title = document.createElement("strong");
      title.textContent = d.title || d.slides[0].text;
      root.append(title);
      for (const line of d.lines || []) {
        const p = document.createElement("p");
        p.textContent = line;
        root.append(p);
      }
      return;
    }
    throw Error("\u539F\u4EF6\u6CA1\u6709\u53EF\u7528\u7684\u7F29\u7565\u56FE");
  }

  // packages/workspace/host-interactions.mjs
  function deliveryCardMode(count, canPreview, delivered = true, reservedSpace = false) {
    if (!delivered || count === 0) return "pending";
    return canPreview && (count === 1 || reservedSpace) ? "expanded" : "compact";
  }

  // packages/workspace/ui-locale.mjs
  function officeLanguage(doc, supplied) {
    const win = doc.defaultView;
    let parentLanguage;
    try {
      if (win?.parent && win.parent !== win) parentLanguage = win.parent.document.documentElement.lang;
    } catch {
    }
    const query = new URLSearchParams(win?.location?.search || "");
    const tag = supplied || doc.documentElement.dataset.officeLocale || query.get("lang") || parentLanguage || doc.documentElement.lang || win?.navigator.language || "en";
    return /^zh(?:[-_]|$)/i.test(tag) ? "zh" : "en";
  }
  var officeLabels = {
    zh: {
      save: "\u4FDD\u5B58",
      print: "\u6253\u5370",
      slideshow: "\u64AD\u653E\u5E7B\u706F\u7247",
      undo: "\u4E0A\u4E00\u6B65",
      redo: "\u4E0B\u4E00\u6B65",
      new: "\u65B0\u5EFA",
      more: "\u66F4\u591A",
      version: "\u7248\u672C",
      update: "\u66F4\u65B0",
      copy: "\u53E6\u5B58\u4E3A",
      reveal: "\u6253\u5F00\u6240\u5728\u6587\u4EF6\u5939",
      feedback: "\u63D0\u4EA4\u53CD\u9988",
      docx: "\u65B0\u5EFA Word",
      xlsx: "\u65B0\u5EFA Excel",
      pptx: "\u65B0\u5EFA PPT",
      dirty: "\u672A\u4FDD\u5B58",
      manual: "\u5DF2\u4FDD\u5B58",
      auto: "\u5DF2\u81EA\u52A8\u4FDD\u5B58",
      website: "OfficeSDK \u5B98\u7F51",
      updateTitle: "\u66F4\u65B0 OfficeSDK",
      updateTo: "\u53EF\u66F4\u65B0\u81F3",
      files: "\u4EA4\u4ED8\u6587\u4EF6",
      preview: "\u5728\u53F3\u4FA7\u5DE5\u4F5C\u533A\u9884\u89C8",
      focus: "\u4E13\u6CE8\u6A21\u5F0F",
      noResponse: "\u5BBF\u4E3B\u672A\u54CD\u5E94",
      openError: "\u65E0\u6CD5\u6253\u5F00\u6587\u4EF6"
    },
    en: {
      save: "Save",
      print: "Print",
      slideshow: "From Beginning",
      undo: "Undo",
      redo: "Redo",
      new: "New",
      more: "More options",
      version: "Version",
      update: "Update",
      copy: "Save As",
      reveal: "Open File Location",
      feedback: "Feedback",
      docx: "Blank document",
      xlsx: "Blank workbook",
      pptx: "Blank Presentation",
      dirty: "Unsaved",
      manual: "Saved",
      auto: "Saved automatically",
      website: "OfficeSDK website",
      updateTitle: "Update OfficeSDK",
      updateTo: "Update to",
      files: "Files",
      preview: "Preview in side panel",
      focus: "Focus",
      noResponse: "The app did not respond",
      openError: "Could not open the file"
    }
  };
  function officeLabelsFor(doc) {
    return officeLabels[officeLanguage(doc)];
  }

  // packages/workspace/card-file-icons.mjs
  var cardFileIcons = {
    "docx": "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iIzU2ODZmZSIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTEwLjUxMTggMjAuNUw4LjI0MTc5IDEzLjVIMTAuMjgxOEwxMi4xOTE4IDE5LjU2SDExLjE2MThMMTMuMTcxOCAxMy41SDE0Ljk5MThMMTYuODkxOCAxOS41NkgxNS45MDE4TDE3Ljg3MTggMTMuNUgxOS43NjE4TDE3LjQ5MTggMjAuNUgxNS4zNzE4TDEzLjc1MTggMTUuMzVIMTQuMzIxOEwxMi42MzE4IDIwLjVIMTAuNTExOFoiIGZpbGw9IndoaXRlIiB0cmFuc2Zvcm09InRyYW5zbGF0ZSgxNCAxNikgc2NhbGUoMS4yMikgdHJhbnNsYXRlKC0xNCAtMTYpIi8+PC9zdmc+",
    "xlsx": "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iIzIyYzU1ZSIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTE0IDExLjVIMTEuNEMxMC41NTk5IDExLjUgMTAuMTM5OSAxMS41IDkuODE5MDEgMTEuNjYzNUM5LjUzNjc3IDExLjgwNzMgOS4zMDczIDEyLjAzNjggOS4xNjM0OSAxMi4zMTlDOSAxMi42Mzk5IDkgMTMuMDU5OSA5IDEzLjlWMTYuNU0xNCAxMS41SDE2LjZDMTcuNDQwMSAxMS41IDE3Ljg2MDEgMTEuNSAxOC4xODEgMTEuNjYzNUMxOC40NjMyIDExLjgwNzMgMTguNjkyNyAxMi4wMzY4IDE4LjgzNjUgMTIuMzE5QzE5IDEyLjYzOTkgMTkgMTMuMDU5OSAxOSAxMy45VjE2LjVNMTQgMTEuNVYyMS41TTE0IDIxLjVIMTYuNkMxNy40NDAxIDIxLjUgMTcuODYwMSAyMS41IDE4LjE4MSAyMS4zMzY1QzE4LjQ2MzIgMjEuMTkyNyAxOC42OTI3IDIwLjk2MzIgMTguODM2NSAyMC42ODFDMTkgMjAuMzYwMSAxOSAxOS45NDAxIDE5IDE5LjFWMTYuNU0xNCAyMS41SDExLjRDMTAuNTU5OSAyMS41IDEwLjEzOTkgMjEuNSA5LjgxOTAxIDIxLjMzNjVDOS41MzY3NyAyMS4xOTI3IDkuMzA3MyAyMC45NjMyIDkuMTYzNDkgMjAuNjgxQzkgMjAuMzYwMSA5IDE5Ljk0MDEgOSAxOS4xVjE2LjVNMTkgMTYuNUg5IiBmaWxsPSJub25lIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjEuMiIvPjwvc3ZnPg==",
    "pptx": "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iI2Y1OWUwYiIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTExLjAxMzIgMjAuNVYxMy41SDE0LjIxMzJDMTQuODUzMiAxMy41IDE1LjQwMzIgMTMuNjAzMyAxNS44NjMyIDEzLjgxQzE2LjMyOTkgMTQuMDE2NyAxNi42ODk5IDE0LjMxNjcgMTYuOTQzMiAxNC43MUMxNy4xOTY2IDE1LjA5NjcgMTcuMzIzMiAxNS41NTY3IDE3LjMyMzIgMTYuMDlDMTcuMzIzMiAxNi42MTY3IDE3LjE5NjYgMTcuMDczMyAxNi45NDMyIDE3LjQ2QzE2LjY4OTkgMTcuODQ2NyAxNi4zMjk5IDE4LjE0NjcgMTUuODYzMiAxOC4zNkMxNS40MDMyIDE4LjU2NjcgMTQuODUzMiAxOC42NyAxNC4yMTMyIDE4LjY3SDEyLjExMzJMMTIuOTkzMiAxNy44MVYyMC41SDExLjAxMzJaTTEyLjk5MzIgMTguMDJMMTIuMTEzMiAxNy4xMUgxNC4wOTMyQzE0LjUwNjYgMTcuMTEgMTQuODEzMiAxNy4wMiAxNS4wMTMyIDE2Ljg0QzE1LjIxOTkgMTYuNjYgMTUuMzIzMiAxNi40MSAxNS4zMjMyIDE2LjA5QzE1LjMyMzIgMTUuNzYzMyAxNS4yMTk5IDE1LjUxIDE1LjAxMzIgMTUuMzNDMTQuODEzMiAxNS4xNSAxNC41MDY2IDE1LjA2IDE0LjA5MzIgMTUuMDZIMTIuMTEzMkwxMi45OTMyIDE0LjE1VjE4LjAyWiIgZmlsbD0id2hpdGUiIHRyYW5zZm9ybT0idHJhbnNsYXRlKDE0IDE2KSBzY2FsZSgxLjIyKSB0cmFuc2xhdGUoLTE0IC0xNikiLz48L3N2Zz4="
  };

  // packages/workspace/delivery-theme.mjs
  var deliveryTokens = `
  --office-card-shadow:0 2px 7px light-dark(#10131a15,#0005);
  --office-card-glass:light-dark(rgba(249,250,252,.90),rgba(22,26,33,.73));
  --office-card-text:light-dark(#252a31,#f3f5f8);
  --office-card-border:light-dark(rgba(34,44,59,.16),rgba(255,255,255,.23));
  --office-card-glint:light-dark(rgba(255,255,255,.72),rgba(255,255,255,.09));
  --office-card-canvas:light-dark(#eff1f4,#262a32);
  --office-card-hover:light-dark(rgba(33,43,60,.09),rgba(255,255,255,.15));
  --office-card-mask:light-dark(rgba(24,32,44,.62),rgba(12,17,24,.72));
  --office-card-focus:light-dark(#325f9f,#a4caff);
`;
  var deliverySurface = "background:var(--office-card-glass);color:var(--office-card-text);border:1px solid var(--office-card-border);backdrop-filter:blur(12px) saturate(1.18);box-shadow:inset 0 1px var(--office-card-glint),var(--office-card-shadow);";
  var focusGlyph = { viewBox: "0 0 20 20", path: "M11.5 3.5h5v5M3.5 11.5v5h5" };
  var folderViewBox = "1 4.5 22 16";
  var barGeometry = "box-sizing:border-box;height:52px;min-height:52px;display:flex;align-items:center;gap:0;padding:0 6px 0 12px;border-radius:10px;--office-card-title-size:clamp(12px,3.696cqw,16px);--office-card-text-offset:.5px;";
  var deliveryMotion = `
.office-delivery-motion{box-sizing:border-box;max-width:calc(100% - 6px);margin-inline:3px;transform-origin:center;transition:transform 150ms ease-out}
@media(hover:hover) and (prefers-reduced-motion:no-preference){.office-delivery-motion:hover{transform:scale(1.012)}}
@media(prefers-reduced-motion:reduce){.office-delivery-motion{transition:none}}
`;
  var compactCardStyle = `
.office-card-bar{${deliveryTokens}${deliverySurface}${barGeometry}}
.office-delivery-strip{width:min(400px,calc(100% - 6px));min-width:0;container-type:inline-size}
.office-card-bar button{color:inherit;font:inherit;border:0;background:transparent;cursor:pointer}
.office-card-bar .office-card-open{position:relative;display:flex;align-items:center;align-self:stretch;gap:9px;min-width:0;flex:1;padding:0 6px 0 0;text-align:start;border-radius:6px}
.office-card-open>img{display:block;width:var(--office-card-title-size);height:var(--office-card-title-size);flex:none}
.office-card-copy{position:relative;top:var(--office-card-text-offset);display:grid;align-items:center;min-width:0;flex:1}
.office-card-name,.office-card-hint{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.office-card-name{font:640 var(--office-card-title-size)/1.2 system-ui,sans-serif;transition:transform 150ms ease-out}
.office-card-hint{position:absolute;inset:auto 0;top:50%;font:400 calc(var(--office-card-title-size)*.78)/1.2 system-ui,sans-serif;color:inherit;pointer-events:none;opacity:0;transform:translateY(.4em);transition:opacity 130ms ease-out,transform 150ms ease-out}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-name{transform:translateY(-.48em)}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-hint{opacity:.82;transform:translateY(.25em)}
.office-card-bar :is(.office-card-folder,.office-card-focus){display:grid;place-items:center;flex:0 0 36px;width:36px;height:36px;padding:0;border-radius:6px}
.office-card-bar :is(.office-card-folder,.office-card-focus):is(:hover,:focus-visible){background:var(--office-card-hover)}
:is(.office-card-bar,[data-office-card-actions]) :is(.office-card-folder,.office-card-focus) svg{display:block;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}
.office-card-folder svg{width:auto;height:var(--office-card-title-size);aspect-ratio:22/16}
.office-card-focus svg{width:var(--office-card-title-size);height:var(--office-card-title-size)}
.office-card-bar button:focus-visible{outline:2px solid var(--office-card-focus);outline-offset:-2px}
@container(max-width:300px){.office-card-bar :is(.office-card-focus,.office-card-folder){width:32px;flex-basis:32px}}
@media(prefers-reduced-motion:reduce){.office-card-name,.office-card-hint{transition:none}}
`;

  // packages/workspace/file-actions.mjs
  var fileActionPaths = {
    more: "M3 6h18M3 12h18M3 18h18",
    outline: "M4 5.5h16M4 9v9.5h4M4 12h4M11 12h9M11 18.5h9",
    save: "M5 4h10.8L20.5 8.6V19a1.5 1.5 0 0 1-1.5 1.5H5A1.5 1.5 0 0 1 3.5 19V5.5A1.5 1.5 0 0 1 5 4zM7.5 4v5h8V4.3M7.5 20.5v-7h9v7",
    print: "M7 8V3.5h10V8M7 17H4.5A1.5 1.5 0 0 1 3 15.5v-5A2.5 2.5 0 0 1 5.5 8h13a2.5 2.5 0 0 1 2.5 2.5v5a1.5 1.5 0 0 1-1.5 1.5H17M7 14h10v6.5H7zM17.5 11h.5",
    slideshow: "M5 4.5h14A1.5 1.5 0 0 1 20.5 6v12a1.5 1.5 0 0 1-1.5 1.5H5A1.5 1.5 0 0 1 3.5 18V6A1.5 1.5 0 0 1 5 4.5zM10 8.5l5.5 3.5-5.5 3.5z",
    new: "M12 3v18M3 12h18",
    undo: "m9 4-6 6 6 6M3.5 10h9a8 8 0 0 1 8 8v2",
    redo: "m15 4 6 6-6 6m5.5-6h-9a8 8 0 0 0-8 8v2",
    copy: "M20.5 8.6 15.8 4H5a1.5 1.5 0 0 0-1.5 1.5V19A1.5 1.5 0 0 0 5 20.5h4M7.5 4v5h8V4.3M7.5 20.5v-7h5.8M12 20.5l.8-3.4 6.8-6.8a1.2 1.2 0 0 1 1.7 0l.8.8a1.2 1.2 0 0 1 0 1.7l-6.8 6.8z",
    reveal: "M3 7a1.5 1.5 0 0 1 1.5-1.5h4.3l2.2 2H20a1 1 0 0 1 1 1v1M3 7v11.5a1 1 0 0 0 1 1h14.5l3-9H7l-3 9",
    feedback: "M4.5 3.5h15A1.5 1.5 0 0 1 21 5v11a1.5 1.5 0 0 1-1.5 1.5H11l-6 4v-4h-.5A1.5 1.5 0 0 1 3 16V5a1.5 1.5 0 0 1 1.5-1.5zM7.5 9h9M7.5 12.5h6",
    version: "M12 21a9 9 0 1 0 0-18 9 9 0 1 0 0 18zM12 11v6M12 7.5v.2",
    update: "M12 3.5v11m-4-4 4 4 4-4M4 16v2.5A1.5 1.5 0 0 0 5.5 20h13a1.5 1.5 0 0 0 1.5-1.5V16",
    check: "m3.5 12 5.5 5.5 11.5-12"
  };

  // packages/workspace/delivery-strips.mjs
  function showDeliveryStrips(files, { open, reveal, resize, report, decorate, keepCard = false, container, focusWorkspace, reservedSpace = false }) {
    const mode = deliveryCardMode(files.length, typeof decorate === "function", true, reservedSpace);
    if (mode === "pending") return;
    const labels = officeLabelsFor(document);
    if (!document.getElementById("office-delivery-style")) {
      const style = document.createElement("style");
      style.id = "office-delivery-style";
      style.textContent = compactCardStyle + deliveryMotion;
      document.head.append(style);
    }
    const nav = document.createElement("nav");
    nav.dataset.officeDelivery = "";
    nav.setAttribute("aria-label", labels.files);
    nav.style.cssText = "display:grid;gap:5px;padding:4px 0;width:min(100%,422px)";
    const bind = (button, action) => {
      button.onclick = async () => {
        button.disabled = true;
        try {
          await action();
        } catch (error) {
          report(error);
        } finally {
          button.disabled = false;
        }
      };
    };
    for (const file of files) {
      const icon = cardFileIcons[file.name.split(".").pop().toLowerCase()];
      if (!icon) continue;
      const row = document.createElement("div"), primary = document.createElement("button"), folder = document.createElement("button");
      row.className = "office-card-bar office-delivery-strip office-delivery-motion";
      primary.type = folder.type = "button";
      primary.className = "office-card-open";
      folder.className = "office-card-folder";
      const copy = document.createElement("span");
      const focus = typeof focusWorkspace === "function" ? document.createElement("button") : null;
      const img = document.createElement("img"), label = document.createElement("span"), hint = document.createElement("span");
      img.src = icon;
      img.alt = "";
      label.className = "office-card-name";
      label.textContent = file.name;
      hint.className = "office-card-hint";
      hint.textContent = labels.preview;
      hint.setAttribute("aria-hidden", "true");
      primary.setAttribute("aria-label", file.name + " \xB7 " + hint.textContent);
      copy.className = "office-card-copy";
      copy.append(label, hint);
      primary.append(img, copy);
      folder.title = labels.reveal;
      folder.setAttribute("aria-label", folder.title + " \xB7 " + file.name);
      folder.innerHTML = '<svg viewBox="' + folderViewBox + '" aria-hidden="true"><path d="' + fileActionPaths.reveal + '"/></svg>';
      bind(primary, async () => {
        await open(file, false);
        if (!keepCard) nav.remove();
      });
      bind(folder, () => reveal(file));
      row.append(primary);
      if (focus) {
        focus.type = "button";
        focus.className = "office-card-focus";
        focus.title = labels.focus;
        focus.setAttribute("aria-label", focus.title + " \xB7 " + file.name);
        focus.innerHTML = '<svg viewBox="' + focusGlyph.viewBox + '" aria-hidden="true"><path d="' + focusGlyph.path + '"/></svg>';
        bind(focus, async () => {
          try {
            await focusWorkspace(file);
          } catch (error) {
            if (error?.name === "NotAllowedError" || error?.code === -32601) nav.querySelectorAll(".office-card-focus").forEach((button) => button.remove());
            throw error;
          }
        });
        row.append(focus);
      }
      row.append(folder);
      nav.append(mode === "expanded" ? decorate({ file, row, focus, primary }) : row);
    }
    if (container) container.append(nav);
    else document.body.prepend(nav);
    const size = () => resize(Math.ceil(nav.getBoundingClientRect().height));
    if (resize) {
      size();
      if (keepCard) new ResizeObserver(size).observe(nav);
    }
  }

  // packages/workspace/delivery-cards.mjs
  function renderCards({ files, tool, open, focusWorkspace, resize, report, reservedSpace, container, inlinePreview = true }) {
    if (!document.getElementById("officesdk-expanded-card-style")) {
      const style = document.createElement("style");
      style.id = "officesdk-expanded-card-style";
      style.textContent = `
[data-office-delivery]{${deliveryTokens}}
[data-office-delivery], [data-office-delivery] *{box-sizing:border-box}[data-office-delivery]{font:14px system-ui}[data-office-delivery]{padding:4px!important;max-width:408px}
[data-office-delivery]:has(>.office-delivery-card){padding:6px 5px 9px!important}
.office-delivery-card{position:relative;aspect-ratio:16/9;overflow:hidden;border-radius:13px;container-type:inline-size;background:var(--office-card-canvas);border:1px solid var(--office-card-border);box-shadow:var(--office-card-shadow)}
.office-delivery-card .office-card-bar{position:absolute;inset:auto 7px 7px}
.office-delivery-card .office-preview{display:block;width:100%;height:100%;background:white;color:#24292f;text-align:left;padding:0;border:0;overflow:hidden;cursor:pointer}
.office-paper{height:100%;overflow:hidden;pointer-events:none}.office-paper canvas{width:100%;display:block}.office-paper .slides{height:100%;object-fit:cover}
.office-paper table{width:100%;border-collapse:collapse;table-layout:fixed;font:clamp(10px,3cqw,14px)/1.35 system-ui}.office-paper :is(td,th){height:21px;padding:0 4px;border:1px solid #cdd3da;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.office-paper th{background:#eff1f3;font-weight:500;text-align:center}.office-paper thead th:first-child{width:8%}
.office-paper p,.office-paper strong{display:block;margin:10px 24px;font-size:12px}.office-paper strong{margin-top:18px;font-size:15px}
.office-delivery-card>.office-card-focus{${deliverySurface};position:absolute;top:8px;right:8px;border-radius:7px;height:29px;display:flex;align-items:center;gap:0;padding:6px;cursor:pointer;font:12px system-ui}
.office-delivery-card>.office-card-focus svg{width:16px;height:16px;flex:none;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}.focus-label{max-width:0;overflow:hidden;white-space:nowrap;transition:max-width .15s}.office-card-focus:is(:hover,:focus-visible) .focus-label{max-width:70px;margin-left:4px}
#delivery-notice{margin:0;color:var(--office-card-text)}`;
      document.head.append(style);
    }
    function fullCard({ file, row, focus, primary }) {
      const card = document.createElement("article"), preview = document.createElement("button"), paper = document.createElement("div");
      card.className = "office-delivery-card office-delivery-motion";
      card.dataset.officeCardActions = "";
      row.className = "office-card-bar";
      preview.className = "office-preview";
      preview.type = "button";
      preview.setAttribute("aria-label", primary.getAttribute("aria-label"));
      paper.className = "office-paper";
      preview.append(paper);
      preview.onclick = () => primary.click();
      card.append(preview, row);
      if (focus) {
        const hint = document.createElement("span");
        hint.className = "focus-label";
        hint.textContent = focus.title;
        focus.append(hint);
        card.append(focus);
      }
      const compact = () => {
        row.className = "office-card-bar office-delivery-strip office-delivery-motion";
        if (focus?.parentNode === card) {
          focus.querySelector(".focus-label")?.remove();
          row.insertBefore(focus, row.lastChild);
        }
        card.replaceWith(row);
      };
      tool("office_delivery_preview", { path: file.path }).then((r) => paintPreview(paper, r._meta.preview)).catch(() => {
        if (!reservedSpace) {
          compact();
          return;
        }
        const hint = document.createElement("p");
        hint.textContent = document.documentElement.lang.startsWith("zh") ? "\u7F29\u7565\u56FE\u6682\u4E0D\u53EF\u7528" : "Preview unavailable";
        paper.replaceChildren(hint);
      });
      return card;
    }
    return showDeliveryStrips(files, {
      container,
      keepCard: true,
      reservedSpace,
      focusWorkspace,
      decorate: inlinePreview ? fullCard : void 0,
      open,
      reveal: (file) => tool("office_delivery_reveal", { path: file.path }),
      resize,
      report
    });
  }

  // catalog/hermes/desktop/card.mjs
  function fileCard({ React, ctx, id, session, disabled, name, allowFocus, open, multiple }) {
    const root = React.useRef(null);
    const actions = React.useRef(null);
    actions.current = { open, ctx };
    React.useEffect(() => {
      const node = root.current;
      if (!node || !name) return;
      const notice = document.createElement("div");
      notice.setAttribute("role", "status");
      renderCards({
        container: node,
        files: [{ name, path: id }],
        inlinePreview: !multiple,
        open: () => actions.current.open(false),
        focusWorkspace: allowFocus && !disabled ? () => actions.current.open(true) : void 0,
        report: (error) => {
          notice.textContent = error.message;
        },
        async tool(toolName) {
          const route = toolName === "office_delivery_preview" ? "/card-thumbnail" : "/card-reveal";
          const result = await actions.current.ctx.rest(route, { method: "POST", body: { id, session } });
          return { _meta: result };
        }
      });
      node.append(notice);
      return () => node.replaceChildren();
    }, [id, session, name, allowFocus, disabled, multiple]);
    return React.createElement("div", { ref: root, inert: disabled || void 0 });
  }
  return __toCommonJS(card_exports);
})();

// src/desktop.mjs
import * as sdk from "@hermes/plugin-sdk";
import React, { useEffect, useRef, useState } from "react";
import { PANES_AREA, COMPOSER_AREAS, host, useValue } from "@hermes/plugin-sdk";
var h = React.createElement;
var desktop_default = { id: "officesdk", name: "OfficeSDK", register(ctx) {
  ctx.storage?.set?.("loadedBuild", "1.0.5");
  ctx.rest("/desktop-ready", { method: "POST", body: { version: "1.0.5" } }).catch(() => {
  });
  const cardEvents = new EventTarget(), pendingCards = /* @__PURE__ */ new Map();

  let cardRequest = 0;
  const focusedSession = () => host.state.focusedStoredSessionId?.get?.() || host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
  function queueOpen(session, request) {
    pendingCards.set(session, { ...request, requestId: ++cardRequest });
    host.revealPane?.("officesdk:editor");
    cardEvents.dispatchEvent(new Event("open"));
  }
  let focusAllowed=typeof HTMLElement.prototype.showPopover==='function' && typeof HTMLElement.prototype.hidePopover==='function' && typeof host.revealPane==='function';
  const focusChanges=new EventTarget();
  function FileCard({ id, sessionId, multiple }) {
    const [allowFocus,setAllowFocus]=useState(focusAllowed);
    useEffect(()=>{
      const changed=()=>setAllowFocus(focusAllowed);
      focusChanges.addEventListener('change',changed);changed();
      return ()=>focusChanges.removeEventListener('change',changed);
    },[]);
    const stored = useValue(host.state.focusedStoredSessionId ?? host.state.activeSessionId);
    const runtime = useValue(host.state.focusedSessionId ?? host.state.activeSessionId);
    const session = sessionId || stored || runtime;
    const [name, setName] = useState("");

    useEffect(() => {
      let live = true;
      setName("");
      if (session && /^[a-f0-9]{48}$/.test(id)) ctx.rest("/card-info", { method: "POST", body: { session, id } }).then((v) => {
        if (live) setName(v.name);
      }).catch(() => {
      });
      return () => {
        live = false;
      };
    }, [session, id]);
    const disabled=session!==stored && session!==runtime;
    return OfficeHermesCard.fileCard({React,ctx,id,session,disabled,name,allowFocus,multiple,open:focus=>{if(!disabled)queueOpen(session,{id,focus})}});
  }
  if (sdk.TRANSCRIPT_DIRECTIVE_AREA) ctx.register({
    id: "office-file",
    area: sdk.TRANSCRIPT_DIRECTIVE_AREA,
    data: { name: "officesdk-file", render: ({ attrs, sessionId }) => h(FileCard, { id: attrs.id, sessionId, multiple: attrs.multiple === "true" }) }
  });
  let readContext = null;
  function Pane() {
    const runtime = useValue(host.state.focusedSessionId || host.state.activeSessionId);
    const stored = useValue(host.state.focusedStoredSessionId || host.state.activeSessionId);
    const cwd = useValue(host.state.cwd), busy = useValue(host.state.busy);
    const session = stored || runtime;
    const [binding, setBinding] = useState(null), [error, setError] = useState(""), [retry, setRetry] = useState(0);
    const frame = useRef(null), shell = useRef(null);
    const busyRef=useRef(busy);busyRef.current=busy;
    function setPanelFocus(expanded) {
      const node = shell.current;
      if (!node) return false;
      if (expanded && !node.matches(":popover-open")) {
        node.setAttribute("popover", "manual");
        try {
          node.showPopover();
        } catch {
          node.removeAttribute("popover");
          focusAllowed=false;focusChanges.dispatchEvent(new Event("change"));
        }
      } else if (!expanded && node.hasAttribute("popover")) {
        if (node.matches(":popover-open")) node.hidePopover();
        node.removeAttribute("popover");
      }
      return node.matches(":popover-open");
    }
    useEffect(() => () => {
      setPanelFocus(false);
    }, [session]);
    useEffect(() => {
      let active = true;
      setBinding(null);
      setError("");
      const refresh = () => ctx.rest("/panel", { method: "POST", body: { session, cwd } }).then((value) => {
        if (active) {
          setError("");
          setBinding((old) => old?.url === value.url ? old : value);
        }
      }, (err) => {
        if (active) setError(String(err.message || err));
      });
      if (session) void refresh();
      const heartbeat = session ? setInterval(refresh, 15e3) : null;
      return () => {
        active = false;
        clearInterval(heartbeat);
      };
    }, [session, cwd, retry]);
    useEffect(() => {
      if (!binding?.url) return;
      const origin = new URL(binding.url).origin, pending = /* @__PURE__ */ new Map();
      const post = (type, extra = {}) => frame.current?.contentWindow?.postMessage({ office: true, session, type, ...extra }, origin);
      const publishFocus = () => post("panel-focus", { expanded: !!shell.current?.matches(":popover-open") });
      const escape = (event) => {
        if (event.key === "Escape" && !event.defaultPrevented && shell.current?.matches(":popover-open")) {
          setPanelFocus(false);
          publishFocus();
          event.preventDefault();
        }
      };
      window.addEventListener("keydown", escape);
      const openCard = () => {
        const card = pendingCards.get(session);
        if (card) post(card.path ? "open-local-file" : "open-card", card);
      };
      cardEvents.addEventListener("open", openCard);
      let generation=0, epoch, revision=0, published=0, disposed=false;
      let writes=Promise.resolve();
      const sync = async () => {
        const current=generation;
        await writes;
        if(disposed || current!==generation)return;
        const draft = await host.composer.getDraft(runtime);
        if(!disposed && current===generation && published===revision)post("chat-state", { draft, running: busyRef.current, epoch, revision });
      };
      const listener = (e) => {
        const m = e.data;
        if (e.source !== frame.current?.contentWindow || e.origin !== origin || !m?.office || m.session !== session) return;
        if (m.type === "ready") {
          epoch=m.epoch;revision=published=0;generation++;
          openCard();
          publishFocus();
          try {
            post("restore", { view: JSON.parse(sessionStorage.getItem("officesdk-view:" + session) || "null") });
          } catch {
          }
          void sync();
        }
        if (m.type === "set-panel-focus" && typeof m.expanded === "boolean") {
          const expanded = setPanelFocus(m.expanded);
          post("panel-focus", { expanded, failed: expanded !== m.expanded });
        }
        if (m.type === "website") void ctx.os.openExternal("https://officesdk.com");
        if (m.type === "card-opened") {
          const card = pendingCards.get(session);
          if (card && card.id === m.id && (m.requestId === card.requestId || m.requestId == null)) {
            pendingCards.delete(session);
            if (card.focus) post("panel-focus", { expanded: setPanelFocus(true) });
          }
        }
        if (m.type === "tabs" && Array.isArray(m.view?.files)) sessionStorage.setItem("officesdk-view:" + session, JSON.stringify(m.view));
        if (m.type === "draft" && typeof m.text === "string") {
          generation++;
          epoch=m.epoch;
          revision=m.revision || 0;
          const change=generation;
          writes=writes.catch(()=>{}).then(async()=>{
            if(disposed || change!==generation)return;
            await host.composer.setDraft(runtime || stored,m.text);
            if(change===generation)published=revision;
          });
          void sync().catch(()=>{});
        }
        if (m.type === "insert" && typeof m.text === "string") void host.composer.insertText(runtime, m.text);
        if (m.type === "submit" && typeof m.text === "string") {
          void writes.then(async()=>{if(!disposed)post("submitted",{id:m.id,accepted:await host.composer?.submit?.(runtime || stored,m.text)===true})})
            .catch(()=>post("submitted",{id:m.id,accepted:false}));
        }
        if (m.type === "context") pending.get(m.id)?.(m);
      };
      readContext = () => new Promise((resolve) => {
        const id = crypto.randomUUID(), finish = (v) => {
          pending.delete(id);
          clearTimeout(timer2);
          resolve(v);
        };
        const timer2 = setTimeout(() => finish(null), 1e3);
        pending.set(id, finish);
        post("context", { id });
      });
      window.addEventListener("message", listener);
      const timer = setInterval(() => void sync().catch(() => {
      }), 2e3);
      return () => {
        window.removeEventListener("keydown", escape);
        cardEvents.removeEventListener("open", openCard);
        window.removeEventListener("message", listener);
        disposed=true;
        clearInterval(timer);
        readContext = null;
        for (const finish of pending.values()) finish(null);
      };
    }, [binding, runtime, stored, session]);
    if (error || binding?.error) return h("div", { role: "alert" }, String(error || binding.error), h("button", { onClick: () => setRetry((n) => n + 1) }, "\u91CD\u8BD5"));
    if (!binding?.url) return h("p", {}, session ? "\u6B63\u5728\u8FDE\u63A5 OfficeSDK\u2026" : "\u6253\u5F00 Hermes \u5BF9\u8BDD\u540E\u5373\u53EF\u7F16\u8F91 Office \u6587\u4EF6\u3002");
    const u = new URL(binding.url);
    u.searchParams.set("parent", location.origin);
    u.searchParams.set("lang", document.documentElement.lang || navigator.language);
    return h(
      React.Fragment,
      null,
      h("style", {}, `
        .hermes-officesdk-shell{display:flex;width:100%;height:100%;min-width:0;min-height:0}
        .hermes-officesdk-shell:popover-open{position:fixed;inset:env(titlebar-area-height,0px) 0 0;margin:0;width:auto;height:auto;max-width:none;max-height:none;border:0;padding:0;background:white;overflow:hidden}
        .hermes-officesdk-shell:popover-open::backdrop{background:transparent;pointer-events:none}
      `),
      h(
        "div",
        { ref: shell, className: "hermes-officesdk-shell" },
        h("iframe", { ref: frame, src: u.href, title: "OfficeSDK \u6587\u6863\u5DE5\u4F5C\u533A", allowFullScreen: true, allow: "clipboard-write; fullscreen", referrerPolicy: "no-referrer", style: { display: "block", border: 0, width: "100%", height: "100%", minHeight: 0 } })
      )
    );
  }
  ctx.register({ id: "editor", area: PANES_AREA, title: "OfficeSDK", data: { placement: "right", width: "52%" }, render: () => h(Pane) });
  const editorToolNames = /* @__PURE__ */ new Set(["office_open", "presentation_create", "presentation_read", "presentation_edit", "presentation_save", "document_create", "document_read", "document_edit", "document_save", "spreadsheet_create", "spreadsheet_read", "spreadsheet_edit", "spreadsheet_save", "selection_rewrite"]);
  const revealCurrentDocument = (event = {}) => {
    const payload = event.payload || {};
    const tool = payload.name || payload.tool_name || payload.toolName || payload.tool;
    if (!editorToolNames.has(tool)) return;
    const current = host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
    const source = event.sessionId || event.session_id || payload.sessionId || payload.session_id;
    if (!current || source && source !== current) return;
    if (source) host.revealPane?.("officesdk:editor");
  };
  ctx.onEvent?.("tool.start", revealCurrentDocument);
  let lastGeneration = 0;
  let lastSession = "";
  let outstanding = false;
  let running = true;
  const checkDocumentFocus = async () => {
    if (!running || outstanding || document.visibilityState === "hidden") return;
    const session = host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
    if (!session) return;
    outstanding = true;
    try {
      const receipt = await ctx.rest("/document-focus", { method: "POST", body: { session } });
      const focused = host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
      if (!running || focused !== session || !receipt?.generation) return;
      if (lastSession === session && lastGeneration === receipt.generation) return;
      lastSession = session;
      lastGeneration = receipt.generation;
      if (!host.paneVisibility?.("officesdk:editor")?.get?.()) host.revealPane?.("officesdk:editor");
    } catch {
    } finally {
      outstanding = false;
    }
  };
  const focusTimer = setInterval(checkDocumentFocus, 1500);
  ctx.onDispose?.(() => {
    running = false;
    clearInterval(focusTimer);
  });
  ctx.register({ id: "file-context", area: COMPOSER_AREAS.middleware, data: { handler: async (d) => {
    const focused = () => host.state.focusedStoredSessionId?.get?.() || host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
    const before = focused();
    if (before && typeof d.text === "string" && d.text.length <= 4096 && /^(?:请|麻烦|帮我|给我|打开|预览|please|open|preview)/i.test(d.text.trim()) && /\.(docx|xlsx|pptx)/i.test(d.text)) {
      try {
        const result = await ctx.rest("/typed-open", { method: "POST", body: { text: d.text } });
        if (result?.path && before === focused()) {
          queueOpen(before, { path: result.path, picked: false });
          return d;
        }
      } catch {
      }
    }
    const c = await readContext?.();
    if (!c?.path || before !== focused() || c.session !== before) return d;
    return { ...d, text: d.text + "\n\n[OfficeSDK \u5F53\u524D\u6587\u4EF6] " + JSON.stringify(c.path) + (c.selection ? "\n[\u9009\u4E2D\u5185\u5BB9] " + JSON.stringify(c.selection).slice(0, 2e3) : "") + "\n\u8BF7\u901A\u8FC7\u5F53\u524D\u4F1A\u8BDD\u7684 OfficeSDK \u5DE5\u5177\u8BFB\u53D6\u672A\u4FDD\u5B58\u4FEE\u6539\u3002" };
  } } });
} };
export {
  desktop_default as default
};
