var OfficeHermesCard=(()=>{var E=Object.defineProperty;var Z=Object.getOwnPropertyDescriptor;var B=Object.getOwnPropertyNames;var H=Object.prototype.hasOwnProperty;var P=(e,r)=>{for(var c in r)E(e,c,{get:r[c],enumerable:!0})},G=(e,r,c,s)=>{if(r&&typeof r=="object"||typeof r=="function")for(let d of B(r))!H.call(e,d)&&d!==c&&E(e,d,{get:()=>r[d],enumerable:!(s=Z(r,d))||s.enumerable});return e};var W=e=>G(E({},"__esModule",{value:!0}),e);var q={};P(q,{createCardRegistry:()=>_,fileCard:()=>K});async function L(e,r){let c=a=>a>26?c(Math.floor((a-1)/26))+String.fromCharCode(65+(a-1)%26):String.fromCharCode(64+a);function s(a){let l=document.createElement("table"),i=Math.max(4,...a.rows.map(o=>o.length)),g=l.createTHead().insertRow();for(let o=0;o<=i;o++){let n=document.createElement("th");n.textContent=o?c((a.firstColumn||1)+o-1):"",g.append(n)}let D=l.createTBody(),N=new Map(a.rows.map((o,n)=>[a.rowNumbers?.[n]||n+1,o])),M=a.rowNumbers?.[0]||1;for(let o=M;o<M+12;o++){let n=D.insertRow(),u=document.createElement("th");u.textContent=o,n.append(u);for(let t=0;t<i;t++)n.insertCell().textContent=N.get(o)?.[t]||""}e.replaceChildren(l)}async function d(a,l){let i=new Image;i.src="data:image/png;base64,"+a,await i.decode();let g=document.createElement("canvas");g.width=i.width,g.height=i.height;let D=g.getContext("2d",{willReadFrequently:!0});D.drawImage(i,0,0);let N=D.getImageData(0,0,i.width,i.height).data,M=i.width,o=i.height,n=-1,u=-1;for(let p=0;p<i.height;p++)for(let f=0;f<i.width;f++)N[(p*i.width+f)*4+3]>=250&&(M=Math.min(M,f),n=Math.max(n,f),o=Math.min(o,p),u=Math.max(u,p));if(n<M)throw Error();let t=document.createElement("canvas");t.width=n-M+1,t.height=u-o+1,t.getContext("2d").drawImage(g,M,o,t.width,t.height,0,0,t.width,t.height),l&&(t.className="slides"),e.replaceChildren(t)}if(r.thumbnail)return d(r.thumbnail,!1);if(r.rows)return s(r);if(r.slides?.[0]?.png)return d(r.slides[0].png,!0);if(r.title||r.slides?.[0]?.text){let a=document.createElement("strong");a.textContent=r.title||r.slides[0].text,e.append(a);for(let l of r.lines||[]){let i=document.createElement("p");i.textContent=l,e.append(i)}return}throw Error("\u539F\u4EF6\u6CA1\u6709\u53EF\u7528\u7684\u7F29\u7565\u56FE")}function O(e,r,c=!0,s=!1){return!c||e===0?"pending":r&&(e===1||s)?"expanded":"compact"}function $(e,r){let c=e.defaultView,s;try{c?.parent&&c.parent!==c&&(s=c.parent.document.documentElement.lang)}catch{}let d=new URLSearchParams(c?.location?.search||""),a=r||e.documentElement.dataset.officeLocale||d.get("lang")||s||e.documentElement.lang||c?.navigator.language||"en";return/^zh(?:[-_]|$)/i.test(a)?"zh":"en"}var F={zh:{save:"\u4FDD\u5B58",print:"\u6253\u5370",slideshow:"\u64AD\u653E\u5E7B\u706F\u7247",undo:"\u4E0A\u4E00\u6B65",redo:"\u4E0B\u4E00\u6B65",new:"\u65B0\u5EFA",more:"\u66F4\u591A",version:"\u7248\u672C",update:"\u66F4\u65B0",copy:"\u53E6\u5B58\u4E3A",reveal:"\u6253\u5F00\u6240\u5728\u6587\u4EF6\u5939",feedback:"\u63D0\u4EA4\u53CD\u9988",docx:"\u65B0\u5EFA Word",xlsx:"\u65B0\u5EFA Excel",pptx:"\u65B0\u5EFA PPT",dirty:"\u672A\u4FDD\u5B58",manual:"\u5DF2\u4FDD\u5B58",auto:"\u5DF2\u81EA\u52A8\u4FDD\u5B58",website:"OfficeSDK \u5B98\u7F51",updateTitle:"\u66F4\u65B0 OfficeSDK",updateTo:"\u53EF\u66F4\u65B0\u81F3",files:"\u4EA4\u4ED8\u6587\u4EF6",preview:"\u5728\u53F3\u4FA7\u5DE5\u4F5C\u533A\u9884\u89C8",focus:"\u4E13\u6CE8\u6A21\u5F0F",noResponse:"\u5BBF\u4E3B\u672A\u54CD\u5E94",openError:"\u65E0\u6CD5\u6253\u5F00\u6587\u4EF6"},en:{save:"Save",print:"Print",slideshow:"From Beginning",undo:"Undo",redo:"Redo",new:"New",more:"More options",version:"Version",update:"Update",copy:"Save As",reveal:"Open File Location",feedback:"Feedback",docx:"Blank document",xlsx:"Blank workbook",pptx:"Blank Presentation",dirty:"Unsaved",manual:"Saved",auto:"Saved automatically",website:"OfficeSDK website",updateTitle:"Update OfficeSDK",updateTo:"Update to",files:"Files",preview:"Preview in side panel",focus:"Focus mode",noResponse:"The app did not respond",openError:"Could not open the file"}};function b(e){return F[$(e)]}var S={docx:"data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iIzU2ODZmZSIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTEwLjUxMTggMjAuNUw4LjI0MTc5IDEzLjVIMTAuMjgxOEwxMi4xOTE4IDE5LjU2SDExLjE2MThMMTMuMTcxOCAxMy41SDE0Ljk5MThMMTYuODkxOCAxOS41NkgxNS45MDE4TDE3Ljg3MTggMTMuNUgxOS43NjE4TDE3LjQ5MTggMjAuNUgxNS4zNzE4TDEzLjc1MTggMTUuMzVIMTQuMzIxOEwxMi42MzE4IDIwLjVIMTAuNTExOFoiIGZpbGw9IndoaXRlIiB0cmFuc2Zvcm09InRyYW5zbGF0ZSgxNCAxNikgc2NhbGUoMS4yMikgdHJhbnNsYXRlKC0xNCAtMTYpIi8+PC9zdmc+",xlsx:"data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iIzIyYzU1ZSIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTE0IDExLjVIMTEuNEMxMC41NTk5IDExLjUgMTAuMTM5OSAxMS41IDkuODE5MDEgMTEuNjYzNUM5LjUzNjc3IDExLjgwNzMgOS4zMDczIDEyLjAzNjggOS4xNjM0OSAxMi4zMTlDOSAxMi42Mzk5IDkgMTMuMDU5OSA5IDEzLjlWMTYuNU0xNCAxMS41SDE2LjZDMTcuNDQwMSAxMS41IDE3Ljg2MDEgMTEuNSAxOC4xODEgMTEuNjYzNUMxOC40NjMyIDExLjgwNzMgMTguNjkyNyAxMi4wMzY4IDE4LjgzNjUgMTIuMzE5QzE5IDEyLjYzOTkgMTkgMTMuMDU5OSAxOSAxMy45VjE2LjVNMTQgMTEuNVYyMS41TTE0IDIxLjVIMTYuNkMxNy40NDAxIDIxLjUgMTcuODYwMSAyMS41IDE4LjE4MSAyMS4zMzY1QzE4LjQ2MzIgMjEuMTkyNyAxOC42OTI3IDIwLjk2MzIgMTguODM2NSAyMC42ODFDMTkgMjAuMzYwMSAxOSAxOS45NDAxIDE5IDE5LjFWMTYuNU0xNCAyMS41SDExLjRDMTAuNTU5OSAyMS41IDEwLjEzOTkgMjEuNSA5LjgxOTAxIDIxLjMzNjVDOS41MzY3NyAyMS4xOTI3IDkuMzA3MyAyMC45NjMyIDkuMTYzNDkgMjAuNjgxQzkgMjAuMzYwMSA5IDE5Ljk0MDEgOSAxOS4xVjE2LjVNMTkgMTYuNUg5IiBmaWxsPSJub25lIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjEuMiIvPjwvc3ZnPg==",pptx:"data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyOCAyOCI+PHBhdGggZD0iTTguNDg5MjQgMjhIMTkuNTEwOEMyMS42NDc5IDI4IDIyLjcxNjUgMjggMjMuNTU5NCAyNy42NTA5QzI0LjY4MzMgMjcuMTg1MyAyNS41NzYyIDI2LjI5MjQgMjYuMDQxNyAyNS4xNjg1QzI2LjM5MDkgMjQuMzI1NiAyNi4zOTA5IDIzLjI1NyAyNi4zOTA5IDIxLjExOTlWOC43OTQ0M0MyNi4zOTA5IDguMzI4NzcgMjYuMzkwOSA4LjA5NTkzIDI2LjM0NzEgNy44NzUwN0MyNi4yODg3IDcuNTgwNTggMjYuMTczIDcuMzAwNDIgMjYuMDA2NyA3LjA1MDQ4QzI1Ljg4MiA2Ljg2MzAzIDI1LjcxNzcgNi42OTc5OSAyNS4zODkzIDYuMzY3OTJMMjAuMDYxMSAxLjAxMzU0QzE5LjczMDQgMC42ODEyMzUgMTkuNTY1MSAwLjUxNTA4MSAxOS4zNzY5IDAuMzg4ODVDMTkuMTI2IDAuMjIwNTQxIDE4Ljg0NDMgMC4xMDM0NjMgMTguNTQ4MSAwLjA0NDM0MTJDMTguMzI1OSAwIDE4LjA5MTUgMCAxNy42MjI2IDBIOC40ODkyNEM2LjM1MjA5IDAgNS4yODM1MSAwIDQuNDQwNiAwLjM0OTE0NUMzLjMxNjcyIDAuODE0NjcxIDIuNDIzOCAxLjcwNzU5IDEuOTU4MjggMi44MzE0N0MxLjYwOTEzIDMuNjc0MzggMS42MDkxMyA0Ljc0Mjk2IDEuNjA5MTMgNi44ODAxMVYyMS4xMTk5QzEuNjA5MTMgMjMuMjU3IDEuNjA5MTMgMjQuMzI1NiAxLjk1ODI4IDI1LjE2ODVDMi40MjM4IDI2LjI5MjQgMy4zMTY3MiAyNy4xODUzIDQuNDQwNiAyNy42NTA5QzUuMjgzNTEgMjggNi4zNTIwOSAyOCA4LjQ4OTI0IDI4WiIgZmlsbD0iI2Y1OWUwYiIvPjxwYXRoIGQ9Ik0yNi4zOTA5IDcuMzc0NDVMMTkuMDUyNSAwVjMuNzc0NDVDMTkuMDUyNSA0Ljg5MjcxIDE5LjA1MjUgNS40NTE4NCAxOS4yMzUyIDUuODkyODlDMTkuNDc4OCA2LjQ4MDk2IDE5Ljk0NiA2Ljk0ODE4IDIwLjUzNDEgNy4xOTE3NkMyMC45NzUxIDcuMzc0NDUgMjEuNTM0MiA3LjM3NDQ1IDIyLjY1MjUgNy4zNzQ0NUgyNi4zOTA5WiIgZmlsbD0id2hpdGUiIG9wYWNpdHk9Ii43Ii8+PHBhdGggZD0iTTExLjAxMzIgMjAuNVYxMy41SDE0LjIxMzJDMTQuODUzMiAxMy41IDE1LjQwMzIgMTMuNjAzMyAxNS44NjMyIDEzLjgxQzE2LjMyOTkgMTQuMDE2NyAxNi42ODk5IDE0LjMxNjcgMTYuOTQzMiAxNC43MUMxNy4xOTY2IDE1LjA5NjcgMTcuMzIzMiAxNS41NTY3IDE3LjMyMzIgMTYuMDlDMTcuMzIzMiAxNi42MTY3IDE3LjE5NjYgMTcuMDczMyAxNi45NDMyIDE3LjQ2QzE2LjY4OTkgMTcuODQ2NyAxNi4zMjk5IDE4LjE0NjcgMTUuODYzMiAxOC4zNkMxNS40MDMyIDE4LjU2NjcgMTQuODUzMiAxOC42NyAxNC4yMTMyIDE4LjY3SDEyLjExMzJMMTIuOTkzMiAxNy44MVYyMC41SDExLjAxMzJaTTEyLjk5MzIgMTguMDJMMTIuMTEzMiAxNy4xMUgxNC4wOTMyQzE0LjUwNjYgMTcuMTEgMTQuODEzMiAxNy4wMiAxNS4wMTMyIDE2Ljg0QzE1LjIxOTkgMTYuNjYgMTUuMzIzMiAxNi40MSAxNS4zMjMyIDE2LjA5QzE1LjMyMzIgMTUuNzYzMyAxNS4yMTk5IDE1LjUxIDE1LjAxMzIgMTUuMzNDMTQuODEzMiAxNS4xNSAxNC41MDY2IDE1LjA2IDE0LjA5MzIgMTUuMDZIMTIuMTEzMkwxMi45OTMyIDE0LjE1VjE4LjAyWiIgZmlsbD0id2hpdGUiIHRyYW5zZm9ybT0idHJhbnNsYXRlKDE0IDE2KSBzY2FsZSgxLjIyKSB0cmFuc2xhdGUoLTE0IC0xNikiLz48L3N2Zz4="};var w=`
  --office-card-shadow:0 2px 7px light-dark(#10131a15,#0005);
  --office-card-glass:light-dark(rgba(249,250,252,.90),rgba(22,26,33,.73));
  --office-card-text:light-dark(#252a31,#f3f5f8);
  --office-card-border:light-dark(rgba(34,44,59,.16),rgba(255,255,255,.23));
  --office-card-glint:light-dark(rgba(255,255,255,.72),rgba(255,255,255,.09));
  --office-card-canvas:light-dark(#eff1f4,#262a32);
  --office-card-hover:light-dark(rgba(33,43,60,.09),rgba(255,255,255,.15));
  --office-card-mask:light-dark(rgba(24,32,44,.62),rgba(12,17,24,.72));
  --office-card-focus:light-dark(#325f9f,#a4caff);
`,R="background:var(--office-card-glass);color:var(--office-card-text);border:1px solid var(--office-card-border);backdrop-filter:blur(12px) saturate(1.18);box-shadow:inset 0 1px var(--office-card-glint),var(--office-card-shadow);",v={viewBox:"1.8 1.8 16.4 16.4",path:"M11.5 3H17v5.5M3 11.5V17h5.5"},k="1 4.3 22 16.4",J="box-sizing:border-box;height:52px;min-height:52px;display:flex;align-items:center;gap:0;padding:0 6px 0 12px;border-radius:10px;--office-card-title-size:clamp(12px,3.696cqw,16px);--office-card-text-offset:.5px;",U=`
.office-delivery-motion{box-sizing:border-box;max-width:calc(100% - 6px);margin-inline:3px;transform-origin:center;transition:transform 150ms ease-out}
@media(hover:hover) and (prefers-reduced-motion:no-preference){.office-delivery-motion:hover{transform:scale(1.012)}}
@media(prefers-reduced-motion:reduce){.office-delivery-motion{transition:none}}
`,X=e=>`
${e} button:is(.office-card-focus,.office-card-folder):is(:hover,:focus-visible,:active){background:transparent;box-shadow:none}
/* Both the native deliverable and the recovered strip share one right-anchored action row. */
${e} button:is(.office-card-folder,.office-card-focus){--action-size:var(--office-card-title-size);--rest-width:36px;box-sizing:border-box;flex:none;width:var(--rest-width);height:36px;gap:0}
${e} button.office-card-focus{display:flex;align-items:center;justify-content:flex-start;padding-inline-start:calc((var(--rest-width) - var(--action-size))/2);overflow:hidden;white-space:nowrap;transition:width 180ms cubic-bezier(.2,.75,.2,1)}
${e} .office-card-focus svg{flex:none;width:var(--action-size);height:var(--action-size)}
${e} .office-card-focus .office-focus-label{flex:none;padding-inline-start:6px;opacity:0;font:500 var(--action-size)/1 system-ui,sans-serif;transition:opacity 120ms ease-out}
${e} button.office-card-focus:is(:hover,:focus-visible){width:calc(var(--rest-width) + 4 * var(--action-size) + 6px)}
${e} button.office-card-focus[lang=en]:is(:hover,:focus-visible){width:calc(var(--rest-width) + 6 * var(--action-size) + 6px)}
${e} .office-card-focus:is(:hover,:focus-visible) .office-focus-label{opacity:1}
${e} .office-card-folder svg{height:var(--action-size);width:auto;aspect-ratio:22/16.4}
${e} .office-card-folder path{transition:opacity 110ms ease-out}
${e} .office-folder-open,${e} .office-card-folder:is(:hover,:focus-visible) .office-folder-closed{opacity:0}
${e} .office-card-folder:is(:hover,:focus-visible) .office-folder-open{opacity:1}
${e} button:focus-visible{outline:2px solid var(--office-card-focus);outline-offset:-2px}
@container(max-width:300px){${e} button:is(.office-card-focus,.office-card-folder){--rest-width:32px}}
@media(prefers-reduced-motion:reduce){${e} button.office-card-focus,${e} .office-card-focus .office-focus-label,${e} .office-card-folder path{transition:none}}
`,C=`
.office-card-bar{${w}${R}${J}}
.office-delivery-strip{width:min(400px,calc(100% - 6px));min-width:0;container-type:inline-size}
.office-card-bar button{color:inherit;font:inherit;border:0;background:transparent;cursor:pointer}
.office-card-bar .office-card-open{position:relative;display:flex;align-items:center;align-self:stretch;gap:9px;min-width:0;flex:1;padding:0 6px 0 0;text-align:start;border-radius:6px}
.office-card-open>img{display:block;width:var(--office-card-title-size);height:var(--office-card-title-size);flex:none}
.office-card-copy{position:relative;top:var(--office-card-text-offset);display:grid;align-items:center;min-width:0;flex:1}
.office-card-name,.office-card-hint{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.office-card-name{font:640 var(--office-card-title-size)/1.2 system-ui,sans-serif;transition:transform 150ms ease-out}
.office-card-hint{position:absolute;inset:auto 0;top:50%;font:400 calc(var(--office-card-title-size)*.78)/1.2 system-ui,sans-serif;color:inherit;pointer-events:none;opacity:0;transform:translateY(.4em);transition:opacity 130ms ease-out,transform 150ms ease-out}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-name{transform:translateY(-.5em)}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-hint{opacity:.82;transform:translateY(.18em)}
.office-card-bar :is(.office-card-folder,.office-card-focus){display:grid;place-items:center;flex:0 0 36px;width:36px;height:36px;padding:0;border-radius:6px}
:is(.office-card-bar,[data-office-card-actions]) :is(.office-card-folder,.office-card-focus) svg{display:block;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}
.office-card-folder svg{width:auto;height:var(--office-card-title-size);aspect-ratio:22/16}
.office-card-focus svg{width:var(--office-card-title-size);height:var(--office-card-title-size)}
.office-card-bar button:focus-visible{outline:2px solid var(--office-card-focus);outline-offset:-2px}
@container(max-width:300px){.office-card-bar :is(.office-card-focus,.office-card-folder){width:32px;flex-basis:32px}}
@media(prefers-reduced-motion:reduce){.office-card-name,.office-card-hint{transition:none}}
${X(".office-card-bar")}
`;function Q(e,{open:r,reveal:c,resize:s,report:d,decorate:a,keepCard:l=!1,container:i,focusWorkspace:g,reservedSpace:D=!1}){let N=O(e.length,typeof a=="function",!0,D);if(N==="pending")return;let M=b(document);if(!document.getElementById("office-delivery-style")){let t=document.createElement("style");t.id="office-delivery-style",t.textContent=C+U,document.head.append(t)}let o=document.createElement("nav");o.dataset.officeDelivery="",o.setAttribute("aria-label",M.files),o.style.cssText="display:grid;gap:5px;padding:4px 0;width:min(100%,422px)";let n=(t,p)=>{t.onclick=async()=>{t.disabled=!0;try{await p()}catch(f){d(f)}finally{t.disabled=!1}}};for(let t of e){let p=S[t.name.split(".").pop().toLowerCase()];if(!p)continue;let f=document.createElement("div"),I=document.createElement("button"),j=document.createElement("button");f.className="office-card-bar office-delivery-strip office-delivery-motion",I.type=j.type="button",I.className="office-card-open",j.className="office-card-folder";let T=document.createElement("span"),x=typeof g=="function"?document.createElement("button"):null,h=document.createElement("img"),A=document.createElement("span"),y=document.createElement("span");if(h.src=p,h.alt="",A.className="office-card-name",A.textContent=t.name,y.className="office-card-hint",y.textContent=M.preview,y.setAttribute("aria-hidden","true"),I.setAttribute("aria-label",t.name+" \xB7 "+y.textContent),T.className="office-card-copy",T.append(A,y),I.append(h,T),j.title=M.reveal,j.setAttribute("aria-label",j.title+" \xB7 "+t.name),j.innerHTML='<svg viewBox="'+k+'" aria-hidden="true"><path class="office-folder-closed" d="M3 7a1.5 1.5 0 0 1 1.5-1.5h4.3l2.2 2H20a1 1 0 0 1 1 1v9.5a1.5 1.5 0 0 1-1.5 1.5H4.5A1.5 1.5 0 0 1 3 18z"/><path class="office-folder-open" d="M3 7a1.5 1.5 0 0 1 1.5-1.5h4.3l2.2 2H20a1 1 0 0 1 1 1v1M3 7v11.5a1 1 0 0 0 1 1h14.5l3-9H7l-3 9"/></svg>',n(I,async()=>{await r(t,!1),l||o.remove()}),n(j,()=>c(t)),f.append(I),x){x.type="button",x.className="office-card-focus",x.title=M.focus,x.lang=M.focus==="\u4E13\u6CE8\u6A21\u5F0F"?"zh":"en",x.setAttribute("aria-label",x.title+" \xB7 "+t.name),x.innerHTML='<svg viewBox="'+v.viewBox+'" aria-hidden="true"><path d="'+v.path+'"/></svg>';let z=document.createElement("span");z.className="office-focus-label",z.setAttribute("aria-hidden","true"),z.textContent=M.focus,x.append(z),n(x,async()=>{try{await g(t)}catch(m){throw(m?.name==="NotAllowedError"||m?.code===-32601)&&o.querySelectorAll(".office-card-focus").forEach(V=>V.remove()),m}}),f.append(x)}f.append(j),o.append(N==="expanded"?a({file:t,row:f,focus:x,primary:I}):f)}i?i.append(o):document.body.prepend(o);let u=()=>s(Math.ceil(o.getBoundingClientRect().height));s&&(u(),l&&new ResizeObserver(u).observe(o))}function Y({files:e,tool:r,open:c,focusWorkspace:s,resize:d,report:a,reservedSpace:l,container:i,inlinePreview:g=!0}){if(!document.getElementById("officesdk-expanded-card-style")){let N=document.createElement("style");N.id="officesdk-expanded-card-style",N.textContent=`
[data-office-delivery]{${w}}
[data-office-delivery], [data-office-delivery] *{box-sizing:border-box}[data-office-delivery]{font:14px system-ui}[data-office-delivery]{padding:4px!important;max-width:408px}
[data-office-delivery]:has(>.office-delivery-card){padding:6px 5px 9px!important}
.office-delivery-card{position:relative;aspect-ratio:16/9;overflow:hidden;border-radius:13px;container-type:inline-size;background:var(--office-card-canvas);border:1px solid var(--office-card-border);box-shadow:var(--office-card-shadow)}
.office-delivery-card .office-card-bar{position:absolute;inset:auto 7px 7px}
.office-delivery-card .office-preview{display:block;width:100%;height:100%;background:white;color:#24292f;text-align:left;padding:0;border:0;overflow:hidden;cursor:pointer}
.office-paper{height:100%;overflow:hidden;pointer-events:none}.office-paper canvas{width:100%;display:block}.office-paper .slides{height:100%;object-fit:cover}
.office-paper table{width:100%;border-collapse:collapse;table-layout:fixed;font:clamp(10px,3cqw,14px)/1.35 system-ui}.office-paper :is(td,th){height:21px;padding:0 4px;border:1px solid #cdd3da;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.office-paper th{background:#eff1f3;font-weight:500;text-align:center}.office-paper thead th:first-child{width:8%}
.office-paper p,.office-paper strong{display:block;margin:10px 24px;font-size:12px}.office-paper strong{margin-top:18px;font-size:15px}
#delivery-notice{margin:0;color:var(--office-card-text)}`,document.head.append(N)}function D({file:N,row:M,primary:o}){let n=document.createElement("article"),u=document.createElement("button"),t=document.createElement("div");n.className="office-delivery-card office-delivery-motion",n.dataset.officeCardActions="",M.className="office-card-bar",u.className="office-preview",u.type="button",u.setAttribute("aria-label",o.getAttribute("aria-label")),t.className="office-paper",u.append(t),u.onclick=()=>o.click(),n.append(u,M);let p=()=>{M.className="office-card-bar office-delivery-strip office-delivery-motion",n.replaceWith(M)};return r("office_delivery_preview",{path:N.path}).then(f=>L(t,f._meta.preview)).catch(()=>{if(!l){p();return}let f=document.createElement("p");f.textContent=document.documentElement.lang.startsWith("zh")?"\u7F29\u7565\u56FE\u6682\u4E0D\u53EF\u7528":"Preview unavailable",t.replaceChildren(f)}),n}return Q(e,{container:i,keepCard:!0,reservedSpace:l,focusWorkspace:s,decorate:g?D:void 0,open:c,reveal:N=>r("office_delivery_reveal",{path:N.path}),resize:d,report:a})}function _(){let e=new Map;return function(c,s,d,a){let l=JSON.stringify([c,s]),i=e.get(l)??new Map;e.set(l,i);let g=i.get(d)??new Set;i.set(d,g),g.add(a);let D=()=>{for(let N of i.values())for(let M of N)M(i.size>1)};return g.size===1&&i.size===2?D():a(i.size>1),()=>{g.delete(a),!g.size&&(i.delete(d),i.size?i.size===1&&D():e.delete(l))}}}function K({React:e,ctx:r,id:c,session:s,delivery:d,track:a,disabled:l,name:i,allowFocus:g,open:D,multiple:N}){let[M,o]=e.useState(N);e.useLayoutEffect(()=>{if(s&&i&&/^[a-f0-9]{32}$/.test(d))return a(s,d,c,o);o(N)},[s,d,c,i,a,N]);let n=e.useRef(null),u=e.useRef(null);return u.current={open:D,ctx:r},e.useEffect(()=>{let t=n.current;if(!t||!i)return;let p=document.createElement("div");return p.setAttribute("role","status"),Y({container:t,files:[{name:i,path:c}],inlinePreview:!M,open:()=>u.current.open(!1),focusWorkspace:g&&!l?()=>u.current.open(!0):void 0,report:f=>{p.textContent=f.message},async tool(f){let I=f==="office_delivery_preview"?"/card-thumbnail":"/card-reveal";return{_meta:await u.current.ctx.rest(I,{method:"POST",body:{id:c,session:s}})}}}),t.append(p),()=>t.replaceChildren()},[c,s,i,g,l,M]),e.createElement("div",{ref:n,inert:l||void 0})}return W(q);})();

// src/desktop.mjs
import * as sdk from "@hermes/plugin-sdk";
import React, { useEffect, useRef, useState } from "react";
import { PANES_AREA, COMPOSER_AREAS, host, useValue } from "@hermes/plugin-sdk";
var h = React.createElement;
var desktop_default = { id: "officesdk", name: "OfficeSDK", register(ctx) {
  ctx.storage?.set?.("loadedBuild", "1.0.9");
  ctx.rest("/desktop-ready", { method: "POST", body: { version: "1.0.9" } }).catch(() => {
  });
  const cardEvents = new EventTarget(), pendingCards = /* @__PURE__ */ new Map();

  const track = OfficeHermesCard.createCardRegistry();
  let cardRequest = 0;
  const focusedSession = () => host.state.focusedStoredSessionId?.get?.() || host.state.focusedSessionId?.get?.() || host.state.activeSessionId?.get?.();
  function queueOpen(session, request) {
    pendingCards.set(session, { ...request, requestId: ++cardRequest });
    host.revealPane?.("officesdk:editor");
    cardEvents.dispatchEvent(new Event("open"));
  }
  let focusAllowed=typeof HTMLElement.prototype.showPopover==='function' && typeof HTMLElement.prototype.hidePopover==='function' && typeof host.revealPane==='function';
  const focusChanges=new EventTarget();
  function FileCard({ id, sessionId, delivery, multiple }) {
    const [allowFocus,setAllowFocus]=useState(focusAllowed);
    useEffect(()=>{
      const changed=()=>setAllowFocus(focusAllowed);
      focusChanges.addEventListener('change',changed);changed();
      return ()=>focusChanges.removeEventListener('change',changed);
    },[]);
    const stored = useValue(host.state.focusedStoredSessionId ?? host.state.activeSessionId);
    const runtime = useValue(host.state.focusedSessionId ?? host.state.activeSessionId);
    const session = sessionId || stored || runtime;
    const [card, setCard] = useState(null);
    const name = card?.session === session && card?.id === id ? card.name : "";

    useEffect(() => {
      let live = true;
      setCard(null);
      if (session && /^[a-f0-9]{48}$/.test(id)) ctx.rest("/card-info", { method: "POST", body: { session, id } }).then((v) => {
        if (live) setCard({session, id, name: v.name});
      }).catch(() => {
      });
      return () => {
        live = false;
      };
    }, [session, id]);
    const disabled=session!==stored && session!==runtime;
    return OfficeHermesCard.fileCard({React,ctx,id,session,delivery,track,disabled,name,allowFocus,multiple,open:focus=>{if(!disabled)queueOpen(session,{id,focus})}});
  }
  if (sdk.TRANSCRIPT_DIRECTIVE_AREA) ctx.register({
    id: "office-file",
    area: sdk.TRANSCRIPT_DIRECTIVE_AREA,
    data: { name: "officesdk-file", render: ({ attrs, sessionId }) => h(FileCard, { id: attrs.id, sessionId, delivery: attrs.delivery, multiple: attrs.multiple === "true" }) }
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
