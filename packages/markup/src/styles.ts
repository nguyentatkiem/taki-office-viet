/** CSS đọc/xuất cho Markdown và HTML (inline, không CDN). */
export const DOCUMENT_CSS = `
body{font-family:"Segoe UI","Noto Sans",system-ui,-apple-system,Arial,sans-serif;font-size:15px;line-height:1.65;color:#1d1d1b;max-width:820px;margin:0 auto;padding:28px 32px;background:#fff}
h1,h2,h3,h4,h5,h6{line-height:1.25;margin:1.4em 0 .6em;font-weight:650}
h1{font-size:2em;border-bottom:1px solid #e3e3de;padding-bottom:.25em}
h2{font-size:1.5em;border-bottom:1px solid #ececE8;padding-bottom:.2em}
h3{font-size:1.25em}
p,ul,ol,blockquote,pre,table{margin:0 0 1em}
a{color:#1f5fbf}
code{font-family:"Cascadia Mono",Consolas,"SF Mono","Noto Sans Mono","Liberation Mono","JetBrains Mono",monospace;font-size:.9em;background:#f2f2ef;padding:.1em .35em;border-radius:4px}
pre{background:#f6f6f3;border:1px solid #e3e3de;border-radius:6px;padding:12px 14px;overflow:auto}
pre code{background:none;padding:0}
blockquote{border-left:4px solid #d6d6cf;padding:.2em 1em;color:#55554f}
table{border-collapse:collapse}
th,td{border:1px solid #cfcfc8;padding:6px 10px;text-align:left}
th{background:#f2f2ef}
img{max-width:100%}
.task-list-item{list-style:none}
.task-list-item input{margin:0 .4em 0 -1.4em}
hr{border:0;border-top:1px solid #e3e3de;margin:2em 0}
`;

export const PRINT_CSS = `
@page{size:A4;margin:2cm}
body{max-width:none;margin:0;padding:0;font-size:11.5pt}
pre,table,img,blockquote{page-break-inside:avoid}
h1,h2,h3{page-break-after:avoid}
`;

export const DARK_PREVIEW_CSS = `
@media (prefers-color-scheme: dark){body{background:#1f1f1e;color:#e6e6e3}h1,h2{border-color:#3a3a37}code,pre{background:#2a2a28;border-color:#3a3a37}th{background:#2a2a28}th,td{border-color:#44443f}blockquote{color:#b5b5ae;border-color:#4a4a45}a{color:#7aa7ff}}
`;
