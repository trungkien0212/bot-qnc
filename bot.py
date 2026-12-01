<!DOCTYPE html>
<html lang="vi"><head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <meta name="apple-mobile-web-app-title" content="Kho QNC">
  <meta name="theme-color" content="#0f172a">
  <title>Phần mềm bán hàng và Quản Lý Kho QNComputer</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&amp;display=swap" rel="stylesheet">
  <style>
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: #f1f5f9;
      -webkit-tap-highlight-color: transparent;
    }
    ::-webkit-scrollbar { width: 6px; height: 6px; }
    ::-webkit-scrollbar-track { background: #f1f5f9; }
    ::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 3px; }
    ::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
    
    @page {
      size: A5 portrait;
      margin: 8mm;
    }
    @media print {
      html, body {
        width: 148mm;
        height: 210mm;
        margin: 0 !important;
        padding: 0 !important;
        background: #fff !important;
      }
      body * { visibility: hidden; }
      #printArea, #printArea * { visibility: visible; }
      #printArea {
        position: absolute;
        left: 0;
        top: 0;
        width: 132mm;
        padding: 2mm;
        background: white;
        font-family: 'Times New Roman', Times, serif !important;
        font-size: 11pt !important;
        line-height: 1.3 !important;
        color: #000 !important;
      }
      .no-print { display: none !important; }
    }
  </style>
<style>*, ::before, ::after{--tw-border-spacing-x:0;--tw-border-spacing-y:0;--tw-translate-x:0;--tw-translate-y:0;--tw-rotate:0;--tw-skew-x:0;--tw-skew-y:0;--tw-scale-x:1;--tw-scale-y:1;--tw-pan-x: ;--tw-pan-y: ;--tw-pinch-zoom: ;--tw-scroll-snap-strictness:proximity;--tw-gradient-from-position: ;--tw-gradient-via-position: ;--tw-gradient-to-position: ;--tw-ordinal: ;--tw-slashed-zero: ;--tw-numeric-figure: ;--tw-numeric-spacing: ;--tw-numeric-fraction: ;--tw-ring-inset: ;--tw-ring-offset-width:0px;--tw-ring-offset-color:#fff;--tw-ring-color:rgb(59 130 246 / 0.5);--tw-ring-offset-shadow:0 0 #0000;--tw-ring-shadow:0 0 #0000;--tw-shadow:0 0 #0000;--tw-shadow-colored:0 0 #0000;--tw-blur: ;--tw-brightness: ;--tw-contrast: ;--tw-grayscale: ;--tw-hue-rotate: ;--tw-invert: ;--tw-saturate: ;--tw-sepia: ;--tw-drop-shadow: ;--tw-backdrop-blur: ;--tw-backdrop-brightness: ;--tw-backdrop-contrast: ;--tw-backdrop-grayscale: ;--tw-backdrop-hue-rotate: ;--tw-backdrop-invert: ;--tw-backdrop-opacity: ;--tw-backdrop-saturate: ;--tw-backdrop-sepia: ;--tw-contain-size: ;--tw-contain-layout: ;--tw-contain-paint: ;--tw-contain-style: }::backdrop{--tw-border-spacing-x:0;--tw-border-spacing-y:0;--tw-translate-x:0;--tw-translate-y:0;--tw-rotate:0;--tw-skew-x:0;--tw-skew-y:0;--tw-scale-x:1;--tw-scale-y:1;--tw-pan-x: ;--tw-pan-y: ;--tw-pinch-zoom: ;--tw-scroll-snap-strictness:proximity;--tw-gradient-from-position: ;--tw-gradient-via-position: ;--tw-gradient-to-position: ;--tw-ordinal: ;--tw-slashed-zero: ;--tw-numeric-figure: ;--tw-numeric-spacing: ;--tw-numeric-fraction: ;--tw-ring-inset: ;--tw-ring-offset-width:0px;--tw-ring-offset-color:#fff;--tw-ring-color:rgb(59 130 246 / 0.5);--tw-ring-offset-shadow:0 0 #0000;--tw-ring-shadow:0 0 #0000;--tw-shadow:0 0 #0000;--tw-shadow-colored:0 0 #0000;--tw-blur: ;--tw-brightness: ;--tw-contrast: ;--tw-grayscale: ;--tw-hue-rotate: ;--tw-invert: ;--tw-saturate: ;--tw-sepia: ;--tw-drop-shadow: ;--tw-backdrop-blur: ;--tw-backdrop-brightness: ;--tw-backdrop-contrast: ;--tw-backdrop-grayscale: ;--tw-backdrop-hue-rotate: ;--tw-backdrop-invert: ;--tw-backdrop-opacity: ;--tw-backdrop-saturate: ;--tw-backdrop-sepia: ;--tw-contain-size: ;--tw-contain-layout: ;--tw-contain-paint: ;--tw-contain-style: }/* ! tailwindcss v3.4.17 | MIT License | https://tailwindcss.com */*,::after,::before{box-sizing:border-box;border-width:0;border-style:solid;border-color:#e5e7eb}::after,::before{--tw-content:''}:host,html{line-height:1.5;-webkit-text-size-adjust:100%;-moz-tab-size:4;tab-size:4;font-family:ui-sans-serif, system-ui, sans-serif, "Apple Color Emoji", "Segoe UI Emoji", "Segoe UI Symbol", "Noto Color Emoji";font-feature-settings:normal;font-variation-settings:normal;-webkit-tap-highlight-color:transparent}body{margin:0;line-height:inherit}hr{height:0;color:inherit;border-top-width:1px}abbr:where([title]){-webkit-text-decoration:underline dotted;text-decoration:underline dotted}h1,h2,h3,h4,h5,h6{font-size:inherit;font-weight:inherit}a{color:inherit;text-decoration:inherit}b,strong{font-weight:bolder}code,kbd,pre,samp{font-family:ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;font-feature-settings:normal;font-variation-settings:normal;font-size:1em}small{font-size:80%}sub,sup{font-size:75%;line-height:0;position:relative;vertical-align:baseline}sub{bottom:-.25em}sup{top:-.5em}table{text-indent:0;border-color:inherit;border-collapse:collapse}button,input,optgroup,select,textarea{font-family:inherit;font-feature-settings:inherit;font-variation-settings:inherit;font-size:100%;font-weight:inherit;line-height:inherit;letter-spacing:inherit;color:inherit;margin:0;padding:0}button,select{text-transform:none}button,input:where([type=button]),input:where([type=reset]),input:where([type=submit]){-webkit-appearance:button;background-color:transparent;background-image:none}:-moz-focusring{outline:auto}:-moz-ui-invalid{box-shadow:none}progress{vertical-align:baseline}::-webkit-inner-spin-button,::-webkit-outer-spin-button{height:auto}[type=search]{-webkit-appearance:textfield;outline-offset:-2px}::-webkit-search-decoration{-webkit-appearance:none}::-webkit-file-upload-button{-webkit-appearance:button;font:inherit}summary{display:list-item}blockquote,dd,dl,figure,h1,h2,h3,h4,h5,h6,hr,p,pre{margin:0}fieldset{margin:0;padding:0}legend{padding:0}menu,ol,ul{list-style:none;margin:0;padding:0}dialog{padding:0}textarea{resize:vertical}input::placeholder,textarea::placeholder{opacity:1;color:#9ca3af}[role=button],button{cursor:pointer}:disabled{cursor:default}audio,canvas,embed,iframe,img,object,svg,video{display:block;vertical-align:middle}img,video{max-width:100%;height:auto}[hidden]:where(:not([hidden=until-found])){display:none}.fixed{position:fixed}.absolute{position:absolute}.relative{position:relative}.sticky{position:sticky}.inset-0{inset:0px}.bottom-0{bottom:0px}.bottom-16{bottom:4rem}.left-0{left:0px}.left-3{left:0.75rem}.right-0{right:0px}.right-5{right:1.25rem}.top-0{top:0px}.top-2\.5{top:0.625rem}.z-30{z-index:30}.z-50{z-index:50}.mx-auto{margin-left:auto;margin-right:auto}.mb-1{margin-bottom:0.25rem}.mb-5{margin-bottom:1.25rem}.mt-1{margin-top:0.25rem}.mt-2{margin-top:0.5rem}.mr-1{margin-right:0.25rem}.block{display:block}.flex{display:flex}.grid{display:grid}.hidden{display:none}.h-10{height:2.5rem}.h-14{height:3.5rem}.h-16{height:4rem}.h-48{height:12rem}.h-64{height:16rem}.h-fit{height:-moz-fit-content;height:fit-content}.max-h-72{max-height:18rem}.w-10{width:2.5rem}.w-14{width:3.5rem}.w-48{width:12rem}.w-64{width:16rem}.w-full{width:100%}.min-w-\[150px\]{min-width:150px}.min-w-\[240px\]{min-width:240px}.max-w-7xl{max-width:80rem}.max-w-\[150px\]{max-width:150px}.max-w-md{max-width:28rem}.max-w-sm{max-width:24rem}.flex-1{flex:1 1 0%}.shrink-0{flex-shrink:0}.border-collapse{border-collapse:collapse}.translate-y-20{--tw-translate-y:5rem;transform:translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y))}.transform{transform:translate(var(--tw-translate-x), var(--tw-translate-y)) rotate(var(--tw-rotate)) skewX(var(--tw-skew-x)) skewY(var(--tw-skew-y)) scaleX(var(--tw-scale-x)) scaleY(var(--tw-scale-y))}.cursor-pointer{cursor:pointer}.grid-cols-1{grid-template-columns:repeat(1, minmax(0, 1fr))}.grid-cols-2{grid-template-columns:repeat(2, minmax(0, 1fr))}.flex-col{flex-direction:column}.flex-wrap{flex-wrap:wrap}.items-start{align-items:flex-start}.items-center{align-items:center}.items-baseline{align-items:baseline}.justify-end{justify-content:flex-end}.justify-center{justify-content:center}.justify-between{justify-content:space-between}.justify-around{justify-content:space-around}.gap-1{gap:0.25rem}.gap-1\.5{gap:0.375rem}.gap-2{gap:0.5rem}.gap-2\.5{gap:0.625rem}.gap-3{gap:0.75rem}.gap-4{gap:1rem}.gap-5{gap:1.25rem}.space-y-1 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(0.25rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(0.25rem * var(--tw-space-y-reverse))}.space-y-1\.5 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(0.375rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(0.375rem * var(--tw-space-y-reverse))}.space-y-2 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(0.5rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(0.5rem * var(--tw-space-y-reverse))}.space-y-3 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(0.75rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(0.75rem * var(--tw-space-y-reverse))}.space-y-4 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(1rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(1rem * var(--tw-space-y-reverse))}.space-y-5 > :not([hidden]) ~ :not([hidden]){--tw-space-y-reverse:0;margin-top:calc(1.25rem * calc(1 - var(--tw-space-y-reverse)));margin-bottom:calc(1.25rem * var(--tw-space-y-reverse))}.space-x-1 > :not([hidden]) ~ :not([hidden]){--tw-space-x-reverse:0;margin-right:calc(0.25rem * var(--tw-space-x-reverse));margin-left:calc(0.25rem * calc(1 - var(--tw-space-x-reverse)))}.divide-y > :not([hidden]) ~ :not([hidden]){--tw-divide-y-reverse:0;border-top-width:calc(1px * calc(1 - var(--tw-divide-y-reverse)));border-bottom-width:calc(1px * var(--tw-divide-y-reverse))}.divide-slate-200 > :not([hidden]) ~ :not([hidden]){--tw-divide-opacity:1;border-color:rgb(226 232 240 / var(--tw-divide-opacity, 1))}.overflow-hidden{overflow:hidden}.overflow-x-auto{overflow-x:auto}.whitespace-nowrap{white-space:nowrap}.rounded{border-radius:0.25rem}.rounded-2xl{border-radius:1rem}.rounded-full{border-radius:9999px}.rounded-lg{border-radius:0.5rem}.rounded-md{border-radius:0.375rem}.rounded-xl{border-radius:0.75rem}.border{border-width:1px}.border-b{border-bottom-width:1px}.border-t{border-top-width:1px}.border-amber-500\/40{border-color:rgb(245 158 11 / 0.4)}.border-blue-100{--tw-border-opacity:1;border-color:rgb(219 234 254 / var(--tw-border-opacity, 1))}.border-rose-200{--tw-border-opacity:1;border-color:rgb(254 205 211 / var(--tw-border-opacity, 1))}.border-sky-200{--tw-border-opacity:1;border-color:rgb(186 230 253 / var(--tw-border-opacity, 1))}.border-slate-200{--tw-border-opacity:1;border-color:rgb(226 232 240 / var(--tw-border-opacity, 1))}.border-slate-200\/80{border-color:rgb(226 232 240 / 0.8)}.border-slate-300{--tw-border-opacity:1;border-color:rgb(203 213 225 / var(--tw-border-opacity, 1))}.border-slate-700{--tw-border-opacity:1;border-color:rgb(51 65 85 / var(--tw-border-opacity, 1))}.border-sky-500\/40{border-color:rgb(14 165 233 / 0.4)}.border-emerald-500\/40{border-color:rgb(16 185 129 / 0.4)}.bg-amber-500\/20{background-color:rgb(245 158 11 / 0.2)}.bg-blue-50{--tw-bg-opacity:1;background-color:rgb(239 246 255 / var(--tw-bg-opacity, 1))}.bg-blue-600{--tw-bg-opacity:1;background-color:rgb(37 99 235 / var(--tw-bg-opacity, 1))}.bg-emerald-600{--tw-bg-opacity:1;background-color:rgb(5 150 105 / var(--tw-bg-opacity, 1))}.bg-indigo-50{--tw-bg-opacity:1;background-color:rgb(238 242 255 / var(--tw-bg-opacity, 1))}.bg-indigo-600{--tw-bg-opacity:1;background-color:rgb(79 70 229 / var(--tw-bg-opacity, 1))}.bg-rose-50{--tw-bg-opacity:1;background-color:rgb(255 241 242 / var(--tw-bg-opacity, 1))}.bg-rose-600\/90{background-color:rgb(225 29 72 / 0.9)}.bg-sky-50{--tw-bg-opacity:1;background-color:rgb(240 249 255 / var(--tw-bg-opacity, 1))}.bg-sky-600{--tw-bg-opacity:1;background-color:rgb(2 132 199 / var(--tw-bg-opacity, 1))}.bg-slate-100{--tw-bg-opacity:1;background-color:rgb(241 245 249 / var(--tw-bg-opacity, 1))}.bg-slate-200{--tw-bg-opacity:1;background-color:rgb(226 232 240 / var(--tw-bg-opacity, 1))}.bg-slate-50{--tw-bg-opacity:1;background-color:rgb(248 250 252 / var(--tw-bg-opacity, 1))}.bg-slate-800{--tw-bg-opacity:1;background-color:rgb(30 41 59 / var(--tw-bg-opacity, 1))}.bg-slate-800\/80{background-color:rgb(30 41 59 / 0.8)}.bg-slate-900{--tw-bg-opacity:1;background-color:rgb(15 23 42 / var(--tw-bg-opacity, 1))}.bg-slate-900\/60{background-color:rgb(15 23 42 / 0.6)}.bg-slate-950{--tw-bg-opacity:1;background-color:rgb(2 6 23 / var(--tw-bg-opacity, 1))}.bg-slate-950\/80{background-color:rgb(2 6 23 / 0.8)}.bg-slate-950\/95{background-color:rgb(2 6 23 / 0.95)}.bg-white{--tw-bg-opacity:1;background-color:rgb(255 255 255 / var(--tw-bg-opacity, 1))}.bg-amber-100{--tw-bg-opacity:1;background-color:rgb(254 243 199 / var(--tw-bg-opacity, 1))}.bg-emerald-100{--tw-bg-opacity:1;background-color:rgb(209 250 229 / var(--tw-bg-opacity, 1))}.bg-emerald-50{--tw-bg-opacity:1;background-color:rgb(236 253 245 / var(--tw-bg-opacity, 1))}.bg-purple-100{--tw-bg-opacity:1;background-color:rgb(243 232 255 / var(--tw-bg-opacity, 1))}.bg-sky-100{--tw-bg-opacity:1;background-color:rgb(224 242 254 / var(--tw-bg-opacity, 1))}.bg-sky-500\/20{background-color:rgb(14 165 233 / 0.2)}.bg-emerald-500\/20{background-color:rgb(16 185 129 / 0.2)}.bg-gradient-to-b{background-image:linear-gradient(to bottom, var(--tw-gradient-stops))}.bg-gradient-to-br{background-image:linear-gradient(to bottom right, var(--tw-gradient-stops))}.from-blue-50{--tw-gradient-from:#eff6ff var(--tw-gradient-from-position);--tw-gradient-to:rgb(239 246 255 / 0) var(--tw-gradient-to-position);--tw-gradient-stops:var(--tw-gradient-from), var(--tw-gradient-to)}.from-blue-500{--tw-gradient-from:#3b82f6 var(--tw-gradient-from-position);--tw-gradient-to:rgb(59 130 246 / 0) var(--tw-gradient-to-position);--tw-gradient-stops:var(--tw-gradient-from), var(--tw-gradient-to)}.from-blue-600{--tw-gradient-from:#2563eb var(--tw-gradient-from-position);--tw-gradient-to:rgb(37 99 235 / 0) var(--tw-gradient-to-position);--tw-gradient-stops:var(--tw-gradient-from), var(--tw-gradient-to)}.to-indigo-600{--tw-gradient-to:#4f46e5 var(--tw-gradient-to-position)}.to-indigo-700{--tw-gradient-to:#4338ca var(--tw-gradient-to-position)}.to-white{--tw-gradient-to:#fff var(--tw-gradient-to-position)}.object-contain{object-fit:contain}.p-1{padding:0.25rem}.p-1\.5{padding:0.375rem}.p-2{padding:0.5rem}.p-2\.5{padding:0.625rem}.p-3{padding:0.75rem}.p-3\.5{padding:0.875rem}.p-4{padding:1rem}.p-5{padding:1.25rem}.p-6{padding:1.5rem}.px-2{padding-left:0.5rem;padding-right:0.5rem}.px-2\.5{padding-left:0.625rem;padding-right:0.625rem}.px-3{padding-left:0.75rem;padding-right:0.75rem}.px-3\.5{padding-left:0.875rem;padding-right:0.875rem}.px-4{padding-left:1rem;padding-right:1rem}.px-5{padding-left:1.25rem;padding-right:1.25rem}.py-0\.5{padding-top:0.125rem;padding-bottom:0.125rem}.py-1{padding-top:0.25rem;padding-bottom:0.25rem}.py-1\.5{padding-top:0.375rem;padding-bottom:0.375rem}.py-2{padding-top:0.5rem;padding-bottom:0.5rem}.py-2\.5{padding-top:0.625rem;padding-bottom:0.625rem}.py-3{padding-top:0.75rem;padding-bottom:0.75rem}.pb-2{padding-bottom:0.5rem}.pb-20{padding-bottom:5rem}.pb-3{padding-bottom:0.75rem}.pl-9{padding-left:2.25rem}.pr-4{padding-right:1rem}.pt-1{padding-top:0.25rem}.pt-2{padding-top:0.5rem}.pt-5{padding-top:1.25rem}.text-left{text-align:left}.text-center{text-align:center}.text-right{text-align:right}.font-mono{font-family:ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace}.text-2xl{font-size:1.5rem;line-height:2rem}.text-\[10px\]{font-size:10px}.text-\[11px\]{font-size:11px}.text-base{font-size:1rem;line-height:1.5rem}.text-lg{font-size:1.125rem;line-height:1.75rem}.text-sm{font-size:0.875rem;line-height:1.25rem}.text-xl{font-size:1.25rem;line-height:1.75rem}.text-xs{font-size:0.75rem;line-height:1rem}.font-bold{font-weight:700}.font-extrabold{font-weight:800}.font-medium{font-weight:500}.font-semibold{font-weight:600}.uppercase{text-transform:uppercase}.lowercase{text-transform:lowercase}.leading-none{line-height:1}.leading-relaxed{line-height:1.625}.leading-tight{line-height:1.25}.tracking-tight{letter-spacing:-0.025em}.tracking-wider{letter-spacing:0.05em}.text-amber-300{--tw-text-opacity:1;color:rgb(252 211 77 / var(--tw-text-opacity, 1))}.text-amber-400{--tw-text-opacity:1;color:rgb(251 191 36 / var(--tw-text-opacity, 1))}.text-amber-600{--tw-text-opacity:1;color:rgb(217 119 6 / var(--tw-text-opacity, 1))}.text-amber-700{--tw-text-opacity:1;color:rgb(180 83 9 / var(--tw-text-opacity, 1))}.text-blue-600{--tw-text-opacity:1;color:rgb(37 99 235 / var(--tw-text-opacity, 1))}.text-blue-700{--tw-text-opacity:1;color:rgb(29 78 216 / var(--tw-text-opacity, 1))}.text-emerald-300{--tw-text-opacity:1;color:rgb(110 231 183 / var(--tw-text-opacity, 1))}.text-emerald-600{--tw-text-opacity:1;color:rgb(5 150 105 / var(--tw-text-opacity, 1))}.text-emerald-700{--tw-text-opacity:1;color:rgb(4 120 87 / var(--tw-text-opacity, 1))}.text-indigo-700{--tw-text-opacity:1;color:rgb(67 56 202 / var(--tw-text-opacity, 1))}.text-rose-600{--tw-text-opacity:1;color:rgb(225 29 72 / var(--tw-text-opacity, 1))}.text-sky-300{--tw-text-opacity:1;color:rgb(125 211 252 / var(--tw-text-opacity, 1))}.text-sky-400{--tw-text-opacity:1;color:rgb(56 189 248 / var(--tw-text-opacity, 1))}.text-sky-700{--tw-text-opacity:1;color:rgb(3 105 161 / var(--tw-text-opacity, 1))}.text-slate-100{--tw-text-opacity:1;color:rgb(241 245 249 / var(--tw-text-opacity, 1))}.text-slate-300{--tw-text-opacity:1;color:rgb(203 213 225 / var(--tw-text-opacity, 1))}.text-slate-400{--tw-text-opacity:1;color:rgb(148 163 184 / var(--tw-text-opacity, 1))}.text-slate-500{--tw-text-opacity:1;color:rgb(100 116 139 / var(--tw-text-opacity, 1))}.text-slate-600{--tw-text-opacity:1;color:rgb(71 85 105 / var(--tw-text-opacity, 1))}.text-slate-700{--tw-text-opacity:1;color:rgb(51 65 85 / var(--tw-text-opacity, 1))}.text-slate-800{--tw-text-opacity:1;color:rgb(30 41 59 / var(--tw-text-opacity, 1))}.text-slate-900{--tw-text-opacity:1;color:rgb(15 23 42 / var(--tw-text-opacity, 1))}.text-white{--tw-text-opacity:1;color:rgb(255 255 255 / var(--tw-text-opacity, 1))}.text-amber-800{--tw-text-opacity:1;color:rgb(146 64 14 / var(--tw-text-opacity, 1))}.text-emerald-800{--tw-text-opacity:1;color:rgb(6 95 70 / var(--tw-text-opacity, 1))}.text-purple-800{--tw-text-opacity:1;color:rgb(107 33 168 / var(--tw-text-opacity, 1))}.text-sky-800{--tw-text-opacity:1;color:rgb(7 89 133 / var(--tw-text-opacity, 1))}.underline{-webkit-text-decoration-line:underline;text-decoration-line:underline}.opacity-0{opacity:0}.shadow{--tw-shadow:0 1px 3px 0 rgb(0 0 0 / 0.1), 0 1px 2px -1px rgb(0 0 0 / 0.1);--tw-shadow-colored:0 1px 3px 0 var(--tw-shadow-color), 0 1px 2px -1px var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.shadow-2xl{--tw-shadow:0 25px 50px -12px rgb(0 0 0 / 0.25);--tw-shadow-colored:0 25px 50px -12px var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.shadow-inner{--tw-shadow:inset 0 2px 4px 0 rgb(0 0 0 / 0.05);--tw-shadow-colored:inset 0 2px 4px 0 var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.shadow-lg{--tw-shadow:0 10px 15px -3px rgb(0 0 0 / 0.1), 0 4px 6px -4px rgb(0 0 0 / 0.1);--tw-shadow-colored:0 10px 15px -3px var(--tw-shadow-color), 0 4px 6px -4px var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.shadow-md{--tw-shadow:0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);--tw-shadow-colored:0 4px 6px -1px var(--tw-shadow-color), 0 2px 4px -2px var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.shadow-sm{--tw-shadow:0 1px 2px 0 rgb(0 0 0 / 0.05);--tw-shadow-colored:0 1px 2px 0 var(--tw-shadow-color);box-shadow:var(--tw-ring-offset-shadow, 0 0 #0000), var(--tw-ring-shadow, 0 0 #0000), var(--tw-shadow)}.outline-none{outline:2px solid transparent;outline-offset:2px}.backdrop-blur-sm{--tw-backdrop-blur:blur(4px);-webkit-backdrop-filter:var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia);backdrop-filter:var(--tw-backdrop-blur) var(--tw-backdrop-brightness) var(--tw-backdrop-contrast) var(--tw-backdrop-grayscale) var(--tw-backdrop-hue-rotate) var(--tw-backdrop-invert) var(--tw-backdrop-opacity) var(--tw-backdrop-saturate) var(--tw-backdrop-sepia)}.transition{transition-property:color, background-color, border-color, fill, stroke, opacity, box-shadow, transform, filter, -webkit-text-decoration-color, -webkit-backdrop-filter;transition-property:color, background-color, border-color, text-decoration-color, fill, stroke, opacity, box-shadow, transform, filter, backdrop-filter;transition-property:color, background-color, border-color, text-decoration-color, fill, stroke, opacity, box-shadow, transform, filter, backdrop-filter, -webkit-text-decoration-color, -webkit-backdrop-filter;transition-timing-function:cubic-bezier(0.4, 0, 0.2, 1);transition-duration:150ms}.transition-all{transition-property:all;transition-timing-function:cubic-bezier(0.4, 0, 0.2, 1);transition-duration:150ms}.duration-300{transition-duration:300ms}.hover\:bg-blue-700:hover{--tw-bg-opacity:1;background-color:rgb(29 78 216 / var(--tw-bg-opacity, 1))}.hover\:bg-emerald-500:hover{--tw-bg-opacity:1;background-color:rgb(16 185 129 / var(--tw-bg-opacity, 1))}.hover\:bg-emerald-700:hover{--tw-bg-opacity:1;background-color:rgb(4 120 87 / var(--tw-bg-opacity, 1))}.hover\:bg-indigo-700:hover{--tw-bg-opacity:1;background-color:rgb(67 56 202 / var(--tw-bg-opacity, 1))}.hover\:bg-rose-600:hover{--tw-bg-opacity:1;background-color:rgb(225 29 72 / var(--tw-bg-opacity, 1))}.hover\:bg-sky-500:hover{--tw-bg-opacity:1;background-color:rgb(14 165 233 / var(--tw-bg-opacity, 1))}.hover\:bg-sky-700:hover{--tw-bg-opacity:1;background-color:rgb(3 105 161 / var(--tw-bg-opacity, 1))}.hover\:bg-slate-200:hover{--tw-bg-opacity:1;background-color:rgb(226 232 240 / var(--tw-bg-opacity, 1))}.hover\:bg-slate-300:hover{--tw-bg-opacity:1;background-color:rgb(203 213 225 / var(--tw-bg-opacity, 1))}.hover\:bg-slate-50:hover{--tw-bg-opacity:1;background-color:rgb(248 250 252 / var(--tw-bg-opacity, 1))}.hover\:bg-slate-700:hover{--tw-bg-opacity:1;background-color:rgb(51 65 85 / var(--tw-bg-opacity, 1))}.hover\:bg-slate-900:hover{--tw-bg-opacity:1;background-color:rgb(15 23 42 / var(--tw-bg-opacity, 1))}.hover\:bg-emerald-100:hover{--tw-bg-opacity:1;background-color:rgb(209 250 229 / var(--tw-bg-opacity, 1))}.hover\:bg-indigo-100:hover{--tw-bg-opacity:1;background-color:rgb(224 231 255 / var(--tw-bg-opacity, 1))}.hover\:bg-rose-100:hover{--tw-bg-opacity:1;background-color:rgb(255 228 230 / var(--tw-bg-opacity, 1))}.hover\:text-slate-700:hover{--tw-text-opacity:1;color:rgb(51 65 85 / var(--tw-text-opacity, 1))}.hover\:text-white:hover{--tw-text-opacity:1;color:rgb(255 255 255 / var(--tw-text-opacity, 1))}.hover\:underline:hover{-webkit-text-decoration-line:underline;text-decoration-line:underline}.focus\:border-blue-500:focus{--tw-border-opacity:1;border-color:rgb(59 130 246 / var(--tw-border-opacity, 1))}.focus\:ring-2:focus{--tw-ring-offset-shadow:var(--tw-ring-inset) 0 0 0 var(--tw-ring-offset-width) var(--tw-ring-offset-color);--tw-ring-shadow:var(--tw-ring-inset) 0 0 0 calc(2px + var(--tw-ring-offset-width)) var(--tw-ring-color);box-shadow:var(--tw-ring-offset-shadow), var(--tw-ring-shadow), var(--tw-shadow, 0 0 #0000)}.focus\:ring-blue-500:focus{--tw-ring-opacity:1;--tw-ring-color:rgb(59 130 246 / var(--tw-ring-opacity, 1))}@media (min-width: 640px){.sm\:col-span-2{grid-column:span 2 / span 2}.sm\:col-span-3{grid-column:span 3 / span 3}.sm\:col-span-4{grid-column:span 4 / span 4}.sm\:col-span-6{grid-column:span 6 / span 6}.sm\:col-span-8{grid-column:span 8 / span 8}.sm\:inline{display:inline}.sm\:max-w-\[210px\]{max-width:210px}.sm\:grid-cols-12{grid-template-columns:repeat(12, minmax(0, 1fr))}.sm\:grid-cols-2{grid-template-columns:repeat(2, minmax(0, 1fr))}.sm\:grid-cols-3{grid-template-columns:repeat(3, minmax(0, 1fr))}.sm\:flex-row{flex-direction:row}.sm\:items-center{align-items:center}.sm\:gap-2{gap:0.5rem}.sm\:p-8{padding:2rem}.sm\:px-3{padding-left:0.75rem;padding-right:0.75rem}.sm\:text-2xl{font-size:1.5rem;line-height:2rem}.sm\:text-base{font-size:1rem;line-height:1.5rem}.sm\:text-sm{font-size:0.875rem;line-height:1.25rem}.sm\:text-xs{font-size:0.75rem;line-height:1rem}}@media (min-width: 768px){.md\:bottom-5{bottom:1.25rem}.md\:inline{display:inline}.md\:flex-row{flex-direction:row}.md\:pb-6{padding-bottom:1.5rem}.md\:text-lg{font-size:1.125rem;line-height:1.75rem}}@media (min-width: 1024px){.lg\:col-span-2{grid-column:span 2 / span 2}.lg\:flex{display:flex}.lg\:hidden{display:none}.lg\:grid-cols-2{grid-template-columns:repeat(2, minmax(0, 1fr))}.lg\:grid-cols-3{grid-template-columns:repeat(3, minmax(0, 1fr))}.lg\:grid-cols-4{grid-template-columns:repeat(4, minmax(0, 1fr))}}</style></head>
<body class="text-slate-800 pb-20 md:pb-6">

  <!-- LOGIN SCREEN OVERLAY -->
  <div id="loginOverlay" class="fixed inset-0 bg-slate-950/95 backdrop-blur-sm z-50 flex items-center justify-center p-4 hidden">
    <div class="bg-white rounded-2xl max-w-md w-full p-6 sm:p-8 shadow-2xl space-y-5 border border-slate-200">
      <div class="text-center space-y-2">
        <div class="w-14 h-14 mx-auto rounded-2xl bg-gradient-to-br from-blue-600 to-indigo-700 text-white flex items-center justify-center font-bold text-2xl shadow-lg">
          QNC
        </div>
        <h2 class="text-xl font-bold text-slate-900">ĐĂNG NHẬP KHO QNC</h2>
        <p class="text-xs text-slate-500">Công ty Tin học QNC • Phường Nghĩa Lộ, Quảng Ngãi</p>
      </div>

      <form onsubmit="handleLogin(event)" class="space-y-4">
        <div>
          <label class="block text-xs font-bold text-slate-700 uppercase mb-1">Tên đăng nhập (Username)</label>
          <input type="text" id="loginUsername" required="" autocomplete="username" placeholder="Nhập tài khoản (VD: admin, kho, kythuat)" class="w-full px-3.5 py-2.5 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-blue-500 outline-none">
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 uppercase mb-1">Mật khẩu (Password)</label>
          <input type="password" id="loginPassword" required="" autocomplete="current-password" placeholder="••••••••" class="w-full px-3.5 py-2.5 border border-slate-300 rounded-xl text-sm focus:ring-2 focus:ring-blue-500 outline-none">
        </div>
        <div class="flex items-center justify-between text-xs">
          <span class="text-slate-500">🔒 Tự động khóa phiên khi thoát trình duyệt</span>
          <button type="button" onclick="toggleQuickAccounts()" class="text-blue-600 hover:underline font-medium">Tài khoản mặc định</button>
        </div>

        <div id="quickAccountsBox" class="hidden bg-slate-50 p-3 rounded-xl border border-slate-200 text-xs space-y-1.5 text-slate-600">
          <div class="font-bold text-slate-700">Danh sách tài khoản khởi tạo:</div>
          <div class="flex justify-between"><span>👑 Quản trị (Toàn quyền):</span> <code class="font-mono font-bold text-blue-700">admin / qnc2026</code></div>
          <div class="flex justify-between"><span>📦 Thủ kho (Nhập/Xuất):</span> <code class="font-mono font-bold text-emerald-700">kho / 123456</code></div>
          <div class="flex justify-between"><span>🛠️ Kỹ thuật (Xem/Xuất):</span> <code class="font-mono font-bold text-indigo-700">kythuat / 123456</code></div>
        </div>

        <div id="loginCloudSyncNote" class="hidden text-[11px] text-sky-700 bg-sky-50 border border-sky-200 p-2 rounded-lg text-center"></div>
        <div id="loginErrorMsg" class="hidden text-xs text-rose-600 bg-rose-50 border border-rose-200 p-2.5 rounded-lg font-medium text-center"></div>

        <button type="submit" class="w-full py-3 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-xl text-sm shadow-md transition">
          🔐 Đăng Nhập Hệ Thống
        </button>
      </form>
    </div>
  </div>

  <!-- APP SHELL (Hidden until logged in) -->
  <div id="appShell" class="">
    <!-- Top Navbar -->
    <header class="bg-slate-900 text-white sticky top-0 z-30 shadow-md">
      <div class="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between gap-2">
        <div class="flex items-center gap-2.5">
          <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-blue-500 to-indigo-600 flex items-center justify-center font-bold text-lg shadow-inner shrink-0">
            QNC
          </div>
          <div>
            <div class="flex items-center gap-2">
              <h1 class="font-bold text-sm sm:text-base md:text-lg leading-tight tracking-tight">QNC WAREHOUSE</h1>
              <span id="cloudStatusBadge" onclick="switchTab('sync')" class="cursor-pointer text-[10px] sm:text-xs px-2 py-0.5 rounded-full font-medium border bg-emerald-500/20 text-emerald-300 border-emerald-500/40">🟢 Cloud Đã Đồng Bộ</span>
            </div>
            <p class="text-[11px] text-slate-400">
              Xin chào, <b id="currentUserDisplay" class="text-white">Quản trị QNC</b> (<span id="currentRoleDisplay" class="text-sky-300">Quản trị viên</span>)
            </p>
          </div>
        </div>

        <!-- Desktop Navigation -->
        <nav class="hidden lg:flex items-center gap-1 bg-slate-800/80 p-1 rounded-xl">
          <button onclick="switchTab('inventory')" id="nav-inventory" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium transition text-slate-300">📦 Tồn Kho (<span id="badgeCount">52</span>)</button>
          <button onclick="switchTab('inbound')" id="nav-inbound" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition" style="display: inline-block;">📥 Nhập Kho</button>
          <button onclick="switchTab('outbound')" id="nav-outbound" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">📤 Xuất Bán / KT</button>
          <button onclick="switchTab('history')" id="nav-history" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium text-slate-300 hover:text-white transition">🕒 Lịch Sử</button>
          <button onclick="switchTab('sync')" id="nav-sync" class="nav-btn px-3 py-2 rounded-lg text-sm font-medium hover:text-white transition bg-blue-600 text-white">☁️ Cloud &amp; User</button>
        </nav>

        <!-- Action Buttons -->
        <div class="flex items-center gap-1.5 sm:gap-2">
          <button onclick="pullFromCloud(true)" id="btnPullCloud" class="bg-sky-600 hover:bg-sky-500 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Tải dữ liệu mới nhất từ Google Sheets">
            <span>🔄</span><span class="hidden sm:inline">Làm mới</span>
          </button>
          <button onclick="exportBotExcel()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Xuất chuẩn kho_hang.xlsx">
            <span>⬇️</span><span class="hidden sm:inline">Xuất .xlsx</span>
          </button>
          <button onclick="logoutUser()" class="bg-rose-600/90 hover:bg-rose-600 text-white px-2.5 sm:px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold flex items-center gap-1 shadow transition" title="Đăng xuất tài khoản">
            <span>🚪</span><span class="hidden md:inline">Thoát</span>
          </button>
        </div>
      </div>
    </header>

    <!-- Mobile Bottom Navigation -->
    <nav class="lg:hidden fixed bottom-0 left-0 right-0 bg-white border-t border-slate-200 z-30 flex justify-around py-1.5 shadow-lg">
      <button onclick="switchTab('inventory')" id="mnav-inventory" class="mnav-btn flex flex-col items-center p-1 text-[11px] text-slate-500">
        <span class="text-lg">📦</span><span>Tồn Kho</span>
      </button>
      <button onclick="switchTab('inbound')" id="mnav-inbound" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]" style="display: flex;">
        <span class="text-lg">📥</span><span>Nhập Kho</span>
      </button>
      <button onclick="switchTab('outbound')" id="mnav-outbound" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">📤</span><span>Xuất Bán</span>
      </button>
      <button onclick="switchTab('history')" id="mnav-history" class="mnav-btn flex flex-col items-center p-1 text-slate-500 text-[11px]">
        <span class="text-lg">🕒</span><span>Lịch Sử</span>
      </button>
      <button onclick="switchTab('sync')" id="mnav-sync" class="mnav-btn flex flex-col items-center p-1 text-[11px] text-blue-600 font-semibold">
        <span class="text-lg">☁️</span><span>Cloud/User</span>
      </button>
    </nav>

    <!-- Main Container -->
    <main class="max-w-7xl mx-auto px-4 pt-5">

      <!-- KPI Summary Bar -->
      <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-5">
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Tổng mặt hàng</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalSkus" class="text-2xl font-bold text-slate-800">52</span>
            <span id="kpiTotalGroups" class="text-xs text-blue-600 font-medium bg-blue-50 px-2 py-0.5 rounded-full">35 nhóm MaSP</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Tổng số lượng tồn</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalQty" class="text-2xl font-bold text-slate-800">56</span>
            <span class="text-xs text-slate-500">Đơn vị tính</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Giá trị kho (giá bán)</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiTotalValue" class="text-lg sm:text-2xl font-bold text-emerald-600">123.146.000 đ</span>
          </div>
        </div>
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80">
          <div class="text-xs font-medium text-slate-500 uppercase">Sắp hết / Hết (≤ 1)</div>
          <div class="mt-1 flex items-baseline justify-between">
            <span id="kpiLowStock" class="text-2xl font-bold text-amber-600">49</span>
            <button onclick="filterLowStock()" class="text-xs text-amber-700 underline font-medium">Xem ngay</button>
          </div>
        </div>
      </div>

      <!-- TAB 1: TỒN KHO -->
      <section id="tab-inventory" class="tab-section space-y-4 hidden">
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80 flex flex-col md:flex-row gap-3 justify-between">
          <div class="flex flex-1 gap-2">
            <div class="relative flex-1">
              <input type="text" id="searchInput" oninput="renderInventory()" placeholder="Tìm theo MaSP (CAMERA, RAM, SSD...) hoặc Tên sản phẩm..." class="w-full pl-9 pr-4 py-2.5 bg-slate-50 border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none">
              <span class="absolute left-3 top-2.5 text-slate-400">🔍</span>
            </div>
            <select id="groupFilter" onchange="renderInventory()" class="bg-slate-50 border border-slate-300 rounded-lg px-3 py-2.5 text-sm font-medium text-slate-700 outline-none focus:ring-2 focus:ring-blue-500 max-w-[150px] sm:max-w-[210px]"><option value="">Tất cả MaSP (35)</option><option value="BKAV">BKAV</option><option value="CAMERA">CAMERA</option><option value="CAPHDMI3M">CAPHDMI3M</option><option value="CAPHDMI5M">CAPHDMI5M</option><option value="CAPMANG">CAPMANG</option><option value="CAPMAYIN">CAPMAYIN</option><option value="CASE">CASE</option><option value="CHUOTCODAY">CHUOTCODAY</option><option value="CHUOTKODAY">CHUOTKODAY</option><option value="CPU">CPU</option><option value="CUMDRUM">CUMDRUM</option><option value="DRUMMAYIN">DRUMMAYIN</option><option value="FAN">FAN</option><option value="GATMAYIN">GATMAYIN</option><option value="GIAYIN">GIAYIN</option><option value="HOPMUCCOQUAN">HOPMUCCOQUAN</option><option value="HOPMUCMAYIN2">HOPMUCMAYIN2</option><option value="HUB">HUB</option><option value="HUBUSSB">HUBUSSB</option><option value="IN2900">IN2900</option><option value="LAPTOPCU">LAPTOPCU</option><option value="LOEPMAYIN">LOEPMAYIN</option><option value="LOSAYMAYIN">LOSAYMAYIN</option><option value="LOTCHUOT">LOTCHUOT</option><option value="MAIN">MAIN</option><option value="MANHINH">MANHINH</option><option value="MANHINH22IN">MANHINH22IN</option><option value="PHIMLOGITECH">PHIMLOGITECH</option><option value="PINLAPTOP">PINLAPTOP</option><option value="RAM">RAM</option><option value="SACMUC">SACMUC</option><option value="SSD">SSD</option><option value="SWITCH">SWITCH</option><option value="TRUCTU">TRUCTU</option><option value="WIFI">WIFI</option></select>
          </div>
          <div class="flex flex-wrap gap-2 justify-end">
            <button onclick="toggleLowStockFilter()" id="btnLowFilter" class="px-3 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50 transition">
              ⚠️ Tồn thấp (≤1)
            </button>
            <label id="btnImportExcelWrap" class="cursor-pointer bg-slate-100 hover:bg-slate-200 text-slate-700 px-3 py-2 rounded-lg text-sm font-medium flex items-center gap-1 border border-slate-300 transition" style="display: flex;">
              <span>📂 Nạp Excel</span>
              <input type="file" id="importExcelInput" accept=".xlsx,.xls" class="hidden" onchange="handleImportExcel(event)">
            </label>
            <button id="btnAddProduct" onclick="openAddProductModal()" class="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg text-sm font-semibold shadow-sm transition flex items-center gap-1" style="display: flex;">
              <span>+ Thêm Mã Mới</span>
            </button>
          </div>
        </div>

        <!-- Inventory Table -->
        <div class="bg-white rounded-xl shadow-sm border border-slate-200/80 overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-left border-collapse">
              <thead>
                <tr class="bg-slate-800 text-white text-xs uppercase tracking-wider">
                  <th class="py-3 px-3 font-semibold w-10 text-center">#</th>
                  <th class="py-3 px-3 font-semibold">MaSP</th>
                  <th class="py-3 px-3 font-semibold min-w-[240px]">TenSP (Tên Linh Kiện / Thiết Bị)</th>
                  <th class="py-3 px-3 font-semibold text-center">TonKho</th>
                  <th class="py-3 px-3 font-semibold text-right">GiaBan (VNĐ)</th>
                  <th class="py-3 px-3 font-semibold text-center">DonVi</th>
                  <th class="py-3 px-3 font-semibold min-w-[150px]">GhiChu</th>
                  <th class="py-3 px-3 font-semibold text-center">Thao tác</th>
                </tr>
              </thead>
              <tbody id="inventoryTableBody" class="divide-y divide-slate-200 text-sm"><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">1</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">BKAV</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Phần mềm diệt virus BKAV Pro 1PC</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">250.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Thẻ</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(0)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(0)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(0)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">2</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAMERA</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Camera Dahua IP xoay 360 độ 2MP ngoài trời</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800">2</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">25.000.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Kệ A1 - Bảo hành 24T</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(1)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(1)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(1)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">3</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAMERA</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Camera IP IMOU 4G IIPC-K7FP-3H0TE, 3MP, full color, quay 355°, đèn cảnh báo</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.350.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(2)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(2)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(2)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">4</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAMERA</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Camera Imou</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.100.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(3)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(3)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(3)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">5</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAMERA</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Camera quan sát IMOU IPC F52FP</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(4)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(4)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(4)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">6</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAPHDMI3M</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cáp HDMI 3m</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">150.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(5)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(5)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(5)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">7</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAPHDMI5M</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cáp HDMI 5m</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(6)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(6)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(6)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">8</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAPMANG</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Dây cáp mạng Cat6 (Thùng 305m)</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">11.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Mét</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Kho tầng 1</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(7)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(7)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(7)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">9</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAPMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cáp máy USB in 1,5m</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">90.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(8)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(8)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(8)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">10</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CAPMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cáp máy USB in 3m</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">150.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(9)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(9)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(9)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">11</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CASE</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Case XIGMATEK MYX AIR 3F</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">750.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(10)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(10)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(10)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">12</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CASE</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Vỏ thùng máy tính VSP 2896</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">250.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(11)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(11)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(11)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">13</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CHUOTCODAY</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Chuột có dây Logitech B100</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">130.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(12)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(12)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(12)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">14</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CHUOTKODAY</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Chuột không dây Logitech B175</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">220.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(13)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(13)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(13)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">15</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CHUOTKODAY</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Chuột Không Dây DAREU LM135G</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(14)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(14)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(14)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">16</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CPU</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">CPU INTEL CORE I5 14600KF</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">5.650.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(15)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(15)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(15)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">17</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CPU</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">CPU i3 14100 tray new</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">3.300.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(16)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(16)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(16)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">18</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">CUMDRUM</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cụm drum</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">550.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(17)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(17)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(17)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">19</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">DRUMMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Thay drum</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">180.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Thanh</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(18)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(18)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(18)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">20</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">FAN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">FAN CPU Gen 12 Socket 1700</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">230.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(19)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(19)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(19)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">21</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">GATMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Thay gat</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">150.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Thanh</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(20)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(20)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(20)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">22</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">GIAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">giấy in nhiệt K57 x 38 ( thùng 100 cuộn)</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">450.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Thùng</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(21)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(21)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(21)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">23</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HOPMUCCOQUAN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hộp mực máy in bán cơ quan</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">600.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Hộp</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(22)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(22)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(22)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">24</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HOPMUCMAYIN2</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hộp mực máy in bán khách lẻ</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">400.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Hộp</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(23)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(23)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(23)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">25</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HUB</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hub 5 cổng 100MB</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">250.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(24)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(24)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(24)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">26</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HUB</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hub 5 cổng 1GB</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">385.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(25)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(25)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(25)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">27</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HUB</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hub 8 cổng 100MB</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">300.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(26)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(26)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(26)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">28</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HUB</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Hub 8 cổng 1GB</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">425.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(27)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(27)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(27)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">29</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">HUBUSSB</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Bộ chia 4 cổng USB 2.0 Ugreen 20277 màu đen</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">220.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(28)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(28)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(28)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">30</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">IN2900</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Máy in Canon LBP 2900</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">4.200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Đang về hàng</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(29)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(29)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(29)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">31</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">LAPTOPCU</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Dell 7290 i5 8th/8/128/HD 12.5inch</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800">3</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">4.200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Tặng kèm chuột, lót chuột, túi xách</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(30)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(30)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(30)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">32</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">LAPTOPCU</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Dell latitude 5320 i5/8/256 13.3inch</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800">2</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">5.600.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Tặng kèm chuột, lót chuột, túi xách</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(31)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(31)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(31)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">33</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">LOEPMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Cụm Lô ép máy in</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">280.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(32)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(32)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(32)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">34</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">LOSAYMAYIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Lô sấy máy in</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(33)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(33)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(33)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">35</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">LOTCHUOT</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Lót chuột may viền (KT: 20*25)</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">45.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(34)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(34)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(34)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">36</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MAIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">MAIN ASUS PRIME H610M K DDR4</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.740.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(35)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(35)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(35)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">37</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MAIN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Mainboard Asus B760M-A</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.850.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(36)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(36)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(36)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">38</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MANHINH</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Màn hình LCD Dahua DHI-LM24-B221, 23.8 inch</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.200.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(37)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(37)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(37)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">39</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MANHINH</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Màn hình LCD ASUS 25inch VG259Q5A FHD IPS 200Hz HDMI, DP</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.900.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(38)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(38)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(38)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">40</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MANHINH</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Màn hình Dell E2225HM (21.5" - FHD - 100Hz- 5ms (VGA-HDMI-DP)</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.450.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(39)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(39)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(39)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">41</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">MANHINH22IN</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Màn hình 22 in</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.000.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(40)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(40)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(40)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">42</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">PHIMLOGITECH</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Bàn phím Logitech K120</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">250.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(41)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(41)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(41)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">43</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">PINLAPTOP</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Pin laptop Hp Pavilion HT03XL ZIN</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">485.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(42)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(42)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(42)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">44</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">RAM</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">DDR4 8GB</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.450.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(43)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(43)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(43)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">45</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">RAM</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Bộ nhớ RAM OCPC SUPPER CLOCK 8GB/3200MHz DDR4 (tản nhiệt)</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.650.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(44)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(44)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(44)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">46</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">SACMUC</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Sạc mực</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">100.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Bình</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(45)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(45)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(45)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">47</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">SSD</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Ổ cứng 240 Lexar N100</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.750.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(46)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(46)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(46)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">48</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">SSD</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Ổ cứng SSD 512GB NVMe ADATA</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">2.500.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">Tủ kính 2 - Bảo hành 36T</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(47)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(47)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(47)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">49</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">SSD</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Ổ cứng SSD HIKSEMI (2.5inchSATA3) dung lượng 512GB P/N:HS-SSD-WAVE(S) 512G</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">1.900.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(48)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(48)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(48)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">50</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">SWITCH</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Switch MERCUSYS 6 cổng 10/100Mbps (4 cổng PoE+) MS106LP</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">480.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(49)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(49)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(49)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">51</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">TRUCTU</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Trục từ máy in</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">150.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(50)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(50)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(50)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr><tr class="hover:bg-slate-50 transition">
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">52</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">WIFI</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">Thiết bị thu phát wifi Ruijie RG-EW1200</td>
          <td class="py-2.5 px-3 text-center"><span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">1</span></td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">625.000</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">Cái</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">—</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            <button onclick="quickInbound(51)" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>
            <button onclick="quickOutbound(51)" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            <button onclick="openEditProductModal(51)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>
          </td>
        </tr></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- TAB 2: NHẬP KHO -->
      <section id="tab-inbound" class="tab-section hidden">
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-5">
          <div class="lg:col-span-2 bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
            <div class="flex items-center justify-between border-b pb-3">
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">📥 Lập Phiếu Nhập Kho Linh Kiện</h2>
              <span class="text-xs bg-blue-50 text-blue-700 font-semibold px-2.5 py-1 rounded-md" id="inboundVoucherCode">PN-20261202-01</span>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Nhà cung cấp / Nguồn nhập</label>
                <input type="text" id="inSupplier" placeholder="VD: Viễn Sơn, Thủy Linh, Dahua VN..." class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Người nhận / Thủ kho</label>
                <input type="text" id="inStaff" value="Kho QNC" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-slate-50">
              </div>
            </div>

            <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-3">
              <div class="flex items-center justify-between">
                <span class="text-xs font-bold uppercase text-slate-600">Thêm mặt hàng vào phiếu nhập</span>
                <button onclick="openAddProductModal()" class="text-xs text-blue-600 font-semibold hover:underline">+ Tạo mã sản phẩm mới</button>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-6">
                  <select id="inProductSelect" onchange="onSelectInboundProduct()" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm"><option value="0">[BKAV] Phần mềm diệt virus BKAV Pro 1PC (Tồn: 1 Thẻ)</option><option value="1">[CAMERA] Camera Dahua IP xoay 360 độ 2MP ngoài trời (Tồn: 2 Cái)</option><option value="2">[CAMERA] Camera IP IMOU 4G IIPC-K7FP-3H0TE, 3MP, full color, quay 355°, đèn cảnh báo (Tồn: 1 Cái)</option><option value="3">[CAMERA] Camera Imou (Tồn: 1 Cái)</option><option value="4">[CAMERA] Camera quan sát IMOU IPC F52FP (Tồn: 1 Cái)</option><option value="5">[CAPHDMI3M] Cáp HDMI 3m (Tồn: 1 Cái)</option><option value="6">[CAPHDMI5M] Cáp HDMI 5m (Tồn: 1 Cái)</option><option value="7">[CAPMANG] Dây cáp mạng Cat6 (Thùng 305m) (Tồn: 1 Mét)</option><option value="8">[CAPMAYIN] Cáp máy USB in 1,5m (Tồn: 1 Cái)</option><option value="9">[CAPMAYIN] Cáp máy USB in 3m (Tồn: 1 Cái)</option><option value="10">[CASE] Case XIGMATEK MYX AIR 3F (Tồn: 1 Cái)</option><option value="11">[CASE] Vỏ thùng máy tính VSP 2896 (Tồn: 1 Cái)</option><option value="12">[CHUOTCODAY] Chuột có dây Logitech B100 (Tồn: 1 Cái)</option><option value="13">[CHUOTKODAY] Chuột không dây Logitech B175 (Tồn: 1 Cái)</option><option value="14">[CHUOTKODAY] Chuột Không Dây DAREU LM135G (Tồn: 1 Cái)</option><option value="15">[CPU] CPU INTEL CORE I5 14600KF (Tồn: 1 Cái)</option><option value="16">[CPU] CPU i3 14100 tray new (Tồn: 1 Cái)</option><option value="17">[CUMDRUM] Cụm drum (Tồn: 1 Cái)</option><option value="18">[DRUMMAYIN] Thay drum (Tồn: 1 Thanh)</option><option value="19">[FAN] FAN CPU Gen 12 Socket 1700 (Tồn: 1 Cái)</option><option value="20">[GATMAYIN] Thay gat (Tồn: 1 Thanh)</option><option value="21">[GIAYIN] giấy in nhiệt K57 x 38 ( thùng 100 cuộn) (Tồn: 1 Thùng)</option><option value="22">[HOPMUCCOQUAN] Hộp mực máy in bán cơ quan (Tồn: 1 Hộp)</option><option value="23">[HOPMUCMAYIN2] Hộp mực máy in bán khách lẻ (Tồn: 1 Hộp)</option><option value="24">[HUB] Hub 5 cổng 100MB (Tồn: 1 Cái)</option><option value="25">[HUB] Hub 5 cổng 1GB (Tồn: 1 Cái)</option><option value="26">[HUB] Hub 8 cổng 100MB (Tồn: 1 Cái)</option><option value="27">[HUB] Hub 8 cổng 1GB (Tồn: 1 Cái)</option><option value="28">[HUBUSSB] Bộ chia 4 cổng USB 2.0 Ugreen 20277 màu đen (Tồn: 1 Cái)</option><option value="29">[IN2900] Máy in Canon LBP 2900 (Tồn: 1 Cái)</option><option value="30">[LAPTOPCU] Dell 7290 i5 8th/8/128/HD 12.5inch (Tồn: 3 Cái)</option><option value="31">[LAPTOPCU] Dell latitude 5320 i5/8/256 13.3inch (Tồn: 2 Cái)</option><option value="32">[LOEPMAYIN] Cụm Lô ép máy in (Tồn: 1 Cái)</option><option value="33">[LOSAYMAYIN] Lô sấy máy in (Tồn: 1 Cái)</option><option value="34">[LOTCHUOT] Lót chuột may viền (KT: 20*25) (Tồn: 1 Cái)</option><option value="35">[MAIN] MAIN ASUS PRIME H610M K DDR4 (Tồn: 1 Cái)</option><option value="36">[MAIN] Mainboard Asus B760M-A (Tồn: 1 Cái)</option><option value="37">[MANHINH] Màn hình LCD Dahua DHI-LM24-B221, 23.8 inch (Tồn: 1 Cái)</option><option value="38">[MANHINH] Màn hình LCD ASUS 25inch VG259Q5A FHD IPS 200Hz HDMI, DP (Tồn: 1 Cái)</option><option value="39">[MANHINH] Màn hình Dell E2225HM (21.5" - FHD - 100Hz- 5ms (VGA-HDMI-DP) (Tồn: 1 Cái)</option><option value="40">[MANHINH22IN] Màn hình 22 in (Tồn: 1 Cái)</option><option value="41">[PHIMLOGITECH] Bàn phím Logitech K120 (Tồn: 1 Cái)</option><option value="42">[PINLAPTOP] Pin laptop Hp Pavilion HT03XL ZIN (Tồn: 1 Cái)</option><option value="43">[RAM] DDR4 8GB (Tồn: 1 Cái)</option><option value="44">[RAM] Bộ nhớ RAM OCPC SUPPER CLOCK 8GB/3200MHz DDR4 (tản nhiệt) (Tồn: 1 Cái)</option><option value="45">[SACMUC] Sạc mực (Tồn: 1 Bình)</option><option value="46">[SSD] Ổ cứng 240 Lexar N100 (Tồn: 1 Cái)</option><option value="47">[SSD] Ổ cứng SSD 512GB NVMe ADATA (Tồn: 1 Cái)</option><option value="48">[SSD] Ổ cứng SSD HIKSEMI (2.5inchSATA3) dung lượng 512GB P/N:HS-SSD-WAVE(S) 512G (Tồn: 1 Cái)</option><option value="49">[SWITCH] Switch MERCUSYS 6 cổng 10/100Mbps (4 cổng PoE+) MS106LP (Tồn: 1 Cái)</option><option value="50">[TRUCTU] Trục từ máy in (Tồn: 1 Cái)</option><option value="51">[WIFI] Thiết bị thu phát wifi Ruijie RG-EW1200 (Tồn: 1 Cái)</option></select>
                </div>
                <div class="sm:col-span-2">
                  <input type="number" id="inQty" value="1" min="1" placeholder="SL" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm text-center font-semibold">
                </div>
                <div class="sm:col-span-4">
                  <input type="number" id="inCostPrice" placeholder="Giá nhập (tuỳ chọn)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                </div>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-8">
                  <input type="text" id="inNoteUpdate" placeholder="Cập nhật GhiChu (VD: Kệ A2 - Bảo hành 36T, Serial...)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                </div>
                <div class="sm:col-span-4">
                  <button onclick="addToInboundCart()" class="w-full bg-blue-600 hover:bg-blue-700 text-white font-semibold py-2 px-3 rounded-lg text-sm transition">
                    + Thêm vào phiếu
                  </button>
                </div>
              </div>
            </div>

            <div class="overflow-x-auto border rounded-lg">
              <table class="w-full text-left text-sm">
                <thead class="bg-slate-100 text-slate-600 text-xs uppercase">
                  <tr>
                    <th class="p-2.5">MaSP</th>
                    <th class="p-2.5">Tên sản phẩm</th>
                    <th class="p-2.5 text-center">SL Nhập</th>
                    <th class="p-2.5 text-right">Đơn giá nhập</th>
                    <th class="p-2.5">Ghi chú mới</th>
                    <th class="p-2.5 text-center">Xóa</th>
                  </tr>
                </thead>
                <tbody id="inboundCartBody" class="divide-y">
                  <tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có linh kiện nào trong phiếu nhập</td></tr>
                </tbody>
              </table>
            </div>

            <div class="flex justify-end gap-2 pt-2">
              <button onclick="clearInboundCart()" class="px-4 py-2 border border-slate-300 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-50">Làm mới</button>
              <button onclick="submitInboundVoucher()" class="px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-sm font-bold shadow">
                ✅ Xác Nhận Nhập Kho &amp; Đồng Bộ
              </button>
            </div>
          </div>

          <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3 h-fit">
            <h3 class="font-bold text-slate-800 text-base">☁️ Tự động đồng bộ Cloud &amp; Bot</h3>
            <p class="text-xs text-slate-600 leading-relaxed">
              Mọi phiếu nhập kho đều tự động ghi nhận tài khoản người thực hiện và đồng bộ ngay lên Google Sheets QNC.
            </p>
          </div>
        </div>
      </section>

      <!-- TAB 3: XUẤT BÁN / GIAO KỸ THUẬT -->
      <section id="tab-outbound" class="tab-section hidden">
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-5">
          <div class="lg:col-span-2 bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
            <div class="flex items-center justify-between border-b pb-3">
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">📤 Lập Phiếu Xuất Bán / Giao Kỹ Thuật</h2>
              <span class="text-xs bg-indigo-50 text-indigo-700 font-semibold px-2.5 py-1 rounded-md" id="outboundVoucherCode">PX-20261202-01</span>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Loại xuất kho</label>
                <select id="outType" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white">
                  <option value="Bán lẻ / Khách hàng">Bán lẻ / Khách hàng</option>
                  <option value="Xuất Kỹ Thuật lắp đặt">Xuất Kỹ Thuật lắp đặt</option>
                  <option value="Dự án / Cơ quan">Dự án / Cơ quan</option>
                  <option value="Xuất bảo hành / Đổi trả">Xuất bảo hành / Đổi trả</option>
                </select>
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">Khách hàng / Kỹ thuật nhận</label>
                <input type="text" id="outCustomer" placeholder="Tên khách hàng hoặc KTV..." class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1">SĐT / Địa chỉ lắp đặt</label>
                <input type="text" id="outPhone" placeholder="090x... / Phường Nghĩa Lộ" class="w-full px-3 py-2 border border-slate-300 rounded-lg text-sm">
              </div>
            </div>

            <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-3">
              <span class="text-xs font-bold uppercase text-slate-600 block">Chọn linh kiện / thiết bị xuất kho</span>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-6">
                  <select id="outProductSelect" onchange="onSelectOutboundProduct()" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm"><option value="0">[BKAV] Phần mềm diệt virus BKAV Pro 1PC (Tồn: 1 Thẻ)</option><option value="1">[CAMERA] Camera Dahua IP xoay 360 độ 2MP ngoài trời (Tồn: 2 Cái)</option><option value="2">[CAMERA] Camera IP IMOU 4G IIPC-K7FP-3H0TE, 3MP, full color, quay 355°, đèn cảnh báo (Tồn: 1 Cái)</option><option value="3">[CAMERA] Camera Imou (Tồn: 1 Cái)</option><option value="4">[CAMERA] Camera quan sát IMOU IPC F52FP (Tồn: 1 Cái)</option><option value="5">[CAPHDMI3M] Cáp HDMI 3m (Tồn: 1 Cái)</option><option value="6">[CAPHDMI5M] Cáp HDMI 5m (Tồn: 1 Cái)</option><option value="7">[CAPMANG] Dây cáp mạng Cat6 (Thùng 305m) (Tồn: 1 Mét)</option><option value="8">[CAPMAYIN] Cáp máy USB in 1,5m (Tồn: 1 Cái)</option><option value="9">[CAPMAYIN] Cáp máy USB in 3m (Tồn: 1 Cái)</option><option value="10">[CASE] Case XIGMATEK MYX AIR 3F (Tồn: 1 Cái)</option><option value="11">[CASE] Vỏ thùng máy tính VSP 2896 (Tồn: 1 Cái)</option><option value="12">[CHUOTCODAY] Chuột có dây Logitech B100 (Tồn: 1 Cái)</option><option value="13">[CHUOTKODAY] Chuột không dây Logitech B175 (Tồn: 1 Cái)</option><option value="14">[CHUOTKODAY] Chuột Không Dây DAREU LM135G (Tồn: 1 Cái)</option><option value="15">[CPU] CPU INTEL CORE I5 14600KF (Tồn: 1 Cái)</option><option value="16">[CPU] CPU i3 14100 tray new (Tồn: 1 Cái)</option><option value="17">[CUMDRUM] Cụm drum (Tồn: 1 Cái)</option><option value="18">[DRUMMAYIN] Thay drum (Tồn: 1 Thanh)</option><option value="19">[FAN] FAN CPU Gen 12 Socket 1700 (Tồn: 1 Cái)</option><option value="20">[GATMAYIN] Thay gat (Tồn: 1 Thanh)</option><option value="21">[GIAYIN] giấy in nhiệt K57 x 38 ( thùng 100 cuộn) (Tồn: 1 Thùng)</option><option value="22">[HOPMUCCOQUAN] Hộp mực máy in bán cơ quan (Tồn: 1 Hộp)</option><option value="23">[HOPMUCMAYIN2] Hộp mực máy in bán khách lẻ (Tồn: 1 Hộp)</option><option value="24">[HUB] Hub 5 cổng 100MB (Tồn: 1 Cái)</option><option value="25">[HUB] Hub 5 cổng 1GB (Tồn: 1 Cái)</option><option value="26">[HUB] Hub 8 cổng 100MB (Tồn: 1 Cái)</option><option value="27">[HUB] Hub 8 cổng 1GB (Tồn: 1 Cái)</option><option value="28">[HUBUSSB] Bộ chia 4 cổng USB 2.0 Ugreen 20277 màu đen (Tồn: 1 Cái)</option><option value="29">[IN2900] Máy in Canon LBP 2900 (Tồn: 1 Cái)</option><option value="30">[LAPTOPCU] Dell 7290 i5 8th/8/128/HD 12.5inch (Tồn: 3 Cái)</option><option value="31">[LAPTOPCU] Dell latitude 5320 i5/8/256 13.3inch (Tồn: 2 Cái)</option><option value="32">[LOEPMAYIN] Cụm Lô ép máy in (Tồn: 1 Cái)</option><option value="33">[LOSAYMAYIN] Lô sấy máy in (Tồn: 1 Cái)</option><option value="34">[LOTCHUOT] Lót chuột may viền (KT: 20*25) (Tồn: 1 Cái)</option><option value="35">[MAIN] MAIN ASUS PRIME H610M K DDR4 (Tồn: 1 Cái)</option><option value="36">[MAIN] Mainboard Asus B760M-A (Tồn: 1 Cái)</option><option value="37">[MANHINH] Màn hình LCD Dahua DHI-LM24-B221, 23.8 inch (Tồn: 1 Cái)</option><option value="38">[MANHINH] Màn hình LCD ASUS 25inch VG259Q5A FHD IPS 200Hz HDMI, DP (Tồn: 1 Cái)</option><option value="39">[MANHINH] Màn hình Dell E2225HM (21.5" - FHD - 100Hz- 5ms (VGA-HDMI-DP) (Tồn: 1 Cái)</option><option value="40">[MANHINH22IN] Màn hình 22 in (Tồn: 1 Cái)</option><option value="41">[PHIMLOGITECH] Bàn phím Logitech K120 (Tồn: 1 Cái)</option><option value="42">[PINLAPTOP] Pin laptop Hp Pavilion HT03XL ZIN (Tồn: 1 Cái)</option><option value="43">[RAM] DDR4 8GB (Tồn: 1 Cái)</option><option value="44">[RAM] Bộ nhớ RAM OCPC SUPPER CLOCK 8GB/3200MHz DDR4 (tản nhiệt) (Tồn: 1 Cái)</option><option value="45">[SACMUC] Sạc mực (Tồn: 1 Bình)</option><option value="46">[SSD] Ổ cứng 240 Lexar N100 (Tồn: 1 Cái)</option><option value="47">[SSD] Ổ cứng SSD 512GB NVMe ADATA (Tồn: 1 Cái)</option><option value="48">[SSD] Ổ cứng SSD HIKSEMI (2.5inchSATA3) dung lượng 512GB P/N:HS-SSD-WAVE(S) 512G (Tồn: 1 Cái)</option><option value="49">[SWITCH] Switch MERCUSYS 6 cổng 10/100Mbps (4 cổng PoE+) MS106LP (Tồn: 1 Cái)</option><option value="50">[TRUCTU] Trục từ máy in (Tồn: 1 Cái)</option><option value="51">[WIFI] Thiết bị thu phát wifi Ruijie RG-EW1200 (Tồn: 1 Cái)</option></select>
                </div>
                <div class="sm:col-span-2">
                  <input type="number" id="outQty" value="1" min="1" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm text-center font-semibold">
                </div>
                <div class="sm:col-span-4">
                  <input type="number" id="outPrice" placeholder="Đơn giá bán" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm font-semibold text-emerald-700">
                </div>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div class="sm:col-span-8">
                  <input type="text" id="outSerial" placeholder="Số Serial / IMEI / Ghi chú bảo hành trên phiếu xuất..." class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                </div>
                <div class="sm:col-span-4">
                  <button onclick="addToOutboundCart()" class="w-full bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded-lg text-sm transition">
                    + Thêm vào đơn
                  </button>
                </div>
              </div>
            </div>

            <div class="overflow-x-auto border rounded-lg">
              <table class="w-full text-left text-sm">
                <thead class="bg-slate-100 text-slate-600 text-xs uppercase">
                  <tr>
                    <th class="p-2.5">MaSP</th>
                    <th class="p-2.5">Tên thiết bị</th>
                    <th class="p-2.5 text-center">SL</th>
                    <th class="p-2.5 text-right">Đơn giá</th>
                    <th class="p-2.5 text-right">Thành tiền</th>
                    <th class="p-2.5 text-center">Xóa</th>
                  </tr>
                </thead>
                <tbody id="outboundCartBody" class="divide-y">
                  <tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có sản phẩm nào trong phiếu xuất</td></tr>
                </tbody>
                <tfoot class="bg-slate-50 font-bold text-slate-800">
                  <tr>
                    <td colspan="4" class="p-2.5 text-right">Tổng cộng thanh toán:</td>
                    <td class="p-2.5 text-right text-indigo-700 text-base" id="outboundTotalAmount">0 đ</td>
                    <td></td>
                  </tr>
                </tfoot>
              </table>
            </div>

            <div class="flex flex-wrap justify-end gap-2 pt-2">
              <button onclick="clearOutboundCart()" class="px-4 py-2 border border-slate-300 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-50">Hủy đơn</button>
              <button onclick="submitOutboundVoucher(true)" class="px-4 py-2.5 bg-slate-800 hover:bg-slate-900 text-white rounded-lg text-sm font-semibold shadow">
                🖨️ Xuất Kho &amp; In Phiếu QNC
              </button>
              <button onclick="submitOutboundVoucher(false)" class="px-5 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-bold shadow">
                ✅ Xác Nhận Xuất Kho &amp; Đồng Bộ
              </button>
            </div>
          </div>

          <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3 h-fit text-center">
            <div class="flex items-center justify-between border-b pb-2">
              <h3 class="font-bold text-slate-800 text-sm">📱 Mã VietQR Thanh Toán</h3>
              <span class="text-[11px] font-semibold px-2 py-0.5 rounded bg-blue-50 text-blue-700">VietinBank</span>
            </div>
            <div class="bg-slate-50 p-3 rounded-xl border border-slate-200 flex flex-col items-center justify-center">
              <img id="outboundLiveQrImg" src="https://img.vietqr.io/image/ICB-110002954797-compact2.png?amount=0&amp;addInfo=TT%20PX-20261201-01&amp;accountName=CONG%20TY%20TNHH%20MTV%20CONG%20NGHE%20QNC" alt="VietQR VietinBank QNC" class="w-48 h-48 object-contain rounded-lg bg-white p-1 shadow-xs">
              <div class="mt-2 text-xs font-bold text-slate-800" id="qrAccountNameDisplay">CONG TY TNHH MTV CONG NGHE QNC</div>
              <div class="text-xs font-mono font-semibold text-blue-700" id="qrAccountNoDisplay">STK: 110002954797 • VietinBank</div>
              <div class="text-sm font-bold text-emerald-700 mt-1" id="qrAmountDisplay">0 đ</div>
            </div>
            <button type="button" onclick="openQrModalFromOutbound()" class="w-full py-2 bg-sky-600 hover:bg-sky-700 text-white rounded-lg text-xs font-bold shadow-xs transition">
              🔍 Phóng To Mã QR Cho Khách Quét
            </button>
            <p class="text-[11px] text-slate-500 leading-relaxed text-left">
              Mã QR tự động điền sẵn <b>số tiền đơn hàng</b> và <b>mã phiếu xuất</b>. Khi bấm <b>Xuất Kho &amp; In Phiếu QNC</b>, mã QR cũng tự động in kèm ở góc dưới phiếu.
            </p>
          </div>
        </div>
      </section>

      <!-- TAB 4: LỊCH SỬ GIAO DỊCH -->
      <section id="tab-history" class="tab-section hidden space-y-4">
        <div class="bg-white p-4 rounded-xl shadow-sm border border-slate-200/80 flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
          <div>
            <h2 class="text-lg font-bold text-slate-800">🕒 Nhật Ký Nhập – Xuất Kho</h2>
            <p class="text-xs text-slate-500">Ghi nhận đầy đủ người lập phiếu, đối tác và thời gian đồng bộ trên Google Sheets.</p>
          </div>
          <button onclick="exportFullReportExcel()" class="bg-slate-800 hover:bg-slate-700 text-white px-3.5 py-2 rounded-lg text-xs font-semibold">
            📊 Xuất Báo Cáo Tổng Hợp (.xlsx)
          </button>
        </div>

        <div class="bg-white rounded-xl shadow-sm border border-slate-200/80 overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-left text-sm">
              <thead class="bg-slate-800 text-white text-xs uppercase">
                <tr>
                  <th class="p-3">Mã Phiếu</th>
                  <th class="p-3">Thời Gian</th>
                  <th class="p-3">Loại</th>
                  <th class="p-3">Đối Tác / Khách</th>
                  <th class="p-3">Người Lập</th>
                  <th class="p-3">Chi Tiết Mặt Hàng</th>
                  <th class="p-3 text-right">Tổng Tiền</th>
                  <th class="p-3 text-center">In Phiếu</th>
                </tr>
              </thead>
              <tbody id="historyTableBody" class="divide-y divide-slate-200"><tr><td colspan="8" class="p-6 text-center text-slate-400">Chưa có giao dịch nhập/xuất nào được ghi nhận</td></tr></tbody>
            </table>
          </div>
        </div>
      </section>

      <!-- TAB 5: CẤU HÌNH CLOUD, USER & BOT TELEGRAM -->
      <section id="tab-sync" class="tab-section space-y-5">

        <!-- QUẢN LÝ TÀI KHOẢN ĐĂNG NHẬP (ADMIN ONLY) -->
        <div id="userManagementCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4" style="display: block;">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b pb-3">
            <div>
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">👥 Quản Lý Tài Khoản Đăng Nhập (User Login)</h2>
              <p class="text-xs text-slate-500">Tạo tài khoản cho nhân viên kho và kỹ thuật viên. Danh sách User tự động đồng bộ lên sheet <b>Users</b> của Google Sheets.</p>
            </div>
          </div>

          <div class="grid grid-cols-1 sm:grid-cols-12 gap-2 bg-slate-50 p-3.5 rounded-xl border border-slate-200">
            <div class="sm:col-span-3">
              <input type="text" id="newUsername" placeholder="Tên đăng nhập (vd: ktv1)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm lowercase">
            </div>
            <div class="sm:col-span-3">
              <input type="text" id="newPassword" placeholder="Mật khẩu" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
            </div>
            <div class="sm:col-span-3">
              <input type="text" id="newFullName" placeholder="Họ tên hiển thị (vd: Anh Tuấn)" class="w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm">
            </div>
            <div class="sm:col-span-3 flex gap-2">
              <select id="newUserRole" class="flex-1 px-2.5 py-2 bg-white border border-slate-300 rounded-lg text-sm">
                <option value="kythuat">Kỹ thuật / Bán hàng</option>
                <option value="kho">Thủ kho</option>
                <option value="admin">Quản trị (Admin)</option>
              </select>
              <button onclick="addNewUser()" class="bg-blue-600 hover:bg-blue-700 text-white px-3.5 py-2 rounded-lg text-sm font-bold whitespace-nowrap">
                + Tạo
              </button>
            </div>
          </div>

          <div class="overflow-x-auto border rounded-lg">
            <table class="w-full text-left text-sm">
              <thead class="bg-slate-100 text-slate-700 text-xs uppercase">
                <tr>
                  <th class="p-2.5">Username</th>
                  <th class="p-2.5">Họ Tên</th>
                  <th class="p-2.5">Quyền Hạn</th>
                  <th class="p-2.5">Mật Khẩu</th>
                  <th class="p-2.5 text-center">Thao Tác</th>
                </tr>
              </thead>
              <tbody id="usersTableBody" class="divide-y"><tr>
          <td class="p-2.5 font-mono font-bold text-blue-700">admin</td>
          <td class="p-2.5 font-medium">Quản trị QNC</td>
          <td class="p-2.5 text-xs">
            <span class="px-2 py-0.5 rounded-full font-semibold bg-purple-100 text-purple-800">
              Quản trị viên
            </span>
          </td>
          <td class="p-2.5 font-mono text-xs text-slate-600">qnc2026</td>
          <td class="p-2.5 text-center space-x-1">
            <button onclick="changeUserPassword(0)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-medium">🔑 Đổi MK</button>
            
          </td>
        </tr><tr>
          <td class="p-2.5 font-mono font-bold text-blue-700">kho</td>
          <td class="p-2.5 font-medium">Thủ kho QNC</td>
          <td class="p-2.5 text-xs">
            <span class="px-2 py-0.5 rounded-full font-semibold bg-emerald-100 text-emerald-800">
              Thủ kho
            </span>
          </td>
          <td class="p-2.5 font-mono text-xs text-slate-600">123456</td>
          <td class="p-2.5 text-center space-x-1">
            <button onclick="changeUserPassword(1)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-medium">🔑 Đổi MK</button>
            <button onclick="deleteUser(1)" class="px-2 py-1 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded text-xs font-medium">Xóa</button>
          </td>
        </tr><tr>
          <td class="p-2.5 font-mono font-bold text-blue-700">kythuat</td>
          <td class="p-2.5 font-medium">Kỹ thuật viên QNC</td>
          <td class="p-2.5 text-xs">
            <span class="px-2 py-0.5 rounded-full font-semibold bg-sky-100 text-sky-800">
              Kỹ thuật / Bán hàng
            </span>
          </td>
          <td class="p-2.5 font-mono text-xs text-slate-600">123456</td>
          <td class="p-2.5 text-center space-x-1">
            <button onclick="changeUserPassword(2)" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-medium">🔑 Đổi MK</button>
            <button onclick="deleteUser(2)" class="px-2 py-1 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded text-xs font-medium">Xóa</button>
          </td>
        </tr></tbody>
            </table>
          </div>
        </div>

        <!-- Card 1: Kết nối Google Apps Script -->
        <div id="cloudConfigCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-4">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b pb-3">
            <div>
              <h2 class="text-lg font-bold text-slate-800 flex items-center gap-2">☁️ Kết Nối Database Trung Tâm (Google Sheets)</h2>
              <p class="text-xs text-slate-500">Dán URL Web App từ Google Apps Script vào đây để Windows, iOS và Bot Telegram dùng chung dữ liệu.</p>
            </div>
            <span id="syncLastTime" class="text-xs font-medium text-slate-500 bg-slate-100 px-2.5 py-1 rounded">Đồng bộ lúc 00:32:39</span>
          </div>

          <div class="space-y-2">
            <label class="block text-xs font-bold text-slate-700">Google Apps Script Web App URL (https://script.google.com/macros/s/.../exec)</label>
            <div class="flex flex-col sm:flex-row gap-2">
              <input type="url" id="gasWebAppUrl" placeholder="Dán đường dẫn Web App Google Apps Script vào đây..." class="flex-1 px-3.5 py-2.5 border border-slate-300 rounded-lg text-sm font-mono focus:ring-2 focus:ring-blue-500 outline-none">
              <button onclick="saveGasUrlAndPush()" class="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2.5 rounded-lg text-sm font-bold shadow whitespace-nowrap">
                💾 Lưu &amp; Đẩy Dữ Liệu Lên Cloud
              </button>
              <button onclick="pullFromCloud(true)" class="bg-slate-800 hover:bg-slate-900 text-white px-4 py-2.5 rounded-lg text-sm font-semibold whitespace-nowrap">
                ⬇️ Tải Từ Cloud Về
              </button>
              <button onclick="downloadPreconfiguredHtml()" class="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2.5 rounded-lg text-sm font-bold shadow whitespace-nowrap" title="Tải về file HTML đã gắn cứng link Google Sheets để không bao giờ phải nhập lại">
                📌 Tải Bản Gắn Sẵn Link
              </button>
            </div>
          </div>

          <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 pt-2">
            <div class="bg-slate-900 text-slate-100 p-4 rounded-xl space-y-2">
              <div class="flex items-center justify-between">
                <span class="text-xs font-bold text-amber-400">1️⃣ Code Google Apps Script (Hỗ trợ cả KhoHang, LichSu &amp; Users)</span>
                <button onclick="copyCodeBlock('gasCodeBlock')" class="text-xs bg-slate-800 hover:bg-slate-700 px-2.5 py-1 rounded border border-slate-700">Copy GAS</button>
              </div>
              <pre id="gasCodeBlock" class="bg-slate-950 p-3 rounded-lg text-[11px] font-mono text-emerald-300 overflow-x-auto max-h-72 leading-relaxed">function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetKho = ss.getSheetByName('KhoHang');
  if (!sheetKho) {
    sheetKho = ss.insertSheet('KhoHang');
    sheetKho.appendRow(['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']);
  }
  var sheetLs = ss.getSheetByName('LichSu');
  if (!sheetLs) {
    sheetLs = ss.insertSheet('LichSu');
    sheetLs.appendRow(['MaPhieu', 'ThoiGian', 'Loai', 'HinhThuc', 'DoiTac', 'SDT', 'ChiTietJSON', 'TongTien', 'NguoiTao']);
  }
  var sheetUsers = ss.getSheetByName('Users');
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet('Users');
    sheetUsers.appendRow(['Username', 'Password', 'FullName', 'Role']);
    sheetUsers.appendRow(['admin', 'qnc2026', 'Quản trị QNC', 'admin']);
    sheetUsers.appendRow(['kho', '123456', 'Thủ kho QNC', 'kho']);
    sheetUsers.appendRow(['kythuat', '123456', 'Kỹ thuật viên QNC', 'kythuat']);
  }
  var sheetCfg = ss.getSheetByName('Config');
  if (!sheetCfg) {
    sheetCfg = ss.insertSheet('Config');
    sheetCfg.appendRow(['Key', 'Value']);
  }

  var action = (e &amp;&amp; e.parameter &amp;&amp; e.parameter.action) ? e.parameter.action : 'getAll';
  if (action === 'getKho') {
    return jsonResponse({ status: 'ok', inventory: readInventory(sheetKho) });
  }
  
  return jsonResponse({
    status: 'ok',
    inventory: readInventory(sheetKho),
    transactions: readTransactions(sheetLs),
    users: readUsers(sheetUsers),
    config: readConfig(sheetCfg)
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetKho = ss.getSheetByName('KhoHang') || ss.insertSheet('KhoHang');
    var sheetLs = ss.getSheetByName('LichSu') || ss.insertSheet('LichSu');
    var sheetUsers = ss.getSheetByName('Users') || ss.insertSheet('Users');
    var sheetCfg = ss.getSheetByName('Config') || ss.insertSheet('Config');

    if (payload.action === 'syncConfig' &amp;&amp; payload.config) {
      sheetCfg.clearContents();
      var cRows = [['Key', 'Value']];
      Object.keys(payload.config).forEach(function(k) {
        cRows.push([String(k), String(payload.config[k] || '')]);
      });
      sheetCfg.getRange(1, 1, cRows.length, 2).setValues(cRows);
      return jsonResponse({ status: 'ok' });
    }

    if (payload.action === 'syncUsers' &amp;&amp; Array.isArray(payload.users)) {
      sheetUsers.clearContents();
      var uRows = [['Username', 'Password', 'FullName', 'Role']];
      payload.users.forEach(function(u) {
        uRows.push([
          String(u.username || '').trim().toLowerCase(),
          String(u.password || '').trim(),
          String(u.fullName || '').trim(),
          String(u.role || 'kythuat').trim()
        ]);
      });
      sheetUsers.getRange(1, 1, uRows.length, 4).setValues(uRows);
      return jsonResponse({ status: 'ok' });
    }

    if (payload.action === 'syncAll' &amp;&amp; Array.isArray(payload.inventory)) {
      sheetKho.clearContents();
      var rows = [['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']];
      payload.inventory.forEach(function(item) {
        rows.push([
          String(item.MaSP || '').trim().toUpperCase(),
          String(item.TenSP || '').trim(),
          Number(item.TonKho || 0),
          Number(item.GiaBan || 0),
          String(item.DonVi || 'Cái').trim(),
          item.GhiChu ? String(item.GhiChu).trim() : ''
        ]);
      });
      sheetKho.getRange(1, 1, rows.length, 6).setValues(rows);

      if (payload.transaction) {
        if (sheetLs.getLastRow() === 0) {
          sheetLs.appendRow(['MaPhieu', 'ThoiGian', 'Loai', 'HinhThuc', 'DoiTac', 'SDT', 'ChiTietJSON', 'TongTien', 'NguoiTao']);
        }
        var t = payload.transaction;
        sheetLs.insertRowAfter(1);
        sheetLs.getRange(2, 1, 1, 9).setValues([[
          t.id || '',
          t.time || '',
          t.type || '',
          t.subType || '',
          t.partner || '',
          t.phone || '',
          JSON.stringify(t.items || []),
          Number(t.total || 0),
          t.createdBy || ''
        ]]);
      }
      return jsonResponse({ status: 'ok', updatedAt: new Date().toISOString() });
    }
    return jsonResponse({ status: 'error', message: 'Invalid action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function readInventory(sheet) {
  var data = sheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i &lt; data.length; i++) {
    if (!data[i][0] &amp;&amp; !data[i][1]) continue;
    list.push({
      MaSP: String(data[i][0] || '').trim().toUpperCase(),
      TenSP: String(data[i][1] || '').trim(),
      TonKho: Number(data[i][2] || 0),
      GiaBan: Number(data[i][3] || 0),
      DonVi: String(data[i][4] || 'Cái').trim(),
      GhiChu: String(data[i][5] || '').trim()
    });
  }
  return list;
}

function readTransactions(sheet) {
  var data = sheet.getDataRange().getValues();
  var list = [];
  var limit = Math.min(data.length, 101);
  for (var i = 1; i &lt; limit; i++) {
    if (!data[i][0]) continue;
    var items = [];
    try { items = JSON.parse(data[i][6] || '[]'); } catch (e) {}
    list.push({
      id: String(data[i][0]),
      time: String(data[i][1]),
      type: String(data[i][2]),
      subType: String(data[i][3]),
      partner: String(data[i][4]),
      phone: String(data[i][5]),
      items: items,
      total: Number(data[i][7] || 0),
      createdBy: String(data[i][8] || '')
    });
  }
  return list;
}

function readUsers(sheet) {
  var data = sheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i &lt; data.length; i++) {
    if (!data[i][0]) continue;
    list.push({
      username: String(data[i][0]).trim().toLowerCase(),
      password: String(data[i][1]).trim(),
      fullName: String(data[i][2]).trim(),
      role: String(data[i][3] || 'kythuat').trim()
    });
  }
  return list;
}

function readConfig(sheet) {
  var data = sheet.getDataRange().getValues();
  var cfg = {};
  for (var i = 1; i &lt; data.length; i++) {
    if (!data[i][0]) continue;
    cfg[String(data[i][0]).trim()] = String(data[i][1] || '').trim();
  }
  return cfg;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}</pre>
            </div>

            <div class="bg-slate-900 text-slate-100 p-4 rounded-xl space-y-2">
              <div class="flex items-center justify-between">
                <span class="text-xs font-bold text-sky-400">2️⃣ Hàm đọc kho cho bot.py</span>
                <button onclick="copyCodeBlock('pyBotCodeBlock')" class="text-xs bg-slate-800 hover:bg-slate-700 px-2.5 py-1 rounded border border-slate-700">Copy Python</button>
              </div>
              <pre id="pyBotCodeBlock" class="bg-slate-950 p-3 rounded-lg text-[11px] font-mono text-sky-300 overflow-x-auto max-h-72 leading-relaxed">import requests
import pandas as pd

GAS_URL = "DAN_URL_GOOGLE_APPS_SCRIPT_CUA_BAN_VAO_DAY"

def lay_du_lieu_kho():
    res = requests.get(f"{GAS_URL}?action=getKho", timeout=10)
    data = res.json()
    if data.get("status") == "ok":
        df = pd.DataFrame(data["inventory"])
        df.to_excel("kho_hang.xlsx", index=False)
        return df
    return pd.read_excel("kho_hang.xlsx")</pre>
            </div>
          </div>
        </div>

        <!-- Card Bank VietQR Config -->
        <div class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <div class="flex items-center justify-between border-b pb-2">
            <h3 class="font-bold text-sm text-slate-800">🏦 Cấu Hình Tài Khoản Nhận Thanh Toán VietQR</h3>
            <span class="text-xs text-emerald-700 font-medium">Mặc định: VietinBank QNC</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Ngân hàng (Mã VietQR)</label>
              <select id="bankCodeInput" class="w-full px-3 py-2 border rounded-lg text-xs bg-white">
                <option value="ICB" selected="">VietinBank (ICB)</option>
                <option value="VCB">Vietcombank (VCB)</option>
                <option value="BIDV">BIDV</option>
                <option value="VBA">Agribank (VBA)</option>
                <option value="MB">MB Bank (MB)</option>
                <option value="TCB">Techcombank (TCB)</option>
                <option value="ACB">ACB</option>
                <option value="STB">Sacombank (STB)</option>
              </select>
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Số tài khoản</label>
              <input type="text" id="bankAccNoInput" value="110002954797" class="w-full px-3 py-2 border rounded-lg text-xs font-mono font-bold">
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Tên chủ tài khoản (Không dấu)</label>
              <input type="text" id="bankAccNameInput" value="CONG TY TNHH MTV CONG NGHE QNC" class="w-full px-3 py-2 border rounded-lg text-xs uppercase font-semibold">
            </div>
          </div>
          <div>
            <button onclick="saveBankConfig()" class="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold">💾 Lưu Thông Tin Ngân Hàng</button>
          </div>
        </div>

        <!-- Card 2: Telegram Bot API -->
        <div id="tgConfigCard" class="bg-white p-5 rounded-xl shadow-sm border border-slate-200/80 space-y-3">
          <h3 class="font-bold text-sm text-slate-800">🤖 Tùy chọn thêm: Tự động báo cáo qua Telegram Bot API</h3>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <input type="password" id="tgBotToken" placeholder="Bot Token (7123456:AAH...)" class="px-3 py-2 border rounded-lg text-xs">
            <input type="text" id="tgChatId" placeholder="Chat ID (-100123456789)" class="px-3 py-2 border rounded-lg text-xs">
            <label class="flex items-center gap-2 text-xs font-medium text-slate-700 px-3 py-2 bg-slate-50 rounded-lg border">
              <input type="checkbox" id="tgAutoNotify" class="rounded text-blue-600">
              <span>Tự báo tin Telegram khi nhập/xuất</span>
            </label>
          </div>
          <div class="flex gap-2">
            <button onclick="saveTelegramConfig()" class="px-3.5 py-2 bg-slate-200 hover:bg-slate-300 text-slate-800 rounded-lg text-xs font-semibold">Lưu cấu hình Telegram</button>
            <button onclick="sendExcelToTelegram()" class="px-4 py-2 bg-sky-600 hover:bg-sky-700 text-white rounded-lg text-xs font-semibold">
              ✈️ Gửi file kho_hang.xlsx lên Telegram ngay
            </button>
          </div>
        </div>
      </section>

    </main>
  </div>

  <!-- MODAL: THÊM / SỬA MÃ SẢN PHẨM -->
  <div id="productModal" class="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 hidden flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-md w-full p-5 shadow-2xl space-y-4">
      <div class="flex justify-between items-center border-b pb-3">
        <h3 id="modalTitle" class="font-bold text-base text-slate-800">Thêm Linh Kiện / Thiết Bị Mới</h3>
        <button onclick="closeProductModal()" class="text-slate-400 hover:text-slate-700 text-xl font-bold">×</button>
      </div>
      <input type="hidden" id="editIndex" value="-1">
      <div class="space-y-3 text-sm">
        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">MaSP (Mã nhóm) *</label>
            <input type="text" id="mMaSP" list="maspSuggestions" placeholder="VD: CAMERA, SSD, RAM" class="w-full px-3 py-2 border rounded-lg uppercase font-semibold">
            <datalist id="maspSuggestions"><option value="BKAV"></option><option value="CAMERA"></option><option value="CAPHDMI3M"></option><option value="CAPHDMI5M"></option><option value="CAPMANG"></option><option value="CAPMAYIN"></option><option value="CASE"></option><option value="CHUOTCODAY"></option><option value="CHUOTKODAY"></option><option value="CPU"></option><option value="CUMDRUM"></option><option value="DRUMMAYIN"></option><option value="FAN"></option><option value="GATMAYIN"></option><option value="GIAYIN"></option><option value="HOPMUCCOQUAN"></option><option value="HOPMUCMAYIN2"></option><option value="HUB"></option><option value="HUBUSSB"></option><option value="IN2900"></option><option value="LAPTOPCU"></option><option value="LOEPMAYIN"></option><option value="LOSAYMAYIN"></option><option value="LOTCHUOT"></option><option value="MAIN"></option><option value="MANHINH"></option><option value="MANHINH22IN"></option><option value="PHIMLOGITECH"></option><option value="PINLAPTOP"></option><option value="RAM"></option><option value="SACMUC"></option><option value="SSD"></option><option value="SWITCH"></option><option value="TRUCTU"></option><option value="WIFI"></option></datalist>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Đơn vị tính *</label>
            <input type="text" id="mDonVi" value="Cái" placeholder="Cái, Thẻ, Mét..." class="w-full px-3 py-2 border rounded-lg">
          </div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">TenSP (Tên đầy đủ sản phẩm) *</label>
          <input type="text" id="mTenSP" placeholder="VD: Camera Dahua DH-IPC-HFW1230S1P..." class="w-full px-3 py-2 border rounded-lg">
        </div>
        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Tồn kho hiện tại *</label>
            <input type="number" id="mTonKho" value="1" min="0" class="w-full px-3 py-2 border rounded-lg font-semibold">
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Giá bán (VNĐ) *</label>
            <input type="number" id="mGiaBan" value="0" min="0" step="1000" class="w-full px-3 py-2 border rounded-lg font-semibold text-emerald-700">
          </div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">Ghi chú (Vị trí kệ / Bảo hành)</label>
          <input type="text" id="mGhiChu" placeholder="VD: Kệ A1 - Bảo hành 24T" class="w-full px-3 py-2 border rounded-lg">
        </div>
      </div>
      <div class="flex justify-end gap-2 pt-2 border-t">
        <button onclick="closeProductModal()" class="px-4 py-2 border rounded-lg text-sm font-medium text-slate-600">Hủy</button>
        <button onclick="saveProductModal()" class="px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-sm font-bold">Lưu &amp; Đồng Bộ Cloud</button>
      </div>
    </div>
  </div>

  <!-- MODAL: PHÓNG TO MÃ QR THANH TOÁN CHO KHÁCH -->
  <div id="qrPaymentModal" class="fixed inset-0 bg-slate-950/80 backdrop-blur-xs z-50 hidden flex items-center justify-center p-4">
    <div class="bg-white rounded-2xl max-w-sm w-full p-5 shadow-2xl text-center space-y-3 border border-slate-200">
      <div class="flex justify-between items-center border-b pb-2">
        <span class="font-bold text-sm text-slate-800">📱 Quét Mã Thanh Toán VietQR</span>
        <button onclick="closeQrModal()" class="text-slate-400 hover:text-slate-700 text-2xl font-bold leading-none">×</button>
      </div>
      <div class="bg-gradient-to-b from-blue-50 to-white p-3 rounded-xl border border-blue-100">
        <img id="modalQrImg" src="" alt="VietQR" class="w-64 h-64 mx-auto object-contain rounded-lg bg-white p-1.5 shadow">
      </div>
      <div class="space-y-1">
        <div id="modalQrAccName" class="font-bold text-sm text-slate-900">CONG TY TNHH MTV CONG NGHE QNC</div>
        <div id="modalQrBankInfo" class="text-xs font-mono font-semibold text-blue-700">VietinBank • STK: 110002954797</div>
        <div id="modalQrAmount" class="text-xl font-extrabold text-emerald-600 pt-1">0 đ</div>
        <div id="modalQrContent" class="text-xs text-slate-500 bg-slate-100 py-1 px-2 rounded font-mono">ND: THANH TOAN QNC</div>
      </div>
      <button onclick="closeQrModal()" class="w-full py-2.5 bg-slate-800 hover:bg-slate-900 text-white rounded-xl text-sm font-bold">Đóng</button>
    </div>
  </div>

  <!-- HIDDEN PRINT AREA -->
  <div id="printArea" class="hidden"></div>

  <!-- Toast Notification -->
  <div id="toast" class="fixed bottom-16 md:bottom-5 right-5 bg-slate-900 text-white px-4 py-3 rounded-xl shadow-lg text-sm font-medium transform transition-all duration-300 z-50 translate-y-20 opacity-0">💾 Đã lưu &amp; đồng bộ cấu hình Telegram lên Google Sheets!</div>

  <script>
    const INITIAL_INVENTORY = [{"MaSP": "BKAV", "TenSP": "Phần mềm diệt virus BKAV Pro 1PC", "TonKho": 1, "GiaBan": 250000, "DonVi": "Thẻ", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera Dahua IP xoay 360 độ 2MP ngoài trời", "TonKho": 2, "GiaBan": 25000000, "DonVi": "Cái", "GhiChu": "Kệ A1 - Bảo hành 24T"}, {"MaSP": "CAMERA", "TenSP": "Camera IP IMOU 4G IIPC-K7FP-3H0TE, 3MP, full color, quay 355°, đèn cảnh báo", "TonKho": 1, "GiaBan": 1350000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera Imou", "TonKho": 1, "GiaBan": 1100000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAMERA", "TenSP": "Camera quan sát IMOU IPC F52FP", "TonKho": 1, "GiaBan": 1200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPHDMI3M", "TenSP": "Cáp HDMI 3m", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPHDMI5M", "TenSP": "Cáp HDMI 5m", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPMANG", "TenSP": "Dây cáp mạng Cat6 (Thùng 305m)", "TonKho": 1, "GiaBan": 11000, "DonVi": "Mét", "GhiChu": "Kho tầng 1"}, {"MaSP": "CAPMAYIN", "TenSP": "Cáp máy USB in 1,5m", "TonKho": 1, "GiaBan": 90000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CAPMAYIN", "TenSP": "Cáp máy USB in 3m", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CASE", "TenSP": "Case XIGMATEK MYX AIR 3F", "TonKho": 1, "GiaBan": 750000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CASE", "TenSP": "Vỏ thùng máy tính VSP 2896", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTCODAY", "TenSP": "Chuột có dây Logitech B100", "TonKho": 1, "GiaBan": 130000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTKODAY", "TenSP": "Chuột không dây Logitech B175", "TonKho": 1, "GiaBan": 220000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CHUOTKODAY", "TenSP": "Chuột Không Dây DAREU LM135G", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CPU", "TenSP": "CPU INTEL CORE I5 14600KF", "TonKho": 1, "GiaBan": 5650000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CPU", "TenSP": "CPU i3 14100 tray new", "TonKho": 1, "GiaBan": 3300000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "CUMDRUM", "TenSP": "Cụm drum", "TonKho": 1, "GiaBan": 550000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "DRUMMAYIN", "TenSP": "Thay drum", "TonKho": 1, "GiaBan": 180000, "DonVi": "Thanh", "GhiChu": ""}, {"MaSP": "FAN", "TenSP": "FAN CPU Gen 12 Socket 1700", "TonKho": 1, "GiaBan": 230000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "GATMAYIN", "TenSP": "Thay gat", "TonKho": 1, "GiaBan": 150000, "DonVi": "Thanh", "GhiChu": ""}, {"MaSP": "GIAYIN", "TenSP": "giấy in nhiệt K57 x 38 ( thùng 100 cuộn)", "TonKho": 1, "GiaBan": 450000, "DonVi": "Thùng", "GhiChu": ""}, {"MaSP": "HOPMUCCOQUAN", "TenSP": "Hộp mực máy in bán cơ quan", "TonKho": 1, "GiaBan": 600000, "DonVi": "Hộp", "GhiChu": ""}, {"MaSP": "HOPMUCMAYIN2", "TenSP": "Hộp mực máy in bán khách lẻ", "TonKho": 1, "GiaBan": 400000, "DonVi": "Hộp", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 5 cổng 100MB", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 5 cổng 1GB", "TonKho": 1, "GiaBan": 385000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 8 cổng 100MB", "TonKho": 1, "GiaBan": 300000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUB", "TenSP": "Hub 8 cổng 1GB", "TonKho": 1, "GiaBan": 425000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "HUBUSSB", "TenSP": "Bộ chia 4 cổng USB 2.0 Ugreen 20277 màu đen", "TonKho": 1, "GiaBan": 220000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "IN2900", "TenSP": "Máy in Canon LBP 2900", "TonKho": 1, "GiaBan": 4200000, "DonVi": "Cái", "GhiChu": "Đang về hàng"}, {"MaSP": "LAPTOPCU", "TenSP": "Dell 7290 i5 8th/8/128/HD 12.5inch", "TonKho": 3, "GiaBan": 4200000, "DonVi": "Cái", "GhiChu": "Tặng kèm chuột, lót chuột, túi xách"}, {"MaSP": "LAPTOPCU", "TenSP": "Dell latitude 5320 i5/8/256 13.3inch", "TonKho": 2, "GiaBan": 5600000, "DonVi": "Cái", "GhiChu": "Tặng kèm chuột, lót chuột, túi xách"}, {"MaSP": "LOEPMAYIN", "TenSP": "Cụm Lô ép máy in", "TonKho": 1, "GiaBan": 280000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "LOSAYMAYIN", "TenSP": "Lô sấy máy in", "TonKho": 1, "GiaBan": 200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "LOTCHUOT", "TenSP": "Lót chuột may viền (KT: 20*25)", "TonKho": 1, "GiaBan": 45000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MAIN", "TenSP": "MAIN ASUS PRIME H610M K DDR4", "TonKho": 1, "GiaBan": 1740000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MAIN", "TenSP": "Mainboard Asus B760M-A", "TonKho": 1, "GiaBan": 2850000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình LCD Dahua DHI-LM24-B221, 23.8 inch", "TonKho": 1, "GiaBan": 2200000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình LCD ASUS 25inch VG259Q5A FHD IPS 200Hz HDMI, DP", "TonKho": 1, "GiaBan": 2900000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH", "TenSP": "Màn hình Dell E2225HM (21.5\" - FHD - 100Hz- 5ms (VGA-HDMI-DP)", "TonKho": 1, "GiaBan": 2450000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "MANHINH22IN", "TenSP": "Màn hình 22 in", "TonKho": 1, "GiaBan": 2000000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "PHIMLOGITECH", "TenSP": "Bàn phím Logitech K120", "TonKho": 1, "GiaBan": 250000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "PINLAPTOP", "TenSP": "Pin laptop Hp Pavilion HT03XL ZIN", "TonKho": 1, "GiaBan": 485000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "RAM", "TenSP": "DDR4 8GB", "TonKho": 1, "GiaBan": 1450000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "RAM", "TenSP": "Bộ nhớ RAM OCPC SUPPER CLOCK 8GB/3200MHz DDR4 (tản nhiệt)", "TonKho": 1, "GiaBan": 1650000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SACMUC", "TenSP": "Sạc mực", "TonKho": 1, "GiaBan": 100000, "DonVi": "Bình", "GhiChu": ""}, {"MaSP": "SSD", "TenSP": "Ổ cứng 240 Lexar N100", "TonKho": 1, "GiaBan": 1750000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SSD", "TenSP": "Ổ cứng SSD 512GB NVMe ADATA", "TonKho": 1, "GiaBan": 2500000, "DonVi": "Cái", "GhiChu": "Tủ kính 2 - Bảo hành 36T"}, {"MaSP": "SSD", "TenSP": "Ổ cứng SSD HIKSEMI (2.5inchSATA3) dung lượng 512GB P/N:HS-SSD-WAVE(S) 512G", "TonKho": 1, "GiaBan": 1900000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "SWITCH", "TenSP": "Switch MERCUSYS 6 cổng 10/100Mbps (4 cổng PoE+) MS106LP", "TonKho": 1, "GiaBan": 480000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "TRUCTU", "TenSP": "Trục từ máy in", "TonKho": 1, "GiaBan": 150000, "DonVi": "Cái", "GhiChu": ""}, {"MaSP": "WIFI", "TenSP": "Thiết bị thu phát wifi Ruijie RG-EW1200", "TonKho": 1, "GiaBan": 625000, "DonVi": "Cái", "GhiChu": ""}];
    const GAS_SOURCE_TEXT = "function doGet(e) {\n  var ss = SpreadsheetApp.getActiveSpreadsheet();\n  var sheetKho = ss.getSheetByName('KhoHang');\n  if (!sheetKho) {\n    sheetKho = ss.insertSheet('KhoHang');\n    sheetKho.appendRow(['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']);\n  }\n  var sheetLs = ss.getSheetByName('LichSu');\n  if (!sheetLs) {\n    sheetLs = ss.insertSheet('LichSu');\n    sheetLs.appendRow(['MaPhieu', 'ThoiGian', 'Loai', 'HinhThuc', 'DoiTac', 'SDT', 'ChiTietJSON', 'TongTien', 'NguoiTao']);\n  }\n  var sheetUsers = ss.getSheetByName('Users');\n  if (!sheetUsers) {\n    sheetUsers = ss.insertSheet('Users');\n    sheetUsers.appendRow(['Username', 'Password', 'FullName', 'Role']);\n    sheetUsers.appendRow(['admin', 'qnc2026', 'Quản trị QNC', 'admin']);\n    sheetUsers.appendRow(['kho', '123456', 'Thủ kho QNC', 'kho']);\n    sheetUsers.appendRow(['kythuat', '123456', 'Kỹ thuật viên QNC', 'kythuat']);\n  }\n  var sheetCfg = ss.getSheetByName('Config');\n  if (!sheetCfg) {\n    sheetCfg = ss.insertSheet('Config');\n    sheetCfg.appendRow(['Key', 'Value']);\n  }\n\n  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';\n  if (action === 'getKho') {\n    return jsonResponse({ status: 'ok', inventory: readInventory(sheetKho) });\n  }\n  \n  return jsonResponse({\n    status: 'ok',\n    inventory: readInventory(sheetKho),\n    transactions: readTransactions(sheetLs),\n    users: readUsers(sheetUsers),\n    config: readConfig(sheetCfg)\n  });\n}\n\nfunction doPost(e) {\n  var lock = LockService.getScriptLock();\n  lock.waitLock(15000);\n  try {\n    var payload = JSON.parse(e.postData.contents);\n    var ss = SpreadsheetApp.getActiveSpreadsheet();\n    var sheetKho = ss.getSheetByName('KhoHang') || ss.insertSheet('KhoHang');\n    var sheetLs = ss.getSheetByName('LichSu') || ss.insertSheet('LichSu');\n    var sheetUsers = ss.getSheetByName('Users') || ss.insertSheet('Users');\n    var sheetCfg = ss.getSheetByName('Config') || ss.insertSheet('Config');\n\n    if (payload.action === 'syncConfig' && payload.config) {\n      sheetCfg.clearContents();\n      var cRows = [['Key', 'Value']];\n      Object.keys(payload.config).forEach(function(k) {\n        cRows.push([String(k), String(payload.config[k] || '')]);\n      });\n      sheetCfg.getRange(1, 1, cRows.length, 2).setValues(cRows);\n      return jsonResponse({ status: 'ok' });\n    }\n\n    if (payload.action === 'syncUsers' && Array.isArray(payload.users)) {\n      sheetUsers.clearContents();\n      var uRows = [['Username', 'Password', 'FullName', 'Role']];\n      payload.users.forEach(function(u) {\n        uRows.push([\n          String(u.username || '').trim().toLowerCase(),\n          String(u.password || '').trim(),\n          String(u.fullName || '').trim(),\n          String(u.role || 'kythuat').trim()\n        ]);\n      });\n      sheetUsers.getRange(1, 1, uRows.length, 4).setValues(uRows);\n      return jsonResponse({ status: 'ok' });\n    }\n\n    if (payload.action === 'syncAll' && Array.isArray(payload.inventory)) {\n      sheetKho.clearContents();\n      var rows = [['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']];\n      payload.inventory.forEach(function(item) {\n        rows.push([\n          String(item.MaSP || '').trim().toUpperCase(),\n          String(item.TenSP || '').trim(),\n          Number(item.TonKho || 0),\n          Number(item.GiaBan || 0),\n          String(item.DonVi || 'Cái').trim(),\n          item.GhiChu ? String(item.GhiChu).trim() : ''\n        ]);\n      });\n      sheetKho.getRange(1, 1, rows.length, 6).setValues(rows);\n\n      if (payload.transaction) {\n        if (sheetLs.getLastRow() === 0) {\n          sheetLs.appendRow(['MaPhieu', 'ThoiGian', 'Loai', 'HinhThuc', 'DoiTac', 'SDT', 'ChiTietJSON', 'TongTien', 'NguoiTao']);\n        }\n        var t = payload.transaction;\n        sheetLs.insertRowAfter(1);\n        sheetLs.getRange(2, 1, 1, 9).setValues([[\n          t.id || '',\n          t.time || '',\n          t.type || '',\n          t.subType || '',\n          t.partner || '',\n          t.phone || '',\n          JSON.stringify(t.items || []),\n          Number(t.total || 0),\n          t.createdBy || ''\n        ]]);\n      }\n      return jsonResponse({ status: 'ok', updatedAt: new Date().toISOString() });\n    }\n    return jsonResponse({ status: 'error', message: 'Invalid action' });\n  } catch (err) {\n    return jsonResponse({ status: 'error', message: err.toString() });\n  } finally {\n    lock.releaseLock();\n  }\n}\n\nfunction readInventory(sheet) {\n  var data = sheet.getDataRange().getValues();\n  var list = [];\n  for (var i = 1; i < data.length; i++) {\n    if (!data[i][0] && !data[i][1]) continue;\n    list.push({\n      MaSP: String(data[i][0] || '').trim().toUpperCase(),\n      TenSP: String(data[i][1] || '').trim(),\n      TonKho: Number(data[i][2] || 0),\n      GiaBan: Number(data[i][3] || 0),\n      DonVi: String(data[i][4] || 'Cái').trim(),\n      GhiChu: String(data[i][5] || '').trim()\n    });\n  }\n  return list;\n}\n\nfunction readTransactions(sheet) {\n  var data = sheet.getDataRange().getValues();\n  var list = [];\n  var limit = Math.min(data.length, 101);\n  for (var i = 1; i < limit; i++) {\n    if (!data[i][0]) continue;\n    var items = [];\n    try { items = JSON.parse(data[i][6] || '[]'); } catch (e) {}\n    list.push({\n      id: String(data[i][0]),\n      time: String(data[i][1]),\n      type: String(data[i][2]),\n      subType: String(data[i][3]),\n      partner: String(data[i][4]),\n      phone: String(data[i][5]),\n      items: items,\n      total: Number(data[i][7] || 0),\n      createdBy: String(data[i][8] || '')\n    });\n  }\n  return list;\n}\n\nfunction readUsers(sheet) {\n  var data = sheet.getDataRange().getValues();\n  var list = [];\n  for (var i = 1; i < data.length; i++) {\n    if (!data[i][0]) continue;\n    list.push({\n      username: String(data[i][0]).trim().toLowerCase(),\n      password: String(data[i][1]).trim(),\n      fullName: String(data[i][2]).trim(),\n      role: String(data[i][3] || 'kythuat').trim()\n    });\n  }\n  return list;\n}\n\nfunction readConfig(sheet) {\n  var data = sheet.getDataRange().getValues();\n  var cfg = {};\n  for (var i = 1; i < data.length; i++) {\n    if (!data[i][0]) continue;\n    cfg[String(data[i][0]).trim()] = String(data[i][1] || '').trim();\n  }\n  return cfg;\n}\n\nfunction jsonResponse(obj) {\n  return ContentService.createTextOutput(JSON.stringify(obj))\n    .setMimeType(ContentService.MimeType.JSON);\n}";

    // Dán link Google Apps Script Web App của QNC vào đây để cố định vĩnh viễn trên mọi thiết bị:
    const DEFAULT_GAS_URL = "https://script.google.com/macros/s/AKfycbwkZNPSiOJsEGjhcRR2i7P2e5u0CzXSrk7-9U9zXaKEsU7ajVgF8a2EmtoMkf66BVex/exec";
    // Cấu hình mặc định Ngân hàng & Telegram (tự động cập nhật khi bấm Tải Bản Gắn Sẵn Link):
    const DEFAULT_APP_CONFIG = {
  "bankCode": "ICB",
  "accNo": "110002954797",
  "accName": "CONG TY TNHH MTV CONG NGHE QNC",
  "tgBotToken": "AKfycbwkZNPSiOJsEGjhcRR2i7P2e5u0CzXSrk7-9U9zXaKEsU7ajVgF8a2EmtoMkf66BVex",
  "tgChatId": "-1001929860295",
  "tgAutoNotify": "false"
};

    const DEFAULT_USERS = [
      { username: 'admin', password: 'qnc2026', fullName: 'Quản trị QNC', role: 'admin' },
      { username: 'kho', password: '123456', fullName: 'Thủ kho QNC', role: 'kho' },
      { username: 'kythuat', password: '123456', fullName: 'Kỹ thuật viên QNC', role: 'kythuat' }
    ];

    function getActiveGasUrl() {
      const stored = (localStorage.getItem('qnc_gas_url') || '').trim();
      if (stored && stored.startsWith('https://script.google.com/')) return stored;
      if (DEFAULT_GAS_URL && DEFAULT_GAS_URL.startsWith('https://script.google.com/')) return DEFAULT_GAS_URL.trim();
      return '';
    }

    let usersList = [];
    let currentUser = null;
    let inventory = [];
    let transactions = [];
    let inboundCart = [];
    let outboundCart = [];
    let onlyLowStock = false;

    function initApp() {
      document.getElementById('gasCodeBlock').textContent = GAS_SOURCE_TEXT;

      const savedUsers = localStorage.getItem('qnc_warehouse_users_v1');
      if (savedUsers) {
        usersList = JSON.parse(savedUsers);
      } else {
        usersList = JSON.parse(JSON.stringify(DEFAULT_USERS));
        localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      }

      const savedInv = localStorage.getItem('qnc_warehouse_inventory_v2');
      const savedTx = localStorage.getItem('qnc_warehouse_transactions_v2');
      if (savedInv) {
        inventory = JSON.parse(savedInv);
      } else {
        inventory = JSON.parse(JSON.stringify(INITIAL_INVENTORY));
        saveLocalState();
      }
      if (savedTx) {
        transactions = JSON.parse(savedTx);
      }

      const savedGasUrl = getActiveGasUrl();
      if (savedGasUrl) {
        localStorage.setItem('qnc_gas_url', savedGasUrl);
      }
      document.getElementById('gasWebAppUrl').value = savedGasUrl;
      applyConfigToInputs();

      // Xóa mọi phiên đăng nhập lưu vĩnh viễn cũ; chỉ giữ phiên tạm trong tab hiện tại (đóng trình duyệt là bắt đăng nhập lại)
      localStorage.removeItem('qnc_current_user');
      const sessionUserStr = sessionStorage.getItem('qnc_current_user');
      if (sessionUserStr) {
        try {
          currentUser = JSON.parse(sessionUserStr);
          enterApp();
        } catch (e) {}
      }

      if (savedGasUrl) {
        pullFromCloud(false);
      }
    }

    function toggleQuickAccounts() {
      const box = document.getElementById('quickAccountsBox');
      box.classList.toggle('hidden');
    }

    function handleLogin(e) {
      e.preventDefault();
      const uName = document.getElementById('loginUsername').value.trim().toLowerCase();
      const uPass = document.getElementById('loginPassword').value.trim();
      const errBox = document.getElementById('loginErrorMsg');

      const found = usersList.find(u => u.username.toLowerCase() === uName && u.password === uPass);
      if (!found) {
        errBox.textContent = '❌ Sai tên đăng nhập hoặc mật khẩu!';
        errBox.classList.remove('hidden');
        return;
      }

      errBox.classList.add('hidden');
      currentUser = found;
      localStorage.removeItem('qnc_current_user');
      sessionStorage.setItem('qnc_current_user', JSON.stringify(found));
      enterApp();
    }

    function logoutUser() {
      localStorage.removeItem('qnc_current_user');
      sessionStorage.removeItem('qnc_current_user');
      currentUser = null;
      document.getElementById('appShell').classList.add('hidden');
      document.getElementById('loginOverlay').classList.remove('hidden');
      document.getElementById('loginPassword').value = '';
    }

    function getRoleLabel(role) {
      if (role === 'admin') return 'Quản trị viên';
      if (role === 'kho') return 'Thủ kho';
      return 'Kỹ thuật / Bán hàng';
    }

    function enterApp() {
      document.getElementById('loginOverlay').classList.add('hidden');
      document.getElementById('appShell').classList.remove('hidden');

      document.getElementById('currentUserDisplay').textContent = currentUser.fullName || currentUser.username;
      document.getElementById('currentRoleDisplay').textContent = getRoleLabel(currentUser.role);
      document.getElementById('inStaff').value = currentUser.fullName || currentUser.username;

      applyRolePermissions();
      updateVoucherCodes();
      refreshAll();
    }

    function applyRolePermissions() {
      const role = currentUser.role;
      const isAdmin = role === 'admin';
      const isKTV = role === 'kythuat';

      // Chỉ Admin mới thấy khung Quản lý User
      document.getElementById('userManagementCard').style.display = isAdmin ? 'block' : 'none';

      // Kỹ thuật viên không nhập kho / không sửa giá gốc / không import đè Excel
      document.getElementById('nav-inbound').style.display = isKTV ? 'none' : 'inline-block';
      document.getElementById('mnav-inbound').style.display = isKTV ? 'none' : 'flex';
      document.getElementById('btnAddProduct').style.display = isKTV ? 'none' : 'flex';
      document.getElementById('btnImportExcelWrap').style.display = isAdmin ? 'flex' : 'none';
    }

    // USER MANAGEMENT FUNCTIONS
    function renderUsersTable() {
      const tbody = document.getElementById('usersTableBody');
      if (!tbody) return;
      tbody.innerHTML = '';
      usersList.forEach((u, idx) => {
        const isProtected = u.username === 'admin';
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-blue-700">${u.username}</td>
          <td class="p-2.5 font-medium">${u.fullName}</td>
          <td class="p-2.5 text-xs">
            <span class="px-2 py-0.5 rounded-full font-semibold ${u.role === 'admin' ? 'bg-purple-100 text-purple-800' : (u.role === 'kho' ? 'bg-emerald-100 text-emerald-800' : 'bg-sky-100 text-sky-800')}">
              ${getRoleLabel(u.role)}
            </span>
          </td>
          <td class="p-2.5 font-mono text-xs text-slate-600">${u.password}</td>
          <td class="p-2.5 text-center space-x-1">
            <button onclick="changeUserPassword(${idx})" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-medium">🔑 Đổi MK</button>
            ${!isProtected ? `<button onclick="deleteUser(${idx})" class="px-2 py-1 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded text-xs font-medium">Xóa</button>` : ''}
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    async function addNewUser() {
      const username = document.getElementById('newUsername').value.trim().toLowerCase();
      const password = document.getElementById('newPassword').value.trim();
      const fullName = document.getElementById('newFullName').value.trim();
      const role = document.getElementById('newUserRole').value;

      if (!username || !password || !fullName) {
        alert('Vui lòng nhập đầy đủ Tên đăng nhập, Mật khẩu và Họ tên!');
        return;
      }
      if (usersList.some(u => u.username === username)) {
        alert('Tên đăng nhập này đã tồn tại!');
        return;
      }

      usersList.push({ username, password, fullName, role });
      localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      document.getElementById('newUsername').value = '';
      document.getElementById('newPassword').value = '';
      document.getElementById('newFullName').value = '';
      renderUsersTable();
      showToast(`✅ Đã tạo tài khoản "${username}"!`);
      await syncUsersToCloud();
    }

    async function changeUserPassword(idx) {
      const newPass = prompt(`Nhập mật khẩu mới cho tài khoản "${usersList[idx].username}":`, usersList[idx].password);
      if (newPass && newPass.trim()) {
        usersList[idx].password = newPass.trim();
        localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
        renderUsersTable();
        showToast('✅ Đã cập nhật mật khẩu!');
        await syncUsersToCloud();
      }
    }

    async function deleteUser(idx) {
      if (!confirm(`Xóa tài khoản "${usersList[idx].username}"?`)) return;
      usersList.splice(idx, 1);
      localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
      renderUsersTable();
      showToast('🗑️ Đã xóa tài khoản!');
      await syncUsersToCloud();
    }

    async function syncUsersToCloud() {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;
      try {
        await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'syncUsers', users: usersList })
        });
      } catch (e) {}
    }

    function saveLocalState() {
      localStorage.setItem('qnc_warehouse_inventory_v2', JSON.stringify(inventory));
      localStorage.setItem('qnc_warehouse_transactions_v2', JSON.stringify(transactions));
    }

    function setCloudBadge(state, text) {
      const badge = document.getElementById('cloudStatusBadge');
      badge.className = 'cursor-pointer text-[10px] sm:text-xs px-2 py-0.5 rounded-full font-medium border ';
      if (state === 'ok') {
        badge.className += 'bg-emerald-500/20 text-emerald-300 border-emerald-500/40';
      } else if (state === 'syncing') {
        badge.className += 'bg-sky-500/20 text-sky-300 border-sky-500/40';
      } else if (state === 'error') {
        badge.className += 'bg-rose-500/20 text-rose-300 border-rose-500/40';
      } else {
        badge.className += 'bg-amber-500/20 text-amber-300 border-amber-500/40';
      }
      badge.textContent = text;
    }

    async function pushToCloud(txRecord = null) {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;

      setCloudBadge('syncing', '☁️ Đang đồng bộ...');
      try {
        const res = await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'syncAll',
            inventory: inventory,
            transaction: txRecord
          })
        });
        const data = await res.json();
        if (data.status === 'ok') {
          const timeStr = new Date().toLocaleTimeString('vi-VN');
          setCloudBadge('ok', '🟢 Cloud Đã Đồng Bộ');
          document.getElementById('syncLastTime').textContent = 'Đồng bộ lúc ' + timeStr;
        } else {
          setCloudBadge('error', '🔴 Lỗi Cloud');
        }
      } catch (err) {
        setCloudBadge('error', '🔴 Mất kết nối Cloud');
      }
    }

    async function pullFromCloud(notifyUser = true) {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) {
        if (notifyUser) {
          switchTab('sync');
          alert('Vui lòng dán Google Apps Script Web App URL vào ô cấu hình trước!');
        }
        return;
      }

      setCloudBadge('syncing', '🔄 Đang tải...');
      try {
        const res = await fetch(`${gasUrl}?action=getAll&t=${Date.now()}`);
        const data = await res.json();
        if (data.status === 'ok') {
          if (Array.isArray(data.inventory) && data.inventory.length > 0) {
            inventory = data.inventory;
          }
          if (Array.isArray(data.transactions)) {
            transactions = data.transactions;
          }
          if (Array.isArray(data.users) && data.users.length > 0) {
            usersList = data.users;
            localStorage.setItem('qnc_warehouse_users_v1', JSON.stringify(usersList));
          }
          if (data.config && typeof data.config === 'object') {
            if (data.config.bankCode) localStorage.setItem('qnc_bank_code', data.config.bankCode);
            if (data.config.accNo) localStorage.setItem('qnc_bank_accno', data.config.accNo);
            if (data.config.accName) localStorage.setItem('qnc_bank_accname', data.config.accName);
            if (data.config.tgBotToken !== undefined) localStorage.setItem('qnc_tg_token', data.config.tgBotToken);
            if (data.config.tgChatId !== undefined) localStorage.setItem('qnc_tg_chatid', data.config.tgChatId);
            if (data.config.tgAutoNotify !== undefined) localStorage.setItem('qnc_tg_autonotify', data.config.tgAutoNotify);
            applyConfigToInputs();
          }
          saveLocalState();
          updateVoucherCodes();
          refreshAll();
          const timeStr = new Date().toLocaleTimeString('vi-VN');
          setCloudBadge('ok', '🟢 Cloud Đã Đồng Bộ');
          document.getElementById('syncLastTime').textContent = 'Cập nhật lúc ' + timeStr;
          const loginNote = document.getElementById('loginCloudSyncNote');
          if (loginNote) {
            loginNote.textContent = '🟢 Đã đồng bộ tài khoản & kho từ Google Sheets';
            loginNote.classList.remove('hidden');
          }
          if (notifyUser) showToast('✅ Đã tải dữ liệu & danh sách User mới nhất từ Cloud!');
        } else {
          setCloudBadge('error', '🔴 Lỗi dữ liệu Cloud');
        }
      } catch (err) {
        setCloudBadge('error', '🔴 Lỗi kết nối Cloud');
        if (notifyUser) showToast('⚠️ Không kết nối được Google Sheets, đang dùng bản lưu offline.');
      }
    }

    async function saveGasUrlAndPush() {
      const url = document.getElementById('gasWebAppUrl').value.trim();
      if (!url || !url.startsWith('https://script.google.com/')) {
        alert('URL chưa đúng định dạng Google Apps Script (bắt đầu bằng https://script.google.com/...)');
        return;
      }
      localStorage.setItem('qnc_gas_url', url);
      showToast('⏳ Đang đẩy dữ liệu kho & tài khoản lên Google Sheets...');
      await pushToCloud(null);
      await syncUsersToCloud();
      await syncConfigToCloud();
      showToast('✅ Đã kết nối & đồng bộ xong kho, tài khoản & cấu hình lên Google Sheets!');
    }

    function refreshAll() {
      updateKPIs();
      populateGroupDropdowns();
      renderInventory();
      populateProductSelects();
      renderHistory();
      renderUsersTable();
    }

    function formatVND(num) {
      return Number(num || 0).toLocaleString('vi-VN') + ' đ';
    }

    function showToast(msg) {
      const t = document.getElementById('toast');
      t.textContent = msg;
      t.classList.remove('translate-y-20', 'opacity-0');
      setTimeout(() => {
        t.classList.add('translate-y-20', 'opacity-0');
      }, 3000);
    }

    function switchTab(tabName) {
      document.querySelectorAll('.tab-section').forEach(el => el.classList.add('hidden'));
      document.getElementById('tab-' + tabName).classList.remove('hidden');

      document.querySelectorAll('.nav-btn').forEach(btn => {
        btn.classList.remove('bg-blue-600', 'text-white');
        btn.classList.add('text-slate-300');
      });
      const activeNav = document.getElementById('nav-' + tabName);
      if (activeNav) {
        activeNav.classList.add('bg-blue-600', 'text-white');
        activeNav.classList.remove('text-slate-300');
      }

      document.querySelectorAll('.mnav-btn').forEach(btn => {
        btn.classList.remove('text-blue-600', 'font-semibold');
        btn.classList.add('text-slate-500');
      });
      const activeMNav = document.getElementById('mnav-' + tabName);
      if (activeMNav) {
        activeMNav.classList.add('text-blue-600', 'font-semibold');
        activeMNav.classList.remove('text-slate-500');
      }
    }

    function updateKPIs() {
      const totalSkus = inventory.length;
      const groups = new Set(inventory.map(i => i.MaSP));
      const totalQty = inventory.reduce((sum, i) => sum + Number(i.TonKho || 0), 0);
      const totalVal = inventory.reduce((sum, i) => sum + (Number(i.TonKho || 0) * Number(i.GiaBan || 0)), 0);
      const lowCount = inventory.filter(i => Number(i.TonKho || 0) <= 1).length;

      document.getElementById('badgeCount').textContent = totalSkus;
      document.getElementById('kpiTotalSkus').textContent = totalSkus;
      document.getElementById('kpiTotalGroups').textContent = `${groups.size} nhóm MaSP`;
      document.getElementById('kpiTotalQty').textContent = totalQty.toLocaleString('vi-VN');
      document.getElementById('kpiTotalValue').textContent = formatVND(totalVal);
      document.getElementById('kpiLowStock').textContent = lowCount;
    }

    function populateGroupDropdowns() {
      const groups = [...new Set(inventory.map(i => i.MaSP))].sort();
      const filterSel = document.getElementById('groupFilter');
      const currentVal = filterSel.value;
      filterSel.innerHTML = '<option value="">Tất cả MaSP (' + groups.length + ')</option>';
      const datalist = document.getElementById('maspSuggestions');
      datalist.innerHTML = '';

      groups.forEach(g => {
        const opt = document.createElement('option');
        opt.value = g;
        opt.textContent = g;
        filterSel.appendChild(opt);

        const dopt = document.createElement('option');
        dopt.value = g;
        datalist.appendChild(dopt);
      });
      filterSel.value = currentVal;
    }

    function toggleLowStockFilter() {
      onlyLowStock = !onlyLowStock;
      const btn = document.getElementById('btnLowFilter');
      if (onlyLowStock) {
        btn.classList.add('bg-amber-100', 'border-amber-400', 'text-amber-800');
      } else {
        btn.classList.remove('bg-amber-100', 'border-amber-400', 'text-amber-800');
      }
      renderInventory();
    }

    function filterLowStock() {
      switchTab('inventory');
      onlyLowStock = true;
      document.getElementById('btnLowFilter').classList.add('bg-amber-100', 'border-amber-400', 'text-amber-800');
      renderInventory();
    }

    function renderInventory() {
      const q = document.getElementById('searchInput').value.toLowerCase().trim();
      const grp = document.getElementById('groupFilter').value;
      const tbody = document.getElementById('inventoryTableBody');
      tbody.innerHTML = '';

      const isKTV = currentUser && currentUser.role === 'kythuat';

      let filtered = inventory.map((item, idx) => ({ ...item, _idx: idx })).filter(item => {
        const matchQ = !q || item.MaSP.toLowerCase().includes(q) || item.TenSP.toLowerCase().includes(q) || (item.GhiChu && item.GhiChu.toLowerCase().includes(q));
        const matchG = !grp || item.MaSP === grp;
        const matchLow = !onlyLowStock || Number(item.TonKho) <= 1;
        return matchQ && matchG && matchLow;
      });

      if (filtered.length === 0) {
        tbody.innerHTML = '<tr><td colspan="8" class="p-6 text-center text-slate-400">Không tìm thấy linh kiện phù hợp</td></tr>';
        return;
      }

      filtered.forEach((item, i) => {
        const qty = Number(item.TonKho || 0);
        let qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800">${qty}</span>`;
        if (qty === 0) qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-rose-100 text-rose-700">Hết (0)</span>`;
        else if (qty === 1) qtyBadge = `<span class="px-2.5 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-800">${qty}</span>`;

        const tr = document.createElement('tr');
        tr.className = 'hover:bg-slate-50 transition';
        tr.innerHTML = `
          <td class="py-2.5 px-3 text-center text-slate-400 text-xs">${i + 1}</td>
          <td class="py-2.5 px-3 font-mono font-bold text-xs text-blue-700">${item.MaSP}</td>
          <td class="py-2.5 px-3 font-medium text-slate-800">${item.TenSP}</td>
          <td class="py-2.5 px-3 text-center">${qtyBadge}</td>
          <td class="py-2.5 px-3 text-right font-semibold text-slate-700">${Number(item.GiaBan).toLocaleString('vi-VN')}</td>
          <td class="py-2.5 px-3 text-center text-slate-600 text-xs">${item.DonVi}</td>
          <td class="py-2.5 px-3 text-xs text-slate-500">${item.GhiChu || '—'}</td>
          <td class="py-2.5 px-3 text-center whitespace-nowrap">
            ${!isKTV ? `<button onclick="quickInbound(${item._idx})" class="px-2 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 rounded text-xs font-semibold mr-1" title="Nhập thêm">+Nhập</button>` : ''}
            <button onclick="quickOutbound(${item._idx})" class="px-2 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded text-xs font-semibold mr-1" title="Xuất bán">-Xuất</button>
            ${!isKTV ? `<button onclick="openEditProductModal(${item._idx})" class="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded text-xs" title="Sửa">✏️</button>` : ''}
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function quickInbound(idx) {
      switchTab('inbound');
      document.getElementById('inProductSelect').value = idx;
      onSelectInboundProduct();
      document.getElementById('inQty').focus();
    }

    function quickOutbound(idx) {
      switchTab('outbound');
      document.getElementById('outProductSelect').value = idx;
      onSelectOutboundProduct();
      document.getElementById('outQty').focus();
    }

    function populateProductSelects() {
      const inSel = document.getElementById('inProductSelect');
      const outSel = document.getElementById('outProductSelect');
      inSel.innerHTML = '';
      outSel.innerHTML = '';

      inventory.forEach((item, idx) => {
        const label = `[${item.MaSP}] ${item.TenSP} (Tồn: ${item.TonKho} ${item.DonVi})`;
        const opt1 = document.createElement('option');
        opt1.value = idx;
        opt1.textContent = label;
        inSel.appendChild(opt1);

        const opt2 = document.createElement('option');
        opt2.value = idx;
        opt2.textContent = label;
        outSel.appendChild(opt2);
      });

      onSelectInboundProduct();
      onSelectOutboundProduct();
    }

    function onSelectInboundProduct() {
      const idx = document.getElementById('inProductSelect').value;
      if (inventory[idx]) {
        document.getElementById('inNoteUpdate').value = inventory[idx].GhiChu || '';
      }
    }

    function onSelectOutboundProduct() {
      const idx = document.getElementById('outProductSelect').value;
      if (inventory[idx]) {
        document.getElementById('outPrice').value = inventory[idx].GiaBan || 0;
      }
    }

    function openAddProductModal() {
      document.getElementById('modalTitle').textContent = 'Thêm Linh Kiện / Thiết Bị Mới';
      document.getElementById('editIndex').value = '-1';
      document.getElementById('mMaSP').value = '';
      document.getElementById('mTenSP').value = '';
      document.getElementById('mTonKho').value = '1';
      document.getElementById('mGiaBan').value = '0';
      document.getElementById('mDonVi').value = 'Cái';
      document.getElementById('mGhiChu').value = '';
      document.getElementById('productModal').classList.remove('hidden');
    }

    function openEditProductModal(idx) {
      const item = inventory[idx];
      document.getElementById('modalTitle').textContent = 'Cập Nhật Thông Tin Sản Phẩm';
      document.getElementById('editIndex').value = idx;
      document.getElementById('mMaSP').value = item.MaSP;
      document.getElementById('mTenSP').value = item.TenSP;
      document.getElementById('mTonKho').value = item.TonKho;
      document.getElementById('mGiaBan').value = item.GiaBan;
      document.getElementById('mDonVi').value = item.DonVi;
      document.getElementById('mGhiChu').value = item.GhiChu || '';
      document.getElementById('productModal').classList.remove('hidden');
    }

    function closeProductModal() {
      document.getElementById('productModal').classList.add('hidden');
    }

    async function saveProductModal() {
      const idx = parseInt(document.getElementById('editIndex').value);
      const ma = document.getElementById('mMaSP').value.trim().toUpperCase();
      const ten = document.getElementById('mTenSP').value.trim();
      const ton = parseInt(document.getElementById('mTonKho').value) || 0;
      const gia = parseInt(document.getElementById('mGiaBan').value) || 0;
      const dv = document.getElementById('mDonVi').value.trim() || 'Cái';
      const gc = document.getElementById('mGhiChu').value.trim();

      if (!ma || !ten) {
        alert('Vui lòng nhập đầy đủ MaSP và TenSP!');
        return;
      }

      const obj = { MaSP: ma, TenSP: ten, TonKho: ton, GiaBan: gia, DonVi: dv, GhiChu: gc };
      if (idx >= 0) {
        inventory[idx] = obj;
        showToast('✅ Đã cập nhật thông tin sản phẩm');
      } else {
        inventory.push(obj);
        inventory.sort((a, b) => a.MaSP.localeCompare(b.MaSP));
        showToast('✅ Đã thêm mã sản phẩm mới vào kho');
      }

      saveLocalState();
      refreshAll();
      closeProductModal();
      await pushToCloud(null);
    }

    // INBOUND LOGIC
    function addToInboundCart() {
      const idx = parseInt(document.getElementById('inProductSelect').value);
      const qty = parseInt(document.getElementById('inQty').value) || 0;
      const cost = parseInt(document.getElementById('inCostPrice').value) || 0;
      const note = document.getElementById('inNoteUpdate').value.trim();

      if (qty <= 0) {
        alert('Số lượng nhập phải lớn hơn 0');
        return;
      }

      const item = inventory[idx];
      inboundCart.push({
        invIndex: idx,
        MaSP: item.MaSP,
        TenSP: item.TenSP,
        DonVi: item.DonVi,
        qty: qty,
        costPrice: cost,
        newNote: note
      });
      renderInboundCart();
    }

    function renderInboundCart() {
      const tbody = document.getElementById('inboundCartBody');
      if (inboundCart.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có linh kiện nào trong phiếu nhập</td></tr>';
        return;
      }
      tbody.innerHTML = '';
      inboundCart.forEach((c, i) => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-xs text-blue-700">${c.MaSP}</td>
          <td class="p-2.5 text-xs font-medium">${c.TenSP}</td>
          <td class="p-2.5 text-center font-bold text-emerald-700">+${c.qty} ${c.DonVi}</td>
          <td class="p-2.5 text-right text-xs">${c.costPrice ? formatVND(c.costPrice) : '—'}</td>
          <td class="p-2.5 text-xs text-slate-500">${c.newNote || '—'}</td>
          <td class="p-2.5 text-center"><button onclick="inboundCart.splice(${i},1);renderInboundCart()" class="text-rose-500 font-bold">✕</button></td>
        `;
        tbody.appendChild(tr);
      });
    }

    function clearInboundCart() {
      inboundCart = [];
      renderInboundCart();
    }

    async function submitInboundVoucher() {
      if (inboundCart.length === 0) {
        alert('Vui lòng thêm ít nhất 1 sản phẩm vào phiếu nhập!');
        return;
      }
      const supplier = document.getElementById('inSupplier').value.trim() || 'Nhà cung cấp';
      const staff = document.getElementById('inStaff').value.trim() || (currentUser ? currentUser.fullName : 'Kho QNC');
      const code = document.getElementById('inboundVoucherCode').textContent;

      let totalAmount = 0;
      inboundCart.forEach(c => {
        inventory[c.invIndex].TonKho = Number(inventory[c.invIndex].TonKho || 0) + c.qty;
        if (c.newNote) {
          inventory[c.invIndex].GhiChu = c.newNote;
        }
        totalAmount += (c.qty * c.costPrice);
      });

      const txRecord = {
        id: code,
        time: new Date().toLocaleString('vi-VN'),
        type: 'NHẬP KHO',
        subType: 'Nhập hàng',
        partner: `${supplier} (Nhận: ${staff})`,
        phone: '',
        items: JSON.parse(JSON.stringify(inboundCart)),
        total: totalAmount,
        createdBy: currentUser ? currentUser.fullName : staff
      };

      transactions.unshift(txRecord);
      saveLocalState();
      clearInboundCart();
      updateVoucherCodes();
      refreshAll();
      showToast(`✅ Đã hoàn tất phiếu nhập ${code} & cộng tồn kho!`);

      await pushToCloud(txRecord);
      if (document.getElementById('tgAutoNotify').checked) {
        sendTelegramMessage(txRecord);
      }
    }

    // OUTBOUND LOGIC
    function addToOutboundCart() {
      const idx = parseInt(document.getElementById('outProductSelect').value);
      const qty = parseInt(document.getElementById('outQty').value) || 0;
      const price = parseInt(document.getElementById('outPrice').value) || 0;
      const serial = document.getElementById('outSerial').value.trim();

      const item = inventory[idx];
      if (qty <= 0) {
        alert('Số lượng xuất phải lớn hơn 0');
        return;
      }
      if (qty > Number(item.TonKho)) {
        alert(`Cảnh báo: Tồn kho hiện tại của "${item.TenSP}" chỉ còn ${item.TonKho} ${item.DonVi}!`);
        return;
      }

      outboundCart.push({
        invIndex: idx,
        MaSP: item.MaSP,
        TenSP: item.TenSP,
        DonVi: item.DonVi,
        qty: qty,
        price: price,
        serial: serial
      });
      document.getElementById('outSerial').value = '';
      renderOutboundCart();
    }

    function renderOutboundCart() {
      const tbody = document.getElementById('outboundCartBody');
      if (outboundCart.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="p-4 text-center text-slate-400 text-xs">Chưa có sản phẩm nào trong phiếu xuất</td></tr>';
        document.getElementById('outboundTotalAmount').textContent = '0 đ';
        updateLiveOutboundQr(0);
        return;
      }
      tbody.innerHTML = '';
      let total = 0;
      outboundCart.forEach((c, i) => {
        const lineTotal = c.qty * c.price;
        total += lineTotal;
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-2.5 font-mono font-bold text-xs text-indigo-700">${c.MaSP}</td>
          <td class="p-2.5 text-xs">
            <div class="font-medium">${c.TenSP}</div>
            ${c.serial ? `<div class="text-[11px] text-slate-500">SN/BH: ${c.serial}</div>` : ''}
          </td>
          <td class="p-2.5 text-center font-bold">${c.qty} ${c.DonVi}</td>
          <td class="p-2.5 text-right text-xs">${Number(c.price).toLocaleString('vi-VN')}</td>
          <td class="p-2.5 text-right font-semibold text-xs">${Number(lineTotal).toLocaleString('vi-VN')}</td>
          <td class="p-2.5 text-center"><button onclick="outboundCart.splice(${i},1);renderOutboundCart()" class="text-rose-500 font-bold">✕</button></td>
        `;
        tbody.appendChild(tr);
      });
      document.getElementById('outboundTotalAmount').textContent = formatVND(total);
      updateLiveOutboundQr(total);
    }

    function clearOutboundCart() {
      outboundCart = [];
      renderOutboundCart();
    }

    async function submitOutboundVoucher(shouldPrint) {
      if (outboundCart.length === 0) {
        alert('Vui lòng thêm ít nhất 1 sản phẩm vào phiếu xuất!');
        return;
      }
      const outType = document.getElementById('outType').value;
      const customer = document.getElementById('outCustomer').value.trim() || 'Khách lẻ';
      const phone = document.getElementById('outPhone').value.trim();
      const code = document.getElementById('outboundVoucherCode').textContent;

      let totalAmount = 0;
      outboundCart.forEach(c => {
        inventory[c.invIndex].TonKho = Math.max(0, Number(inventory[c.invIndex].TonKho || 0) - c.qty);
        totalAmount += (c.qty * c.price);
      });

      const txRecord = {
        id: code,
        time: new Date().toLocaleString('vi-VN'),
        type: 'XUẤT KHO',
        subType: outType,
        partner: customer,
        phone: phone,
        items: JSON.parse(JSON.stringify(outboundCart)),
        total: totalAmount,
        createdBy: currentUser ? currentUser.fullName : ''
      };

      transactions.unshift(txRecord);
      saveLocalState();
      clearOutboundCart();
      updateVoucherCodes();
      refreshAll();
      showToast(`✅ Đã xuất kho phiếu ${code} & trừ tồn kho!`);

      if (shouldPrint) {
        printVoucher(txRecord);
      }

      await pushToCloud(txRecord);
      if (document.getElementById('tgAutoNotify').checked) {
        sendTelegramMessage(txRecord);
      }
    }

    function updateVoucherCodes() {
      const now = new Date();
      const dStr = now.getFullYear().toString() + String(now.getMonth() + 1).padStart(2, '0') + String(now.getDate()).padStart(2, '0');
      const count = transactions.length + 1;
      document.getElementById('inboundVoucherCode').textContent = `PN-${dStr}-${String(count).padStart(2, '0')}`;
      document.getElementById('outboundVoucherCode').textContent = `PX-${dStr}-${String(count).padStart(2, '0')}`;
    }

    // APP CONFIG SYNC (BANK + TELEGRAM)
    function getBankConfig() {
      return {
        bankCode: localStorage.getItem('qnc_bank_code') || DEFAULT_APP_CONFIG.bankCode || 'ICB',
        accNo: localStorage.getItem('qnc_bank_accno') || DEFAULT_APP_CONFIG.accNo || '110002954797',
        accName: localStorage.getItem('qnc_bank_accname') || DEFAULT_APP_CONFIG.accName || 'CONG TY TNHH MTV CONG NGHE QNC'
      };
    }

    function getTelegramConfig() {
      return {
        token: (localStorage.getItem('qnc_tg_token') || DEFAULT_APP_CONFIG.tgBotToken || '').trim(),
        chatId: (localStorage.getItem('qnc_tg_chatid') || DEFAULT_APP_CONFIG.tgChatId || '').trim(),
        autoNotify: (localStorage.getItem('qnc_tg_autonotify') || DEFAULT_APP_CONFIG.tgAutoNotify || 'false') === 'true'
      };
    }

    function applyConfigToInputs() {
      const bCfg = getBankConfig();
      if (document.getElementById('bankCodeInput')) document.getElementById('bankCodeInput').value = bCfg.bankCode;
      if (document.getElementById('bankAccNoInput')) document.getElementById('bankAccNoInput').value = bCfg.accNo;
      if (document.getElementById('bankAccNameInput')) document.getElementById('bankAccNameInput').value = bCfg.accName;

      const tCfg = getTelegramConfig();
      if (document.getElementById('tgBotToken')) document.getElementById('tgBotToken').value = tCfg.token;
      if (document.getElementById('tgChatId')) document.getElementById('tgChatId').value = tCfg.chatId;
      if (document.getElementById('tgAutoNotify')) document.getElementById('tgAutoNotify').checked = tCfg.autoNotify;

      updateLiveOutboundQr(getCurrentOutboundTotal());
    }

    async function syncConfigToCloud() {
      const gasUrl = getActiveGasUrl();
      if (!gasUrl) return;
      const bCfg = getBankConfig();
      const tCfg = getTelegramConfig();
      try {
        await fetch(gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'syncConfig',
            config: {
              bankCode: bCfg.bankCode,
              accNo: bCfg.accNo,
              accName: bCfg.accName,
              tgBotToken: tCfg.token,
              tgChatId: tCfg.chatId,
              tgAutoNotify: tCfg.autoNotify ? 'true' : 'false'
            }
          })
        });
      } catch (e) {}
    }

    async function saveBankConfig() {
      const code = document.getElementById('bankCodeInput').value.trim() || 'ICB';
      const no = document.getElementById('bankAccNoInput').value.trim() || '110002954797';
      const name = document.getElementById('bankAccNameInput').value.trim().toUpperCase() || 'CONG TY TNHH MTV CONG NGHE QNC';
      localStorage.setItem('qnc_bank_code', code);
      localStorage.setItem('qnc_bank_accno', no);
      localStorage.setItem('qnc_bank_accname', name);
      updateLiveOutboundQr(getCurrentOutboundTotal());
      showToast('⏳ Đang lưu & đồng bộ thông tin ngân hàng lên Cloud...');
      await syncConfigToCloud();
      showToast('💾 Đã lưu & đồng bộ tài khoản VietQR lên Google Sheets!');
    }

    function buildVietQrUrl(amount, addInfo) {
      const cfg = getBankConfig();
      const amt = Math.max(0, Math.round(Number(amount || 0)));
      const info = encodeURIComponent(addInfo || 'THANH TOAN QNC');
      const name = encodeURIComponent(cfg.accName);
      return `https://img.vietqr.io/image/${cfg.bankCode}-${cfg.accNo}-compact2.png?amount=${amt}&addInfo=${info}&accountName=${name}`;
    }

    function getCurrentOutboundTotal() {
      return outboundCart.reduce((sum, c) => sum + (c.qty * c.price), 0);
    }

    function updateLiveOutboundQr(totalAmount) {
      const cfg = getBankConfig();
      const code = document.getElementById('outboundVoucherCode') ? document.getElementById('outboundVoucherCode').textContent : 'QNC';
      const addInfo = `TT ${code}`;
      const imgEl = document.getElementById('outboundLiveQrImg');
      if (imgEl) {
        imgEl.src = buildVietQrUrl(totalAmount, addInfo);
      }
      const nameEl = document.getElementById('qrAccountNameDisplay');
      const noEl = document.getElementById('qrAccountNoDisplay');
      const amtEl = document.getElementById('qrAmountDisplay');
      if (nameEl) nameEl.textContent = cfg.accName;
      if (noEl) noEl.textContent = `STK: ${cfg.accNo} • ${cfg.bankCode === 'ICB' ? 'VietinBank' : cfg.bankCode}`;
      if (amtEl) amtEl.textContent = formatVND(totalAmount);
    }

    function openQrModal(amount, addInfo) {
      const cfg = getBankConfig();
      document.getElementById('modalQrImg').src = buildVietQrUrl(amount, addInfo);
      document.getElementById('modalQrAccName').textContent = cfg.accName;
      document.getElementById('modalQrBankInfo').textContent = `${cfg.bankCode === 'ICB' ? 'VietinBank' : cfg.bankCode} • STK: ${cfg.accNo}`;
      document.getElementById('modalQrAmount').textContent = formatVND(amount);
      document.getElementById('modalQrContent').textContent = `Nội dung CK: ${addInfo}`;
      document.getElementById('qrPaymentModal').classList.remove('hidden');
    }

    function openQrModalFromOutbound() {
      const total = getCurrentOutboundTotal();
      const code = document.getElementById('outboundVoucherCode').textContent;
      openQrModal(total, `TT ${code}`);
    }

    function openQrByHistoryIndex(idx) {
      const tx = transactions[idx];
      if (!tx) return;
      openQrModal(tx.total, `TT ${tx.id}`);
    }

    function closeQrModal() {
      document.getElementById('qrPaymentModal').classList.add('hidden');
    }

    function renderHistory() {
      const tbody = document.getElementById('historyTableBody');
      if (transactions.length === 0) {
        tbody.innerHTML = '<tr><td colspan="8" class="p-6 text-center text-slate-400">Chưa có giao dịch nhập/xuất nào được ghi nhận</td></tr>';
        return;
      }
      tbody.innerHTML = '';
      transactions.forEach((tx, idx) => {
        const isIn = tx.type === 'NHẬP KHO';
        const badge = isIn
          ? '<span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 text-xs font-bold">NHẬP KHO</span>'
          : '<span class="px-2 py-0.5 rounded bg-indigo-100 text-indigo-800 text-xs font-bold">XUẤT KHO</span>';
        const summaryItems = tx.items.map(i => `${i.TenSP} (x${i.qty})`).join(', ');
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td class="p-3 font-mono font-bold text-xs">${tx.id}</td>
          <td class="p-3 text-xs text-slate-500">${tx.time}</td>
          <td class="p-3">${badge}</td>
          <td class="p-3 text-xs font-medium">${tx.partner} ${tx.phone ? ' - ' + tx.phone : ''}</td>
          <td class="p-3 text-xs text-slate-600">${tx.createdBy || '—'}</td>
          <td class="p-3 text-xs text-slate-600 max-w-xs truncate" title="${summaryItems}">${summaryItems}</td>
          <td class="p-3 text-right font-bold text-xs">${formatVND(tx.total)}</td>
          <td class="p-3 text-center whitespace-nowrap space-x-1">
            ${!isIn ? `<button onclick='openQrByHistoryIndex(${idx})' class="px-2 py-1 bg-sky-50 hover:bg-sky-100 text-sky-700 rounded text-xs font-semibold" title="Hiện mã QR thanh toán">📱 QR</button>` : ''}
            <button onclick='printVoucherByIndex(${idx})' class="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 rounded text-xs font-semibold">🖨️ In</button>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function printVoucherByIndex(idx) {
      printVoucher(transactions[idx]);
    }

    function printVoucher(tx) {
      const printArea = document.getElementById('printArea');
      const cfg = getBankConfig();
      const rowsHtml = tx.items.map((item, i) => `
        <tr>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${i + 1}</td>
          <td style="border:1px solid #000; padding:3px 4px;">${item.TenSP} ${item.serial ? '<br/><i style="font-size:9.5pt;">(SN/BH: ' + item.serial + ')</i>' : ''}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${item.DonVi}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:center;">${item.qty}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:right;">${Number(item.price || item.costPrice || 0).toLocaleString('vi-VN')}</td>
          <td style="border:1px solid #000; padding:3px 4px; text-align:right;">${Number((item.price || item.costPrice || 0) * item.qty).toLocaleString('vi-VN')}</td>
        </tr>
      `).join('');

      printArea.innerHTML = `
        <div style="width:100%; font-family: 'Times New Roman', Times, serif; font-size: 11pt; line-height: 1.3; color: #000;">
          <div style="display:flex; justify-content:space-between; align-items:flex-start; border-bottom: 1.5px solid #000; padding-bottom: 5px; margin-bottom: 8px;">
            <div style="width:62%;">
              <div style="font-weight:bold; font-size:11.5pt; color:#0b4f9f;">CÔNG TY TNHH MTV CÔNG NGHỆ QNC</div>
              <div style="font-size:9.5pt;">ĐC: Phường Nghĩa Lộ, tỉnh Quảng Ngãi</div>
              <div style="font-size:9.5pt;">Tel/Zalo: 0904455609</div>
              <div style="font-size:9.5pt;">STK: ${cfg.accNo} - VietinBank CN Quảng Ngãi</div>
            </div>
            <div style="width:38%; text-align:right; font-size:9.5pt;">
              <div style="font-weight:bold;">Số: ${tx.id}</div>
              <div>Ngày: ${tx.time}</div>
              ${tx.createdBy ? `<div>Lập: ${tx.createdBy}</div>` : ''}
            </div>
          </div>

          <h2 style="text-align:center; font-weight:bold; font-size:13pt; margin: 6px 0 8px 0; text-transform:uppercase;">
            ${tx.type === 'NHẬP KHO' ? 'PHIẾU NHẬP KHO LINH KIỆN' : 'PHIẾU XUẤT KHO KIÊM BẢO HÀNH'}
          </h2>

          <div style="margin-bottom: 8px; font-size:10.5pt;">
            <div><b>Khách hàng / Đơn vị nhận:</b> ${tx.partner}</div>
            ${tx.phone ? `<div><b>Điện thoại / Địa chỉ:</b> ${tx.phone}</div>` : ''}
            ${tx.subType ? `<div><b>Hình thức:</b> ${tx.subType}</div>` : ''}
          </div>

          <table style="width:100%; border-collapse:collapse; margin-bottom:10px; font-size:10pt;">
            <thead>
              <tr style="background:#f2f2f2;">
                <th style="border:1px solid #000; padding:4px 3px; width:26px;">STT</th>
                <th style="border:1px solid #000; padding:4px 4px;">Tên linh kiện / Thiết bị</th>
                <th style="border:1px solid #000; padding:4px 3px; width:38px;">ĐVT</th>
                <th style="border:1px solid #000; padding:4px 3px; width:30px;">SL</th>
                <th style="border:1px solid #000; padding:4px 4px; width:72px;">Đơn giá</th>
                <th style="border:1px solid #000; padding:4px 4px; width:80px;">Thành tiền</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              <tr>
                <td colspan="5" style="border:1px solid #000; padding:4px; text-align:right; font-weight:bold;">TỔNG CỘNG:</td>
                <td style="border:1px solid #000; padding:4px; text-align:right; font-weight:bold;">${Number(tx.total).toLocaleString('vi-VN')} đ</td>
              </tr>
            </tbody>
          </table>

          <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-top:10px; font-size:10pt;">
            ${tx.type === 'XUẤT KHO' && Number(tx.total) > 0 ? `
            <div style="width:34%; text-align:center; border:1px dashed #666; padding:4px; border-radius:4px;">
              <img src="${buildVietQrUrl(tx.total, 'TT ' + tx.id)}" style="width:92px; height:92px; margin:0 auto; display:block;" />
              <div style="font-size:8.5pt; font-weight:bold; margin-top:2px;">Quét QR thanh toán</div>
              <div style="font-size:8pt;">STK: ${cfg.accNo}</div>
            </div>` : '<div style="width:10%;"></div>'}
            <div style="width:32%; text-align:center;">
              <b>Người nhận hàng</b><br/>
              <i style="font-size:9pt;">(Ký, ghi rõ họ tên)</i>
            </div>
            <div style="width:32%; text-align:center;">
              <b>Đại diện Công ty QNC</b><br/>
              <i style="font-size:9pt;">(Ký, đóng dấu)</i>
            </div>
          </div>
        </div>
      `;
      printArea.classList.remove('hidden');
      setTimeout(() => {
        window.print();
        printArea.classList.add('hidden');
      }, 250);
    }

    function buildBotWorkbook() {
      const rows = inventory.map(item => ({
        MaSP: String(item.MaSP || '').trim().toUpperCase(),
        TenSP: String(item.TenSP || '').trim(),
        TonKho: Number(item.TonKho || 0),
        GiaBan: Number(item.GiaBan || 0),
        DonVi: String(item.DonVi || 'Cái').trim(),
        GhiChu: item.GhiChu ? String(item.GhiChu).trim() : ''
      }));

      const ws = XLSX.utils.json_to_sheet(rows, {
        header: ['MaSP', 'TenSP', 'TonKho', 'GiaBan', 'DonVi', 'GhiChu']
      });

      ws['!cols'] = [
        { wch: 16 },
        { wch: 62 },
        { wch: 10 },
        { wch: 14 },
        { wch: 10 },
        { wch: 32 }
      ];

      for (let r = 2; r <= rows.length + 1; r++) {
        const cellRef = 'D' + r;
        if (ws[cellRef]) {
          ws[cellRef].z = '#,##0';
        }
      }

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
      return wb;
    }

    function exportBotExcel() {
      const wb = buildBotWorkbook();
      XLSX.writeFile(wb, 'kho_hang.xlsx');
      showToast('⬇️ Đã xuất file kho_hang.xlsx chuẩn!');
    }

    function exportFullReportExcel() {
      const wb = buildBotWorkbook();
      const txRows = transactions.map(t => ({
        MaPhieu: t.id,
        ThoiGian: t.time,
        LoaiGiaoDich: t.type,
        DoiTac: t.partner,
        NguoiLap: t.createdBy || '',
        ChiTiet: t.items.map(i => `${i.MaSP} - ${i.TenSP} (x${i.qty})`).join('; '),
        TongTien: t.total
      }));
      const wsTx = XLSX.utils.json_to_sheet(txRows);
      XLSX.utils.book_append_sheet(wb, wsTx, 'LichSuNhapXuat');
      XLSX.writeFile(wb, 'BaoCao_Kho_QNC.xlsx');
      showToast('📊 Đã xuất báo cáo tổng hợp Excel!');
    }

    function handleImportExcel(event) {
      const file = event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = async function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

        if (jsonData.length === 0) {
          alert('File Excel trống!');
          return;
        }

        const parsed = [];
        jsonData.forEach(row => {
          const ma = String(row.MaSP || row['Mã SP'] || '').trim().toUpperCase();
          const ten = String(row.TenSP || row['Tên SP'] || '').trim();
          if (!ma && !ten) return;
          let gc = String(row.GhiChu || row['Ghi chú'] || '').trim();
          if (gc === '0') gc = '';
          parsed.push({
            MaSP: ma,
            TenSP: ten,
            TonKho: parseInt(row.TonKho || row['Tồn kho'] || 0) || 0,
            GiaBan: parseInt(row.GiaBan || row['Giá bán'] || 0) || 0,
            DonVi: String(row.DonVi || row['Đơn vị'] || 'Cái').trim() || 'Cái',
            GhiChu: gc
          });
        });

        if (parsed.length > 0) {
          inventory = parsed;
          saveLocalState();
          refreshAll();
          showToast(`📂 Đã nạp ${parsed.length} mặt hàng & đang đồng bộ Cloud...`);
          await pushToCloud(null);
        } else {
          alert('Không tìm thấy cột MaSP / TenSP hợp lệ trong file Excel.');
        }
        event.target.value = '';
      };
      reader.readAsArrayBuffer(file);
    }

    async function saveTelegramConfig() {
      localStorage.setItem('qnc_tg_token', document.getElementById('tgBotToken').value.trim());
      localStorage.setItem('qnc_tg_chatid', document.getElementById('tgChatId').value.trim());
      localStorage.setItem('qnc_tg_autonotify', document.getElementById('tgAutoNotify').checked ? 'true' : 'false');
      showToast('⏳ Đang lưu & đồng bộ cấu hình Telegram lên Cloud...');
      await syncConfigToCloud();
      showToast('💾 Đã lưu & đồng bộ cấu hình Telegram lên Google Sheets!');
    }

    async function sendTelegramMessage(txRecord) {
      const tCfg = getTelegramConfig();
      const token = tCfg.token;
      const chatId = tCfg.chatId;
      if (!token || !chatId) return;

      const lines = txRecord.items.map(i => `• [${i.MaSP}] ${i.TenSP}: <b>${i.qty} ${i.DonVi}</b>`).join('\n');
      const icon = txRecord.type === 'NHẬP KHO' ? '📥' : '📤';
      const text = `${icon} <b>${txRecord.type} (${txRecord.id})</b>\n👤 Đối tác: ${txRecord.partner}\n🧑‍💻 Người lập: ${txRecord.createdBy || 'QNC'}\n${lines}\n💰 Tổng: <b>${formatVND(txRecord.total)}</b>`;

      try {
        await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML' })
        });
      } catch (e) {}
    }

    async function sendExcelToTelegram() {
      const token = document.getElementById('tgBotToken').value.trim();
      const chatId = document.getElementById('tgChatId').value.trim();
      if (!token || !chatId) {
        alert('Vui lòng nhập Bot Token và Chat ID trước khi gửi!');
        return;
      }
      saveTelegramConfig();
      const wb = buildBotWorkbook();
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      const formData = new FormData();
      formData.append('chat_id', chatId);
      formData.append('document', blob, 'kho_hang.xlsx');
      formData.append('caption', `📦 File kho_hang.xlsx đồng bộ từ QNC Warehouse (${new Date().toLocaleString('vi-VN')})`);

      try {
        showToast('⏳ Đang gửi file kho_hang.xlsx lên Telegram...');
        const res = await fetch(`https://api.telegram.org/bot${token}/sendDocument`, {
          method: 'POST',
          body: formData
        });
        const result = await res.json();
        if (result.ok) {
          showToast('✅ Đã gửi file kho_hang.xlsx lên Telegram thành công!');
        } else {
          alert('Lỗi Telegram API: ' + result.description);
        }
      } catch (err) {
        alert('Không thể kết nối tới Telegram API: ' + err.message);
      }
    }

    function copyCodeBlock(elId) {
      const code = document.getElementById(elId).innerText;
      navigator.clipboard.writeText(code);
      showToast('📋 Đã copy đoạn mã vào bộ nhớ tạm!');
    }


    function downloadPreconfiguredHtml() {
      const url = document.getElementById('gasWebAppUrl').value.trim();
      if (!url || !url.startsWith('https://script.google.com/')) {
        alert('Vui lòng dán Google Apps Script Web App URL hợp lệ trước khi tải bản gắn sẵn link!');
        return;
      }
      localStorage.setItem('qnc_gas_url', url);

      // Lưu luôn cấu hình Ngân hàng & Telegram hiện tại trên form
      const code = document.getElementById('bankCodeInput').value.trim() || 'ICB';
      const no = document.getElementById('bankAccNoInput').value.trim() || '110002954797';
      const name = document.getElementById('bankAccNameInput').value.trim().toUpperCase() || 'CONG TY TNHH MTV CONG NGHE QNC';
      const tgToken = document.getElementById('tgBotToken').value.trim();
      const tgChat = document.getElementById('tgChatId').value.trim();
      const tgAuto = document.getElementById('tgAutoNotify').checked ? 'true' : 'false';

      localStorage.setItem('qnc_bank_code', code);
      localStorage.setItem('qnc_bank_accno', no);
      localStorage.setItem('qnc_bank_accname', name);
      localStorage.setItem('qnc_tg_token', tgToken);
      localStorage.setItem('qnc_tg_chatid', tgChat);
      localStorage.setItem('qnc_tg_autonotify', tgAuto);

      const bakedConfigObj = {
        bankCode: code,
        accNo: no,
        accName: name,
        tgBotToken: tgToken,
        tgChatId: tgChat,
        tgAutoNotify: tgAuto
      };

      let currentDoc = '<!DOCTYPE html>\n' + document.documentElement.outerHTML;
      currentDoc = currentDoc.replace(/const DEFAULT_GAS_URL = "[^"]*";/, `const DEFAULT_GAS_URL = "${url}";`);
      currentDoc = currentDoc.replace(/const DEFAULT_APP_CONFIG = \{[\s\S]*?\};/, `const DEFAULT_APP_CONFIG = ${JSON.stringify(bakedConfigObj, null, 2)};`);

      const blob = new Blob([currentDoc], { type: 'text/html;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'QNC_Warehouse_Configured.html';
      a.click();
      URL.revokeObjectURL(a.href);
      showToast('📌 Đã tải file gắn cứng Link Cloud + Ngân hàng + Telegram!');
    }

    window.addEventListener('DOMContentLoaded', initApp);
  </script>


</body></html>
