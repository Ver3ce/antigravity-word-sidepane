import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import { viteSingleFile } from 'vite-plugin-singlefile';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

function chineseFontSizesPlugin(): Plugin {
  let patched = false;
  return {
    name: 'word-sidepane-chinese-font-sizes',
    transform(code, id) {
      if (!id.replace(/\\/g, '/').includes('@eigenpal/docx-editor-react/dist/')) {
        return null;
      }
      const startMarker = 'var fr=[8,9,10,11,12,14,16,18,20,24,28,36,48,72],br=1,gr=400;';
      const endMarker = 'var yr={display:"inline-flex",alignItems:"center",gap:"4px"}';
      const sIdx = code.indexOf(startMarker);
      const eIdx = code.indexOf(endMarker);
      if (sIdx === -1 || eIdx === -1 || eIdx <= sIdx) {
        return null;
      }

      const replacement = `
var __CN_SIZES=[
  {label:"初号",pt:42},{label:"小初",pt:36},
  {label:"一号",pt:26},{label:"小一",pt:24},
  {label:"二号",pt:22},{label:"小二",pt:18},
  {label:"三号",pt:16},{label:"小三",pt:15},
  {label:"四号",pt:14},{label:"小四",pt:12},
  {label:"五号",pt:10.5},{label:"小五",pt:9},
  {label:"六号",pt:7.5},{label:"小六",pt:6.5},
  {label:"七号",pt:5.5},{label:"八号",pt:5}
];
var __PT_TO_CN=new Map(__CN_SIZES.map(function(x){return [x.pt,x.label];}));
var __CN_TO_PT=new Map(__CN_SIZES.map(function(x){return [x.label,x.pt];}));
var fr=[5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,15,16,18,20,22,24,26,28,36,42,48,72],br=1,gr=400;
function __formatSizeLabel(val,fallback){
  if(val===void 0||val===null)return fallback;
  var rounded=Math.round(val*2)/2;
  return __PT_TO_CN.get(rounded)||String(rounded);
}
function __parseSizeInput(raw){
  var trimmed=(raw||"").trim();
  if(__CN_TO_PT.has(trimmed))return __CN_TO_PT.get(trimmed);
  var num=parseFloat(trimmed);
  return isNaN(num)?NaN:num;
}
function eo(e,t,o){for(let r of t)if(r>e)return r;return Math.min(e+1,o)}
function to(e,t,o){for(let r=t.length-1;r>=0;r--)if(t[r]<e)return t[r];return Math.max(e-1,o)}
function oo({value:e,onChange:t,sizes:o=fr,disabled:r=false,className:n,placeholder:l="11",minSize:i=br,maxSize:c$1=gr}){
  let{t:u}=b$1(),[a,p]=useState(false),[b$2,d]=useState(""),[f,m]=useState(false),s=useRef(null),
  g=useCallback(()=>{m(false),p(false);},[]),
  {containerRef:h,dropdownRef:v,dropdownStyle:y}=c({isOpen:f,onClose:g}),
  C=e??(parseFloat(l)||11),
  L=__formatSizeLabel(e,l),
  P=useCallback(S=>{if(S.preventDefault(),r)return;let D=to(C,o,i);t?.(D);},[C,o,i,r,t]),
  U=useCallback(S=>{if(S.preventDefault(),r)return;let D=eo(C,o,c$1);t?.(D);},[C,o,c$1,r,t]),
  F=useCallback(S=>{S.preventDefault(),!r&&(p(true),d(L),m(true),requestAnimationFrame(()=>{s.current?.focus(),s.current?.select();}));},[r,L]),
  we=useCallback(S=>{d(S.target.value);},[]),
  Z=useCallback(()=>{p(false);let S=__parseSizeInput(b$2);if(!isNaN(S)&&S>=i&&S<=c$1){let D=Math.round(S*2)/2;t?.(D);}},[b$2,i,c$1,t]),
  ge=useCallback(S=>{if(S.key==="Enter")S.preventDefault(),Z(),m(false);else if(S.key==="Escape")p(false),m(false);else if(S.key==="ArrowUp"){S.preventDefault();let D=eo(C,o,c$1);d(__formatSizeLabel(D,String(D))),t?.(D);}else if(S.key==="ArrowDown"){S.preventDefault();let D=to(C,o,i);d(__formatSizeLabel(D,String(D))),t?.(D);}},[Z,C,o,c$1,i,t]),
  q=useCallback(S=>{t?.(S),m(false),p(false);},[t]),
  j=useCallback(S=>{S.target.tagName!=="INPUT"&&S.preventDefault();},[]);
  return jsxs("div",{ref:h,className:M("flex items-center",n),onMouseDown:j,children:[
    jsx(K,{variant:"ghost",size:"icon-sm",className:M("h-7 w-7 text-muted-foreground hover:text-foreground hover:bg-muted/80 rounded-r-none",r&&"opacity-30 cursor-not-allowed"),onMouseDown:P,disabled:r||C<=i,"aria-label":u("fontSize.decrease"),"data-testid":"font-size-decrease",children:jsx(b,{name:"remove",size:18})}),
    jsx("div",{className:"relative",children:a
      ?jsx("input",{ref:s,type:"text",value:b$2,onChange:we,onBlur:Z,onKeyDown:ge,style:{width:"50px"},className:M("h-7 text-center text-xs border border-input bg-doc-bg-input text-doc-text","focus:outline-none focus:ring-1 focus:ring-ring","rounded-none"),"aria-label":u("fontSize.label"),"data-testid":"font-size-input"})
      :jsx("button",{type:"button",onClick:F,style:{width:"50px"},className:M("h-7 text-center text-xs border border-border bg-doc-bg-input text-doc-text","hover:border-input hover:bg-doc-bg-hover","focus:outline-none focus:ring-1 focus:ring-ring","rounded-none",r&&"opacity-50 cursor-not-allowed"),disabled:r,"aria-label":u("fontSize.label"),"aria-haspopup":"listbox","aria-expanded":f,"data-testid":"font-size-display",children:L})
    }),
    f&&jsxs("div",{ref:v,style:{...y,backgroundColor:"var(--doc-surface)",border:"1px solid var(--doc-border)",borderRadius:8,boxShadow:"0 4px 14px var(--doc-shadow)",maxHeight:300,overflowY:"auto",minWidth:124,padding:"4px 0"},role:"listbox","aria-label":u("fontSize.listLabel"),children:[
      jsx("div",{style:{padding:"3px 10px",fontSize:"11px",color:"var(--doc-text-muted)",fontWeight:600},children:"中文字号"}),
      __CN_SIZES.map(item=>jsxs("button",{type:"button",onClick:()=>q(item.pt),style:{display:"flex",alignItems:"center",justifyContent:"space-between",width:"100%",padding:"5px 10px",fontSize:"12.5px"},className:M("hover:bg-muted",Math.abs(item.pt-C)<0.01&&"bg-muted font-medium"),role:"option","aria-selected":Math.abs(item.pt-C)<0.01,children:[
        jsx("span",{children:item.label}),
        jsx("span",{style:{fontSize:"11px",color:"var(--doc-text-muted)"},children:item.pt+"pt"})
      ]},"cn-"+item.label)),
      jsx("div",{style:{height:"1px",backgroundColor:"var(--doc-border)",margin:"4px 0"}}),
      jsx("div",{style:{padding:"3px 10px",fontSize:"11px",color:"var(--doc-text-muted)",fontWeight:600},children:"数字磅值 (pt)"}),
      o.map(S=>jsx("button",{type:"button",onClick:()=>q(S),style:{display:"flex",alignItems:"center",justifyContent:"flex-start",width:"100%",padding:"5px 10px",fontSize:"12.5px"},className:M("hover:bg-muted",Math.abs(S-C)<0.01&&"bg-muted font-medium"),role:"option","aria-selected":Math.abs(S-C)<0.01,children:String(S)},"pt-"+S))
    ]}),
    jsx(K,{variant:"ghost",size:"icon-sm",className:M("h-7 w-7 text-muted-foreground hover:text-foreground hover:bg-muted/80 rounded-l-none",r&&"opacity-30 cursor-not-allowed"),onMouseDown:U,disabled:r||C>=c$1,"aria-label":u("fontSize.increase"),"data-testid":"font-size-increase",children:jsx(b,{name:"add",size:18})})
  ]})
}
`;

      patched = true;
      return {
        code: code.slice(0, sIdx) + replacement + code.slice(eIdx),
        map: null,
      };
    },
    buildEnd() {
      if (!patched) {
        this.error('chineseFontSizesPlugin failed to patch FontSizePicker in @eigenpal/docx-editor-react');
      }
    },
  };
}

export default defineConfig({
  root: __dirname,
  plugins: [chineseFontSizesPlugin(), react(), viteSingleFile()],
  build: {
    outDir: path.resolve(__dirname, 'dist'),
    emptyOutDir: true,
    assetsInlineLimit: 100_000_000,
    cssCodeSplit: false,
    minify: 'esbuild',
    rollupOptions: {
      input: path.resolve(__dirname, 'index.html'),
    },
  },
});
