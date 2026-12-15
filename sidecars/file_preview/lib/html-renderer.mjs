import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { isPathInsideDir, isSensitivePath, safeRealpath } from "./path-auth.mjs";
import { getDataPaths } from "./shared-state.mjs";

const MAX_HTML_BYTES = 15 * 1024 * 1024;
const MAX_INLINE_ASSET_BYTES = 6 * 1024 * 1024;
const MAX_TOTAL_INLINE_BYTES = 16 * 1024 * 1024;
const MAX_SOURCE_CHARS = 2 * 1024 * 1024;

const MIME_MAP = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
  ".bmp": "image/bmp",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
  ".eot": "application/vnd.ms-fontobject",
  ".css": "text/css",
  ".js": "application/javascript",
  ".mjs": "application/javascript",
  ".mp3": "audio/mpeg",
  ".wav": "audio/wav",
  ".mp4": "video/mp4",
  ".webm": "video/webm",
};

const MEDIA_ASSET_EXTS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".gif",
  ".webp",
  ".svg",
  ".ico",
  ".bmp",
  ".woff",
  ".woff2",
  ".ttf",
  ".otf",
  ".eot",
  ".mp3",
  ".wav",
  ".mp4",
  ".webm",
]);

function serializeSafeInitialViewState(vs) {
  if (!vs || typeof vs !== "object") return "null";
  const clean = {};
  if (Number.isFinite(Number(vs.scrollY)) && Number(vs.scrollY) > 0) {
    clean.scrollY = Math.min(5_000_000, Math.round(Number(vs.scrollY)));
  }
  if (Number.isFinite(Number(vs.scrollX)) && Number(vs.scrollX) > 0) {
    clean.scrollX = Math.min(5_000_000, Math.round(Number(vs.scrollX)));
  }
  if (Number.isFinite(Number(vs.ratioY)) && Number(vs.ratioY) > 0) {
    clean.ratioY = Math.min(1, Math.max(0, Number(Number(vs.ratioY).toFixed(4))));
  }
  if (typeof vs.hash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(vs.hash)) {
    clean.hash = vs.hash;
  }
  if (Object.keys(clean).length === 0) return "null";
  return JSON.stringify(clean).replace(/</g, "\\u003c").replace(/>/g, "\\u003e");
}

function buildOpaqueStorageShim(isRemote = false, bridgeToken = "", replyToken = "", initialViewState = null) {
  const allowExternalLinks = !isRemote;
  const linkPolicy = allowExternalLinks
    ? `var safeUrl=_parseHttp(raw);if(safeUrl){e.preventDefault();if(!_bridgeOpenLink(safeUrl,Boolean(e.isTrusted||_isUserAct()))){try{window.open(safeUrl,"_blank","noopener,noreferrer");}catch{}}return}if(/^(?:mailto:|tel:)/i.test(raw)){el.setAttribute("target","_blank");el.setAttribute("rel","noopener noreferrer");return}var localHref=_parseLocalHref(raw);if(localHref){e.preventDefault();_bridgeOpenLocalLink(localHref,Boolean(e.isTrusted||_isUserAct()));return}e.preventDefault()`
    : `e.preventDefault()`;
  const auxGuard = allowExternalLinks
    ? `document.addEventListener("auxclick",function(e){if(e.defaultPrevented||e.button!==1)return;var el=e.target&&e.target.closest?e.target.closest("a,area"):null;if(!el)return;var raw=(el.getAttribute("href")||el.getAttribute("xlink:href")||"").trim();var safeUrl=_parseHttp(raw);if(safeUrl){e.preventDefault();_bridgeOpenLink(safeUrl,Boolean(e.isTrusted||_isUserAct()));return}var localHref=_parseLocalHref(raw);if(localHref){e.preventDefault();_bridgeOpenLocalLink(localHref,Boolean(e.isTrusted||_isUserAct()));}},false);`
    : `document.addEventListener("auxclick",function(e){var el=e.target&&e.target.closest?e.target.closest("a,area"):null;if(!el)return;var raw=(el.getAttribute("href")||el.getAttribute("xlink:href")||"").trim();if(!raw||raw.charAt(0)!=="#")e.preventDefault()},true);`;
  const winOpenShim = allowExternalLinks
    ? `try{var _origOpen=typeof window.open==="function"?window.open.bind(window):null;window.open=function(u){var rawU=typeof u==="string"?u:String(u||"");var safeUrl=_parseHttp(rawU);if(safeUrl&&_isUserAct()&&_bridgeOpenLink(safeUrl,true))return null;if(safeUrl&&_isUserAct()&&_origOpen){try{return _origOpen(safeUrl,"_blank","noopener,noreferrer");}catch{}}var localHref=_parseLocalHref(rawU);if(localHref&&_isUserAct())_bridgeOpenLocalLink(localHref,true);return null;};}catch{}`
    : `try{window.open=function(){return null;};}catch{}`;
  return `<script data-rp-shim="1">(function(){try{if(document.currentScript&&document.currentScript.parentNode)document.currentScript.parentNode.removeChild(document.currentScript);}catch{}var _bt=${JSON.stringify(String(bridgeToken || ""))},_rt=${JSON.stringify(String(replyToken || ""))};var _post=window.parent&&window.parent!==window&&typeof window.parent.postMessage==="function"?window.parent.postMessage.bind(window.parent):null;var _URL=window.URL,_Promise=window.Promise,_setT0=window.setTimeout.bind(window),_clrT0=window.clearTimeout.bind(window),_addW=window.addEventListener.bind(window),_cbSeq=0,_cbPend=new Map();var _uaObj=null,_uaGet=null;try{_uaObj=navigator.userActivation||null;var _uaP=_uaObj&&Object.getPrototypeOf(_uaObj),_uaD=_uaP&&Object.getOwnPropertyDescriptor(_uaP,"isActive");if(_uaD&&typeof _uaD.get==="function")_uaGet=_uaD.get;}catch{}function _isUserAct(){try{if(_uaObj&&_uaGet)return Boolean(_uaGet.call(_uaObj));if(_uaObj)return Boolean(_uaObj.isActive);return false;}catch{return false;}}function _parseHttp(raw){try{if(typeof raw!=="string")return null;var t=raw.trim();if(!t||t.length>4096||/[\\u0000-\\u001f\\u007f]/.test(t))return null;var u=new _URL(t);if(u.protocol!=="https:"&&u.protocol!=="http:")return null;if(!u.hostname||u.username||u.password)return null;var href=u.href;if(!href||href.length>4096||/[\\u0000-\\u001f\\u007f]/.test(href))return null;return href;}catch{return null;}}function _parseLocalHref(raw){try{if(typeof raw!=="string")return null;var t=raw.trim();if(!t||t.length>2048||/[\\u0000-\\u001f\\u007f]/.test(t))return null;if(t.charAt(0)==="#"||t.indexOf("//")===0||t.charAt(0)==="/"||t.charAt(0)==="\\\\")return null;if(/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(t))return null;return t;}catch{return null;}}if(_rt&&_post){_addW("message",function(ev){try{if(ev.source!==window.parent)return;var d=ev.data;if(!d||d.__rpReply!==_rt||d.type!=="clipboard-result")return;var p=_cbPend.get(d.id);if(!p)return;_cbPend.delete(d.id);_clrT0(p.tm);if(d.ok)p.res();else p.rej(new Error(d.error||"Clipboard write failed"));}catch{}});}function _bridgeCopy(str,ua){if(!_bt||!_post)return _Promise.reject(new Error("Clipboard bridge unavailable"));var id="cb_"+(++_cbSeq);return new _Promise(function(res,rej){var tm=_setT0(function(){_cbPend.delete(id);rej(new Error("Clipboard timeout"));},8000);_cbPend.set(id,{res:res,rej:rej,tm:tm});try{_post({__rpBridge:_bt,type:"clipboard-write",id:id,text:str,userActivated:Boolean(ua)},"*");}catch(err){_cbPend.delete(id);_clrT0(tm);rej(err);}});}function _bridgeOpenLink(href,ua){if(!_bt||!_post||!href)return false;try{_post({__rpBridge:_bt,type:"open-link",url:href,userActivated:Boolean(ua)},"*");return true;}catch{return false;}}function _bridgeOpenLocalLink(href,ua){if(!_bt||!_post||!href)return false;try{_post({__rpBridge:_bt,type:"open-local-link",href:href,userActivated:Boolean(ua)},"*");return true;}catch{return false;}}(function(){try{var origClip=navigator.clipboard;var origWT=origClip&&typeof origClip.writeText==="function"?origClip.writeText.bind(origClip):null;var origW=origClip&&typeof origClip.write==="function"?origClip.write.bind(origClip):null;var wtImpl=function(text){var str=String(text==null?"":text),ua=_isUserAct();if(origWT){return origWT(str).then(function(){if(_bt&&_post){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:Boolean(ua)},"*");}catch{}}},function(){return _bridgeCopy(str,ua);});}return _bridgeCopy(str,ua);};var wImpl=function(items){var ua=_isUserAct();var fallback=function(err){try{var arr=Array.from(items||[]);var first=arr.find(function(it){return it&&Array.isArray(it.types)&&it.types.indexOf("text/plain")>=0&&typeof it.getType==="function";});if(first)return first.getType("text/plain").then(function(b){return b.text();}).then(function(t){return _bridgeCopy(t,ua);});}catch{}return _Promise.reject(err||new Error("Clipboard write unavailable"));};if(origW){return origW(items).then(function(){if(_bt&&_post){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:Boolean(ua)},"*");}catch{}}},fallback);}return fallback();};var proxy={writeText:wtImpl,write:wImpl,readText:origClip&&typeof origClip.readText==="function"?origClip.readText.bind(origClip):function(){return _Promise.reject(new Error("Clipboard read unavailable"));},read:origClip&&typeof origClip.read==="function"?origClip.read.bind(origClip):function(){return _Promise.reject(new Error("Clipboard read unavailable"));}};var wrapped=false;try{Object.defineProperty(navigator,"clipboard",{configurable:true,get:function(){return proxy;}});wrapped=true;}catch{}if(!wrapped&&origClip){try{Object.defineProperty(origClip,"writeText",{configurable:true,writable:true,value:wtImpl});}catch{}try{Object.defineProperty(origClip,"write",{configurable:true,writable:true,value:wImpl});}catch{}}}catch{}try{var origExec=typeof document.execCommand==="function"?document.execCommand.bind(document):null;document.execCommand=function(cmd,showUI,val){var isCopy=String(cmd||"").toLowerCase()==="copy",selText="",ua=isCopy?_isUserAct():false;if(isCopy){try{var ae=document.activeElement;if(ae&&(ae.tagName==="TEXTAREA"||ae.tagName==="INPUT")&&typeof ae.value==="string"&&typeof ae.selectionStart==="number"&&typeof ae.selectionEnd==="number"&&ae.selectionEnd>ae.selectionStart){selText=ae.value.slice(ae.selectionStart,ae.selectionEnd);}if(!selText&&window.getSelection)selText=String(window.getSelection()||"");}catch{}}var ok=false;try{ok=origExec?Boolean(origExec(cmd,showUI,val)):false;}catch{}if(isCopy&&ua&&_bt&&_post){if(ok){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:true},"*");}catch{}return true;}if(selText){_bridgeCopy(selText,true).catch(function(){});return true;}}return ok;};}catch{}})();${winOpenShim}for(var k of["localStorage","sessionStorage"]){try{void window[k]}catch(err){if(err&&err.name!=="SecurityError")continue;var m=new Map(),p={getItem:function(x){return m.has(String(x))?m.get(String(x)):null},setItem:function(x,v){m.set(String(x),String(v))},removeItem:function(x){m.delete(String(x))},clear:function(){m.clear()},key:function(i){var ks=Array.from(m.keys());return i>=0&&i<ks.length?ks[i]:null},get length(){return m.size}};try{Object.defineProperty(window,k,{configurable:true,get:function(){return p}})}catch{}}}try{var h=window.history;if(h){["pushState","replaceState"].forEach(function(fn){var orig=h[fn];if(typeof orig==="function"){h[fn]=function(st,t,u){try{return orig.apply(this,arguments)}catch(err){if(!err||err.name!=="SecurityError")throw err;if(typeof u==="string"&&u.indexOf("#")>=0){var hash=u.slice(u.indexOf("#"));try{if(fn==="replaceState"){location.replace(hash)}else{location.hash=hash}}catch{}}}}}})}}catch{}try{if(typeof window.BroadcastChannel==="function"){var OrigBC=window.BroadcastChannel;try{var probe=new OrigBC("__rp_probe__");probe.close()}catch(err){if(err&&err.name==="SecurityError"){window.BroadcastChannel=function(name){this.name=String(name||"");this.onmessage=null;this.onmessageerror=null};window.BroadcastChannel.prototype={postMessage:function(){},close:function(){},addEventListener:function(){},removeEventListener:function(){},dispatchEvent:function(){return false}}}}}}catch{}document.addEventListener("click",function(e){if(e.defaultPrevented)return;var el=e.target&&e.target.closest?e.target.closest("a,area"):null;if(!el)return;var raw=(el.getAttribute("href")||el.getAttribute("xlink:href")||"").trim();if(!raw){if(el.hasAttribute("href")||el.hasAttribute("xlink:href"))e.preventDefault();return}if(raw.charAt(0)==="#"){e.preventDefault();var frag=raw.slice(1);if(!frag){try{location.replace("#")}catch{}window.scrollTo({top:0,behavior:"smooth"});return}var dec=frag;try{dec=decodeURIComponent(frag)}catch{}try{location.hash=raw}catch{}var target=document.getElementById(dec)||document.getElementById(frag);if(!target&&typeof document.getElementsByName==="function"){var named=document.getElementsByName(dec);for(var i=0;i<named.length;i++){if(named[i]&&named[i].tagName==="A"){target=named[i];break}}}if(target&&typeof target.scrollIntoView==="function"){target.scrollIntoView({behavior:"smooth",block:"start"})}return}${linkPolicy}},false);${auxGuard}document.addEventListener("submit",function(e){if(!e.defaultPrevented)e.preventDefault()},${isRemote ? "true" : "false"});
  /* Viewport-bottom sticky horizontal scrollbar dock & overflow-x:hidden safety guard */
  (function initRpHScroll(){
    var _now=Date.now,_raf=window.requestAnimationFrame.bind(window),_setT=window.setTimeout.bind(window),_clrT=window.clearTimeout.bind(window),_getCS=window.getComputedStyle.bind(window),_createEl=document.createElement.bind(document),_attachShadow=Element.prototype.attachShadow;
    var scrollers=[],bound=typeof WeakSet==="function"?new WeakSet():null,dockHost=null,dockBar=null,dockSpacer=null,activeEl=null,syncSrc="",syncUntil=0,lastElWritten=-1,lastDockWritten=-1,rafId=0,scanTimer=0,lastDockKey="",mutatingSelf=false,wheelBound=false;
    function setScrollXInstant(el,x){
      try{if(typeof el.scrollTo==="function"){el.scrollTo({left:x,top:el.scrollTop,behavior:"instant"});return;}}catch{}
      el.scrollLeft=x;
    }
    function ensureDock(){
      try{
        if(dockBar&&dockHost&&dockHost.isConnected)return;
        if(dockBar&&dockHost){document.documentElement.appendChild(dockHost);return;}
        dockHost=_createEl("rp-hscroll-host");
        dockHost.id="__rp_hscroll_host__";
        dockHost.style.cssText="all:initial!important;position:fixed!important;left:0!important;bottom:0!important;width:0!important;height:0!important;z-index:2147483640!important;pointer-events:none!important;display:block!important;visibility:visible!important;opacity:1!important;transform:none!important;";
        var sr=_attachShadow.call(dockHost,{mode:"open"});
        sr.innerHTML='<style>:host{all:initial;}#bar{position:fixed;bottom:0;left:0;height:16px;overflow-x:scroll;overflow-y:hidden;display:none;pointer-events:auto;background:rgba(148,163,184,0.22);border-top:1px solid rgba(148,163,184,0.45);box-shadow:0 -2px 8px rgba(15,23,42,0.12);box-sizing:border-box;backdrop-filter:blur(6px);}#bar::-webkit-scrollbar{height:12px;}#bar::-webkit-scrollbar-track{background:transparent;}#bar::-webkit-scrollbar-thumb{background:rgba(100,116,139,0.72);border-radius:6px;border:2px solid transparent;background-clip:content-box;}#bar::-webkit-scrollbar-thumb:hover{background:rgba(71,85,105,0.92);}#sp{height:1px;pointer-events:none;}</style><div id="bar" aria-label="横向滚动条"><div id="sp"></div></div>';
        dockBar=sr.getElementById("bar");
        dockSpacer=sr.getElementById("sp");
        dockBar.addEventListener("scroll",function(){
          if(!activeEl)return;
          var now=_now();
          if(syncSrc==="el"&&now<syncUntil)return;
          if(lastDockWritten>=0&&Math.abs(dockBar.scrollLeft-lastDockWritten)<=1){lastDockWritten=-1;return;}
          var maxDock=dockBar.scrollWidth-dockBar.clientWidth;
          var maxEl=activeEl.scrollWidth-activeEl.clientWidth;
          if(maxDock>0&&maxEl>0){
            var next=Math.round((dockBar.scrollLeft/maxDock)*maxEl);
            if(Math.abs(activeEl.scrollLeft-next)>=1){
              syncSrc="dock";syncUntil=now+120;lastElWritten=next;
              setScrollXInstant(activeEl,next);
            }
          }
        },{passive:true});
        document.documentElement.appendChild(dockHost);
      }catch{}
    }
    function isPresDoc(){
      try{
        if(document.querySelector(".reveal,.swiper-slide,.slide-stage,.slide-container,#deck-stage,.slide,.slides"))return true;
        var de=document.documentElement,b=document.body;
        if(!de||!b)return false;
        var dOvY=_getCS(de).overflowY,bOvY=_getCS(b).overflowY;
        return dOvY==="hidden"||dOvY==="clip"||bOvY==="hidden"||bOvY==="clip";
      }catch{return true;}
    }
    function checkRootOverflowClip(){
      try{
        if(isPresDoc())return;
        var de=document.documentElement,b=document.body;
        if(!de||!b)return;
        var dSt=_getCS(de),bSt=_getCS(b);
        var dClip=dSt.overflowX==="hidden"||dSt.overflowX==="clip";
        var bClip=bSt.overflowX==="hidden"||bSt.overflowX==="clip";
        if(!dClip&&!bClip)return;
        var vw=de.clientWidth||window.innerWidth;
        var threshold=Math.max(vw+24,window.innerWidth+8);
        var groups=[
          document.querySelectorAll("table,pre,pre > code,svg,canvas,img"),
          document.querySelectorAll("main,section,article,div")
        ];
        for(var g=0;g<groups.length;g++){
          var nodes=groups[g],limit=Math.min(nodes.length,300);
          for(var i=0;i<limit;i++){
            var el=nodes[i];
            if(el.id==="__rp_hscroll_host__")continue;
            var r=el.getBoundingClientRect();
            if(r.width<24||r.height<16||r.right<=threshold)continue;
            var st=_getCS(el);
            if(st.position==="fixed"||st.position==="absolute"||st.pointerEvents==="none"||st.visibility==="hidden"||st.visibility==="collapse"||st.opacity==="0"||st.transform!=="none")continue;
            var anc=el.parentElement,trapped=false;
            while(anc&&anc!==b&&anc!==de){
              var ast=_getCS(anc);
              var ao=ast.overflowX;
              if(ao==="auto"||ao==="scroll"||ao==="overlay"||ao==="hidden"||ao==="clip"||ast.visibility==="hidden"||ast.opacity==="0"||ast.transform!=="none"){trapped=true;break;}
              anc=anc.parentElement;
            }
            if(!trapped){
              mutatingSelf=true;
              try{
                de.style.setProperty("overflow-x","auto","important");
                if(bClip)b.style.setProperty("overflow-x","visible","important");
              }finally{_setT(function(){mutatingSelf=false;},0);}
              return;
            }
          }
        }
      }catch{}
    }
    function getVisibleRect(el,vw,vh){
      var est=_getCS(el);
      if(est.display==="none"||est.visibility==="hidden"||est.visibility==="collapse"||est.opacity==="0")return null;
      var r=el.getBoundingClientRect();
      var top=r.top,bottom=r.bottom,left=r.left,right=r.right;
      var anc=el.parentElement,b=document.body,de=document.documentElement;
      while(anc&&anc!==b&&anc!==de){
        var ast=_getCS(anc);
        if(ast.display==="none"||ast.visibility==="hidden"||ast.visibility==="collapse"||ast.opacity==="0")return null;
        var ovy=ast.overflowY,ovx=ast.overflowX;
        if(ovy==="hidden"||ovy==="clip"||ovy==="auto"||ovy==="scroll"||ovy==="overlay"){
          var ar=anc.getBoundingClientRect();
          top=Math.max(top,ar.top);bottom=Math.min(bottom,ar.bottom);
        }
        if(ovx==="hidden"||ovx==="clip"||ovx==="auto"||ovx==="scroll"||ovx==="overlay"){
          var ar2=anc.getBoundingClientRect();
          left=Math.max(left,ar2.left);right=Math.min(right,ar2.right);
        }
        if(bottom-top<24||right-left<48)return null;
        anc=anc.parentElement;
      }
      return {top:top,bottom:bottom,left:left,right:right,rawBottom:r.bottom};
    }
    function scanScrollers(){
      checkRootOverflowClip();
      var list=[],seen=typeof Set==="function"?new Set():null;
      try{
        var groups=[
          document.querySelectorAll("table,pre,pre > code"),
          document.querySelectorAll("div,section,article,main,aside,figure,details")
        ];
        for(var g=0;g<groups.length;g++){
          var els=groups[g],limit=Math.min(els.length,g===0?600:2000);
          for(var i=0;i<limit;i++){
            var el=els[i];
            if(el.id==="__rp_hscroll_host__")continue;
            if(seen&&seen.has(el))continue;
            if(el.clientWidth<100||el.clientHeight<32)continue;
            if(el.scrollWidth<=el.clientWidth+4)continue;
            var ovx=_getCS(el).overflowX;
            if(ovx==="auto"||ovx==="scroll"||ovx==="overlay"){
              if(seen)seen.add(el);
              list.push(el);
              if(bound&&!bound.has(el)){
                bound.add(el);
                el.addEventListener("scroll",function(ev){
                  var t=ev.currentTarget;
                  if(t!==activeEl||!dockBar)return;
                  var now=_now();
                  if(syncSrc==="dock"&&now<syncUntil)return;
                  if(lastElWritten>=0&&Math.abs(t.scrollLeft-lastElWritten)<=1){lastElWritten=-1;return;}
                  var maxEl=t.scrollWidth-t.clientWidth,maxDock=dockBar.scrollWidth-dockBar.clientWidth;
                  if(maxEl>0&&maxDock>0){
                    var next=Math.round((t.scrollLeft/maxEl)*maxDock);
                    if(Math.abs(dockBar.scrollLeft-next)>=1){
                      syncSrc="el";syncUntil=now+120;lastDockWritten=next;
                      setScrollXInstant(dockBar,next);
                    }
                  }
                },{passive:true});
              }
            }
          }
        }
      }catch{}
      scrollers=list;
      scheduleSync();
    }
    function syncDock(){
      rafId=0;
      try{
        if(!scrollers.length){if(dockBar){dockBar.style.display="none";lastDockKey="";}activeEl=null;return;}
        var vh=window.innerHeight,vw=document.documentElement.clientWidth||window.innerWidth;
        var best=null,bestScore=-1,bestRect=null;
        for(var i=0;i<scrollers.length;i++){
          var el=scrollers[i];
          if(!el.isConnected||el.scrollWidth<=el.clientWidth+4)continue;
          var vr=getVisibleRect(el,vw,vh);
          if(!vr)continue;
          if(vr.top>=vh-28||vr.bottom<=48||vr.right<=24||vr.left>=vw-24)continue;
          if(vr.bottom<vh-2||vr.rawBottom<=vh-2)continue;
          var visH=Math.min(vr.bottom,vh)-Math.max(vr.top,0);
          if(!best){best=el;bestScore=visH;bestRect=vr;}
          else if(best.contains(el)){best=el;bestScore=visH;bestRect=vr;}
          else if(!el.contains(best)&&visH>bestScore){best=el;bestScore=visH;bestRect=vr;}
        }
        if(!best||!bestRect){if(dockBar){dockBar.style.display="none";lastDockKey="";}activeEl=null;return;}
        ensureDock();
        if(!dockBar||!dockSpacer)return;
        var changedEl=activeEl!==best;
        activeEl=best;
        var left=Math.max(0,Math.floor(bestRect.left));
        var right=Math.min(vw,Math.ceil(bestRect.right));
        var dockW=Math.max(120,right-left);
        if(left+dockW>vw)left=Math.max(0,vw-dockW);
        var ratio=best.clientWidth>0?best.scrollWidth/best.clientWidth:1;
        var spW=Math.max(dockW+16,Math.round(dockW*ratio));
        var key=left+"|"+dockW+"|"+spW;
        if(key!==lastDockKey){
          lastDockKey=key;
          dockBar.style.left=left+"px";
          dockBar.style.width=dockW+"px";
          dockSpacer.style.width=spW+"px";
          dockBar.style.display="block";
        }
        if(changedEl||!(syncSrc==="dock"&&_now()<syncUntil)){
          var maxEl=best.scrollWidth-best.clientWidth,maxDock=dockBar.scrollWidth-dockBar.clientWidth;
          if(maxEl>0&&maxDock>0){
            var next=Math.round((best.scrollLeft/maxEl)*maxDock);
            if(Math.abs(dockBar.scrollLeft-next)>=1){
              syncSrc="el";syncUntil=_now()+120;lastDockWritten=next;
              setScrollXInstant(dockBar,next);
            }
          }
        }
      }catch{}
    }
    function scheduleSync(){if(!rafId)rafId=_raf(syncDock);}
    function scheduleScan(delay){_clrT(scanTimer);scanTimer=_setT(scanScrollers,typeof delay==="number"?delay:240);}
    window.addEventListener("scroll",function(ev){
      if(ev&&ev.target&&(ev.target===dockHost||ev.target===dockBar||ev.target===activeEl))return;
      scheduleSync();
    },{passive:true,capture:true});
    window.addEventListener("resize",function(){scheduleScan(180);},{passive:true});
    document.addEventListener("toggle",function(){scheduleScan(80);},true);
    function onShiftWheel(e){
      if(!e.shiftKey||!e.deltaY)return;
      try{
        var cur=e.target&&e.target.nodeType===1?e.target:null;
        while(cur&&cur!==document.documentElement){
          if(cur.scrollWidth>cur.clientWidth+4){
            var o=_getCS(cur).overflowX;
            if(o==="auto"||o==="scroll"||o==="overlay"){setScrollXInstant(cur,cur.scrollLeft+e.deltaY);e.preventDefault();return;}
          }
          cur=cur.parentElement;
        }
        if(activeEl&&activeEl.scrollWidth>activeEl.clientWidth+4){setScrollXInstant(activeEl,activeEl.scrollLeft+e.deltaY);e.preventDefault();}
      }catch{}
    }
    window.addEventListener("keydown",function(e){if(e.key==="Shift"&&!wheelBound){wheelBound=true;document.addEventListener("wheel",onShiftWheel,{passive:false});}},{passive:true});
    function releaseShiftWheel(){if(wheelBound){wheelBound=false;document.removeEventListener("wheel",onShiftWheel,{passive:false});}}
    window.addEventListener("keyup",function(e){if(e.key==="Shift")releaseShiftWheel();},{passive:true});
    window.addEventListener("blur",releaseShiftWheel,{passive:true});
    if(document.readyState==="loading"){document.addEventListener("DOMContentLoaded",scanScrollers,{once:true});}else{_setT(scanScrollers,40);}
    window.addEventListener("load",scanScrollers,{once:true});
    try{
      var mo=new MutationObserver(function(muts){
        if(mutatingSelf)return;
        var structural=false;
        for(var i=0;i<muts.length;i++){
          var mt=muts[i];
          if(mt.target&&mt.target.id==="__rp_hscroll_host__")continue;
          if(mt.type==="childList"||mt.attributeName==="open"||mt.attributeName==="hidden"){structural=true;break;}
        }
        scheduleScan(structural?220:800);
      });
      var startObs=function(){if(document.body)mo.observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:["style","class","hidden","open"]});};
      if(document.body)startObs();else document.addEventListener("DOMContentLoaded",startObs,{once:true});
    }catch{}
  })();
  /* Reading-position persistence & hide/show scroll recovery across tab switches */
  (function initRpViewState(){
    var _initVS=${serializeSafeInitialViewState(initialViewState)};
    var _scrollTo=typeof window.scrollTo==="function"?window.scrollTo.bind(window):null;
    var _rafVS=typeof window.requestAnimationFrame==="function"?window.requestAnimationFrame.bind(window):function(fn){return _setT0(fn,16);};
    var _getCSVS=window.getComputedStyle.bind(window);
    var _userMoved=false,_bootSettled=!_initVS,_restoring=false,_restoreSeq=0,_wasHidden=false,_ioVisible=true,_pendingVS=null,_vsTimer=0,_activeScrollEl=null,_appliedY=_initVS&&_initVS.scrollY?_initVS.scrollY:0;
    var _lastY=_initVS&&_initVS.scrollY?_initVS.scrollY:0;
    var _lastX=_initVS&&_initVS.scrollX?_initVS.scrollX:0;
    var _lastRatioY=_initVS&&_initVS.ratioY?_initVS.ratioY:0;
    var _lastHash=_initVS&&_initVS.hash?_initVS.hash:"";
    var _lastSentSig=_initVS?(_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash):"";
    function _visOk(){try{return !document.hidden&&_ioVisible&&window.innerHeight>40&&window.innerWidth>40;}catch{return false;}}
    function _findPrimaryScroller(){
      try{
        if(_activeScrollEl&&_activeScrollEl.isConnected&&_activeScrollEl.scrollHeight>_activeScrollEl.clientHeight+40&&_activeScrollEl.clientHeight>=window.innerHeight*0.4)return _activeScrollEl;
        var de=document.documentElement;
        if(de&&de.scrollHeight>(window.innerHeight||0)+24)return null;
        var best=null,bestScore=0,nodes=document.querySelectorAll("main,article,section,div");
        var limit=Math.min(nodes.length,400);
        for(var i=0;i<limit;i++){
          var el=nodes[i];
          if(el.id==="__rp_hscroll_host__")continue;
          var ch=el.clientHeight,sh=el.scrollHeight;
          if(ch<window.innerHeight*0.45||sh<=ch+40)continue;
          var ov=_getCSVS(el).overflowY;
          if(ov!=="auto"&&ov!=="scroll"&&ov!=="overlay")continue;
          var sc=ch*sh;
          if(sc>bestScore){best=el;bestScore=sc;}
        }
        if(best)_activeScrollEl=best;
        return best;
      }catch{return null;}
    }
    function _getCurPos(){
      var de=document.documentElement;
      var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
      if(winMaxY>24){
        return {y:Math.max(0,Math.round(window.scrollY||0)),x:Math.max(0,Math.round(window.scrollX||0)),maxY:winMaxY,el:null};
      }
      var el=_findPrimaryScroller();
      if(el){
        return {y:Math.max(0,Math.round(el.scrollTop||0)),x:Math.max(0,Math.round(el.scrollLeft||0)),maxY:Math.max(0,el.scrollHeight-el.clientHeight),el:el};
      }
      return {y:Math.max(0,Math.round(window.scrollY||0)),x:Math.max(0,Math.round(window.scrollX||0)),maxY:winMaxY,el:null};
    }
    function _sendVS(immediate){
      if(!_bt||!_post)return;
      var sig=_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash;
      if(sig===_lastSentSig)return;
      if(_vsTimer){_clrT0(_vsTimer);_vsTimer=0;}
      var emit=function(){
        _vsTimer=0;
        var curSig=_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash;
        if(curSig===_lastSentSig)return;
        _lastSentSig=curSig;
        try{_post({__rpBridge:_bt,type:"view-state",scrollY:_lastY,scrollX:_lastX,ratioY:_lastRatioY,hash:_lastHash,immediate:Boolean(immediate)},"*");}catch{}
      };
      if(immediate)emit();else _vsTimer=_setT0(emit,260);
    }
    function _applyVS(st,force){
      if(!st||typeof st!=="object")return;
      if(!force&&_userMoved)return;
      if(!_visOk()){_pendingVS=st;return;}
      var rseq=++_restoreSeq;
      try{
        var de=document.documentElement;
        var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
        var targetEl=winMaxY>24?null:_findPrimaryScroller();
        var maxY=targetEl?Math.max(0,targetEl.scrollHeight-targetEl.clientHeight):winMaxY;
        var sy=Number(st.scrollY)||0,sx=Math.max(0,Math.round(Number(st.scrollX)||0)),ry=Number(st.ratioY)||0;
        var targetY=0;
        if(sy>0&&sy<=maxY+40)targetY=Math.min(Math.round(sy),maxY);
        else if(ry>0&&maxY>0)targetY=Math.round(Math.min(1,Math.max(0,ry))*maxY);
        else if(sy>0)targetY=Math.round(sy);
        var hasValidHash=typeof st.hash==="string"&&/^#[^\\s\\u0000-\\u001f\\u007f]{1,240}$/.test(st.hash);
        if(hasValidHash&&!location.hash){
          try{window.history&&window.history.replaceState&&window.history.replaceState(null,"",st.hash);}catch{}
        }
        _restoring=true;
        var hashScrolled=false;
        if(hasValidHash&&sy<=0&&ry<=0){
          var hFrag=st.hash.slice(1),hDec=hFrag;
          try{hDec=decodeURIComponent(hFrag);}catch{}
          var hTarget=document.getElementById(hDec)||document.getElementById(hFrag);
          if(!hTarget&&typeof document.getElementsByName==="function"){
            var hNamed=document.getElementsByName(hDec);
            for(var hi=0;hi<hNamed.length;hi++){if(hNamed[hi]&&hNamed[hi].tagName==="A"){hTarget=hNamed[hi];break;}}
          }
          if(hTarget&&typeof hTarget.scrollIntoView==="function"){
            try{hTarget.scrollIntoView({behavior:"instant",block:"start"});hashScrolled=true;}catch{}
          }
        }
        if(!hashScrolled){
          _appliedY=targetY;
          if(targetEl){
            try{if(typeof targetEl.scrollTo==="function")targetEl.scrollTo({left:sx,top:targetY,behavior:"instant"});else{targetEl.scrollTop=targetY;targetEl.scrollLeft=sx;}}catch{targetEl.scrollTop=targetY;targetEl.scrollLeft=sx;}
          }else if(_scrollTo){
            try{_scrollTo({left:sx,top:targetY,behavior:"instant"});}catch{try{_scrollTo(sx,targetY);}catch{}}
          }
        }
        var curTop=targetEl?(targetEl.scrollTop||0):((window.scrollY||window.pageYOffset||(de&&de.scrollTop)||0));
        _appliedY=hashScrolled?curTop:targetY;
        _lastY=hashScrolled?curTop:targetY;_lastX=sx;_lastRatioY=maxY>0?Math.min(1,Math.max(0,_lastY/maxY)):(ry||0);
        _lastHash=location.hash||st.hash||"";
        _setT0(function(){if(_restoreSeq===rseq)_restoring=false;},70);
      }catch{if(_restoreSeq===rseq)_restoring=false;}
    }
    var markUser=function(){_userMoved=true;_bootSettled=true;};
    _addW("wheel",markUser,{passive:true,capture:true});
    _addW("touchstart",markUser,{passive:true,capture:true});
    _addW("pointerdown",function(e){if(e&&e.isPrimary!==false){_userMoved=true;_bootSettled=true;}},{passive:true,capture:true});
    _addW("keydown",function(e){
      if(!e)return;
      var k=e.key;
      if(k==="ArrowUp"||k==="ArrowDown"||k==="PageUp"||k==="PageDown"||k==="Home"||k==="End"||k===" "){_userMoved=true;_bootSettled=true;}
    },{passive:true,capture:true});
    _addW("scroll",function(ev){
      if(_restoring||!_visOk())return;
      var t=ev&&ev.target;
      var isWinTarget=!t||t===window||t===document||t===document.documentElement||t===document.body;
      var de=document.documentElement;
      var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
      var cy,cx,maxY;
      if(isWinTarget){
        if(winMaxY<=24&&_activeScrollEl)return;
        cy=Math.max(0,Math.round(window.scrollY||0));
        cx=Math.max(0,Math.round(window.scrollX||0));
        maxY=winMaxY;
      }else if(winMaxY<=24&&t.nodeType===1&&t.id!=="__rp_hscroll_host__"&&t.clientHeight>=window.innerHeight*0.45&&t.scrollHeight>t.clientHeight+40){
        _activeScrollEl=t;
        cy=Math.max(0,Math.round(t.scrollTop||0));
        cx=Math.max(0,Math.round(t.scrollLeft||0));
        maxY=Math.max(0,t.scrollHeight-t.clientHeight);
      }else{
        return;
      }
      if(_wasHidden&&((cy<=2&&_lastY>10)||(cx<=2&&_lastX>10)))return;
      if(!_bootSettled){
        var expected=Math.min(_appliedY,maxY);
        if(cy>2&&Math.abs(cy-expected)>24){_userMoved=true;_bootSettled=true;}
        else return;
      }
      _lastY=cy;_lastX=cx;
      _lastRatioY=maxY>0?Math.min(1,Math.max(0,cy/maxY)):0;
      _lastHash=location.hash||"";
      _sendVS(false);
    },{passive:true,capture:true});
    _addW("hashchange",function(){
      if(!_visOk())return;
      _lastHash=location.hash||"";
      _sendVS(false);
    },{passive:true});
    var onVisOrResize=function(){
      if(!_visOk()){
        _wasHidden=true;
        _sendVS(true);
        return;
      }
      if(_pendingVS){
        var p=_pendingVS;_pendingVS=null;
        _rafVS(function(){_applyVS(p,true);_wasHidden=false;});
      }else if(_wasHidden){
        var cur=_getCurPos();
        if((cur.y<=2&&_lastY>10)||(cur.x<=2&&_lastX>10)){
          var snap={scrollY:_lastY,scrollX:_lastX,ratioY:_lastRatioY,hash:_lastHash};
          _applyVS(snap,true);
          _rafVS(function(){
            var cur2=_getCurPos();
            if((cur2.y<=2&&_lastY>10)||(cur2.x<=2&&_lastX>10))_applyVS(snap,true);
            _setT0(function(){_wasHidden=false;},60);
          });
        }else{
          _wasHidden=false;
        }
      }
    };
    document.addEventListener("visibilitychange",function(e){if(e&&e.isTrusted)onVisOrResize();});
    _addW("resize",function(e){if(e&&e.isTrusted)onVisOrResize();},{passive:true});
    _addW("pagehide",function(e){if(e&&e.isTrusted)_sendVS(true);});
    try{
      if(typeof IntersectionObserver==="function"){
        var _mountVisSentinel=function(){
          try{
            var de=document.documentElement;
            if(!de||document.getElementById("__rp_vis_sentinel__"))return;
            var s=document.createElement("rp-vis-sentinel");
            s.id="__rp_vis_sentinel__";
            s.setAttribute("aria-hidden","true");
            s.style.cssText="all:initial!important;position:fixed!important;top:0!important;left:0!important;width:1px!important;height:1px!important;display:block!important;pointer-events:none!important;opacity:0!important;z-index:-1!important;";
            de.appendChild(s);
            var io=new IntersectionObserver(function(entries){
              var vis=Boolean(entries&&entries[0]&&entries[0].isIntersecting);
              if(vis===_ioVisible)return;
              _ioVisible=vis;
              onVisOrResize();
            },{threshold:0});
            io.observe(s);
          }catch{}
        };
        if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",_mountVisSentinel,{once:true});
        else _mountVisSentinel();
      }
    }catch{}
    if(_rt&&_post){
      _addW("message",function(ev){
        try{
          if(ev.source!==window.parent)return;
          var d=ev.data;
          if(!d||d.__rpReply!==_rt||d.type!=="restore-view-state"||!d.state)return;
          _applyVS(d.state,true);
          _rafVS(function(){
            var cur=_getCurPos();
            if(cur.y<=2&&(Number(d.state.scrollY)||0)>10)_applyVS(d.state,true);
          });
        }catch{}
      });
    }
    if(_initVS){
      var kick=function(){_rafVS(function(){_applyVS(_initVS,false);});};
      if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",kick,{once:true});
      else kick();
      _addW("load",function(){
        kick();
        _setT0(function(){if(!_userMoved)_applyVS(_initVS,false);_setT0(function(){_bootSettled=true;},90);},220);
      },{once:true});
      _setT0(function(){_bootSettled=true;},1500);
    }
  })();
  /* Ctrl/Cmd + Wheel (and trackpad pinch) zoom bridge to parent viewer */
  (function initRpWheelZoom(){
    if(!_bt||!_post)return;
    var _acc=0,_last=0,_now=Date.now,_abs=Math.abs;
    _addW("wheel",function(e){
      if(!e||!e.isTrusted||e.defaultPrevented||(!e.ctrlKey&&!e.metaKey))return;
      var dy=Number(e.deltaY)||0;
      if(dy===0)return;
      e.preventDefault();
      var step=0;
      if(_abs(dy)>=40){_acc=0;step=dy<0?0.1:-0.1;}
      else{_acc+=dy;if(_abs(_acc)<25)return;step=_acc<0?0.08:-0.08;_acc=0;}
      var now=_now();
      if(now-_last<25)return;
      _last=now;
      try{_post({__rpBridge:_bt,type:"wheel-zoom",delta:step},"*");}catch{}
    },{passive:false});
  })();
  /* Space + Drag (and Space + Arrow keys) viewport panning inside interactive HTML iframe */
  (function initRpSpacePan(){
    var _remW=window.removeEventListener.bind(window),_addD=document.addEventListener.bind(document),_now=Date.now,_abs=Math.abs,_getCS=window.getComputedStyle.bind(window),_scrollTo=typeof window.scrollTo==="function"?window.scrollTo.bind(window):null;
    var _held=false,_drag=false,_moved=false,_lx=0,_ly=0,_sx=0,_sy=0,_elX=null,_elY=null,_suppressUntil=0,_styleDone=false,_pbFx=0,_pbFy=0;
    function _ensureStyle(){
      if(_styleDone)return;
      try{
        var head=document.head||document.documentElement;
        if(!head)return;
        var st=document.createElement("style");
        st.setAttribute("data-rp-pan-style","1");
        st.textContent='html[data-rp-pan="grab"],html[data-rp-pan="grab"] *{cursor:grab!important;user-select:none!important;-webkit-user-select:none!important;-webkit-user-drag:none!important;}html[data-rp-pan="grabbing"],html[data-rp-pan="grabbing"] *{cursor:grabbing!important;user-select:none!important;-webkit-user-select:none!important;-webkit-user-drag:none!important;}';
        head.appendChild(st);
        _styleDone=true;
      }catch{}
    }
    function _setAttr(v){
      try{
        var de=document.documentElement;
        if(!de)return;
        if(v){_ensureStyle();de.setAttribute("data-rp-pan",v);}
        else de.removeAttribute("data-rp-pan");
      }catch{}
    }
    function _deepActive(){
      var a=document.activeElement;
      try{while(a&&a.shadowRoot&&a.shadowRoot.activeElement&&a.shadowRoot.activeElement!==a)a=a.shadowRoot.activeElement;}catch{}
      return a;
    }
    function _isEdit(el){
      if(!el||el.nodeType!==1)return false;
      if(el.isContentEditable)return true;
      var t=el.tagName;
      if(t==="INPUT"||t==="SELECT"||t==="VIDEO"||t==="AUDIO")return true;
      if(t==="TEXTAREA")return !el.readOnly;
      try{return Boolean(el.closest&&el.closest("input,select,video,audio,[contenteditable=''],[contenteditable='true'],[contenteditable='plaintext-only']"));}catch{return false;}
    }
    function _findPair(x,y){
      var root=document.scrollingElement||document.documentElement||document.body;
      var elX=root,elY=root;
      try{
        var px=typeof x==="number"&&Number.isFinite(x)?x:(window.innerWidth||0)/2;
        var py=typeof y==="number"&&Number.isFinite(y)?y:(window.innerHeight||0)/2;
        if(px>0&&py>0&&document.elementFromPoint){
          var cur=document.elementFromPoint(px,py);
          while(cur&&cur.shadowRoot&&typeof cur.shadowRoot.elementFromPoint==="function"){
            var inner=cur.shadowRoot.elementFromPoint(px,py);
            if(!inner||inner===cur)break;
            cur=inner;
          }
          var fx=null,fy=null;
          while(cur&&cur.nodeType===1&&cur!==root&&cur!==document.documentElement){
            if(cur.id!=="__rp_hscroll_host__"){
              var cs=_getCS(cur);
              if(!fx&&cur.scrollWidth>cur.clientWidth+2&&/(?:auto|scroll|overlay)/.test(cs.overflowX||""))fx=cur;
              if(!fy&&cur.scrollHeight>cur.clientHeight+2&&/(?:auto|scroll|overlay)/.test(cs.overflowY||""))fy=cur;
              if(fx&&fy)break;
            }
            cur=cur.parentElement||(cur.getRootNode&&cur.getRootNode().host)||null;
          }
          if(fx)elX=fx;
          if(fy)elY=fy;
        }
      }catch{}
      return {x:elX,y:elY};
    }
    function _winScrollInstant(left,top){
      if(_scrollTo){try{_scrollTo({left:left,top:top,behavior:"instant"});return;}catch{try{_scrollTo(left,top);return;}catch{}}}
      var root=document.scrollingElement||document.documentElement;
      if(root){root.scrollLeft=left;root.scrollTop=top;}
    }
    function _scrollElInstant(el,left,top){
      try{if(typeof el.scrollTo==="function"){el.scrollTo({left:left,top:top,behavior:"instant"});return;}}catch{}
      el.scrollLeft=left;el.scrollTop=top;
    }
    function _panLocal(dx,dy,elX,elY){
      var root=document.scrollingElement||document.documentElement||document.body;
      var tx=elX||root,ty=elY||root,remX=dx,remY=dy;
      var inModal=false;
      try{inModal=Boolean((tx&&tx.closest&&tx.closest("dialog[open]"))||(ty&&ty.closest&&ty.closest("dialog[open]")));}catch{}
      try{
        if(dx!==0&&tx){
          var pl=tx===root?(window.scrollX||tx.scrollLeft||0):(tx.scrollLeft||0);
          if(tx===root){_winScrollInstant(pl-dx,window.scrollY||0);}else{_scrollElInstant(tx,pl-dx,tx.scrollTop||0);}
          var nl=tx===root?(window.scrollX||tx.scrollLeft||0):(tx.scrollLeft||0);
          remX=dx-(pl-nl);
          if(!inModal&&tx!==root&&_abs(remX)>0.5&&root){
            var rl=window.scrollX||root.scrollLeft||0;
            _winScrollInstant(rl-remX,window.scrollY||0);
            var nrl=window.scrollX||root.scrollLeft||0;
            remX=remX-(rl-nrl);
          }
        }
        if(dy!==0&&ty){
          var pt=ty===root?(window.scrollY||ty.scrollTop||0):(ty.scrollTop||0);
          if(ty===root){_winScrollInstant(window.scrollX||0,pt-dy);}else{_scrollElInstant(ty,ty.scrollLeft||0,pt-dy);}
          var nt=ty===root?(window.scrollY||ty.scrollTop||0):(ty.scrollTop||0);
          remY=dy-(pt-nt);
          if(!inModal&&ty!==root&&_abs(remY)>0.5&&root){
            var rt2=window.scrollY||root.scrollTop||0;
            _winScrollInstant(window.scrollX||0,rt2-remY);
            var nrt=window.scrollY||root.scrollTop||0;
            remY=remY-(rt2-nrt);
          }
        }
      }catch{}
      return inModal?{remX:0,remY:0}:{remX:remX,remY:remY};
    }
    function _stopDrag(){
      if(!_drag)return;
      _drag=false;
      _elX=null;_elY=null;
      _remW("pointermove",_onMove,true);
      _remW("pointerup",_onUp,true);
      _remW("pointercancel",_onUp,true);
      _setAttr(_held?"grab":"");
      if(_moved)_suppressUntil=_now()+140;
      _moved=false;
    }
    function _resetAll(){
      _held=false;
      _stopDrag();
      _setAttr("");
    }
    function _emitRem(r){
      if((_abs(r.remX)>0.5||_abs(r.remY)>0.5)&&_bt&&_post){
        try{_post({__rpBridge:_bt,type:"space-pan",dx:Math.max(-500,Math.min(500,r.remX)),dy:Math.max(-500,Math.min(500,r.remY))},"*");}catch{}
      }
    }
    function _onMove(e){
      if(!_drag||!e||!e.isTrusted)return;
      if((e.buttons&1)===0){_stopDrag();return;}
      e.preventDefault();
      e.stopPropagation();
      var dx=e.clientX-_lx,dy=e.clientY-_ly;
      _lx=e.clientX;_ly=e.clientY;
      if(dx===0&&dy===0)return;
      if(_abs(e.clientX-_sx)>2||_abs(e.clientY-_sy)>2)_moved=true;
      _emitRem(_panLocal(dx,dy,_elX,_elY));
    }
    function _onUp(){_stopDrag();}
    _addW("keydown",function(e){
      if(!e||!e.isTrusted||e.defaultPrevented)return;
      if(_held&&e.key==="Escape"){_resetAll();return;}
      if(e.ctrlKey||e.metaKey||e.altKey)return;
      if(e.code==="Space"||e.key===" "){
        var firstTarget=typeof e.composedPath==="function"?e.composedPath()[0]:e.target;
        if(_isEdit(firstTarget)||_isEdit(e.target)||_isEdit(_deepActive()))return;
        e.preventDefault();
        if(!_held){_held=true;_setAttr(_drag?"grabbing":"grab");}
        return;
      }
      if(_held&&(e.key==="ArrowUp"||e.key==="ArrowDown"||e.key==="ArrowLeft"||e.key==="ArrowRight")){
        e.preventDefault();
        e.stopPropagation();
        var dx=e.key==="ArrowLeft"?90:e.key==="ArrowRight"?-90:0;
        var dy=e.key==="ArrowUp"?90:e.key==="ArrowDown"?-90:0;
        var pair=_findPair(NaN,NaN);
        _emitRem(_panLocal(dx,dy,pair.x,pair.y));
      }
    },true);
    _addW("keyup",function(e){
      if(!e||!e.isTrusted)return;
      if(e.code==="Space"||e.key===" ")_resetAll();
    },true);
    _addW("blur",_resetAll);
    _addW("contextmenu",_resetAll,true);
    _addD("visibilitychange",function(){if(document.hidden)_resetAll();});
    _addW("pointerdown",function(e){
      if(!_held||!e||!e.isTrusted||e.button!==0||e.isPrimary===false)return;
      e.preventDefault();
      e.stopPropagation();
      var pair=_findPair(e.clientX,e.clientY);
      _elX=pair.x;_elY=pair.y;
      _sx=_lx=e.clientX;_sy=_ly=e.clientY;_moved=false;_drag=true;
      _setAttr("grabbing");
      _addW("pointermove",_onMove,true);
      _addW("pointerup",_onUp,true);
      _addW("pointercancel",_onUp,true);
    },true);
    _addD("click",function(e){
      if(_now()<_suppressUntil){_suppressUntil=0;e.preventDefault();e.stopPropagation();}
    },true);
    if(_rt&&_post){
      _addW("message",function(ev){
        try{
          if(ev.source!==window.parent)return;
          var d=ev.data;
          if(!d||d.__rpReply!==_rt||d.type!=="pan-by")return;
          var dx=Number(d.dx),dy=Number(d.dy);
          dx=Number.isFinite(dx)?Math.max(-2000,Math.min(2000,dx)):0;
          dy=Number.isFinite(dy)?Math.max(-2000,Math.min(2000,dy)):0;
          _pbFx+=dx;_pbFy+=dy;
          var ix=_pbFx>=0?Math.floor(_pbFx):Math.ceil(_pbFx);
          var iy=_pbFy>=0?Math.floor(_pbFy):Math.ceil(_pbFy);
          if(ix===0&&iy===0)return;
          _pbFx-=ix;_pbFy-=iy;
          var pair=_findPair(Number(d.clientX),Number(d.clientY));
          _panLocal(ix,iy,pair.x,pair.y);
        }catch{}
      });
    }
  })();})();<\\/script>`.replace(
    "<\\/script>",
    "</" + "script>"
  );
}

function buildStaticOverflowGuardStyle() {
  // Zero-specificity :where(...) on table wrappers preserves author max-height classes and avoids clipping inside overflow:hidden cards!
  return `<style data-rp-overflow-guard="1">
:root:root { overflow-x: auto !important; }
:root:root > body { overflow-x: visible !important; }
:where(div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2))) { max-height: min(72vh, 560px); }
div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2)) { overflow: auto !important; }
html::-webkit-scrollbar, div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2))::-webkit-scrollbar { height: 11px; width: 11px; }
html::-webkit-scrollbar-track, div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2))::-webkit-scrollbar-track { background: rgba(148, 163, 184, 0.16); }
html::-webkit-scrollbar-thumb, div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2))::-webkit-scrollbar-thumb { background: rgba(100, 116, 139, 0.6); border-radius: 6px; border: 2px solid transparent; background-clip: content-box; }
html::-webkit-scrollbar-thumb:hover, div:has(> table):not(:has(> section, > article, > main, > header, > footer, > nav, > h1, > h2))::-webkit-scrollbar-thumb:hover { background: rgba(71, 85, 105, 0.85); }
</style>`;
}

function isRemoteCacheFile(filePath) {
  try {
    const { cacheDir } = getDataPaths();
    const remoteRoot = path.join(cacheDir, "remote_ssh");
    const realRoot = safeRealpath(remoteRoot);
    const realFile = safeRealpath(filePath);
    return (
      isPathInsideDir(filePath, remoteRoot) ||
      isPathInsideDir(realFile, remoteRoot) ||
      isPathInsideDir(filePath, realRoot) ||
      isPathInsideDir(realFile, realRoot)
    );
  } catch {
    // Fail closed: if cache path check errors, treat as untrusted remote file
    return true;
  }
}

function readBoundedFileSync(filePath, maxBytes) {
  const fd = fs.openSync(filePath, "r");
  try {
    const st = fs.fstatSync(fd);
    if (!st.isFile()) return null;
    if (st.size > maxBytes) {
      return { tooLarge: true, size: st.size };
    }
    const buf = Buffer.allocUnsafe(st.size);
    let offset = 0;
    while (offset < st.size) {
      const n = fs.readSync(fd, buf, offset, st.size - offset, offset);
      if (n <= 0) break;
      offset += n;
    }
    return { tooLarge: false, buf: buf.subarray(0, offset), size: offset };
  } finally {
    fs.closeSync(fd);
  }
}

function findHtmlCommentEnd(src, startIdx) {
  // HTML5 tokenizer accepts both "-->" and "--!>" as comment end markers
  const end1 = src.indexOf("-->", startIdx);
  const end2 = src.indexOf("--!>", startIdx);
  if (end1 < 0 && end2 < 0) return src.length;
  if (end1 < 0) return end2 + 4;
  if (end2 < 0) return end1 + 3;
  return end1 < end2 ? end1 + 3 : end2 + 4;
}

function decodeMinimalHtmlEntities(str) {
  return String(str || "")
    .replace(/&#x([0-9a-f]+);?/gi, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#(\d+);?/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    });
}

function isDangerousMetaTag(tagText, isRemote) {
  const decoded = decodeMinimalHtmlEntities(tagText);
  if (/(?:^|[\t\n\f\r /])http-equiv\s*=\s*(?:["']?\s*refresh\b)/i.test(decoded)) {
    return true;
  }
  if (isRemote && /(?:^|[\t\n\f\r /])http-equiv\s*=/i.test(decoded)) {
    // For remote HTML, strip all author http-equiv directives except benign content-type
    return !/(?:^|[\t\n\f\r /])http-equiv\s*=\s*["']?\s*content-type\b/i.test(decoded);
  }
  return false;
}

function neutralizeExternalLinksInTag(tagText) {
  // Neutralize both HTML href and SVG xlink:href attributes on non-# links
  return tagText.replace(
    /([\t\n\f\r /])(?:xlink:)?href\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/gi,
    (full, sep, dval, sval, uval) => {
      const raw = (dval ?? sval ?? uval ?? "").trim();
      const decoded = decodeMinimalHtmlEntities(raw).trim();
      if (decoded.startsWith("#")) return full;
      return `${sep}data-blocked-href="${escapeAttr(raw)}" title="远程安全静态模式已禁用外链跳转"`;
    }
  );
}

// Zero-tokenizer fixed HTML5 preamble insertion:
// Only skips leading ASCII whitespace + optional exact simple `<!DOCTYPE html>` (no attributes/comments/tags),
// guaranteeing <base href="about:srcdoc"> and <meta http-equiv="Content-Security-Policy"> are ALWAYS parsed by the browser
// inside <head> BEFORE byte 0 of any author markup (HTML5 tree construction automatically merges a subsequent author <html>/<head>!).
function findSafeHeadInsertOffset(src) {
  const m = src.match(/^[\t\n\f\r ]*(?:<!doctype[\t\n\f\r ]+html[\t\n\f\r ]*>)?/i);
  return m ? m[0].length : 0;
}

// Tag-aware HTML rewriter: strips author <base> & dangerous <meta http-equiv> outside comments/raw-text HTML containers
// (does NOT skip <svg>/<math> so <foreignObject> integration points cannot hide tags), neutralizes external links in remote scriptless mode,
// and injects trusted <base href="about:srcdoc" /> + CSP meta + optional shim at a strict HTML5-verified head preamble offset!
export function rewriteHtmlSrcdocHead(
  rawHtml,
  { includeShim, isRemote = false, allowScripts, bridgeToken = "", replyToken = "", initialViewState = null } = {}
) {
  const src = String(rawHtml || "");
  // Fail-closed: remote HTML requires explicit allowScripts === true (even when calling rewriteHtmlSrcdocHead directly!)
  const effectiveAllowScripts = isRemote
    ? allowScripts === true
    : (allowScripts !== undefined ? allowScripts : includeShim !== false) !== false;
  const effectiveIncludeShim = effectiveAllowScripts && includeShim !== false;
  const cspContent = isRemote
    ? effectiveAllowScripts
      ? "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; media-src data: blob:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';"
      : "default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';"
    : effectiveAllowScripts
    ? "base-uri about:; form-action 'none';"
    : "script-src 'none'; base-uri about:; form-action 'none';";
  const isPres = detectPresentationHint(src);
  const inject =
    `<base href="about:srcdoc" />\n` +
    `<meta http-equiv="Content-Security-Policy" content="${cspContent}" />\n` +
    (effectiveIncludeShim ? `${buildOpaqueStorageShim(isRemote, bridgeToken, replyToken, initialViewState)}\n` : "");
  const trailingOverflowGuard = !effectiveAllowScripts && !isRemote && !isPres ? `\n${buildStaticOverflowGuardStyle()}\n` : "";

  const RAW_OR_INERT_TAGS = new Set([
    "script",
    "style",
    "textarea",
    "title",
    "xmp",
    "template",
    "iframe",
    "noembed",
    "noframes",
    // Only skip <noscript> when scripting is enabled (when scripts are disabled, browsers parse <noscript> contents as real markup!)
    ...(effectiveAllowScripts ? ["noscript"] : []),
  ]);
  const stripExternalLinks = isRemote && !effectiveAllowScripts;
  let out = "";
  let pos = 0;
  const len = src.length;

  while (pos < len) {
    const lt = src.indexOf("<", pos);
    if (lt < 0) {
      out += src.slice(pos);
      break;
    }
    if (lt > pos) out += src.slice(pos, lt);

    // HTML comment <!-- ... --> or <!-- ... --!>
    if (src.startsWith("<!--", lt)) {
      const nextPos = findHtmlCommentEnd(src, lt + 4);
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }

    // Doctype / declaration <! ... >
    if (src.startsWith("<!", lt)) {
      const gt = src.indexOf(">", lt + 2);
      const nextPos = gt < 0 ? len : gt + 1;
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }

    // Parse tag end respecting quoted attribute values
    let i = lt + 1;
    let quote = 0;
    while (i < len) {
      const ch = src.charCodeAt(i);
      if (quote) {
        if (ch === quote) quote = 0;
      } else if (ch === 34 || ch === 39) {
        quote = ch;
      } else if (ch === 62) {
        break;
      }
      i++;
    }
    const nextPos = i < len ? i + 1 : len;
    const tagText = src.slice(lt, nextPos);
    // Strict HTML5 tag-name delimiter check: must be followed by ASCII whitespace, "/", or ">"
    const nameMatch = tagText.match(/^<(\/?)([A-Za-z][A-Za-z0-9:-]*)(?=[\t\n\f\r />]|$)/);

    if (!nameMatch) {
      out += tagText;
      pos = nextPos;
      continue;
    }

    const isClose = nameMatch[1] === "/";
    const tagName = nameMatch[2].toLowerCase();

    if (tagName === "base") {
      pos = nextPos;
      continue;
    }
    if (!isClose && tagName === "meta" && isDangerousMetaTag(tagText, isRemote)) {
      pos = nextPos;
      continue;
    }
    if (stripExternalLinks && !isClose && (tagName === "a" || tagName === "area")) {
      out += neutralizeExternalLinksInTag(tagText);
      pos = nextPos;
      continue;
    }

    out += tagText;
    pos = nextPos;

    if (!isClose && RAW_OR_INERT_TAGS.has(tagName) && !/\/>\s*$/.test(tagText)) {
      const closeRe = new RegExp(`</${tagName}[\\t\\n\\f\\r ]*>`, "ig");
      closeRe.lastIndex = pos;
      const m = closeRe.exec(src);
      const endRaw = m ? m.index + m[0].length : len;
      out += src.slice(pos, endRaw);
      pos = endRaw;
    }
  }

  const insertAt = findSafeHeadInsertOffset(out);
  return `${out.slice(0, insertAt)}\n${inject}${out.slice(insertAt)}${trailingOverflowGuard}`;
}

function escapeAttr(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function isExternalOrSpecial(ref) {
  if (!ref) return true;
  const trimmed = ref.trim();
  if (!trimmed) return true;
  return /^(https?:|data:|blob:|mailto:|tel:|javascript:|#|\/\/)/i.test(trimmed);
}

function resolveConfinedAsset(baseDir, boundaryRoot, ref, allowedExts) {
  if (isExternalOrSpecial(ref)) return null;
  const clean = ref.split("#")[0].split("?")[0].trim();
  if (!clean) return null;
  let decoded = clean;
  try {
    decoded = decodeURIComponent(clean);
  } catch {
    return null;
  }
  const candidate = path.resolve(baseDir, decoded);
  try {
    if (!fs.existsSync(candidate) || !fs.statSync(candidate).isFile()) return null;
    const realCandidate = safeRealpath(candidate);
    // Strict confinement: NEVER read assets outside the HTML file's directory (or authorized root)
    if (!isPathInsideDir(realCandidate, boundaryRoot)) return null;
    if (isSensitivePath(realCandidate)) return null;
    const ext = path.extname(realCandidate).toLowerCase();
    if (allowedExts && !allowedExts.has(ext)) return null;
    return realCandidate;
  } catch {
    return null;
  }
}

function toDataUri(filePath, budget) {
  try {
    const ext = path.extname(filePath).toLowerCase();
    const mime = MIME_MAP[ext];
    if (!mime) return null;
    const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
    if (cap <= 0) return null;
    const readRes = readBoundedFileSync(filePath, cap);
    if (!readRes || readRes.tooLarge) return null;
    budget.used += readRes.size;
    return `data:${mime};base64,${readRes.buf.toString("base64")}`;
  } catch {
    return null;
  }
}

function inlineCssUrls(cssText, cssDir, boundaryRoot, budget) {
  return cssText.replace(/url\(\s*(['"]?)([^)'"]+)\1\s*\)/gi, (full, quote, ref) => {
    const localPath = resolveConfinedAsset(cssDir, boundaryRoot, ref, MEDIA_ASSET_EXTS);
    if (!localPath) return full;
    const dataUri = toDataUri(localPath, budget);
    return dataUri ? `url("${dataUri}")` : full;
  });
}

function detectPresentationHint(html) {
  const sample = String(html || "").slice(0, 120000);
  if (
    /class\s*=\s*["'](?:[^"']*\s)?(?:slide|slides|deck|reveal|presentation|swiper-slide|slide-stage|slide-container)(?:\s[^"']*)?["']/i.test(sample) ||
    /id\s*=\s*["']deck-stage["']/i.test(sample) ||
    /<(?:script|link)\b[^>]*(?:reveal\.js|swiper)/i.test(sample) ||
    /\bdata-guizang\b|\bguizang-ppt\b|class\s*=\s*["'](?:[^"']*\s)?speaker-notes(?:\s[^"']*)?["']/i.test(sample)
  ) {
    return true;
  }
  let hasVpH = false;
  let hasOvH = false;
  const styleRe = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
  let sm;
  while ((sm = styleRe.exec(sample)) !== null) {
    const css = sm[1]
      .replace(/\/\*[\s\S]*?\*\//g, "")
      .replace(/@media\s+print\b[^{]*\{(?:[^{}]*\{[^{}]*\})*[^{}]*\}/gi, "");
    const ruleRe = /([^{}@]+)\{([^{}]*)\}/g;
    let rm;
    while ((rm = ruleRe.exec(css)) !== null) {
      const sels = rm[1].split(",").map((s) => s.trim()).filter(Boolean);
      if (!sels.length || !sels.every((s) => /^(?:html|body|:root)$/i.test(s))) continue;
      const body = rm[2];
      if (/(?:^|;)\s*height\s*:\s*100(?:%|vh|dvh|svh|lvh)\b/i.test(body)) hasVpH = true;
      if (/(?:^|;)\s*(?:overflow|overflow-y)\s*:\s*(?:hidden|clip)\b/i.test(body)) hasOvH = true;
    }
  }
  return hasVpH && hasOvH;
}

function extractHtmlTitle(html, fallbackName) {
  const m = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (m && m[1]) return m[1].replace(/\s+/g, " ").trim();
  return fallbackName;
}

export function renderHtmlFile(filePath, options = {}) {
  // Classify BOTH raw input path and resolved realpath BEFORE opening/reading the file (never short-circuit either check!)
  const rawInRemoteCache = isRemoteCacheFile(filePath);
  const realFile = safeRealpath(filePath);
  const realInRemoteCache = isRemoteCacheFile(realFile);
  const isKnownLocal = options.source === "local";
  const remoteFile = Boolean(options.isRemote) || !isKnownLocal || rawInRemoteCache || realInRemoteCache;
  // Remote HTML defaults to scriptless inside html-renderer itself (requires explicit inlineScripts: true opt-in!)
  const inlineScripts = remoteFile ? options.inlineScripts === true : options.inlineScripts !== false;

  const readRes = readBoundedFileSync(realFile, MAX_HTML_BYTES);
  if (!readRes) {
    throw new Error("目标不是普通 HTML 文件。");
  }
  if (readRes.tooLarge) {
    throw new Error(`HTML 文件超过 ${Math.round(MAX_HTML_BYTES / 1024 / 1024)} MB 预览上限。`);
  }

  const rawBuf = readRes.buf;
  const rawHtml = rawBuf.toString("utf8").replace(/^\uFEFF/, "");
  // Strict fail-closed policy: ONLY inline sibling local assets when caller explicitly marks trusted source="local" AND neither raw nor resolved path is inside remote cache!
  const allowLocalAssetInlining = !remoteFile && options.allowLocalAssetInlining === true;
  const baseDir = path.dirname(realFile);
  // Strictly confine all relative asset reads to the HTML file's own directory tree
  const boundaryRoot = baseDir;
  const budget = { used: rawBuf.length };

  let inlinedCount = 0;
  let blockedAssets = 0;
  let bundled = rawHtml;

  if (allowLocalAssetInlining) {
    // Per-call cryptographic nonce prevents author text from colliding with temporary mask placeholders
    const nonce = crypto.randomBytes(8).toString("hex");
    const maskedComments = [];
    const maskedInlineScripts = [];
    const maskedRawBlocks = [];

    // 0. Mask HTML comments and inline (non-src) <script> bodies FIRST so JS string literals are never rewritten!
    bundled = bundled.replace(/<!--[\s\S]*?(?:--!?>|$)/g, (c) => {
      const token = `__RP_${nonce}_CMT_${maskedComments.length}__`;
      maskedComments.push(c);
      return token;
    });
    bundled = bundled.replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, (full, attrs) => {
      if (/(?:^|[\s/])src\s*=/i.test(attrs)) return full;
      const token = `__RP_${nonce}_ISCR_${maskedInlineScripts.length}__`;
      maskedInlineScripts.push(full);
      return token;
    });

    // 1. Inline local <link rel="stylesheet" href="..."> (preserving media attribute & escaping </style>)
    bundled = bundled.replace(
      /<link\b([^>]*?(?:^|[\s/])rel\s*=\s*["']stylesheet["'][^>]*?)>/gi,
      (tag) => {
        const hrefMatch = tag.match(/(?:^|[\s/])href\s*=\s*["']([^"']+)["']/i);
        if (!hrefMatch || isExternalOrSpecial(hrefMatch[1])) return tag;
        const localPath = resolveConfinedAsset(baseDir, boundaryRoot, hrefMatch[1], new Set([".css"]));
        if (!localPath) {
          blockedAssets++;
          return tag;
        }
        try {
          const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
          if (cap <= 0) return tag;
          const assetRead = readBoundedFileSync(localPath, cap);
          if (!assetRead || assetRead.tooLarge) return tag;
          budget.used += assetRead.size;
          const css = inlineCssUrls(
            assetRead.buf.toString("utf8"),
            path.dirname(localPath),
            boundaryRoot,
            budget
          ).replace(/<\/style/gi, "<\\/style");
          const mediaMatch = tag.match(/(?:^|[\s/])media\s*=\s*("[^"]*"|'[^']*')/i);
          const mediaAttr = mediaMatch ? ` media=${mediaMatch[1]}` : "";
          inlinedCount++;
          return `<style${mediaAttr} data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${css}\n</style>`;
        } catch {
          return tag;
        }
      }
    );

    // 2. Inline local <script src="..."></script> only when interactive mode permits scripts
    bundled = bundled.replace(
      /<script\b([^>]*?)(?:^|[\s/])src\s*=\s*["']([^"']+)["']([^>]*)>\s*<\/script>/gi,
      (tag, pre, src, post) => {
        if (isExternalOrSpecial(src)) return tag;
        if (!inlineScripts) {
          blockedAssets++;
          return "";
        }
        const localPath = resolveConfinedAsset(baseDir, boundaryRoot, src, new Set([".js", ".mjs"]));
        if (!localPath) {
          blockedAssets++;
          return tag;
        }
        try {
          const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
          if (cap <= 0) return tag;
          const assetRead = readBoundedFileSync(localPath, cap);
          if (!assetRead || assetRead.tooLarge) return tag;
          budget.used += assetRead.size;
          const js = assetRead.buf.toString("utf8").replace(/<\/script/gi, "<\\/script");
          const attrs = `${pre} ${post}`.replace(/(?:^|[\s/])src\s*=\s*["'][^"']+["']/gi, "").trim();
          inlinedCount++;
          return `<script ${attrs} data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${js}\n</script>`;
        } catch {
          return tag;
        }
      }
    );

    // 3. Inline local url(...) inside <style> blocks
    bundled = bundled.replace(/<style\b([^>]*)>([\s\S]*?)<\/style>/gi, (full, attrs, css) => {
      const rewritten = inlineCssUrls(css, baseDir, boundaryRoot, budget).replace(/<\/style/gi, "<\\/style");
      if (rewritten !== css) inlinedCount++;
      return `<style${attrs}>${rewritten}</style>`;
    });

    // 4. Mask all <script> and <style> blocks before rewriting media element attributes
    bundled = bundled.replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, (blk) => {
      const token = `__RP_${nonce}_RAW_${maskedRawBlocks.length}__`;
      maskedRawBlocks.push(blk);
      return token;
    });

    // 5. Inline local src/poster attributes on img, source, video, audio (requiring whitespace/slash before attribute name so data-src is untouched!)
    bundled = bundled.replace(
      /(<(?:img|source|video|audio)\b[^>]*?[\s/](?:src|poster)\s*=\s*)(["'])([^"']+)\2/gi,
      (full, prefix, quote, ref) => {
        if (isExternalOrSpecial(ref)) return full;
        const localPath = resolveConfinedAsset(baseDir, boundaryRoot, ref, MEDIA_ASSET_EXTS);
        if (!localPath) {
          blockedAssets++;
          return full;
        }
        const dataUri = toDataUri(localPath, budget);
        if (!dataUri) return full;
        inlinedCount++;
        return `${prefix}${quote}${dataUri}${quote}`;
      }
    );

    const rawRe = new RegExp(`__RP_${nonce}_RAW_(\\d+)__`, "g");
    const iscrRe = new RegExp(`__RP_${nonce}_ISCR_(\\d+)__`, "g");
    const cmtRe = new RegExp(`__RP_${nonce}_CMT_(\\d+)__`, "g");
    bundled = bundled.replace(rawRe, (_, i) => maskedRawBlocks[Number(i)] || "");
    bundled = bundled.replace(iscrRe, (_, i) => maskedInlineScripts[Number(i)] || "");
    bundled = bundled.replace(cmtRe, (_, i) => maskedComments[Number(i)] || "");
  }

  const bridgeToken = inlineScripts ? crypto.randomBytes(16).toString("hex") : "";
  const replyToken = inlineScripts ? crypto.randomBytes(16).toString("hex") : "";
  bundled = rewriteHtmlSrcdocHead(bundled, {
    includeShim: inlineScripts,
    isRemote: remoteFile,
    allowScripts: inlineScripts,
    bridgeToken,
    replyToken,
    initialViewState: options.initialViewState || null,
  });

  const isPresentation = detectPresentationHint(rawHtml);
  const title = extractHtmlTitle(rawHtml, path.basename(filePath));
  const sourceTruncated = rawHtml.length > MAX_SOURCE_CHARS;

  return {
    kind: "html",
    title,
    isRemote: remoteFile,
    html: bundled,
    bridgeToken,
    replyToken,
    source: sourceTruncated ? rawHtml.slice(0, MAX_SOURCE_CHARS) : rawHtml,
    sourceTruncated,
    inlinedAssets: inlinedCount,
    blockedAssets,
    isPresentation,
    size: rawBuf.length,
  };
}
