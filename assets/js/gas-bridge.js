(function () {
  "use strict";
  var endpoint = String((window.JADWAL_CONFIG || {}).GAS_BRIDGE_URL || "").trim();
  var pending = Object.create(null), queue = [], frame = null;
  var frameReady = false, frameOrigin = "", sequence = 0;
  function report(state,message) { var err=new Error(message || "Komunikasi server gagal."); if(state && typeof state.failure==="function") state.failure(err,state.userObject); else console.error("[Jadwal Mingguan]",err.message); }
  function post(req) { if(!frameReady || !frame || !frame.contentWindow || !frameOrigin){queue.push(req);return;} frame.contentWindow.postMessage({channel:"JADWAL_MINGGUAN_BRIDGE",type:"CALL",id:req.id,method:req.method,args:req.args},frameOrigin); }
  function flush(){while(queue.length && frameReady) post(queue.shift());}
  function invoke(method,args,state){
    if(!endpoint){report(state,"URL GAS belum dikonfigurasi pada assets/js/config.js.");return;}
    var id="jm_"+Date.now()+"_"+(++sequence), req={id:id,method:method,args:args,state:state}; pending[id]=req;
    req.timer=window.setTimeout(function(){if(!pending[id])return;delete pending[id];report(state,"Permintaan ke server melewati batas waktu.");},120000); post(req);
  }
  function runner(state){var s=state||{success:null,failure:null,userObject:null};return new Proxy({}, {get:function(_,p){
    if(p==="withSuccessHandler")return function(fn){return runner(Object.assign({},s,{success:fn}));};
    if(p==="withFailureHandler")return function(fn){return runner(Object.assign({},s,{failure:fn}));};
    if(p==="withUserObject")return function(obj){return runner(Object.assign({},s,{userObject:obj}));};
    if(p==="then")return undefined;if(typeof p!=="string")return undefined;
    return function(){invoke(p,Array.prototype.slice.call(arguments),s);};
  }});}
  window.addEventListener("message",function(event){
    if(!frame || event.source!==frame.contentWindow)return;
    var m=event.data||{};if(m.channel!=="JADWAL_MINGGUAN_BRIDGE")return;
    if(m.type==="READY"){
      var host="";try{host=new URL(event.origin).hostname;}catch(_){return;}
      if(host!=="script.google.com" && !host.endsWith(".googleusercontent.com"))return;
      frameOrigin=event.origin;frameReady=true;flush();return;
    }
    if(event.origin!==frameOrigin || m.type!=="RESULT")return;
    var req=pending[m.id];if(!req)return;delete pending[m.id];window.clearTimeout(req.timer);
    if(m.success){if(typeof req.state.success==="function")req.state.success(m.result,req.state.userObject);}
    else report(req.state,m.error || "Server mengembalikan kesalahan.");
  });
  function install(){
    if(!endpoint){console.warn("[Jadwal Mingguan] URL GAS bridge belum diisi.");return;}
    frame=document.createElement("iframe");frame.id="jadwal-gas-bridge";frame.title="Koneksi layanan data";frame.setAttribute("aria-hidden","true");frame.tabIndex=-1;
    frame.style.cssText="position:absolute;width:1px;height:1px;left:-10000px;top:-10000px;border:0;opacity:0;pointer-events:none;";
    frame.onerror=function(){frameReady=false;console.error("[Jadwal Mingguan] Gagal memuat GAS Bridge.");};frame.src=endpoint;document.body.appendChild(frame);
  }
  window.google=window.google||{};window.google.script=window.google.script||{};window.google.script.run=runner();
  if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",install,{once:true});else install();
})();
