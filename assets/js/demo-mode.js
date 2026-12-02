/* LOCAL DEMO DATA — no GAS, Sheets or Drive connection */
(function(){
'use strict';
const menus=[
{id:'M-001',title:'Jadwal Mingguan Pegawai',icon:'calendar',link:'#',active:true,order:1},
{id:'M-002',title:'Data Pegawai',icon:'users',link:'#',active:true,order:2},
{id:'M-003',title:'Dokumen & Administrasi',icon:'folder',link:'#',active:true,order:3},
{id:'M-004',title:'Formulir Layanan',icon:'clipboard',link:'#',active:true,order:4},
{id:'M-005',title:'Informasi Puskesmas',icon:'leaf',link:'#',active:true,order:5}
];
const quick=[
{id:'QAC-DEMO-01',title:'Presensi & SUKET Turun Jaga',icon:'camera',type:'INTERNAL',target:'presensi_suket'},
{id:'QAC-DEMO-02',title:'Kalender Kegiatan',icon:'calendar',type:'INTERNAL',target:'#'},
{id:'QAC-DEMO-03',title:'Arsip Dokumen',icon:'folder',type:'INTERNAL',target:'#'}
];
const agendas=[
{id:'AGD-DEMO-01',title:'Rapat Koordinasi Internal',date:'2026-12-02',time:'08:00',location:'Aula Puskesmas Lendah I',description:'Koordinasi kegiatan dan evaluasi pelaksanaan program.'},
{id:'AGD-DEMO-02',title:'Lokakarya Mini Lintas Sektor Tribulan IV',date:'2026-12-03',time:'09:00',location:'Wilayah Kerja Puskesmas Lendah I',description:'Pertemuan koordinasi lintas sektor.'},
{id:'AGD-DEMO-03',title:'Evaluasi Capaian Program',date:'2026-12-07',time:'10:00',location:'Aula Puskesmas Lendah I',description:'Pembahasan capaian dan tindak lanjut program.'}
];
function result(method,args){
if(method==='getMenus'||method==='getAllMenus')return menus;
if(method==='getQuickAccessMenus'||method==='getAllQuickAccessMenus')return quick;
if(method==='getLatestAgendas'||method==='getAllAgendas')return agendas;
if(method==='getAnnouncement'||method==='getAnnouncementAdmin')return {id:'ANN-DEMO',active:true,text:'MODE PRATINJAU — Data yang tampil merupakan data contoh untuk pemeriksaan tampilan dan alur aplikasi.'};
if(method==='checkAdmin')return !!(args && String(args[0]||'').trim());
if(/validateAdmin|verifyAdmin/i.test(method))return false;
if(/^(get|list|load|fetch|search|find|read|check|is|validate|verify)/i.test(method))return [];
return {success:true,message:'Simulasi berhasil. Perubahan belum disimpan.'};
}
let ok=null,fail=null,run;
run=new Proxy({}, {get(_t,p){
if(p==='withSuccessHandler')return fn=>(ok=fn,run);
if(p==='withFailureHandler')return fn=>(fail=fn,run);
if(typeof p==='symbol')return undefined;
return function(){
const method=String(p),args=Array.prototype.slice.call(arguments),onOk=ok,onFail=fail;ok=null;fail=null;
setTimeout(()=>{try{if(typeof onOk==='function')onOk(result(method,args));}catch(e){if(typeof onFail==='function')onFail(e);else console.warn('[DEMO]',method,e);}},80);
};
}});
window.google=window.google||{};window.google.script=window.google.script||{};window.google.script.run=run;
window.JADWAL_DEMO_MODE=true;
console.info('[JADWAL] Mode demo aktif — backend dan database belum dihubungkan.');
})();