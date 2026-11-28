(function () {
"use strict";

var ON_EK = "OP_";
var TAM_SUTUN = 1048576;
var ILK_VERI_SATIRI = 2; // sifir tabanli; ilk iki satir basliktir
var TIK_MS = 700;        // gozetim araligi
var SEYREK = 5;          // bolme gorunurken her bes tikte bir yoklanir
var EN_COK_TEKRAR = 3;   // yazma hatasinda ayni secim icin yeniden deneme sayisi
var adKaynak = "";
var adHedef = "";
var kaynakSayfa = "";    // kaynak sutunun sayfa kimligi
var kaynakAdres = null;  // kaynak sayfada en son gorulen secim; hic gorulmediyse null
var calisiyor = false;
var bekleyen = false;
var dinleniyor = false;
var kareGeldi = true;
var gorunur = true;
var tikSayisi = 0;
var tekrar = 0;
var tekrarAdres = "";
var basZaman = new Date().getTime();
var sonTik = basZaman;
var sayac = { o: 0, d: 0, y: 0, p: 0, w: 0, h: 0, ara: 0 };
var sonHata = "";
var gunluk = [];
var taniAcik = false;

function yaz(id, metin) {
var e = document.getElementById(id);
if (e) { e.textContent = metin; }
}

function sozVer() {
return new OfficeExtension.Promise(function (coz) { coz(); });
}

function gecen() {
return Math.round((new Date().getTime() - basZaman) / 100) / 10;
}

function taniYaz() {
if (!taniAcik) { return; }
yaz("tani", "t=" + gecen() + " o=" + sayac.o + " d=" + sayac.d + " y=" + sayac.y + " p=" + sayac.p +
" w=" + sayac.w + " h=" + sayac.h + " ara=" + sayac.ara + (gorunur ? " +" : " -") +
(sonHata ? "\n" + sonHata : "") + "\n" + gunluk.join(" "));
}

function kayit(kod) {
gunluk.push(gecen() + kod);
if (gunluk.length > 24) { gunluk.shift(); }
taniYaz();
}

function adlariBul(ctx) {
var adlar = ctx.workbook.names;
adlar.load("items/name");
return ctx.sync().then(function () {
var adaylar = [];
var i;
for (i = 0; i < adlar.items.length; i++) {
var ad = String(adlar.items[i].name);
if (ad.indexOf(ON_EK) === 0) {
var alan = adlar.items[i].getRangeOrNullObject();
alan.load("rowCount,columnCount");
adaylar.push({ ad: ad, alan: alan });
}
}
if (adaylar.length === 0) { return false; }
return ctx.sync().then(function () {
var kaynak = [];
var hedef = [];
for (i = 0; i < adaylar.length; i++) {
var a = adaylar[i].alan;
if (a.isNullObject) { continue; }
if (a.columnCount === 1 && a.rowCount >= TAM_SUTUN) { kaynak.push(adaylar[i].ad); }
else if (a.columnCount === 1 && a.rowCount === 1) { hedef.push(adaylar[i].ad); }
}
if (kaynak.length !== 1 || hedef.length !== 1) { return false; }
adKaynak = kaynak[0];
adHedef = hedef[0];
var sutun = ctx.workbook.names.getItem(adKaynak).getRange();
sutun.worksheet.load("id");
return ctx.sync().then(function () {
kaynakSayfa = sutun.worksheet.id;
return true;
});
});
});
}

function ilkDurum() {
return Excel.run(function (ctx) {
var secili = ctx.workbook.getSelectedRange();
secili.load("address");
secili.worksheet.load("id");
return ctx.sync().then(function () {
if (secili.worksheet.id === kaynakSayfa) { kaynakAdres = secili.address; }
});
}).then(null, function () { return null; });
}

function gozle(tetik) {
if (calisiyor) {
if (tetik !== "y") { bekleyen = true; }
return;
}
calisiyor = true;
var degisen = null;
Excel.run(function (ctx) {
var secili = ctx.workbook.getSelectedRange();
secili.load("address,rowIndex");
secili.worksheet.load("id");
var dolu = null;
var hedef = null;
function yukle() {
dolu = ctx.workbook.names.getItem(adKaynak).getRange().getUsedRangeOrNullObject(true);
dolu.load("values,rowIndex");
hedef = ctx.workbook.names.getItem(adHedef).getRange();
hedef.load("values");
}
if (tetik !== "y") { yukle(); }
return ctx.sync().then(function () {
if (tetik === "y") { sayac.y++; }
if (secili.worksheet.id !== kaynakSayfa) { return null; }
var onceki = kaynakAdres;
kaynakAdres = secili.address;
if (onceki === null || onceki === kaynakAdres) { return null; }
var satir = secili.rowIndex;
degisen = { onceki: onceki, adres: kaynakAdres };
if (tetik === "y") { sayac.p++; }
kayit((tetik === "y" ? "p" : "e") + (satir + 1));
if (satir < ILK_VERI_SATIRI) { return null; }
function uygula() {
if (dolu.isNullObject) { return null; }
var i = satir - dolu.rowIndex;
if (i < 0 || i >= dolu.values.length) { return null; }
var v = dolu.values[i][0];
if (typeof v !== "string" && typeof v !== "number") { return null; }
var metin = String(v);
if (metin.replace(/\s+/g, "") === "") { return null; }
if (metin.charAt(0) === "#" || metin.charAt(0) === "=") { return null; }
if (String(hedef.values[0][0]) === metin) { return null; }
hedef.values = [[v]];
return ctx.sync().then(function () {
sayac.w++;
kayit("w" + (satir + 1));
yaz("son", metin);
});
}
if (dolu !== null) { return uygula(); }
yukle();
return ctx.sync().then(uygula);
});
}).then(function () {
if (degisen !== null) { tekrar = 0; tekrarAdres = ""; }
}, function (e) {
sayac.h++;
sonHata = String(e && e.message ? e.message : e).substring(0, 80);
if (degisen !== null) {
if (tekrarAdres !== degisen.adres) { tekrarAdres = degisen.adres; tekrar = 0; }
if (tekrar < EN_COK_TEKRAR) { tekrar++; kaynakAdres = degisen.onceki; }
}
return null;
}).then(function () {
calisiyor = false;
if (bekleyen) { bekleyen = false; gozle("b"); }
});
}

function kitapSecimi() {
sayac.o++;
kayit("o");
gozle("o");
return sozVer();
}

function belgeSecimi() {
sayac.d++;
kayit("d");
gozle("d");
}

function tik() {
var simdi = new Date().getTime();
var ara = simdi - sonTik;
sonTik = simdi;
if (ara > sayac.ara) { sayac.ara = ara; }
if (ara > 3000) { kayit("a" + Math.round(ara / 1000)); }
var g = kareGeldi;
if (typeof requestAnimationFrame === "function") {
kareGeldi = false;
requestAnimationFrame(function () { kareGeldi = true; });
}
if (g !== gorunur) { gorunur = g; kayit(g ? "g+" : "g-"); }
tikSayisi++;
if (dinleniyor && (!gorunur || tikSayisi % SEYREK === 0)) { gozle("y"); }
taniYaz();
}

function olaylariEkle() {
Excel.run(function (ctx) {
ctx.workbook.onSelectionChanged.add(kitapSecimi);
return ctx.sync();
}).then(null, function (e) {
kayit("x:kitap olayi " + String(e && e.message ? e.message : e).substring(0, 40));
});
try {
Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, belgeSecimi, function (s) {
if (s && s.status && s.status !== "succeeded") { kayit("x:belge olayi"); }
});
} catch (e1) { kayit("x:belge olayi yok"); }
try {
if (Office.addin && Office.addin.onVisibilityModeChanged) {
var s2 = Office.addin.onVisibilityModeChanged(function (a) { kayit("m:" + (a ? a.visibilityMode : "")); });
if (s2 && s2.then) { s2.then(null, function () { return null; }); }
}
} catch (e2) { /* yalniz tani icindir */ }
try {
document.addEventListener("visibilitychange", function () { kayit("v:" + document.visibilityState); });
} catch (e3) { /* yalniz tani icindir */ }
}

var belgeSozu = null;
function belgeyleBasladi() {
try {
if (Office.context.requirements.isSetSupported("SharedRuntime", "1.1") &&
Office.addin && Office.addin.getStartupBehavior) {
return Office.addin.getStartupBehavior().then(
function (d) { return String(d).toLowerCase() === "load"; },
function () { return false; });
}
} catch (e) { /* asagidaki satir doner */ }
return new OfficeExtension.Promise(function (coz) { coz(false); });
}

function bolmeyiGizle() {
try {
if (Office.addin && Office.addin.hide) {
var s = Office.addin.hide();
if (s && s.then) { s.then(function () { kayit("k"); }, function () { kayit("x:gizle"); }); }
}
} catch (e) { kayit("x:gizle"); }
}

function kendiligindenAc() {
try {
if (Office.context.requirements.isSetSupported("SharedRuntime", "1.1") &&
Office.addin && Office.addin.setStartupBehavior) {
return (belgeSozu || sozVer()).then(function () {
return Office.addin.setStartupBehavior(Office.StartupBehavior.load);
}).then(
function () { yaz("acilis", "açık"); },
function () { yaz("acilis", "ayarlanamadı"); });
}
} catch (e) { /* asagidaki satir yazar */ }
yaz("acilis", "bu Excel sürümünde yok");
return sozVer();
}

function basla() {
Excel.run(function (ctx) {
return adlariBul(ctx);
}).then(function (bulundu) {
if (!bulundu) {
yaz("durum", "Bu çalışma kitabında satır seçimi düzeni yok; eklenti burada bir şey yapmaz.");
return null;
}
if (dinleniyor) { return null; }
return ilkDurum().then(function () {
dinleniyor = true;
olaylariEkle();
setInterval(tik, TIK_MS);
yaz("durum", "Etkin: kaynak sayfada bir satıra tıklayın, o satırın değeri hedef hücreye yazılır.");
return kendiligindenAc();
});
}).then(null, function (e) {
yaz("durum", "Başlatılamadı: " + (e && e.message ? e.message : String(e)));
});
}

function taniDugmesi() {
var b = document.getElementById("baslik");
if (!b) { return; }
b.onclick = function () {
taniAcik = !taniAcik;
var e = document.getElementById("tani");
if (e && e.style) { e.style.display = taniAcik ? "block" : "none"; }
taniYaz();
};
}

taniDugmesi();
Office.onReady(function (bilgi) {
if (bilgi && bilgi.host === Office.HostType.Excel) {
belgeSozu = belgeyleBasladi();
belgeSozu.then(function (evet) { if (evet) { bolmeyiGizle(); } });
basla();
}
else { yaz("durum", "Bu eklenti yalnız Excel'de çalışır."); }
});
})();

