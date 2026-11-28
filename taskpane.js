(function () {
"use strict";

var ON_EK = "OP_";
var TAM_SUTUN = 1048576;
var ILK_VERI_SATIRI = 2; // sifir tabanli; ilk iki satir basliktir
var adKaynak = "";
var adHedef = "";
var calisiyor = false;
var bekleyen = false;
var dinleniyor = false;

function yaz(id, metin) {
var e = document.getElementById(id);
if (e) { e.textContent = metin; }
}

function sozVer() {
return new OfficeExtension.Promise(function (coz) { coz(); });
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
return true;
});
});
}

function isle() {
if (calisiyor) { bekleyen = true; return; }
calisiyor = true;
Excel.run(function (ctx) {
var secili = ctx.workbook.getSelectedRange();
secili.load("rowIndex");
secili.worksheet.load("id");
var sutun = ctx.workbook.names.getItem(adKaynak).getRange();
sutun.worksheet.load("id");
var dolu = sutun.getUsedRangeOrNullObject(true);
dolu.load("values,rowIndex");
var hedef = ctx.workbook.names.getItem(adHedef).getRange();
hedef.load("values");
return ctx.sync().then(function () {
if (dolu.isNullObject) { return null; }
if (secili.worksheet.id !== sutun.worksheet.id) { return null; }
if (secili.rowIndex < ILK_VERI_SATIRI) { return null; }
var i = secili.rowIndex - dolu.rowIndex;
if (i < 0 || i >= dolu.values.length) { return null; }
var v = dolu.values[i][0];
if (typeof v !== "string" && typeof v !== "number") { return null; }
var metin = String(v);
if (metin.replace(/\s+/g, "") === "") { return null; }
if (metin.charAt(0) === "#" || metin.charAt(0) === "=") { return null; }
if (String(hedef.values[0][0]) === metin) { return null; }
hedef.values = [[v]];
return ctx.sync().then(function () { yaz("son", metin); });
});
}).then(null, function () {
return null;
}).then(function () {
calisiyor = false;
if (bekleyen) { bekleyen = false; isle(); }
});
}

function secimDegisti() {
isle();
return sozVer();
}

function kendiligindenAc() {
try {
if (Office.context.requirements.isSetSupported("SharedRuntime", "1.1") &&
Office.addin && Office.addin.setStartupBehavior) {
return Office.addin.setStartupBehavior(Office.StartupBehavior.load).then(
function () { yaz("acilis", "açık"); },
function () { yaz("acilis", "ayarlanamadı"); });
}
} catch (e) { /* asagidaki satir yazar */ }
yaz("acilis", "bu Excel sürümünde yok");
return sozVer();
}

function basla() {
Excel.run(function (ctx) {
return adlariBul(ctx).then(function (bulundu) {
if (!bulundu) {
yaz("durum", "Bu çalışma kitabında satır seçimi düzeni yok; eklenti burada bir şey yapmaz.");
return null;
}
if (dinleniyor) { return null; }
ctx.workbook.onSelectionChanged.add(secimDegisti);
return ctx.sync().then(function () {
dinleniyor = true;
yaz("durum", "Etkin: kaynak sayfada bir satıra tıklayın, o satırın değeri hedef hücreye yazılır.");
return kendiligindenAc();
});
});
}).then(null, function (e) {
yaz("durum", "Başlatılamadı: " + (e && e.message ? e.message : String(e)));
});
}

Office.onReady(function (bilgi) {
if (bilgi && bilgi.host === Office.HostType.Excel) { basla(); }
else { yaz("durum", "Bu eklenti yalnız Excel'de çalışır."); }
});
})();
