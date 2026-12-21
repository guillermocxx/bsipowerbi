<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Archivos vs. Enviado a Unity</title>
<style>
  :root { --ink:#1F1E1C; --muted:#6B6963; --line:#E3E0D8; --ok:#2E7D4F; --bad:#C0392B; --grey:#8A8780; --bg:#F5F4EF; }
  * { box-sizing: border-box; }
  body { margin:0; background:var(--bg); color:var(--ink); font-family:'Segoe UI',system-ui,sans-serif; }
  .r { display:flex; flex-direction:column; gap:16px; max-width:980px; margin:0 auto; padding:24px 16px 48px; }
  h1 { margin:0; font-family:Georgia,serif; font-weight:400; font-size:30px; }
  h2 { margin:0 0 4px; font-size:16px; font-weight:600; }
  .sub { margin:0; color:var(--muted); font-size:14px; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:12px; }
  .card { background:#fff; border:1px solid var(--line); border-radius:10px; padding:16px; }
  .lbl { font-size:12px; color:var(--muted); }
  .big { font-family:Georgia,serif; font-size:36px; line-height:1.15; font-variant-numeric:tabular-nums; }
  .ok { color:var(--ok); } .bad { color:var(--bad); }
  svg { display:block; width:100%; height:auto; }
  svg text { fill:var(--muted); font-size:12px; }
  .leg { display:flex; gap:12px; font-size:12px; color:var(--muted); margin-top:4px; }
  .sw { display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:4px; }
  .tw { overflow-x:auto; }
  table { width:100%; border-collapse:collapse; font-variant-numeric:tabular-nums; }
  th,td { text-align:left; padding:6px 8px; border-bottom:1px solid var(--line); }
  th { color:var(--muted); font-weight:400; } .n { text-align:right; }
  .aviso { color:var(--muted); padding:12px; }
  button { margin-left:8px; padding:2px 10px; border:1px solid var(--line); border-radius:6px; background:#fff; cursor:pointer; }
</style>
</head>
<body>
<div class="r" id="app"><h1>Archivos vs. Enviado a Unity</h1><div class="aviso">Cargando datos de SharePoint&#8230;</div></div>
<script>
(function () {
  // Origen de los datos. Cambia estas constantes si cambia la biblioteca o la carpeta.
  var CFG = {
    sitio: 'https://glmsistemas.sharepoint.com/sites/tesoreria',
    biblioteca: 'XP',
    carpeta: 'REPORTE DE MOVIMIENTO DIARIO',
    campoCheck: 'ENVIADO_A_UNITY',
    topCuentas: 15
  };
  var MESES = ['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
  var PATRON = /^rp_([^_]+)_([^_]+)_(\d{4}-\d{2}-\d{2})_/;
  var app = document.getElementById('app');
  var cargadoEn = null;

  function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
  function num(n) { return n.toLocaleString('es-MX'); }
  function fecha(iso, anio) { var p = iso.split('-'); var b = p[2] + ' ' + MESES[parseInt(p[1], 10) - 1]; return anio ? b + ' ' + p[0] : b; }

  function pedir(url) {
    return fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json;odata=nometadata' } }).then(function (r) {
      if (!r.ok) { throw new Error('SharePoint respondi\u00f3 ' + r.status + '. Revisa permisos sobre la biblioteca ' + CFG.biblioteca + ' del sitio de origen.'); }
      return r.json();
    });
  }

  function leer() {
    var titulo = encodeURIComponent(CFG.biblioteca.replace(/'/g, "''"));
    var base = CFG.sitio.replace(/\/$/, '');
    var origen = new URL(base).origin;
    return pedir(base + "/_api/web/lists/getbytitle('" + titulo + "')/rootFolder?$select=ServerRelativeUrl").then(function (raiz) {
      var ruta = raiz.ServerRelativeUrl + '/' + CFG.carpeta;
      var filas = [];
      function pagina(url) {
        return pedir(url).then(function (d) {
          d.value.forEach(function (it) {
            if (it.FSObjType !== 0) { return; }
            if (it.FileDirRef !== ruta && it.FileDirRef.indexOf(ruta + '/') !== 0) { return; }
            var m = it.FileLeafRef.match(PATRON);
            filas.push({ archivo: it.FileLeafRef, check: it[CFG.campoCheck] === true,
              cuenta: m ? m[1] : null, rfc: m ? m[2] : null, fecha: m ? m[3] : null });
          });
          var sig = d['odata.nextLink'] || d['@odata.nextLink'];
          return sig ? pagina(sig.indexOf('http') === 0 ? sig : origen + sig) : filas;
        });
      }
      return pagina(base + "/_api/web/lists/getbytitle('" + titulo + "')/items?$select=FileLeafRef,FileDirRef,FSObjType," +
        encodeURIComponent(CFG.campoCheck) + '&$top=5000');
    });
  }

  function comparativo(total, con) {
    var W = 1000, ml = 90, mr = 70, max = Math.max(total, 1);
    function w(v) { return (v / max) * (W - ml - mr); }
    function barra(y, v, nombre, color) {
      return '<text x="' + (ml - 10) + '" y="' + (y + 20) + '" text-anchor="end">' + nombre + '</text>' +
        '<rect x="' + ml + '" y="' + y + '" width="' + w(v) + '" height="28" rx="3" fill="' + color + '"><title>' + nombre + ': ' + num(v) + '</title></rect>' +
        '<text x="' + (ml + w(v) + 8) + '" y="' + (y + 20) + '">' + num(v) + '</text>';
    }
    return '<svg viewBox="0 0 ' + W + ' 100" role="img" aria-label="Archivos: ' + total + '. Checks: ' + con + '.">' +
      barra(8, total, 'Archivos', '#8A8780') + barra(54, con, 'Checks', '#2E7D4F') + '</svg>';
  }

  function porDia(filas) {
    var mapa = {};
    filas.forEach(function (f) { if (!f.fecha) { return; } var d = mapa[f.fecha] || (mapa[f.fecha] = { ok: 0, no: 0 }); if (f.check) { d.ok++; } else { d.no++; } });
    var fechas = Object.keys(mapa).sort();
    if (!fechas.length) { return '<div class="aviso">Sin archivos con fecha.</div>'; }
    var W = 1000, H = 300, ml = 36, mr = 8, mt = 10, mb = 56;
    var max = Math.max.apply(null, fechas.map(function (f) { return mapa[f].ok + mapa[f].no; }));
    var paso = max <= 8 ? 2 : max <= 20 ? 5 : 10, tope = Math.ceil(max / paso) * paso;
    function y(v) { return H - mb - (v / tope) * (H - mb - mt); }
    var bw = (W - ml - mr) / fechas.length, g = '', t;
    for (t = 0; t <= tope; t += paso) { g += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + y(t) + '" y2="' + y(t) + '" stroke="#E3E0D8"/><text x="' + (ml - 6) + '" y="' + (y(t) + 4) + '" text-anchor="end">' + t + '</text>'; }
    var cada = Math.ceil(fechas.length / Math.max(2, Math.floor((W - ml) / 52)));
    fechas.forEach(function (f, i) {
      var d = mapa[f], x = ml + i * bw + bw * 0.1, w = bw * 0.8;
      g += '<g><title>' + fecha(f, true) + ': ' + (d.ok + d.no) + ' archivos, ' + d.ok + ' con check, ' + d.no + ' sin check</title>' +
        '<rect x="' + x + '" y="' + y(d.ok) + '" width="' + w + '" height="' + (y(0) - y(d.ok)) + '" fill="#2E7D4F"/>' +
        '<rect x="' + x + '" y="' + y(d.ok + d.no) + '" width="' + w + '" height="' + (y(d.ok) - y(d.ok + d.no)) + '" fill="#C0392B"/></g>';
      if (i % cada === 0) { g += '<text transform="translate(' + (x + w / 2) + ',' + (H - mb + 14) + ') rotate(-40)" text-anchor="end">' + fecha(f, false) + '</text>'; }
    });
    return '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Archivos por fecha: ' + fechas.length + ' fechas">' + g + '</svg>';
  }

  function tablaCuentas(filas) {
    var mapa = {};
    filas.forEach(function (f) { if (!f.cuenta) { return; } var d = mapa[f.cuenta] || (mapa[f.cuenta] = { rfc: f.rfc, ok: 0, no: 0 }); if (f.check) { d.ok++; } else { d.no++; } });
    var orden = Object.keys(mapa).sort(function (a, b) { return (mapa[b].ok + mapa[b].no) - (mapa[a].ok + mapa[a].no) || a.localeCompare(b); }).slice(0, CFG.topCuentas);
    return '<div class="tw"><table><thead><tr><th>Cuenta</th><th>RFC</th><th class="n">Con check</th><th class="n">Sin check</th></tr></thead><tbody>' +
      orden.map(function (c) { return '<tr><td>' + esc(c) + '</td><td>' + esc(mapa[c].rfc) + '</td><td class="n">' + mapa[c].ok + '</td><td class="n">' + mapa[c].no + '</td></tr>'; }).join('') + '</tbody></table></div>';
  }

  function tablaPend(pend) {
    if (!pend.length) { return '<div class="aviso">Todos los archivos tienen check.</div>'; }
    return '<div class="tw"><table><thead><tr><th>Archivo</th><th>Tipo</th></tr></thead><tbody>' + pend.map(function (f) {
      var i = f.archivo.lastIndexOf('.'); return '<tr><td>' + esc(f.archivo) + '</td><td>' + esc(i >= 0 ? f.archivo.substring(i + 1).toLowerCase() : '') + '</td></tr>';
    }).join('') + '</tbody></table></div>';
  }

  function pintar(filas) {
    var total = filas.length, con = filas.filter(function (f) { return f.check; }).length, sin = total - con;
    var cob = total ? (con / total * 100).toLocaleString('es-MX', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + '%' : '\u2014';
    var frase = total === 0 ? 'No hay archivos en la carpeta.' : sin === 0
      ? 'Los ' + num(total) + ' archivos de la carpeta tienen check en Enviado a Unity.'
      : 'De ' + num(total) + ' archivos en la carpeta, ' + num(con) + ' tienen check en Enviado a Unity y ' + num(sin) + ' no.';
    function kpi(t, v, c) { return '<div class="card"><div class="lbl">' + t + '</div><div class="big ' + c + '">' + esc(v) + '</div></div>'; }
    app.innerHTML = '<h1>Archivos vs. Enviado a Unity</h1><p class="sub">' + esc(frase) + '</p>' +
      '<div class="kpis">' + kpi('Archivos en la carpeta', num(total), '') + kpi('Checks en ENVIADO_A_UNITY', num(con), 'ok') +
        kpi('Archivos sin check', num(sin), 'bad') + kpi('Cobertura', cob, '') + '</div>' +
      '<div class="card"><h2>Archivos contra checks</h2><p class="sub">Cada archivo de la carpeta frente a los que tienen la casilla marcada.</p>' + comparativo(total, con) + '</div>' +
      '<div class="card"><h2>Archivos por fecha del reporte</h2><p class="sub">Fecha tomada del nombre del archivo (rp_cuenta_RFC_fecha). No incluye los que no traen fecha.</p>' + porDia(filas) +
        '<div class="leg"><span><i class="sw" style="background:#2E7D4F"></i>Con check</span><span><i class="sw" style="background:#C0392B"></i>Sin check</span></div></div>' +
      '<div class="card"><h2>Las ' + CFG.topCuentas + ' cuentas con m\u00e1s archivos</h2>' + tablaCuentas(filas) + '</div>' +
      '<div class="card"><h2>Archivos sin check</h2>' + tablaPend(filas.filter(function (f) { return !f.check; })) + '</div>' +
      '<p class="sub">Datos en vivo de SharePoint \u00b7 actualizado ' + esc(cargadoEn.toLocaleString('es-MX')) + '<button id="recargar">Actualizar</button></p>';
    document.getElementById('recargar').addEventListener('click', cargar);
  }

  function cargar() {
    app.innerHTML = '<h1>Archivos vs. Enviado a Unity</h1><div class="aviso">Cargando datos de SharePoint\u2026</div>';
    leer().then(function (filas) { cargadoEn = new Date(); pintar(filas); }).catch(function (e) {
      app.innerHTML = '<h1>Archivos vs. Enviado a Unity</h1><div class="aviso"><strong>No se pudieron leer los datos.</strong><br>' + esc(e.message) + '<br><button id="reintentar">Reintentar</button></div>';
      document.getElementById('reintentar').addEventListener('click', cargar);
    });
  }
  cargar();
})();
</script>
</body>
</html>
