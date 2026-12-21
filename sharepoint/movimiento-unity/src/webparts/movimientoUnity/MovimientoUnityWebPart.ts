import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './MovimientoUnityWebPart.module.scss';

export interface IMovimientoUnityWebPartProps {
  sitioUrl: string;
  biblioteca: string;
  carpeta: string;
  campoCheck: string;
  topCuentas: number;
}

interface IFila {
  archivo: string;
  check: boolean;
  cuenta: string | undefined;
  rfc: string | undefined;
  fecha: string | undefined;
}

interface IItemSP {
  FileLeafRef: string;
  FileDirRef: string;
  FSObjType: number;
  [campo: string]: unknown;
}

interface IPaginaSP {
  value: IItemSP[];
  'odata.nextLink'?: string;
  '@odata.nextLink'?: string;
}

const MESES: string[] = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const PATRON: RegExp = /^rp_([^_]+)_([^_]+)_(\d{4}-\d{2}-\d{2})_/;

function fmtNum(n: number): string {
  return n.toLocaleString('es-MX');
}

function fmtFecha(iso: string, conAnio: boolean): string {
  const p: string[] = iso.split('-');
  const base: string = `${p[2]} ${MESES[parseInt(p[1], 10) - 1]}`;
  return conAnio ? `${base} ${p[0]}` : base;
}

export default class MovimientoUnityWebPart extends BaseClientSideWebPart<IMovimientoUnityWebPartProps> {

  private _filas: IFila[] | undefined;
  private _error: string | undefined;
  private _cargadoEn: Date | undefined;
  private _cargando: boolean = false;

  public render(): void {
    this._pintar();
    if (!this._filas && !this._error && !this._cargando) {
      this._recargar();
    }
  }

  private _recargar(): void {
    this._cargando = true;
    this._error = undefined;
    this._pintar();
    this._leerBiblioteca()
      .then((filas: IFila[]) => {
        this._filas = filas;
        this._cargadoEn = new Date();
      })
      .catch((e: Error) => {
        this._filas = undefined;
        this._error = e.message;
      })
      .then(() => {
        this._cargando = false;
        this._pintar();
      })
      .catch(() => { /* sin acción */ });
  }

  private async _leerBiblioteca(): Promise<IFila[]> {
    const p: IMovimientoUnityWebPartProps = this.properties;
    const web: string = (p.sitioUrl || this.context.pageContext.web.absoluteUrl).replace(/\/$/, '');
    const titulo: string = encodeURIComponent(p.biblioteca.replace(/'/g, "''"));
    const campo: string = p.campoCheck;

    const pedir: (url: string) => Promise<unknown> = async (url: string): Promise<unknown> => {
      const r: SPHttpClientResponse = await this.context.spHttpClient.get(
        url, SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' } }
      );
      if (!r.ok) {
        throw new Error(`SharePoint respondió ${r.status} ${r.statusText}. Revisa el nombre de la biblioteca y tus permisos.`);
      }
      return r.json();
    };

    const raiz: { ServerRelativeUrl: string } =
      await pedir(`${web}/_api/web/lists/getbytitle('${titulo}')/rootFolder?$select=ServerRelativeUrl`) as { ServerRelativeUrl: string };
    const ruta: string = `${raiz.ServerRelativeUrl}/${p.carpeta}`;

    const filas: IFila[] = [];
    let url: string | undefined =
      `${web}/_api/web/lists/getbytitle('${titulo}')/items?$select=FileLeafRef,FileDirRef,FSObjType,${encodeURIComponent(campo)}&$top=5000`;
    while (url) {
      const pagina: IPaginaSP = await pedir(url) as IPaginaSP;
      pagina.value.forEach((it: IItemSP) => {
        if (it.FSObjType !== 0) { return; }
        if (it.FileDirRef !== ruta && it.FileDirRef.indexOf(`${ruta}/`) !== 0) { return; }
        const m: RegExpMatchArray | null = it.FileLeafRef.match(PATRON);
        filas.push({
          archivo: it.FileLeafRef,
          check: it[campo] === true,
          cuenta: m ? m[1] : undefined,
          rfc: m ? m[2] : undefined,
          fecha: m ? m[3] : undefined
        });
      });
      const sig: string | undefined = pagina['odata.nextLink'] || pagina['@odata.nextLink'];
      url = sig ? (sig.indexOf('http') === 0 ? sig : `${new URL(web).origin}${sig}`) : undefined;
    }
    return filas;
  }

  private _pintar(): void {
    const s: Record<string, string> = styles as unknown as Record<string, string>;
    let cuerpo: string;
    if (this._error) {
      cuerpo = `<div class="${s.aviso}"><strong>No se pudieron leer los datos.</strong><br/>${escape(this._error)}
        <br/><button class="${s.boton}" data-accion="recargar">Reintentar</button></div>`;
    } else if (!this._filas) {
      cuerpo = `<div class="${s.aviso}">Cargando datos de SharePoint…</div>`;
    } else {
      cuerpo = this._cuerpo(this._filas, s);
    }
    this.domElement.innerHTML = `<section class="${s.movimientoUnity}">
      <h1 class="${s.titulo}">Archivos vs. Enviado a Unity</h1>${cuerpo}</section>`;
    const btn: Element | null = this.domElement.querySelector('[data-accion="recargar"]');
    if (btn) { btn.addEventListener('click', () => this._recargar()); }
  }

  private _cuerpo(filas: IFila[], s: Record<string, string>): string {
    const total: number = filas.length;
    const con: number = filas.filter((f: IFila) => f.check).length;
    const sin: number = total - con;
    const cobertura: string = total ? `${(con / total * 100).toLocaleString('es-MX', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%` : '—';
    const frase: string = total === 0
      ? 'No hay archivos en la carpeta.'
      : sin === 0
        ? `Los ${fmtNum(total)} archivos de la carpeta tienen check en Enviado a Unity.`
        : `De ${fmtNum(total)} archivos en la carpeta, ${fmtNum(con)} tienen check en Enviado a Unity y ${fmtNum(sin)} no.`;

    const kpi: (t: string, v: string, c: string) => string = (t: string, v: string, c: string): string =>
      `<div class="${s.tarjeta}"><div class="${s.etiqueta}">${escape(t)}</div><div class="${s.grande} ${c}">${escape(v)}</div></div>`;

    const pendientes: IFila[] = filas.filter((f: IFila) => !f.check);
    const hora: string = this._cargadoEn ? this._cargadoEn.toLocaleString('es-MX') : '';

    return `
      <p class="${s.sub}">${escape(frase)}</p>
      <div class="${s.kpis}">
        ${kpi('Archivos en la carpeta', fmtNum(total), '')}
        ${kpi('Checks en ENVIADO_A_UNITY', fmtNum(con), s.ok)}
        ${kpi('Archivos sin check', fmtNum(sin), s.mal)}
        ${kpi('Cobertura', cobertura, '')}
      </div>
      <div class="${s.tarjeta}">
        <h2>Archivos contra checks</h2>
        <p class="${s.sub}">Cada archivo de la carpeta frente a los que tienen la casilla marcada.</p>
        ${this._svgComparativo(total, con)}
      </div>
      <div class="${s.tarjeta}">
        <h2>Archivos por fecha del reporte</h2>
        <p class="${s.sub}">Fecha tomada del nombre del archivo (rp_cuenta_RFC_fecha). No incluye los que no traen fecha.</p>
        ${this._svgPorDia(filas)}
        <div class="${s.leyenda}"><span><i class="${s.muestra} ${s.fondoOk}"></i>Con check</span><span><i class="${s.muestra} ${s.fondoMal}"></i>Sin check</span></div>
      </div>
      <div class="${s.tarjeta}">
        <h2>Las ${this.properties.topCuentas} cuentas con más archivos</h2>
        ${this._tablaCuentas(filas, s)}
      </div>
      <div class="${s.tarjeta}">
        <h2>Archivos sin check</h2>
        ${this._tablaPendientes(pendientes, s)}
      </div>
      <p class="${s.sub}">Datos en vivo de SharePoint · actualizado ${escape(hora)}
        <button class="${s.boton}" data-accion="recargar">Actualizar</button></p>`;
  }

  private _svgComparativo(total: number, con: number): string {
    const W: number = 1000;
    const margenIzq: number = 90;
    const margenDer: number = 70;
    const max: number = Math.max(total, 1);
    const ancho: (v: number) => number = (v: number): number => (v / max) * (W - margenIzq - margenDer);
    const barra: (y: number, v: number, nombre: string, color: string) => string =
      (y: number, v: number, nombre: string, color: string): string => `
        <text x="${margenIzq - 10}" y="${y + 20}" text-anchor="end" class="${styles.txt}">${nombre}</text>
        <rect x="${margenIzq}" y="${y}" width="${ancho(v)}" height="28" rx="3" fill="${color}"><title>${nombre}: ${fmtNum(v)}</title></rect>
        <text x="${margenIzq + ancho(v) + 8}" y="${y + 20}" class="${styles.txt}">${fmtNum(v)}</text>`;
    return `<svg viewBox="0 0 ${W} 100" role="img" aria-label="Archivos: ${total}. Checks: ${con}." class="${styles.svg}">
      ${barra(8, total, 'Archivos', '#8A8780')}${barra(54, con, 'Checks', '#2E7D4F')}</svg>`;
  }

  private _svgPorDia(filas: IFila[]): string {
    const mapa: Record<string, { ok: number; no: number }> = {};
    filas.forEach((f: IFila) => {
      if (!f.fecha) { return; }
      const d: { ok: number; no: number } = mapa[f.fecha] || (mapa[f.fecha] = { ok: 0, no: 0 });
      if (f.check) { d.ok++; } else { d.no++; }
    });
    const fechas: string[] = Object.keys(mapa).sort();
    if (!fechas.length) { return `<div class="${styles.aviso}">Sin archivos con fecha.</div>`; }
    const W: number = 1000, H: number = 300, ml: number = 36, mr: number = 8, mt: number = 10, mb: number = 56;
    const max: number = Math.max(...fechas.map((f: string) => mapa[f].ok + mapa[f].no));
    const paso: number = max <= 8 ? 2 : max <= 20 ? 5 : 10;
    const tope: number = Math.ceil(max / paso) * paso;
    const y: (v: number) => number = (v: number): number => H - mb - (v / tope) * (H - mb - mt);
    const bw: number = (W - ml - mr) / fechas.length;
    let g: string = '';
    for (let t: number = 0; t <= tope; t += paso) {
      g += `<line x1="${ml}" x2="${W - mr}" y1="${y(t)}" y2="${y(t)}" stroke="#E3E0D8"/><text x="${ml - 6}" y="${y(t) + 4}" text-anchor="end" class="${styles.txt}">${t}</text>`;
    }
    const cada: number = Math.ceil(fechas.length / Math.max(2, Math.floor((W - ml) / 52)));
    fechas.forEach((f: string, i: number) => {
      const d: { ok: number; no: number } = mapa[f];
      const x: number = ml + i * bw + bw * 0.1;
      const w: number = bw * 0.8;
      g += `<g><title>${fmtFecha(f, true)}: ${d.ok + d.no} archivos, ${d.ok} con check, ${d.no} sin check</title>
        <rect x="${x}" y="${y(d.ok)}" width="${w}" height="${y(0) - y(d.ok)}" fill="#2E7D4F"/>
        <rect x="${x}" y="${y(d.ok + d.no)}" width="${w}" height="${y(d.ok) - y(d.ok + d.no)}" fill="#C0392B"/></g>`;
      if (i % cada === 0) {
        g += `<text transform="translate(${x + w / 2},${H - mb + 14}) rotate(-40)" text-anchor="end" class="${styles.txt}">${fmtFecha(f, false)}</text>`;
      }
    });
    return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Archivos por fecha: ${fechas.length} fechas" class="${styles.svg}">${g}</svg>`;
  }

  private _tablaCuentas(filas: IFila[], s: Record<string, string>): string {
    const mapa: Record<string, { rfc: string; ok: number; no: number }> = {};
    filas.forEach((f: IFila) => {
      if (!f.cuenta) { return; }
      const d: { rfc: string; ok: number; no: number } = mapa[f.cuenta] || (mapa[f.cuenta] = { rfc: f.rfc || '', ok: 0, no: 0 });
      if (f.check) { d.ok++; } else { d.no++; }
    });
    const orden: string[] = Object.keys(mapa)
      .sort((a: string, b: string) => (mapa[b].ok + mapa[b].no) - (mapa[a].ok + mapa[a].no) || a.localeCompare(b))
      .slice(0, this.properties.topCuentas);
    const filasHtml: string = orden.map((c: string) =>
      `<tr><td>${escape(c)}</td><td>${escape(mapa[c].rfc)}</td><td class="${s.num}">${mapa[c].ok}</td><td class="${s.num}">${mapa[c].no}</td></tr>`).join('');
    return `<div class="${s.scroll}"><table class="${s.tabla}"><thead><tr><th>Cuenta</th><th>RFC</th><th class="${s.num}">Con check</th><th class="${s.num}">Sin check</th></tr></thead><tbody>${filasHtml}</tbody></table></div>`;
  }

  private _tablaPendientes(pend: IFila[], s: Record<string, string>): string {
    if (!pend.length) { return `<div class="${s.aviso}">Todos los archivos tienen check.</div>`; }
    const filasHtml: string = pend.map((f: IFila) => {
      const i: number = f.archivo.lastIndexOf('.');
      const tipo: string = i >= 0 ? f.archivo.substring(i + 1).toLowerCase() : '';
      return `<tr><td>${escape(f.archivo)}</td><td>${escape(tipo)}</td></tr>`;
    }).join('');
    return `<div class="${s.scroll}"><table class="${s.tabla}"><thead><tr><th>Archivo</th><th>Tipo</th></tr></thead><tbody>${filasHtml}</tbody></table></div>`;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onPropertyPaneFieldChanged(): void {
    this._filas = undefined;
    this._error = undefined;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Origen de los datos' },
        groups: [{
          groupName: 'Biblioteca de SharePoint',
          groupFields: [
            PropertyPaneTextField('sitioUrl', { label: 'URL del sitio (vacío = sitio actual)' }),
            PropertyPaneTextField('biblioteca', { label: 'Título de la biblioteca' }),
            PropertyPaneTextField('carpeta', { label: 'Carpeta dentro de la biblioteca' }),
            PropertyPaneTextField('campoCheck', { label: 'Nombre interno de la columna de check' }),
            PropertyPaneSlider('topCuentas', { label: 'Cuentas en el ranking', min: 5, max: 50, step: 1 })
          ]
        }]
      }]
    };
  }
}
