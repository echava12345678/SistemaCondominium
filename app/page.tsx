'use client';

import { useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';

export default function SistemaCondominiumPage() {
  const rootRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const container = rootRef.current;
    if (!container) return;

    container.innerHTML = `
      <main id="m"></main>
      <nav class="tabs" id="tb" aria-label="Módulos"></nav>
      <dialog id="dlg"></dialog>
      <div id="toast" role="status"></div>
    `;

    const MES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
    const MESL = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
    const MON = ['$', 'COP $', 'USD $', '€', 'S/', 'MX$', 'Q', 'CLP $', 'ARS $', 'Bs', '₡'];
    const TURNOS = ['Mañana', 'Tarde', 'Noche'];

    const esc = (s: any) =>
      String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c] || c));

    const nowD = () => new Date();
    const loc = (d: Date) => new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
    const td = () => loc(nowD());
    const dd = (s: string) => Math.round((new Date(s + 'T00:00').getTime() - new Date(td() + 'T00:00').getTime()) / 864e5);
    const addM = (s: string, n: number) => {
      const d = new Date(s + 'T00:00');
      d.setMonth(d.getMonth() + +n);
      return loc(d);
    };
    const addD = (s: string, n: number) => {
      const d = new Date(s + 'T00:00');
      d.setDate(d.getDate() + +n);
      return loc(d);
    };
    const fd = (s: string) =>
      s ? new Date(s + 'T00:00').toLocaleDateString('es-CO', { day: '2-digit', month: 'short', year: 'numeric' }) : '–';
    const sum = (a: any[], f: (r: any) => any) => a.reduce((x, r) => x + (+f(r) || 0), 0);
    const pad = (n: number | string) => String(n).padStart(2, '0');

    const MODS = [
      'cfg', 'torres', 'areas', 'consejo', 'unidades', 'equipos', 'proveedores',
      'mantenimientos', 'solicitudes', 'eventos', 'pagos', 'rubros', 'gastos',
      'fondo', 'asambleas', 'compromisos', 'porteria', 'log'
    ];
    const C: Record<string, any[]> = {};
    MODS.forEach((k) => (C[k] = []));

    const K = () => ({
      nombre: '',
      tipo: 'Condominio',
      mon: '$',
      anio: nowD().getFullYear(),
      dia: 10,
      gracia: 5,
      recargo: 1.5,
      descuento: 0,
      alertaMant: 15,
      alertaContr: 30,
      fondoIni: 0,
      ...(C.cfg.find((x) => x.id === 'main') || {})
    });
    const fm = (n: any) => K().mon + ' ' + Math.round(+n || 0).toLocaleString('es-CO');

    const SI = ['Sí', 'No'];
    const S: Record<string, any> = {
      consejo: {
        t: 'Consejo de administración',
        f: [
          ['nom', 'Nombre', 't', 0, 1],
          ['cargo', 'Cargo', 's', ['Presidente', 'Vicepresidente', 'Tesorero', 'Secretario', 'Vocal'], 1],
          ['unidad', 'Unidad', 't', 0, 1],
          ['tel', 'Teléfono', 't', 0, 1],
          ['mail', 'Correo', 't', 0, 1]
        ]
      },
      areas: {
        t: 'Áreas comunes',
        f: [
          ['nombre', 'Nombre', 't', 0, 1],
          ['cap', 'Capacidad', 'n', 0, 1],
          ['tarifa', 'Tarifa de alquiler', 'm', 0, 1],
          ['dep', 'Depósito de garantía', 'm', 0, 1],
          ['hor', 'Horario disponible', 't', 0, 1],
          ['foto', 'Foto (enlace)', 'u', 0, 1]
        ]
      },
      torres: {
        t: 'Torres o bloques',
        f: [
          ['nombre', 'Nombre', 't', 0, 1],
          ['pisos', 'Pisos', 'n', 0, 1],
          ['unid', 'Unidades', 'n', 0, 1]
        ]
      },
      unidades: {
        t: 'Unidades y propietarios',
        sort: (a: any, b: any) => String(a.cod).localeCompare(String(b.cod), 'es', { numeric: true }),
        flt: [
          ['torre', 'Torre', 'torres.nombre'],
          ['__st', 'Estado', ['Al día', 'Pendiente', 'En mora']]
        ],
        f: [
          ['cod', 'Código (ej. T1-101)', 't', 0, 1],
          ['torre', 'Torre o bloque', 's', 'torres.nombre', 1],
          ['piso', 'Piso', 'n'],
          ['tipo', 'Tipo', 's', ['Apartamento', 'Casa', 'Local', 'Oficina']],
          ['area', 'Área m²', 'n'],
          ['coef', 'Coeficiente %', 'n'],
          ['cuota', 'Cuota mensual', 'm', 0, 1],
          ['moraAnt', 'Mora año anterior', 'm'],
          ['prop', 'Propietario', 't', 0, 1],
          ['doct', 'Tipo doc.', 's', ['CC', 'CE', 'NIT', 'Pasaporte']],
          ['doc', 'Documento', 't'],
          ['tel', 'Teléfono', 't', 0, 1],
          ['mail', 'Correo', 't'],
          ['res', 'Residente / arrendatario', 't'],
          ['rtel', 'Tel. residente', 't'],
          ['rmail', 'Correo residente', 't'],
          ['parq', 'Parqueadero', 't', 0, 1],
          ['dep', 'Depósito', 't'],
          ['fing', 'Fecha ingreso', 'd'],
          ['obs', 'Observaciones', 'l']
        ],
        c: [
          ['Pagado año', (r: any) => fm(uc(r).pag)],
          ['Saldo pendiente', (r: any) => fm(uc(r).pend)],
          ['Meses mora', (r: any) => (uc(r).pend > 0 ? uc(r).mm : '–')],
          ['Estado', (r: any) => chip(...uc(r).st)]
        ]
      },
      equipos: {
        t: 'Equipos y activos',
        flt: [
          ['cat', 'Categoría', 'equipos.cat'],
          ['__st', 'Estado', ['Al día', 'Por vencer', 'Vencido']]
        ],
        f: [
          ['nom', 'Equipo', 't', 0, 1],
          ['cat', 'Categoría', 't', 0, 1],
          ['marca', 'Marca', 't'],
          ['modelo', 'Modelo', 't'],
          ['serie', 'Serie', 't', 0, 1],
          ['ubic', 'Ubicación', 't', 0, 1],
          ['prov', 'Proveedor asignado', 's', 'proveedores.nom', 1],
          ['poliza', 'Póliza o certificación', 't'],
          ['finst', 'Instalación', 'd'],
          ['vida', 'Vida útil (años)', 'n'],
          ['freq', 'Frecuencia (meses)', 'n', 0, 1],
          ['ult', 'Último mant.', 'd', 0, 1],
          ['repos', 'Valor reposición', 'm'],
          ['foto', 'Fotografía (enlace)', 'u']
        ],
        c: [
          ['Próximo', (r: any) => fd(ec(r).prox)],
          ['Estado', (r: any) => chip(...ec(r).st)],
          ['Costo año', (r: any) => fm(sum(MT().filter((m) => m.equipo === r.nom), (m) => m.costo))]
        ]
      },
      proveedores: {
        t: 'Proveedores y contratos',
        flt: [['__st', 'Estado', ['Vigente', 'Por vencer', 'Vencido', 'Inactivo']]],
        f: [
          ['nom', 'Proveedor', 't', 0, 1],
          ['serv', 'Servicio / categoría', 't', 0, 1],
          ['cont', 'Contacto', 't'],
          ['tel', 'Teléfono', 't', 0, 1],
          ['mail', 'Correo', 't'],
          ['nit', 'NIT / documento', 't'],
          ['activo', '¿Contrato activo?', 's', SI, 0, 'Sí'],
          ['ini', 'Inicio contrato', 'd'],
          ['fin', 'Fin contrato', 'd', 0, 1],
          ['pre', 'Días preaviso', 'n'],
          ['valor', 'Valor mensual', 'm', 0, 1],
          ['pago', 'Forma de pago', 's', ['Transferencia', 'Efectivo', 'Cheque', 'PSE', 'Tarjeta']],
          ['pol', '¿Tiene póliza?', 's', SI],
          ['vpol', 'Venc. póliza', 'd'],
          ['cal', 'Calificación (1-5)', 'n']
        ],
        c: [
          ['Estado', (r: any) => chip(...pc(r).st)],
          ['Días rest.', (r: any) => pc(r).d ?? '–'],
          ['Límite preaviso', (r: any) => (r.fin && +r.pre ? fd(addD(r.fin, -r.pre)) : '–')],
          ['Mant.', (r: any) => MT().filter((m) => m.prov === r.nom).length],
          ['Pagado año', (r: any) => fm(sum(MT().filter((m) => m.prov === r.nom), (m) => m.costo))]
        ]
      },
      mantenimientos: {
        t: 'Registro de mantenimientos',
        sort: (a: any, b: any) => String(b.fprog).localeCompare(String(a.fprog)),
        flt: [
          ['tipo', 'Tipo', ['Preventivo', 'Correctivo', 'Emergencia', 'Inspección']],
          ['__st', 'Estado', ['Realizado', 'Programado', 'Vencido', 'Cancelado']]
        ],
        f: [
          ['fprog', 'Fecha programada', 'd', 0, 1, () => td()],
          ['freal', 'Fecha realizada', 'd', 0, 1],
          ['equipo', 'Equipo o área', 's', 'equipos.nom', 1],
          ['tipo', 'Tipo', 's', ['Preventivo', 'Correctivo', 'Emergencia', 'Inspección'], 1, 'Preventivo'],
          ['estado', 'Estado', 's', ['Programado', 'Realizado', 'Cancelado'], 0, 'Programado'],
          ['desc', 'Descripción', 'l', 0, 1],
          ['prov', 'Proveedor', 's', 'proveedores.nom', 1],
          ['costo', 'Costo', 'm', 0, 1],
          ['fact', 'Factura', 't'],
          ['evid', 'Evidencia (enlace)', 'u', 0, 1],
          ['resp', 'Responsable', 't'],
          ['fuente', 'Fuente de pago', 's', ['Presupuesto ordinario', 'Fondo de reserva'], 0, 'Presupuesto ordinario'],
          ['rubro', 'Rubro presupuestal', 's', 'rubros.nombre']
        ],
        c: [
          ['Estado', (r: any) => chip(...ms(r))],
          ['Atraso', (r: any) => (ms(r)[0] === 'Vencido' ? -dd(r.fprog) + ' d' : '–')]
        ],
        a: (r: any) => {
          if (r.estado === 'Realizado' && r.freal && r.equipo) {
            const e = C.equipos.find((x) => x.nom === r.equipo);
            if (e && (!e.ult || e.ult < r.freal)) put('equipos', { ...e, ult: r.freal }, 'Actualizó fecha');
          }
        }
      },
      solicitudes: {
        t: 'Solicitudes y novedades (PQRS)',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        flt: [
          ['prio', 'Prioridad', ['Alta', 'Media', 'Baja']],
          ['estado', 'Estado', ['Abierta', 'En proceso', 'Resuelta']]
        ],
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['unidad', 'Unidad', 's', 'unidades.cod', 1],
          ['tipo', 'Tipo', 's', ['Convivencia / ruido', 'Daño en área común', 'Reclamo', 'Sugerencia', 'Seguridad'], 1],
          ['canal', 'Canal', 's', ['App', 'WhatsApp', 'Correo', 'Portería'], 0],
          ['desc', 'Descripción', 'l', 0, 1],
          ['prio', 'Prioridad', 's', ['Alta', 'Media', 'Baja'], 1, 'Media'],
          ['resp', 'Responsable', 't', 0, 1],
          ['flim', 'Fecha límite', 'd'],
          ['rta', 'Respuesta dada', 'l'],
          ['fcierre', 'Fecha cierre', 'd'],
          ['evid', 'Evidencia (enlace)', 'u'],
          ['estado', 'Estado', 's', ['Abierta', 'En proceso', 'Resuelta'], 1, 'Abierta']
        ],
        c: [
          ['Días abierta', (r: any) => (r.fecha ? (r.estado === 'Resuelta' && r.fcierre ? -dd(r.fecha) + dd(r.fcierre) : -dd(r.fecha)) : '–')]
        ]
      },
      eventos: {
        t: 'Reservas y eventos',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        flt: [
          ['area', 'Área', 'areas.nombre'],
          ['turno', 'Turno', TURNOS],
          ['estado', 'Estado', ['Reservado', 'Realizado', 'Cancelado']]
        ],
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['area', 'Área', 's', 'areas.nombre', 1],
          ['turno', 'Turno', 's', TURNOS, 1, 'Tarde'],
          ['unidad', 'Unidad / organizador', 's', 'unidades.cod', 1],
          ['hini', 'Hora inicio', 'h', 0, 1],
          ['hfin', 'Hora fin', 'h', 0, 1],
          ['costo', 'Costo', 'm', 0, 1],
          ['fuente', 'Medio de pago', 's', ['Efectivo', 'Transferencia', 'PSE', 'Cuenta de cobro']],
          ['dep', 'Depósito garantía', 's', ['Pendiente', 'Pagado', 'Devuelto', 'Retenido por daños'], 1, 'Pendiente'],
          ['estado', 'Estado', 's', ['Reservado', 'Realizado', 'Cancelado'], 1, 'Reservado']
        ],
        v: (r: any) => {
          if (r.hini && r.hfin && r.hini >= r.hfin) return 'La hora de fin debe ser posterior a la de inicio.';
          const clash = C.eventos.find(
            (o) =>
              o.id !== r.id &&
              o.estado !== 'Cancelado' &&
              r.estado !== 'Cancelado' &&
              o.area === r.area &&
              o.fecha === r.fecha &&
              ((o.turno && r.turno && o.turno === r.turno) || (o.hini && o.hfin && r.hini && r.hfin && o.hini < r.hfin && o.hfin > r.hini))
          );
          return clash ? `Se cruza con la reserva de ${clash.unidad || 'otra unidad'} (${clash.turno || ''} ${clash.hini || ''}–${clash.hfin || ''}).` : '';
        }
      },
      pagos: {
        t: 'Registro de pagos',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        flt: [
          ['mes', 'Mes', MES],
          ['concepto', 'Concepto', ['Cuota ordinaria', 'Cuota extraordinaria', 'Mora', 'Otro']]
        ],
        f: [
          ['fecha', 'Fecha pago', 'd', 0, 1, () => td()],
          ['unidad', 'Unidad', 's', 'unidades.cod', 1],
          ['concepto', 'Concepto', 's', ['Cuota ordinaria', 'Cuota extraordinaria', 'Mora', 'Otro'], 1, 'Cuota ordinaria'],
          ['mes', 'Mes aplicado', 's', MES, 1, () => MES[nowD().getMonth()]],
          ['anio', 'Año', 'n', 0, 0, () => K().anio],
          ['esp', 'Valor esperado', 'm', 0, 1],
          ['pag', 'Valor pagado', 'm', 0, 1],
          ['medio', 'Medio de pago', 's', ['Transferencia', 'Efectivo', 'PSE', 'Consignación', 'Tarjeta'], 1],
          ['comp', 'Comprobante', 't', 0, 1],
          ['rec', 'Recargo mora', 'm']
        ],
        c: [['Saldo', (r: any) => fm((+r.esp || 0) - (+r.pag || 0))]]
      },
      rubros: {
        t: 'Presupuesto anual por rubro',
        f: [
          ['nombre', 'Rubro', 't', 0, 1],
          ['apr', 'Presupuesto aprobado', 'm', 0, 1]
        ],
        c: [
          ['Ejecutado', (r: any) => fm(ex(r.nombre))],
          ['Disponible', (r: any) => fm((+r.apr || 0) - ex(r.nombre))],
          [
            'Avance',
            (r: any) => {
              const p = r.apr > 0 ? Math.round((ex(r.nombre) / r.apr) * 100) : 0;
              return `<div style="display:flex;gap:8px;align-items:center"><div class="bar"><i class="${p > 100 ? 'o' : ''}" style="width:${Math.min(p, 100)}%"></i></div>${chip(p + '%', p > 100 ? 'ba' : p > 90 ? 'wa' : 'ok')}</div>`;
            }
          ]
        ]
      },
      gastos: {
        t: 'Gastos ejecutados',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        flt: [
          ['rubro', 'Rubro', 'rubros.nombre'],
          ['torre', 'Torre / Bloque', 'torres.nombre']
        ],
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['rubro', 'Rubro', 's', 'rubros.nombre', 1],
          ['torre', 'Torre / Bloque', 's', 'torres.nombre', 1, 'Zonas Comunes'],
          ['conc', 'Concepto', 't', 0, 1],
          ['prov', 'Proveedor', 's', 'proveedores.nom', 1],
          ['valor', 'Valor', 'm', 0, 1],
          ['fact', 'Factura', 't'],
          ['evid', 'Soporte (enlace)', 'u'],
          ['fuente', 'Fuente', 's', ['Presupuesto ordinario', 'Fondo de reserva'], 0, 'Presupuesto ordinario'],
          ['aprob', 'Aprobado por', 't']
        ]
      },
      fondo: {
        t: 'Movimientos del fondo de reserva',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['tipo', 'Tipo', 's', ['Aporte', 'Retiro', 'Rendimiento'], 1],
          ['conc', 'Concepto', 't', 0, 1],
          ['valor', 'Valor', 'm', 0, 1],
          ['aut', 'Autorizado por', 's', ['Asamblea', 'Consejo'], 1],
          ['acta', 'Número de acta', 't', 0, 1],
          ['sop', 'Soporte (enlace)', 'u']
        ]
      },
      asambleas: {
        t: 'Registro de reuniones',
        sort: (a: any, b: any) => String(b.fecha).localeCompare(String(a.fecha)),
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['tipo', 'Tipo', 's', ['Consejo', 'Asamblea ordinaria', 'Asamblea extraordinaria', 'Comité'], 1],
          ['hora', 'Hora', 'h', 0, 1],
          ['lugar', 'Lugar o enlace', 't', 0, 1],
          ['quorum', '% quórum', 'n', 0, 1],
          ['asist', 'Asistentes', 'n', 0, 1],
          ['temas', 'Temas tratados', 'l', 0, 1],
          ['acta', 'Enlace al acta', 'u', 0, 1]
        ],
        c: [
          ['Compromisos', (r: any) => C.compromisos.filter((c) => c.reunion === r.fecha).length],
          ['Cumplidos', (r: any) => C.compromisos.filter((c) => c.reunion === r.fecha && c.estado === 'Cumplido').length]
        ]
      },
      compromisos: {
        t: 'Seguimiento de compromisos',
        sort: (a: any, b: any) => String(a.flim).localeCompare(String(b.flim)),
        flt: [
          ['prio', 'Prioridad', ['Alta', 'Media', 'Baja']],
          ['__st', 'Estado', ['Pendiente', 'Cumplido', 'Vencido']]
        ],
        f: [
          ['comp', 'Compromiso', 't', 0, 1],
          ['resp', 'Responsable', 't', 0, 1],
          ['prio', 'Prioridad', 's', ['Alta', 'Media', 'Baja'], 1, 'Media'],
          ['flim', 'Fecha límite', 'd', 0, 1],
          ['avance', '% Avance (0-100)', 'n', 0, 0, 0],
          ['estado', 'Estado', 's', ['Pendiente', 'Cumplido'], 0, 'Pendiente'],
          ['reunion', 'Reunión origen', 's', 'asambleas.fecha'],
          ['obs', 'Observaciones', 'l']
        ],
        c: [
          [
            '% Avance',
            (r: any) => {
              const av = r.estado === 'Cumplido' ? 100 : Math.min(100, Math.max(0, +r.avance || 0));
              return `<div style="display:flex;gap:6px;align-items:center"><div class="bar" style="min-width:65px"><i style="width:${av}%"></i></div><span>${av}%</span></div>`;
            }
          ],
          ['Estado', (r: any) => chip(...cs(r))]
        ]
      },
      porteria: {
        t: 'Minuta de portería',
        sort: (a: any, b: any) => (b.fecha + b.hora).localeCompare(a.fecha + a.hora),
        flt: [['tipo', 'Tipo', ['Visitante', 'Paquete / correspondencia', 'Novedad de turno']]],
        f: [
          ['fecha', 'Fecha', 'd', 0, 1, () => td()],
          ['hora', 'Hora', 'h', 0, 1, () => nowD().toTimeString().slice(0, 5)],
          ['tipo', 'Tipo', 's', ['Visitante', 'Paquete / correspondencia', 'Novedad de turno'], 1],
          ['unidad', 'Unidad', 's', 'unidades.cod', 1],
          ['nombre', 'Nombre / remitente', 't', 0, 1],
          ['det', 'Detalle', 'l', 0, 1],
          ['estado', 'Estado', 's', ['Registrado', 'Entregado', 'Cerrado'], 1, 'Registrado']
        ]
      },
      log: {
        t: 'Pista de auditoría (Neon PostgreSQL)',
        ro: 1,
        sort: (a: any, b: any) => (b.ts || 0) - (a.ts || 0),
        f: [
          ['t', 'Fecha y hora', 't', 0, 1],
          ['acc', 'Acción', 't', 0, 1],
          ['mod', 'Módulo', 't', 0, 1],
          ['res', 'Registro', 't', 0, 1]
        ]
      }
    };

    const MT = () => C.mantenimientos.filter((m) => m.estado === 'Realizado' && String(m.freal || m.fprog).startsWith(String(K().anio)));
    const chip = (...[t, c]: string[]) => `<span class="chip ${c}">${esc(t)}</span>`;

    function mv() {
      const k = K(), n = nowD(), y = n.getFullYear();
      return k.anio < y ? 12 : k.anio > y ? 0 : Math.min(12, n.getMonth() + (n.getDate() > +k.dia + +k.gracia ? 1 : 0));
    }
    const PG = () => C.pagos.filter((p) => p.concepto === 'Cuota ordinaria' && +p.anio === K().anio);
    function uc(u: any) {
      const c = +u.cuota || 0, pg = PG().filter((p) => p.unidad === u.cod), pag = sum(pg, (p) => p.pag), esp = c * mv();
      const pend = Math.max(0, esp + (+u.moraAnt || 0) - pag), mm = c ? Math.ceil(pend / c) : pend > 0 ? 1 : 0;
      return {
        pag, esp, pend, mm,
        last: pg.map((p) => p.fecha).sort().pop(),
        st: pend <= 0 ? ['Al día', 'ok'] : mm <= 1 ? ['Pendiente', 'wa'] : ['En mora', 'ba']
      };
    }
    function ec(e: any) {
      if (!e.ult || !+e.freq) return { prox: '', d: null, st: ['Sin datos', 'wa'] };
      const p = addM(e.ult, e.freq), d = dd(p);
      return { prox: p, d, st: d < 0 ? ['Vencido', 'ba'] : d <= +K().alertaMant ? ['Por vencer', 'wa'] : ['Al día', 'ok'] };
    }
    function pc(p: any) {
      if (p.activo === 'No') return { d: null, st: ['Inactivo', 'wa'] };
      if (!p.fin) return { d: null, st: ['Sin fecha', 'wa'] };
      const d = dd(p.fin);
      return { d, st: d < 0 ? ['Vencido', 'ba'] : d <= +K().alertaContr ? ['Por vencer', 'wa'] : ['Vigente', 'ok'] };
    }
    const ms = (m: any) =>
      m.estado === 'Realizado' ? ['Realizado', 'ok'] : m.estado === 'Cancelado' ? ['Cancelado', 'wa'] : m.fprog && dd(m.fprog) < 0 ? ['Vencido', 'ba'] : ['Programado', 'wa'];
    const cs = (c: any) =>
      c.estado === 'Cumplido' ? ['Cumplido', 'ok'] : c.flim && dd(c.flim) < 0 ? ['Vencido', 'ba'] : ['Pendiente', 'wa'];
    const ex = (n: string) =>
      sum(C.gastos.filter((g) => g.rubro === n && String(g.fecha).startsWith(String(K().anio))), (g) => g.valor) +
      sum(MT().filter((m) => m.rubro === n && m.fuente !== 'Fondo de reserva'), (m) => m.costo);
    const espM = () => sum(C.unidades, (u) => u.cuota);
    const recM = (m: number) => sum(PG().filter((p) => p.mes === MES[m]), (p) => p.pag);
    const fondo = () => (+K().fondoIni || 0) + sum(C.fondo, (f) => (f.tipo === 'Retiro' ? -f.valor : f.valor));
    const cm = () => {
      const y = nowD().getFullYear(), k = K().anio;
      return k < y ? 11 : k > y ? 0 : nowD().getMonth();
    };

    // ---------- Persistencia en Neon PostgreSQL ----------
    let neonOk = false;
    let saving = false;
    let booted = false;
    const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36);

    function toast(t: string) {
      const e = container.querySelector('#toast') as HTMLElement;
      if (!e) return;
      e.textContent = t;
      e.style.display = 'block';
      clearTimeout((toast as any).t);
      (toast as any).t = setTimeout(() => (e.style.display = 'none'), 3500);
    }

    async function syncFromNeon() {
      const r = await fetch('/api/db', { cache: 'no-store' });
      const j = await r.json();
      if (!j.ok) throw new Error(j.error || 'Error de conexión a Neon');
      MODS.forEach((m) => {
        if (Array.isArray(j.data[m])) C[m] = j.data[m];
      });
      neonOk = true;
    }

    async function put(mod: string, row: any, acc?: string) {
      const id = row.id || uid();
      const d: any = {};
      for (const k in row) if (k !== 'id' && row[k] !== undefined) d[k] = row[k];
      const i = C[mod].findIndex((x) => x.id === id);
      const record = { ...d, id };
      if (i < 0) C[mod].push(record);
      else C[mod][i] = record;

      saving = true;
      paint();
      try {
        const res = await fetch('/api/db', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            mod,
            row: record,
            acc: acc || (i < 0 ? 'Creó' : 'Editó'),
            modTitle: S[mod]?.t || mod
          })
        });
        const j = await res.json();
        if (!j.ok) throw new Error(j.error);
        if (mod !== 'cfg') {
          C.log.unshift({
            id: uid(),
            t: new Date().toLocaleString('es-CO'),
            ts: Date.now(),
            acc: acc || (i < 0 ? 'Creó' : 'Editó'),
            mod: S[mod]?.t || mod,
            res: String(d[S[mod]?.f?.[0]?.[0]] ?? id)
          });
        }
      } catch (e: any) {
        toast('Error guardando en Neon: ' + (e.message || 'desconocido'));
      } finally {
        saving = false;
        paint();
      }
      return id;
    }

    async function del(mod: string, id: string) {
      const r = C[mod].find((x) => x.id === id);
      C[mod] = C[mod].filter((x) => x.id !== id);
      saving = true;
      paint();
      try {
        const detail = String(r?.[S[mod]?.f?.[0]?.[0]] ?? id);
        const res = await fetch(
          `/api/db?mod=${encodeURIComponent(mod)}&id=${encodeURIComponent(id)}&title=${encodeURIComponent(S[mod]?.t || mod)}&detail=${encodeURIComponent(detail)}`,
          { method: 'DELETE' }
        );
        const j = await res.json();
        if (!j.ok) throw new Error(j.error);
        C.log.unshift({
          id: uid(),
          t: new Date().toLocaleString('es-CO'),
          ts: Date.now(),
          acc: 'Eliminó',
          mod: S[mod]?.t || mod,
          res: detail
        });
      } catch (e: any) {
        toast('Error eliminando en Neon: ' + (e.message || 'desconocido'));
      } finally {
        saving = false;
        paint();
      }
    }

    async function boot() {
      try {
        await syncFromNeon();
      } catch (e: any) {
        toast('No se pudo conectar a Neon: ' + e.message);
      }
      booted = true;
      paint();
    }

    // ---------- Descargas reales (Excel .xlsx, CSV y JSON) ----------
    function downloadBlob(filename: string, content: BlobPart, mime: string) {
      const blob = new Blob([content], { type: mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    function exportAllExcel() {
      const wb = XLSX.utils.book_new();
      Object.keys(S).forEach((mod) => {
        const s = S[mod];
        const rows = (C[mod] || []).map((r) => {
          const obj: Record<string, any> = {};
          s.f.forEach((f: any) => {
            obj[f[1]] = r[f[0]] ?? '';
          });
          return obj;
        });
        const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ Info: 'Sin registros' }]);
        XLSX.utils.book_append_sheet(wb, ws, s.t.slice(0, 31));
      });
      XLSX.writeFile(wb, `Sistema_Condominium_${K().anio}.xlsx`);
      toast('Libro Excel (.xlsx) descargado');
    }

    function csv(mod: string) {
      const s = S[mod];
      const q = (v: any) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
      const content = '\ufeff' + [s.f.map((f: any) => q(f[1])).join(',')].concat(C[mod].map((r) => s.f.map((f: any) => q(r[f[0]])).join(','))).join('\n');
      downloadBlob(`${mod}.csv`, content, 'text/csv;charset=utf-8;');
    }

    // ---------- UI y componentes ----------
    let cur = 'Dashboard';
    const sv: Record<string, any> = {
      unit: '',
      eqSel: '',
      eqTabSel: '',
      tor: 'Todas',
      est: 'Todos',
      ip: 'Año',
      evm: td().slice(0, 7),
      cy: nowD().getFullYear(),
      cmn: nowD().getMonth(),
      cc: ['Mantenimiento', 'Contrato / póliza', 'Pago', 'Evento', 'Asamblea'],
      flt: {}
    };

    const kpi = (l: string, v: any, c = '', s = '') => `<div class="k ${c}"><b>${l}</b><span>${v}</span>${s ? `<small>${s}</small>` : ''}</div>`;
    const card = (t: string, b: string) => `<section class="card"><h3>${t}</h3>${b}</section>`;
    const empty = (t: string) => `<p class="empty">${t}</p>`;

    const head = (t: string) => {
      const k = K();
      const statusBadge = saving
        ? `<span class="badge warn">Guardando en Neon…</span>`
        : neonOk
        ? `<span class="badge ok">● Neon PostgreSQL conectado</span>`
        : `<span class="badge bad">Sin conexión a Neon</span>`;
      return `
        <div class="hd">
          ${/^https?:\/\//.test(k.logo || '') ? `<img src="${esc(k.logo)}" alt="">` : ''}
          <div>
            <h1>${t}</h1>
            <div class="hd-sub">${esc(k.nombre) || 'Configura tu condominio'} · ${statusBadge}</div>
          </div>
          <button class="pri noprint" data-xlsx style="margin-left:auto;border-color:rgba(255,255,255,.35)">⬇ Exportar Excel (.xlsx)</button>
        </div>
      `;
    };

    function cell(f: any, v: any) {
      if (v == null || v === '') return '–';
      const t = f[2];
      return t === 'd' ? fd(v) : t === 'm' ? fm(v) : t === 'u' ? (/^https?:\/\//.test(v) ? `<a href="${esc(v)}" target="_blank" rel="noopener">Ver enlace</a>` : esc(v)) : esc(v);
    }

    function opts(o: any) {
      if (Array.isArray(o)) return o;
      const [m, f] = String(o).split('.');
      return Array.from(new Set((C[m] || []).map((r) => r[f]).filter(Boolean)));
    }

    function getComputedStatus(mod: string, r: any) {
      if (mod === 'unidades') return uc(r).st[0];
      if (mod === 'equipos') return ec(r).st[0];
      if (mod === 'proveedores') return pc(r).st[0];
      if (mod === 'mantenimientos') return ms(r)[0];
      if (mod === 'compromisos') return cs(r)[0];
      return '';
    }

    function tbl(mod: string, pre = '') {
      const s = S[mod];
      let rows = C[mod].slice().sort(s.sort || ((a: any, b: any) => String(a[s.f[0][0]]).localeCompare(String(b[s.f[0][0]]), 'es', { numeric: true })));
      const cols = s.f.filter((f: any) => f[4]);

      // Aplicar filtros desplegables por módulo
      const activeFlts = sv.flt[mod] || {};
      (s.flt || []).forEach(([fk]: [string]) => {
        const val = activeFlts[fk];
        if (val && val !== 'Todos') {
          rows = rows.filter((r) => (fk === '__st' ? getComputedStatus(mod, r) === val : String(r[fk] || '') === val));
        }
      });

      const fltHtml = (s.flt || [])
        .map(([fk, flabel, fopts]: [string, string, any]) => {
          const curVal = activeFlts[fk] || 'Todos';
          const list = ['Todos', ...opts(fopts)];
          return `<label style="display:flex;align-items:center;gap:5px;font-size:12px;color:var(--mut)">${flabel}: <select data-flt="${mod}:${fk}">${list
            .map((x) => `<option value="${esc(x)}" ${x === curVal ? 'selected' : ''}>${esc(x)}</option>`)
            .join('')}</select></label>`;
        })
        .join('');

      return `<section class="card"><h3>${s.t}</h3>
        <div class="f noprint">
          ${s.ro ? '' : `<button class="pri" data-add="${mod}">+ Nuevo registro</button>`}
          <input type="search" placeholder="Buscar…" data-q aria-label="Buscar en ${esc(s.t)}">
          ${fltHtml}
          <button data-csv="${mod}">CSV</button>
          <span class="mut">${rows.length} registros</span>
        </div>
        ${pre}
        <div class="sc"><table>
          <tr>${cols.map((f: any) => `<th class="${f[2] === 'm' ? 'n' : ''}">${f[1]}</th>`).join('')}${(s.c || []).map((c: any) => `<th>${c[0]}</th>`).join('')}</tr>
          ${
            rows.length
              ? rows
                  .map(
                    (r) =>
                      `<tr ${s.ro ? '' : `data-edit="${mod}:${esc(r.id)}" tabindex="0"`}>${cols
                        .map((f: any) => `<td class="${f[2] === 'm' ? 'n' : ''}">${cell(f, r[f[0]])}</td>`)
                        .join('')}${(s.c || []).map((c: any) => `<td>${c[1](r)}</td>`).join('')}</tr>`
                  )
                  .join('')
              : `<tr><td colspan="${cols.length + (s.c || []).length}" class="empty">Sin registros para mostrar.</td></tr>`
          }
        </table></div>
      </section>`;
    }

    const dlg = container.querySelector('#dlg') as HTMLDialogElement;

    function fld(f: any, r: any) {
      const [k, l, t, o, , df] = f;
      const v = r[k] ?? (typeof df === 'function' ? df() : df) ?? '';
      const w = t === 'l' ? ' w' : '';
      let i = '';
      if (t === 's') {
        const os = opts(o);
        if (v && !os.includes(v)) os.push(v);
        i = `<select name="${k}"><option value=""></option>${os.map((x) => `<option ${x === v ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
      } else if (t === 'l') {
        i = `<textarea name="${k}" rows="2">${esc(v)}</textarea>`;
      } else {
        i = `<input name="${k}" type="${t === 'n' || t === 'm' ? 'number' : t === 'd' ? 'date' : t === 'h' ? 'time' : 'text'}" ${t === 'n' || t === 'm' ? 'step="any"' : ''} value="${esc(v)}" ${k === S[dlg.dataset.mod || '']?.f?.[0]?.[0] ? 'required' : ''}>`;
      }
      return `<label class="${w}">${l}${i}</label>`;
    }

    function edit(mod: string, id?: string) {
      const s = S[mod];
      const r = id ? C[mod].find((x) => x.id === id) || {} : {};
      dlg.dataset.mod = mod;
      dlg.dataset.id = id || '';
      dlg.innerHTML = `<form id="fm"><h2>${id ? 'Editar' : 'Nuevo'} · ${s.t}</h2><div class="fg">${s.f.map((f: any) => fld(f, r)).join('')}</div><p class="er" id="er" role="alert"></p><div class="f"><button class="pri">Guardar en Neon</button><button type="button" data-x>Cancelar</button>${id ? '<button type="button" class="dg" data-del>Eliminar</button>' : ''}</div></form>`;
      dlg.showModal();
    }

    dlg.addEventListener('click', async (e: any) => {
      const mod = dlg.dataset.mod || '';
      const id = dlg.dataset.id || '';
      if (e.target.dataset.x !== undefined) dlg.close();
      if (e.target.dataset.del !== undefined) {
        if (e.target.dataset.sure) {
          await del(mod, id);
          dlg.close();
        } else {
          e.target.dataset.sure = '1';
          e.target.textContent = 'Confirmar eliminación';
        }
      }
    });

    dlg.addEventListener('submit', async (e: any) => {
      e.preventDefault();
      const mod = dlg.dataset.mod || '';
      const id = dlg.dataset.id || '';
      const s = S[mod];
      const row: any = { id: id || undefined };
      const fd2 = new FormData(e.target);
      s.f.forEach((f: any) => {
        const v = fd2.get(f[0]);
        if (v === null) return;
        row[f[0]] = (f[2] === 'n' || f[2] === 'm') && v !== '' ? +v : v;
      });
      const er = s.v ? s.v(row) : '';
      if (er) {
        const erEl = dlg.querySelector('#er');
        if (erEl) erEl.textContent = er;
        return;
      }
      const old = id ? C[mod].find((x) => x.id === id) : null;
      await put(mod, { ...(old || {}), ...row, id: id || undefined });
      if (s.a) s.a({ ...row });
      dlg.close();
    });

    // ---------- Gráficos SVG ----------
    function bars(labels: string[], ser: number[][], cols: string[]) {
      const W = 640, H = 205, L = 58, B = 24, T = 10;
      const max = Math.max(1, ...ser.flat().map(Number)) * 1.1;
      const bw = (W - L) / Math.max(1, labels.length);
      const w = (bw * 0.7) / ser.length;
      let g = '';
      for (let t = 0; t <= 4; t++) {
        const y = T + (H - T - B) * (1 - t / 4);
        g += `<line x1="${L}" x2="${W}" y1="${y}" y2="${y}" stroke="var(--line)"/><text x="${L - 6}" y="${y + 4}" text-anchor="end">${Math.round((max * t) / 4).toLocaleString('es-CO')}</text>`;
      }
      labels.forEach((l, i) => {
        ser.forEach((s, j) => {
          const v = +s[i] || 0;
          const h = ((H - T - B) * v) / max;
          g += `<rect x="${L + i * bw + bw * 0.15 + j * w}" y="${H - B - h}" width="${w}" height="${h}" fill="${cols[j]}"><title>${esc(l)}: ${fm(v)}</title></rect>`;
        });
        g += `<text x="${L + i * bw + bw / 2}" y="${H - 6}" text-anchor="middle">${esc(l)}</text>`;
      });
      return `<svg viewBox="0 0 ${W} ${H}" role="img">${g}</svg>`;
    }

    function hbars(items: { label: string; a: number; b?: number }[], cols: string[]) {
      if (!items.length) return empty('Sin datos para graficar');
      const max = Math.max(1, ...items.flatMap((x) => [x.a, x.b || 0])) * 1.1;
      return `<div style="display:grid;gap:10px">${items
        .map(
          (it) => `<div>
            <div style="display:flex;justify-content:space-between;font-size:12px;margin-bottom:3px"><b>${esc(it.label)}</b><span>${fm(it.a)}${it.b !== undefined ? ' / ' + fm(it.b) : ''}</span></div>
            <div class="bar" style="height:10px;background:var(--line)"><i style="width:${Math.min(100, (it.a / max) * 100)}%;background:${cols[0]}"></i></div>
            ${it.b !== undefined ? `<div class="bar" style="height:7px;margin-top:3px;background:var(--line)"><i style="width:${Math.min(100, (it.b / max) * 100)}%;background:${cols[1] || 'var(--b2)'}"></i></div>` : ''}
          </div>`
        )
        .join('')}</div>`;
    }

    const leg = (a: [string, string][]) => `<div class="leg">${a.map(([n, c]) => `<span><i style="background:${c}"></i>${n}</span>`).join('')}</div>`;

    function donut(p: number, col: string, lab: string, customText?: string) {
      const c = 2 * Math.PI * 42;
      const pct = Math.min(Math.max(p, 0), 100);
      return `<svg viewBox="0 0 120 120" style="max-width:145px;margin:auto" role="img" aria-label="${lab}"><circle cx="60" cy="60" r="42" fill="none" stroke="var(--line)" stroke-width="15"/><circle cx="60" cy="60" r="42" fill="none" stroke="${col}" stroke-width="15" stroke-dasharray="${(c * pct) / 100} ${c}" transform="rotate(-90 60 60)"/><text x="60" y="65" text-anchor="middle" style="font:700 18px 'Playfair Display',serif;fill:var(--ink)">${esc(customText ?? pct + '%')}</text></svg>`;
    }

    const sel = (k: string, o: any[], v: any, n = 0) =>
      `<select data-s="${k}" ${n ? 'data-n=1' : ''}>${o
        .map((x) => (Array.isArray(x) ? `<option value="${x[0]}" ${x[0] == v ? 'selected' : ''}>${esc(x[1])}</option>` : `<option ${x == v ? 'selected' : ''}>${esc(x)}</option>`))
        .join('')}</select>`;

    const small = (h: string[], rows: any[][]) =>
      `<div class="sc"><table><tr>${h.map((x) => `<th>${x}</th>`).join('')}</tr>${
        rows.length ? rows.map((r) => `<tr>${r.map((x) => `<td>${x}</td>`).join('')}</tr>`).join('') : `<tr><td class="empty" colspan="${h.length}">Sin registros</td></tr>`
      }</table></div>`;

    // ---------- Vistas (15 Pestañas completas) ----------
    const V: Record<string, () => string> = {};

    V.Dashboard = () => {
      const k = K(), U = C.unidades, esp = espM(), rec = recM(cm()), pct = esp ? Math.round((rec / esp) * 100) : 0;
      const mora = U.filter((u) => uc(u).st[0] === 'En mora');
      const mtV = C.mantenimientos.filter((m) => ms(m)[0] === 'Vencido');
      const pv = C.proveedores.filter((p) => ['Por vencer', 'Vencido'].includes(pc(p).st[0]));
      const apr = sum(C.rubros, (r) => r.apr), ej = sum(C.rubros, (r) => ex(r.nombre));
      const em = C.mantenimientos.filter((m) => m.tipo === 'Emergencia' && m.estado === 'Realizado').map((m) => m.freal || m.fprog).sort().pop();
      const as = C.asambleas.map((a) => a.fecha).filter((f) => f && dd(f) >= 0).sort()[0];
      const mm = [...Array(6)].map((_, i) => cm() - 5 + i).filter((i) => i >= 0);
      const gas = (i: number) =>
        sum(C.gastos.filter((g) => String(g.fecha).startsWith(k.anio + '-' + pad(i + 1))), (g) => g.valor) +
        sum(MT().filter((m) => String(m.freal || m.fprog).startsWith(k.anio + '-' + pad(i + 1)) && m.fuente !== 'Fondo de reserva'), (m) => m.costo);
      const mr = C.mantenimientos.filter((m) => m.estado === 'Realizado').length;
      const mt = C.mantenimientos.filter((m) => m.estado !== 'Cancelado').length;

      // Top equipos por costo
      const topEq = C.equipos
        .map((e) => ({ e, cost: sum(MT().filter((m) => m.equipo === e.nom), (m) => m.costo), st: ec(e) }))
        .sort((a, b) => b.cost - a.cost)
        .slice(0, 4);

      // Seguimiento de equipo seleccionado
      const selEq = C.equipos.find((e) => e.id === sv.eqSel) || C.equipos[0];
      const selEqCalc = selEq ? ec(selEq) : null;
      const cycleDays = selEq ? (+selEq.freq || 1) * 30 : 30;
      const remPct = selEqCalc && selEqCalc.d !== null ? Math.max(0, Math.min(100, Math.round((selEqCalc.d / cycleDays) * 100))) : 0;

      // Gastos por torre/bloque
      const torresGasto = C.torres.map((t) => ({
        label: t.nombre,
        a: sum(C.gastos.filter((g) => g.torre === t.nombre), (g) => g.valor)
      }));

      // Minicalendario del mes actual
      const now = nowD(), cy = k.anio, cmIdx = cm();
      const firstOff = (new Date(cy, cmIdx, 1).getDay() + 6) % 7;
      const daysInM = new Date(cy, cmIdx + 1, 0).getDate();
      const preM = `${cy}-${pad(cmIdx + 1)}`;
      const miniCells = [...Array(firstOff)]
        .map(() => '<div></div>')
        .concat(
          [...Array(daysInM)].map((_, i) => {
            const dStr = `${preM}-${pad(i + 1)}`;
            const hasM = C.mantenimientos.some((x) => x.fprog === dStr);
            const hasE = C.eventos.some((x) => x.fecha === dStr && x.estado !== 'Cancelado');
            return `<div class="${dStr === td() ? 't' : ''}" style="min-height:28px;text-align:center"><b>${i + 1}</b>${hasM ? '<span class="dot" style="background:var(--bt)"></span>' : ''}${hasE ? '<span class="dot" style="background:var(--hd)"></span>' : ''}</div>`;
          })
        );

      // Matriz semanal de reservas (Semana en curso)
      const monday = new Date(now);
      monday.setDate(now.getDate() - ((now.getDay() + 6) % 7));
      const weekDays = [...Array(7)].map((_, i) => {
        const d = new Date(monday);
        d.setDate(monday.getDate() + i);
        return { iso: loc(d), lbl: ['Lu', 'Ma', 'Mi', 'Ju', 'Vi', 'Sá', 'Do'][i] + ' ' + d.getDate() };
      });

      return (
        head('Dashboard') +
        `<div class="grid">
          ${kpi('Recaudado · ' + MESL[cm()], `${fm(rec)} · ${pct}%`)}
          ${kpi('Morosidad', (U.length ? Math.round((mora.length / U.length) * 100) : 0) + '%', 'bad', `${mora.length} de ${U.length} unidades`)}
          ${kpi('Mant. vencidos', mtV.length, 'bad')}
          ${kpi('Contratos / pólizas', pv.length + ' alerta', 'warn')}
          ${kpi('Presupuesto ejecutado', (apr ? Math.round((ej / apr) * 100) : 0) + '%')}
          ${kpi('Saldo fondo reserva', fm(fondo()))}
          ${kpi('Días sin emergencias', em ? -dd(em) : '–', '', em ? 'desde ' + fd(em) : 'sin emergencias')}
          ${kpi('Próxima reunión', as ? dd(as) + ' días' : '–', '', as ? fd(as) : 'sin programar')}
        </div>

        <div class="grid" style="grid-template-columns:1.1fr 1.9fr">
          <div>
            ${card(
              'El Condominio',
              `<div class="in">
                ${/^https?:\/\//.test(k.foto || '') ? `<img src="${esc(k.foto)}" alt="Edificio" style="width:100%;height:140px;object-fit:cover;margin-bottom:8px;border:1px solid var(--line)">` : ''}
                <b>${esc(k.nombre)}</b>
                <p class="mut" style="margin:3px 0 8px">${esc(k.dir)} · ${esc(k.ciudad)} · ${C.torres.length} bloques · ${U.length} unidades</p>
                <div class="cal">${['L', 'M', 'X', 'J', 'V', 'S', 'D'].map((d) => `<div class="h">${d}</div>`).join('')}${miniCells.join('')}</div>
                <div class="leg" style="margin-top:6px"><span><i style="background:var(--bt)"></i>Mantenimiento</span><span><i style="background:var(--hd)"></i>Reserva</span></div>
              </div>`
            )}
            ${card(
              'Top equipos con más costo',
              `<div class="in" style="display:grid;gap:8px">${
                topEq.length
                  ? topEq
                      .map(
                        ({ e, cost, st }) => `<div style="display:flex;gap:10px;align-items:center;border-bottom:1px solid var(--line);padding-bottom:6px">
                          ${/^https?:\/\//.test(e.foto || '') ? `<img src="${esc(e.foto)}" style="width:44px;height:44px;object-fit:cover;border:1px solid var(--line)">` : ''}
                          <div style="flex:1;min-width:0"><b>${esc(e.nom)}</b><div class="mut">${fm(cost)} · Próx: ${fd(st.prox)}</div></div>
                          ${chip(...st.st)}
                        </div>`
                      )
                      .join('')
                  : empty('Registra equipos')
              }</div>`
            )}
          </div>

          <div>
            <div class="grid g2">
              ${card(
                'Seguimiento de equipo',
                selEq
                  ? `<div class="in">
                      <div style="margin-bottom:8px">${sel('eqSel', C.equipos.map((e) => [e.id, e.nom]), selEq.id)}</div>
                      <div style="display:flex;gap:12px;align-items:center">
                        ${/^https?:\/\//.test(selEq.foto || '') ? `<img src="${esc(selEq.foto)}" style="width:92px;height:92px;object-fit:cover;border:1px solid var(--line)">` : ''}
                        <div style="flex:1">
                          ${donut(remPct, selEqCalc?.st[1] === 'ba' ? 'var(--bt)' : selEqCalc?.st[1] === 'wa' ? 'var(--wt)' : 'var(--b1)', 'Días', selEqCalc?.d !== null ? `${selEqCalc?.d}d` : '–')}
                          <div style="text-align:center;font-size:11px;color:var(--mut)">Días para próximo mant.</div>
                        </div>
                      </div>
                      <p style="font-size:12px;margin:8px 0 0"><b>${esc(selEq.marca || '')} ${esc(selEq.modelo || '')}</b> · Serie: ${esc(selEq.serie || '–')}<br>Ubicación: ${esc(selEq.ubic || '–')} · Prov: ${esc(selEq.prov || '–')}<br>Próximo: <b>${fd(selEqCalc?.prox || '')}</b> ${chip(...(selEqCalc?.st || ['–', 'wa']))}</p>
                    </div>`
                  : empty('No hay equipos registrados')
              )}
              ${card('Análisis de gastos por torre y bloque', `<div class="in">${hbars(torresGasto, ['var(--hd)'])}</div>`)}
            </div>

            <div class="grid g2">
              ${card('Recaudado vs gastado · últimos meses', `<div class="in">${bars(mm.map((i) => MES[i]), [mm.map(recM), mm.map(gas)], ['var(--b1)', 'var(--b2)'])}${leg([['Recaudado', 'var(--b1)'], ['Gastado', 'var(--b2)']])}</div>`)}
              <div class="grid" style="grid-template-columns:1fr 1fr">
                ${card('Estado recaudo', `<div class="in">${donut(pct, 'var(--b1)', 'Recaudado')}</div>`)}
                ${card('Mant. realizados', `<div class="in">${donut(mt ? Math.round((mr / mt) * 100) : 0, 'var(--b1)', 'Realizados')}</div>`)}
              </div>
            </div>

            ${card(
              'Reservas · Semana en curso (Mañana / Tarde / Noche)',
              `<div class="sc"><table>
                <tr><th>Área</th><th>Turno</th>${weekDays.map((d) => `<th>${d.lbl}</th>`).join('')}</tr>
                ${C.areas
                  .map((a) =>
                    TURNOS.map(
                      (tu, idx) =>
                        `<tr>${idx === 0 ? `<td rowspan="3"><b>${esc(a.nombre)}</b></td>` : ''}<td>${tu}</td>${weekDays
                          .map((wd) => {
                            const bk = C.eventos.find((e) => e.area === a.nombre && e.fecha === wd.iso && e.turno === tu && e.estado !== 'Cancelado');
                            return `<td class="${bk ? 'wa' : ''}" style="text-align:center">${bk ? esc(bk.unidad) : '·'}</td>`;
                          })
                          .join('')}</tr>`
                    ).join('')
                  )
                  .join('')}
              </table></div>`
            )}
          </div>
        </div>

        <div class="grid g2">
          ${card('Pagos pendientes', small(['Unidad', 'Propietario', 'Pendiente'], mora.sort((a, b) => uc(b).pend - uc(a).pend).slice(0, 6).map((u) => [esc(u.cod), esc(u.prop), fm(uc(u).pend)])))}
          ${card('Contratos por vencer', small(['Proveedor', 'Vence', 'Estado'], pv.map((p) => [esc(p.nom), fd(p.fin), chip(...pc(p).st)])))}
          ${card('Mantenimientos vencidos', small(['Equipo', 'Programado', 'Costo'], mtV.map((m) => [esc(m.equipo), fd(m.fprog), fm(m.costo)])))}
          ${card('Compromisos vencidos', small(['Compromiso', 'Responsable', 'Límite'], C.compromisos.filter((c) => cs(c)[0] === 'Vencido').map((c) => [esc(c.comp), esc(c.resp), fd(c.flim)])))}
        </div>`
      );
    };

    V['Configuración'] = () => {
      const k = K();
      const f = (l: string, key: string, t = 'text') =>
        `<label for="c_${key}">${l}</label><input id="c_${key}" type="${t}" ${t === 'number' ? 'step="any"' : ''} value="${esc(k[key] ?? '')}" data-k="${key}">`;
      return (
        head('Configuración') +
        `<div class="grid g2">
          ${card(
            'Datos del condominio',
            `<div class="fm">${f('Nombre', 'nombre')}<label for="c_tipo">Tipo</label>${sel('k:tipo', ['Condominio', 'Edificio'], k.tipo).replace('data-s="k:tipo"', 'data-k="tipo"')}${f('Dirección', 'dir')}${f('Ciudad', 'ciudad')}${f('País', 'pais')}<label>Moneda</label>${sel('k:mon', MON, k.mon).replace('data-s="k:mon"', 'data-k="mon"')}${f('Año de trabajo', 'anio', 'number')}${f('Logo (URL https)', 'logo')}${f('Foto edificio (URL https)', 'foto')}${f('Saldo inicial fondo reserva', 'fondoIni', 'number')}</div>`
          )}
          ${card(
            'Administrador y reglas de negocio',
            `<div class="fm">${f('Administrador', 'adm')}${f('Cargo', 'admCargo')}${f('Teléfono', 'admTel')}${f('Correo', 'admMail')}${f('Empresa administradora', 'admEmp')}${f('Honorario mensual (privado)', 'admHon', 'number')}${f('Día límite de pago', 'dia', 'number')}${f('Días de gracia', 'gracia', 'number')}${f('Recargo por mora (%)', 'recargo', 'number')}${f('Descuento pronto pago (%)', 'descuento', 'number')}${f('Alerta mantenimientos (días)', 'alertaMant', 'number')}${f('Alerta contratos (días)', 'alertaContr', 'number')}</div>`
          )}
        </div>
        ${tbl('torres')}${tbl('areas')}${tbl('consejo')}
        ${card('Respaldo y restauración en Neon', `<div class="f"><button class="pri" data-bk>Descargar copia JSON</button><label>Restaurar copia en Neon <input type="file" accept="application/json" data-rs></label><span class="mut">Todos los cambios se sincronizan automáticamente con Neon PostgreSQL.</span></div>`)}`
      );
    };

    V.Unidades = () => {
      const U = C.unidades;
      return (
        head('Unidades y propietarios') +
        `<div class="grid">${kpi('Propietarios al día', U.filter((u) => uc(u).st[0] === 'Al día').length)}${kpi('Unidades en mora', U.filter((u) => uc(u).st[0] === 'En mora').length, 'bad')}${kpi('Cuotas mensuales esperadas', fm(espM()))}</div>` +
        tbl('unidades')
      );
    };

    V.Equipos = () => {
      const E = C.equipos, x = E.map((e) => ec(e).st[0]);
      const selEq = E.find((e) => e.id === sv.eqTabSel) || E[0];
      const st = selEq ? ec(selEq) : null;
      const ficha = selEq
        ? card(
            'Consulta individual de equipo',
            `<div class="f noprint"><label>Seleccionar equipo: ${sel('eqTabSel', E.map((e) => [e.id, `${e.nom} (${e.serie || 'S/N'})`]), selEq.id)}</label></div>
            <div class="in" style="display:flex;gap:16px;flex-wrap:wrap;align-items:center">
              ${/^https?:\/\//.test(selEq.foto || '') ? `<img src="${esc(selEq.foto)}" alt="${esc(selEq.nom)}" style="width:160px;height:120px;object-fit:cover;border:1px solid var(--line)">` : ''}
              <div style="flex:1;display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:8px;font-size:13px">
                <div><span class="mut">Equipo:</span><br><b>${esc(selEq.nom)}</b></div>
                <div><span class="mut">Categoría / Ubicación:</span><br><b>${esc(selEq.cat)} · ${esc(selEq.ubic || '–')}</b></div>
                <div><span class="mut">Marca / Modelo / Serie:</span><br><b>${esc(selEq.marca || '')} ${esc(selEq.modelo || '')} · ${esc(selEq.serie || '–')}</b></div>
                <div><span class="mut">Proveedor asignado:</span><br><b>${esc(selEq.prov || '–')}</b></div>
                <div><span class="mut">Póliza / Certificación:</span><br><b>${esc(selEq.poliza || '–')}</b></div>
                <div><span class="mut">Último / Próximo mant.:</span><br><b>${fd(selEq.ult)} → ${fd(st?.prox || '')}</b> ${chip(...(st?.st || ['–', 'wa']))}</div>
                <div><span class="mut">Vida útil / Frecuencia:</span><br><b>${selEq.vida || '–'} años · Cada ${selEq.freq || '–'} meses</b></div>
                <div><span class="mut">Valor de reposición:</span><br><b>${fm(selEq.repos)}</b></div>
              </div>
            </div>`
          )
        : '';

      return (
        head('Equipos y activos') +
        `<div class="grid">${kpi('Equipos registrados', E.length)}${kpi('Al día', x.filter((s) => s === 'Al día').length)}${kpi('Por vencer', x.filter((s) => s === 'Por vencer').length, 'warn')}${kpi('Vencidos', x.filter((s) => s === 'Vencido').length, 'bad')}${kpi('Costo mantenimiento año', fm(sum(MT(), (m) => m.costo)))}</div>` +
        ficha +
        tbl('equipos')
      );
    };

    V.Proveedores = () => {
      const x = C.proveedores.map((p) => pc(p).st[0]);
      return (
        head('Proveedores y contratos') +
        `<div class="grid">${kpi('Vigentes', x.filter((s) => s === 'Vigente').length)}${kpi('Por vencer', x.filter((s) => s === 'Por vencer').length, 'warn')}${kpi('Vencidos', x.filter((s) => s === 'Vencido').length, 'bad')}${kpi('Valor mensual comprometido', fm(sum(C.proveedores.filter((p) => ['Vigente', 'Por vencer'].includes(pc(p).st[0])), (p) => p.valor)))}</div>` +
        tbl('proveedores')
      );
    };

    V.Mantenimientos = () => {
      const A = C.mantenimientos, T = ['Preventivo', 'Correctivo', 'Emergencia'];
      const by = (t: string) => MES.map((_, i) => sum(MT().filter((m) => m.tipo === t && String(m.freal || m.fprog).slice(5, 7) === pad(i + 1)), (m) => m.costo));
      const mes = td().slice(0, 7);
      const crono = C.equipos
        .map(
          (e) =>
            `<tr><td><b>${esc(e.nom)}</b></td>${MES.map((_, i) => {
              const r = A.filter((m) => m.equipo === e.nom && String(m.fprog).startsWith(K().anio + '-' + pad(i + 1)) && m.estado !== 'Cancelado');
              return `<td class="${r.length ? ms(r[0])[1] : ''}" style="text-align:center;font-weight:700">${r.map((m) => ({ Preventivo: 'P', Correctivo: 'C', Emergencia: 'E', Inspección: 'I' }[m.tipo as string] || '')).join('')}${r.some((m) => ms(m)[0] === 'Vencido') ? 'V' : ''}</td>`;
            }).join('')}</tr>`
        )
        .join('');

      return (
        head('Mantenimientos') +
        `<div class="grid">${kpi('Programados mes', A.filter((m) => m.estado === 'Programado' && String(m.fprog).startsWith(mes)).length, 'warn')}${kpi('Realizados mes', A.filter((m) => m.estado === 'Realizado' && String(m.freal).startsWith(mes)).length)}${kpi('Pendientes', A.filter((m) => m.estado === 'Programado').length)}${kpi('Vencidos', A.filter((m) => ms(m)[0] === 'Vencido').length, 'bad')}${kpi('Emergencias año', MT().filter((m) => m.tipo === 'Emergencia').length, 'bad')}${kpi('Costo total anual', fm(sum(MT(), (m) => m.costo)))}</div>
        <div class="grid g2">
          ${card('Costo preventivo vs correctivo vs emergencia', `<div class="in">${bars(MES, T.map(by), ['var(--b1)', 'var(--b3)', 'var(--b2)'])}${leg([['Preventivo', 'var(--b1)'], ['Correctivo', 'var(--b3)'], ['Emergencia', 'var(--b2)']])}</div>`)}
          ${card('Cronograma anual (P preventivo · C correctivo · E emergencia · V vencido)', `<div class="sc"><table><tr><th>Equipo</th>${MES.map((m) => `<th>${m}</th>`).join('')}</tr>${crono || '<tr><td class="empty" colspan="13">Registra equipos</td></tr>'}</table></div>`)}
        </div>` +
        tbl('mantenimientos')
      );
    };

    V.Solicitudes = () => {
      const A = C.solicitudes, mes = td().slice(0, 7), cl = A.filter((a) => a.fcierre && a.fecha);
      const av = cl.length ? (sum(cl, (a) => (new Date(a.fcierre).getTime() - new Date(a.fecha).getTime()) / 864e5) / cl.length).toFixed(1) : '–';
      return (
        head('Solicitudes y novedades (PQRS)') +
        `<div class="grid">${kpi('Abiertas', A.filter((a) => a.estado === 'Abierta').length, 'bad')}${kpi('En proceso', A.filter((a) => a.estado === 'En proceso').length, 'warn')}${kpi('Resueltas en el mes', A.filter((a) => a.estado === 'Resuelta' && String(a.fcierre).startsWith(mes)).length)}${kpi('Respuesta promedio (días)', av)}</div>` +
        tbl('solicitudes')
      );
    };

    V.Eventos = () => {
      const A = C.eventos.filter((e) => e.estado !== 'Cancelado');
      const ym = sv.evm || td().slice(0, 7);
      const [y, mo] = ym.split('-').map(Number);
      const n = new Date(y, mo, 0).getDate();
      const inM = A.filter((e) => String(e.fecha).startsWith(ym));
      const cnt: Record<string, number> = {};
      A.filter((e) => String(e.fecha).startsWith(String(K().anio))).forEach((e) => (cnt[e.area] = (cnt[e.area] || 0) + 1));
      const top = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];

      const mx = C.areas
        .map((a) =>
          TURNOS.map(
            (tu, idx) =>
              `<tr>${
                idx === 0
                  ? `<td rowspan="3"><div style="display:flex;align-items:center;gap:6px">${/^https?:\/\//.test(a.foto || '') ? `<img src="${esc(a.foto)}" style="width:32px;height:32px;object-fit:cover">` : ''}<b>${esc(a.nombre)}</b></div></td>`
                  : ''
              }<td>${tu}</td>${[...Array(n)]
                .map((_, d) => {
                  const r = inM.filter((e) => e.area === a.nombre && e.fecha === ym + '-' + pad(d + 1) && (e.turno || 'Tarde') === tu);
                  return `<td class="${r.length ? 'wa' : ''}" title="${esc(r.map((e) => e.hini + '–' + e.hfin).join(', '))}" style="text-align:center;padding:3px">${esc(r.map((e) => e.unidad).join(', '))}</td>`;
                })
                .join('')}</tr>`
          ).join('')
        )
        .join('');

      return (
        head('Eventos y áreas comunes') +
        `<div class="grid">${kpi('Reservas del mes', inM.length)}${kpi('Ingresos alquiler mes', fm(sum(inM, (e) => e.costo)))}${kpi('Eventos del año', A.filter((e) => String(e.fecha).startsWith(String(K().anio))).length)}${kpi('Área más utilizada', top ? esc(top[0]) : '–')}</div>` +
        card(
          'Disponibilidad mensual por turno (Mañana / Tarde / Noche)',
          `<div class="f noprint"><label>Mes <input type="month" value="${ym}" data-s="evm"></label></div>
          <div class="sc"><table><tr><th>Área</th><th>Turno</th>${[...Array(n)].map((_, d) => `<th>${d + 1}</th>`).join('')}</tr>${mx || '<tr><td class="empty">Crea áreas comunes en Configuración</td></tr>'}</table></div>`
        ) +
        tbl('eventos')
      );
    };

    V.Pagos = () => {
      const U = C.unidades, u = U.find((x) => x.cod === sv.unit) || U[0];
      const all = U.map((x) => ({ u: x, c: uc(x) }));
      const rows = all.filter((r) => (sv.tor === 'Todas' || r.u.torre === sv.tor) && (sv.est === 'Todos' || r.c.st[0] === sv.est));
      const m = mv(), k = K();
      let ec1 = '';
      if (u) {
        const c = uc(u), pg = PG().filter((p) => p.unidad === u.cod);
        ec1 = `<p class="in" style="margin:0"><b>${esc(u.prop)}</b> · cuota ${fm(u.cuota)} · esperado a hoy ${fm(c.esp)} · pagado ${fm(c.pag)} · mora anterior ${fm(u.moraAnt)} · <b>pendiente ${fm(c.pend)}</b>${+k.recargo && c.pend > 0 ? ` · recargo estimado ${fm((c.pend * k.recargo) / 100)}` : ''}</p>
        <div class="sc"><table><tr><th>Mes</th><th class="n">Esperado</th><th class="n">Pagado</th><th class="n">Saldo</th><th>Estado</th></tr>${MES.map((mm, i) => {
          const p = sum(pg.filter((x) => x.mes === mm), (x) => x.pag), c2 = +u.cuota || 0;
          return `<tr><td>${MESL[i]} ${k.anio}</td><td class="n">${fm(c2)}</td><td class="n">${p ? fm(p) : '–'}</td><td class="n">${p >= c2 ? '–' : fm(c2 - p)}</td><td>${p >= c2 && c2 ? chip('Pagado', 'ok') : i < m ? chip(p ? 'Parcial' : 'En mora', p ? 'wa' : 'ba') : chip('Por vencer', 'wa')}</td></tr>`;
        }).join('')}</table></div>`;
      }
      const tot = sum(all, (r) => r.c.pend);

      return (
        head('Pagos de cuotas') +
        `<div class="grid">${kpi('Recaudado · ' + MESL[cm()], fm(recM(cm())))}${kpi('% frente a esperado', (espM() ? Math.round((recM(cm()) / espM()) * 100) : 0) + '%')}${kpi('Unidades en mora', all.filter((r) => r.c.st[0] === 'En mora').length, 'bad')}${kpi('Total pendiente', fm(tot), 'warn')}</div>
        <div class="grid g2">
          ${card('Estado de cuenta por unidad', `<div class="f noprint">${sel('unit', U.map((x) => x.cod), u?.cod)}<button class="pri" onclick="window.print()">Imprimir / Guardar PDF</button></div>${u ? ec1 : empty('Crea unidades para ver su estado de cuenta.')}`)}
          ${card('Esperado vs recaudado por mes', `<div class="in">${bars(MES, [MES.map(() => espM()), MES.map((_, i) => recM(i))], ['var(--b2)', 'var(--b1)'])}${leg([['Esperado', 'var(--b2)'], ['Recaudado', 'var(--b1)']])}</div>`)}
        </div>
        ${card('Cuadro de recaudo (cartera por unidad)', `<div class="f noprint"><label>Torre ${sel('tor', ['Todas', ...opts('torres.nombre')], sv.tor)}</label><label>Estado ${sel('est', ['Todos', 'Al día', 'Pendiente', 'En mora'], sv.est)}</label></div>${small(['Unidad', 'Propietario', 'Torre', 'Cuota', 'Pagado año', 'Pendiente', 'Meses mora', 'Estado', 'Último pago'], rows.map((r) => [esc(r.u.cod), esc(r.u.prop), esc(r.u.torre), fm(r.u.cuota), fm(r.c.pag), fm(r.c.pend), r.c.pend > 0 ? r.c.mm : '–', chip(...r.c.st), fd(r.c.last)]))}`)}` +
        tbl('pagos')
      );
    };

    V.Presupuesto = () => {
      const apr = sum(C.rubros, (r) => r.apr);
      const ej = sum(C.rubros, (r) => ex(r.nombre));
      const ap = sum(C.fondo.filter((f) => f.tipo === 'Aporte' && String(f.fecha).startsWith(String(K().anio))), (f) => f.valor);
      const ret = sum(C.fondo.filter((f) => f.tipo === 'Retiro' && String(f.fecha).startsWith(String(K().anio))), (f) => f.valor);
      const rec = sum(PG(), (p) => p.pag);
      const pctEj = apr ? Math.round((ej / apr) * 100) : 0;
      const pctFondo = ap + ret > 0 ? Math.round((ap / (ap + ret)) * 100) : 100;

      return (
        head('Presupuesto y fondo de reserva') +
        `<div class="grid">${kpi('Presupuesto aprobado', fm(apr))}${kpi('Ejecutado a hoy', fm(ej))}${kpi('Disponible', fm(apr - ej))}${kpi('% ejecución', pctEj + '%')}${kpi('Saldo fondo reserva', fm(fondo()))}${kpi('Aportes del año', fm(ap))}</div>
        <div class="grid g2">
          ${card('Aprobado vs ejecutado por rubro', `<div class="in">${hbars(C.rubros.map((r) => ({ label: r.nombre, a: +r.apr || 0, b: ex(r.nombre) })), ['var(--b1)', 'var(--b2)'])}${leg([['Aprobado', 'var(--b1)'], ['Ejecutado', 'var(--b2)']])}</div>`)}
          <div class="grid" style="grid-template-columns:1fr 1fr">
            ${card('Ejecución presupuestal', `<div class="in">${donut(pctEj, pctEj > 100 ? 'var(--bt)' : 'var(--b1)', 'Ejecución')}</div>`)}
            ${card('Fondo: Aportes vs Retiros', `<div class="in">${donut(pctFondo, 'var(--hd)', 'Aportes')}<p class="mut" style="text-align:center;margin:6px 0 0">Aportes: ${fm(ap)} · Retiros: ${fm(ret)}</p></div>`)}
          </div>
        </div>
        ${card('Flujo de caja ordinario', small(['Recaudo esperado (año)', 'Recaudo real', 'Gastos ejecutados', 'Balance operativo'], [[fm(espM() * 12), fm(rec), fm(ej), fm(rec - ej)]]))}
        ${tbl('rubros')}${tbl('gastos')}${tbl('fondo')}`
      );
    };

    V.Asambleas = () => {
      const A = C.asambleas, P = C.compromisos;
      const as = A.map((a) => a.fecha).filter((f) => f && dd(f) >= 0).sort()[0];
      const cu = P.filter((c) => c.estado === 'Cumplido').length;
      return (
        head('Asambleas y compromisos') +
        `<div class="grid">${kpi('Próxima reunión', as ? dd(as) + ' días' : '–', '', as ? fd(as) : '')}${kpi('Compromisos pendientes', P.filter((c) => c.estado !== 'Cumplido').length, 'warn')}${kpi('Vencidos', P.filter((c) => cs(c)[0] === 'Vencido').length, 'bad')}${kpi('Cumplidos', cu)}${kpi('% cumplimiento', (P.length ? Math.round((cu / P.length) * 100) : 0) + '%')}</div>` +
        tbl('asambleas') +
        tbl('compromisos')
      );
    };

    V['Portería'] = () => head('Minuta de portería') + tbl('porteria');

    V.Calendario = () => {
      const y = +sv.cy, m = +sv.cmn, cats = sv.cc, k = K(), ev: any[] = [];
      const P = (d: string, c: string, t: string) => d && ev.push({ d, c, t });
      C.mantenimientos.filter((r) => r.estado !== 'Cancelado').forEach((r) => P(r.fprog, 'Mantenimiento', (r.equipo || '') + ' · ' + (r.tipo || '')));
      C.proveedores.forEach((p) => {
        P(p.fin, 'Contrato / póliza', 'Vence contrato: ' + p.nom);
        P(p.vpol, 'Contrato / póliza', 'Vence póliza: ' + p.nom);
      });
      P(`${y}-${pad(m + 1)}-${pad(Math.min(+k.dia || 1, 28))}`, 'Pago', 'Límite pago de cuotas');
      C.eventos.filter((r) => r.estado !== 'Cancelado').forEach((r) => P(r.fecha, 'Evento', (r.area || '') + ' (' + (r.turno || '') + ') · ' + (r.unidad || '')));
      C.asambleas.forEach((r) => P(r.fecha, 'Asamblea', r.tipo || 'Reunión'));

      const pre = `${y}-${pad(m + 1)}`;
      const L = ev.filter((e) => cats.includes(e.c) && e.d.startsWith(pre)).sort((a, b) => a.d.localeCompare(b.d));
      const off = (new Date(y, m, 1).getDay() + 6) % 7;
      const n = new Date(y, m + 1, 0).getDate();
      const cells = [...Array(off)]
        .map(() => '<div></div>')
        .concat(
          [...Array(n)].map((_, i) => {
            const d = `${pre}-${pad(i + 1)}`;
            return `<div class="${d === td() ? 't' : ''}"><b>${i + 1}</b>${L.filter((e) => e.d === d)
              .map((e) => `<span class="ev" title="${esc(e.c + ': ' + e.t)}">${esc(e.t)}</span>`)
              .join('')}</div>`;
          })
        );

      return (
        head('Calendario consolidado') +
        card(
          'Filtros',
          `<div class="f"><label>Mes ${sel('cmn', MESL.map((x, i) => [i, x]), m, 1)}</label><label>Año <input type="number" value="${y}" data-s="cy" data-n=1 style="width:90px"></label>${['Mantenimiento', 'Contrato / póliza', 'Pago', 'Evento', 'Asamblea']
            .map((c) => `<label><input type="checkbox" data-cc="${c}" ${cats.includes(c) ? 'checked' : ''}> ${c}</label>`)
            .join('')}</div>`
        ) +
        `<div class="grid g2" style="grid-template-columns:2fr 1fr"><div class="cal">${['Lu', 'Ma', 'Mi', 'Ju', 'Vi', 'Sá', 'Do'].map((d) => `<div class="h">${d}</div>`).join('')}${cells.join('')}</div>${card('Agenda del mes', small(['Fecha', 'Detalle'], L.map((e) => [fd(e.d), esc(e.c + ': ' + e.t)])))}</div>`
      );
    };

    V.Informe = () => {
      const k = K(), p = sv.ip, mi = p === 'Año' ? -1 : MES.indexOf(p);
      const inP = (d: string) => (mi < 0 ? String(d).startsWith(String(k.anio)) : String(d).startsWith(k.anio + '-' + pad(mi + 1)));
      const pg = PG().filter((x) => mi < 0 || x.mes === MES[mi]);
      const rec = sum(pg, (x) => x.pag), esp = espM() * (mi < 0 ? 12 : 1);
      const mora = C.unidades.filter((u) => uc(u).st[0] === 'En mora');
      const mr = C.mantenimientos.filter((m) => m.estado === 'Realizado' && inP(m.freal || m.fprog));
      const gs = sum(C.gastos.filter((g) => inP(g.fecha)), (g) => g.valor) + sum(mr.filter((m) => m.fuente !== 'Fondo de reserva'), (m) => m.costo);
      const apr = sum(C.rubros, (r) => r.apr) / (mi < 0 ? 1 : 12);
      const proxAs = C.asambleas.map((a) => a.fecha).filter((f) => f && dd(f) >= 0).sort()[0];
      const proxCont = C.proveedores.filter((pr) => ['Por vencer', 'Vencido'].includes(pc(pr).st[0]));

      return (
        head('Informe de gestión') +
        `<div class="f noprint"><label>Periodo ${sel('ip', ['Año', ...MES], p)}</label><button class="pri" onclick="window.print()">Descargar PDF (Imprimir)</button></div>
        <p class="sub">${esc(k.dir)} · ${esc(k.ciudad)} · ${p === 'Año' ? 'Año ' + k.anio : MESL[mi] + ' ' + k.anio} · Administrador: ${esc(k.adm) || '–'}</p>
        <div class="grid">
          ${kpi('Recaudo', fm(rec), '', (esp ? Math.round((rec / esp) * 100) : 0) + '% de ' + fm(esp))}
          ${kpi('Morosidad', (C.unidades.length ? Math.round((mora.length / C.unidades.length) * 100) : 0) + '%', 'bad')}
          ${kpi('Mant. realizados', mr.length)}
          ${kpi('Emergencias', mr.filter((m) => m.tipo === 'Emergencia').length, 'bad')}
          ${kpi('Presupuesto ejecutado', fm(gs), '', apr ? Math.round((gs / apr) * 100) + '% del presupuesto' : '')}
          ${kpi('Fondo de reserva', fm(fondo()))}
          ${kpi('Compromisos pendientes', C.compromisos.filter((c) => c.estado !== 'Cumplido').length, 'warn')}
          ${kpi('Solicitudes abiertas', C.solicitudes.filter((s) => s.estado !== 'Resuelta').length, 'warn')}
          ${kpi('Cartera pendiente', fm(sum(C.unidades, (u) => uc(u).pend)), 'bad')}
        </div>
        <div class="grid g2">
          ${card('Esperado vs recaudado por mes', `<div class="in">${bars(MES, [MES.map(() => espM()), MES.map((_, i) => recM(i))], ['var(--b2)', 'var(--b1)'])}${leg([['Esperado', 'var(--b2)'], ['Recaudado', 'var(--b1)']])}</div>`)}
          ${card(
            'Vencimientos próximos y próxima reunión',
            `<div class="in">
              <p style="margin:0 0 8px"><b>Próxima reunión:</b> ${proxAs ? fd(proxAs) + ' (' + dd(proxAs) + ' días)' : 'Sin reuniones programadas'}</p>
              ${small(['Proveedor / Contrato', 'Vencimiento', 'Estado'], proxCont.map((pr) => [esc(pr.nom), fd(pr.fin), chip(...pc(pr).st)]))}
            </div>`
          )}
        </div>
        <div class="grid g2">
          ${card('Unidades en mora', small(['Unidad', 'Propietario', 'Pendiente', 'Meses'], mora.map((u) => [esc(u.cod), esc(u.prop), fm(uc(u).pend), uc(u).mm])))}
          ${card('Mantenimientos realizados', small(['Fecha', 'Equipo', 'Tipo', 'Costo'], mr.map((m) => [fd(m.freal || m.fprog), esc(m.equipo), esc(m.tipo), fm(m.costo)])))}
        </div>
        ${card(
          'Nota del administrador y firma',
          `<div class="in">
            <textarea rows="3" style="width:100%" data-k="notaInforme" placeholder="Escribe observaciones ejecutivas para el consejo o la asamblea...">${esc(k.notaInforme || '')}</textarea>
            <div style="margin-top:36px;display:flex;justify-content:space-between;gap:24px;flex-wrap:wrap">
              <div style="border-top:1px solid var(--ink);padding-top:6px;min-width:240px"><b>${esc(k.adm || 'Administrador')}</b><br><span class="mut">${esc(k.admEmp || k.nombre)}</span></div>
              <div style="border-top:1px solid var(--ink);padding-top:6px;min-width:240px"><b>Revisión Consejo de Administración</b><br><span class="mut">Fecha: ${fd(td())}</span></div>
            </div>
          </div>`
        )}`
      );
    };

    V['Auditoría'] = () => head('Pista de auditoría') + tbl('log');

    // ---------- Navegación y eventos ----------
    const mEl = container.querySelector('#m') as HTMLElement;
    const tbEl = container.querySelector('#tb') as HTMLElement;
    tbEl.innerHTML = Object.keys(V)
      .map((k) => `<button data-t="${esc(k)}">${k}</button>`)
      .join('');

    let raf = 0;
    function paint() {
      if (!booted) return;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => {
        const y = window.scrollY;
        try {
          mEl.innerHTML = V[cur]();
        } catch (e: any) {
          mEl.innerHTML = '<p class="ban">Error al mostrar esta pestaña: ' + esc(e.message) + '</p>';
        }
        tbEl.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.t === cur));
        window.scrollTo(0, y);
      });
    }

    tbEl.onclick = (e: any) => {
      if (e.target.dataset.t) {
        cur = e.target.dataset.t;
        paint();
        window.scrollTo(0, 0);
      }
    };

    mEl.addEventListener('click', (e: any) => {
      const t = e.target;
      const a = t.closest('[data-add]');
      const r = t.closest('[data-edit]');
      const c = t.closest('[data-csv]');
      if (a) edit(a.dataset.add);
      else if (c) csv(c.dataset.csv);
      else if (t.dataset.xlsx !== undefined) exportAllExcel();
      else if (t.dataset.bk !== undefined)
        downloadBlob('condominium-copia-neon.json', JSON.stringify(Object.fromEntries(MODS.map((k) => [k, C[k]])), null, 2), 'application/json');
      else if (r && !t.closest('a')) {
        const [mod, id] = r.dataset.edit.split(':');
        edit(mod, id);
      }
    });

    mEl.addEventListener('keydown', (e: any) => {
      if (e.key === 'Enter' && e.target.dataset.edit) {
        const [mod, id] = e.target.dataset.edit.split(':');
        edit(mod, id);
      }
    });

    mEl.addEventListener('input', (e: any) => {
      if (e.target.dataset.q !== undefined) {
        const q = e.target.value.toLowerCase();
        e.target.closest('.card')?.querySelectorAll('tr[data-edit]').forEach((r: any) => {
          r.style.display = r.textContent.toLowerCase().includes(q) ? '' : 'none';
        });
      }
    });

    mEl.addEventListener('change', async (e: any) => {
      const t = e.target, d = t.dataset;
      if (d.flt) {
        const [mod, fk] = d.flt.split(':');
        sv.flt[mod] = { ...(sv.flt[mod] || {}), [fk]: t.value };
        paint();
      } else if (d.s) {
        sv[d.s] = d.n ? +t.value : t.value;
        paint();
      } else if (d.cc) {
        sv.cc = t.checked ? [...sv.cc, d.cc] : sv.cc.filter((x: string) => x !== d.cc);
        paint();
      } else if (d.k) {
        await put('cfg', { ...K(), ...(C.cfg.find((x) => x.id === 'main') || {}), id: 'main', [d.k]: t.type === 'number' && t.value !== '' ? +t.value : t.value });
      } else if (d.rs !== undefined && t.files?.[0]) {
        try {
          const o = JSON.parse(await t.files[0].text());
          saving = true;
          paint();
          const res = await fetch('/api/db', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ backup: o })
          });
          const j = await res.json();
          if (!j.ok) throw new Error(j.error);
          await syncFromNeon();
          toast('Copia restaurada en Neon PostgreSQL');
        } catch (x: any) {
          toast('Error restaurando copia: ' + (x.message || 'archivo inválido'));
        } finally {
          saving = false;
          paint();
        }
      }
    });

    boot();
  }, []);

  return (
    <>
      <style>{`
        :root{--bg:#f3f3ef;--card:#fff;--ink:#1f2a24;--mut:#6b766f;--line:#e2e4dc;--hd:#1B4332;--sage:#c9dccd;--rose:#efc2c2;--peach:#f9e4d8;
        --okb:#c9dccd;--okt:#2d5a3f;--wb:#f7e1c8;--wt:#8a5a1c;--bb:#efc2c2;--bt:#8b2f2f;--b1:#a9c7b0;--b2:#d99a9a;--b3:#f0cbb8;color-scheme:light}
        *{box-sizing:border-box}
        body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.4 "DM Sans",system-ui,sans-serif;padding-bottom:68px}
        main{max-width:1360px;margin:0 auto;padding:0 14px 20px}
        .hd{background:var(--hd);margin:0 -14px 14px;padding:16px 20px;display:flex;gap:14px;align-items:center}
        .hd img{height:46px;width:46px;object-fit:cover;border-radius:50%;border:2px solid rgba(255,255,255,.3)}
        .hd-sub{color:rgba(255,255,255,.85);font-size:12px;margin-top:3px;display:flex;gap:8px;align-items:center;flex-wrap:wrap}
        .badge{padding:2px 8px;border-radius:99px;font-size:11px;font-weight:700}
        .badge.ok{background:#2d5a3f;color:#d8f3dc}.badge.warn{background:#8a5a1c;color:#fff3cd}.badge.bad{background:#8b2f2f;color:#ffd6d6}
        h1{margin:0;font:700 clamp(18px,3vw,26px) "Playfair Display",Georgia,serif;letter-spacing:.18em;color:#fff;text-transform:uppercase}
        h2{font:700 20px "Playfair Display",Georgia,serif;margin:0 0 10px}
        .sub{text-align:center;margin:8px 0 14px;color:var(--mut);font-weight:500}
        .mut{color:var(--mut);font-size:12px}
        .grid{display:grid;gap:12px;grid-template-columns:repeat(auto-fit,minmax(195px,1fr));margin-bottom:12px}
        .g2{grid-template-columns:repeat(auto-fit,minmax(330px,1fr))}
        .card{background:var(--card);border:1px solid var(--line);overflow:hidden;margin-bottom:12px}
        .grid>.card{margin:0}
        .card>h3,.k b{display:block;margin:0;padding:6px 10px;background:var(--sage);font-size:11px;letter-spacing:.05em;text-align:center;text-transform:uppercase}
        .in{padding:12px}
        .k{background:var(--card);border:1px solid var(--line)}.k.bad b{background:var(--rose)}.k.warn b{background:var(--peach)}
        .k span{display:block;padding:13px 10px;text-align:center;font:700 21px "Playfair Display",Georgia,serif;overflow-wrap:anywhere}
        .k small{display:block;text-align:center;color:var(--mut);padding-bottom:8px;margin-top:-8px;font-size:11px}
        .sc{overflow-x:auto;max-height:520px}table{border-collapse:collapse;width:100%;font-size:13px}
        th{background:var(--peach);padding:7px 8px;text-align:left;font-size:12px;white-space:nowrap;position:sticky;top:0;z-index:1}
        td{padding:6px 8px;border-top:1px solid var(--line);white-space:nowrap}td.n,th.n{text-align:right}
        tr[data-edit]{cursor:pointer}tr[data-edit]:hover td{background:var(--bg)}
        .chip{display:inline-block;padding:2px 9px;font-size:11px;font-weight:700}
        .ok{background:var(--okb);color:var(--okt)}.wa{background:var(--wb);color:var(--wt)}.ba{background:var(--bb);color:var(--bt)}
        .bar{height:8px;background:var(--line);min-width:85px}.bar i{display:block;height:100%;background:var(--b1)}.bar i.o{background:var(--b2)}
        .f{display:flex;gap:10px;flex-wrap:wrap;align-items:center;padding:10px 12px}
        select,input,textarea,button{font:inherit;color:var(--ink);background:var(--card);border:1px solid var(--line);padding:6px 9px;min-width:0}
        button{cursor:pointer}button.pri{background:var(--hd);color:#fff;border-color:var(--hd)}button.dg{color:var(--bt);border-color:var(--b2)}
        .fm{display:grid;grid-template-columns:180px 1fr;gap:8px;padding:12px;align-items:center}.fm label{color:var(--mut)}
        svg{width:100%;height:auto;display:block}svg text{fill:var(--mut);font:11px "DM Sans",sans-serif}
        .tabs{position:fixed;left:0;right:0;bottom:0;padding:6px 8px;background:var(--card);border-top:1px solid var(--line);display:flex;gap:2px;overflow-x:auto;z-index:5}
        .tabs button{flex:none;border:0;background:none;color:var(--mut);font-weight:500;padding:8px 13px}
        .tabs button.on{background:var(--sage);color:var(--ink);box-shadow:inset 0 -3px var(--hd);font-weight:700}
        .leg{display:flex;gap:14px;justify-content:center;font-size:12px;color:var(--mut);padding:4px 0}.leg i{display:inline-block;width:10px;height:10px;margin-right:5px}
        dialog{width:min(740px,94vw);max-height:92vh;border:1px solid var(--line);background:var(--card);color:var(--ink);padding:18px}
        dialog::backdrop{background:rgba(0,0,0,.45)}
        .fg{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px}.fg label{display:grid;gap:3px;font-size:12px;color:var(--mut)}.fg .w{grid-column:1/-1}
        .er{color:var(--bt);margin:8px 0 0;min-height:1em;font-weight:500}
        .ban{background:var(--wb);color:var(--wt);padding:8px 12px;margin-bottom:12px;font-size:13px}
        .empty{text-align:center;padding:24px 14px;color:var(--mut)}
        .cal{display:grid;grid-template-columns:repeat(7,1fr);gap:1px;background:var(--line)}.cal div{background:var(--card);min-height:70px;padding:3px;font-size:11px;overflow:hidden}.cal .h{min-height:0;background:var(--peach);text-align:center;font-weight:700}.cal b{display:block}.cal .t{background:var(--sage)}
        .dot{display:inline-block;width:6px;height:6px;border-radius:50%;margin:2px 1px 0}
        .ev{display:block;margin-top:2px;padding:1px 4px;background:var(--wb);color:var(--wt);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
        #toast{position:fixed;left:50%;transform:translateX(-50%);bottom:76px;background:var(--hd);color:#fff;padding:8px 16px;z-index:9;display:none}
        @media(max-width:600px){.fm{grid-template-columns:1fr}}
        @media print{.tabs,.f button,#toast,.noprint{display:none!important}body{background:#fff;padding:0}.sc{max-height:none}}
      `}</style>
      <div ref={rootRef} />
    </>
  );
}
