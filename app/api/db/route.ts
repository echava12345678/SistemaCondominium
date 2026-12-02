import { NextRequest, NextResponse } from 'next/server';
import { neon } from '@neondatabase/serverless';

const MODS = [
  'cfg',
  'torres',
  'areas',
  'consejo',
  'unidades',
  'equipos',
  'proveedores',
  'mantenimientos',
  'solicitudes',
  'eventos',
  'pagos',
  'rubros',
  'gastos',
  'fondo',
  'asambleas',
  'compromisos',
  'porteria',
  'log'
] as const;

type ModName = (typeof MODS)[number];

function isValidMod(m: string): m is ModName {
  return (MODS as readonly string[]).includes(m);
}

function getSql() {
  const url = process.env.DATABASE_URL;
  if (!url) throw new Error('Falta configurar DATABASE_URL en .env.local');
  return neon(url);
}

async function exec(sql: any, text: string, params: any[] = []) {
  if (typeof sql.query === 'function') {
    return await sql.query(text, params);
  }
  return await sql(text, params);
}

async function ensureSchema(sql: any) {
  for (const m of MODS) {
    await exec(
      sql,
      `CREATE TABLE IF NOT EXISTS sc_${m} (
        id TEXT PRIMARY KEY,
        payload JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      )`
    );
  }

  await exec(
    sql,
    `CREATE TABLE IF NOT EXISTS sc_audit_log (
      id SERIAL PRIMARY KEY,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      accion TEXT NOT NULL,
      modulo TEXT NOT NULL,
      registro_id TEXT NOT NULL,
      detalle TEXT
    )`
  );
}

export async function GET() {
  try {
    const sql = getSql();
    await ensureSchema(sql);

    const data: Record<string, any[]> = {};
    for (const m of MODS) {
      if (m === 'log') {
        const res = await exec(
          sql,
          `SELECT id::text, created_at, accion, modulo, detalle FROM sc_audit_log ORDER BY id DESC LIMIT 150`
        );
        const rows = Array.isArray(res) ? res : res?.rows || [];
        data.log = rows.map((r: any) => ({
          id: r.id,
          t: new Date(r.created_at).toLocaleString('es-CO'),
          ts: new Date(r.created_at).getTime(),
          acc: r.accion,
          mod: r.modulo,
          res: r.detalle || ''
        }));
      } else {
        const res = await exec(sql, `SELECT payload FROM sc_${m} ORDER BY updated_at ASC`);
        const rows = Array.isArray(res) ? res : res?.rows || [];
        data[m] = rows.map((r: any) => r.payload);
      }
    }

    return NextResponse.json({ ok: true, data });
  } catch (err: any) {
    return NextResponse.json({ ok: false, error: err.message || 'Error leyendo Neon' }, { status: 500 });
  }
}

export async function POST(req: NextRequest) {
  try {
    const sql = getSql();
    const body = await req.json();
    const { mod, row, acc, modTitle } = body;

    if (!isValidMod(mod) || mod === 'log') {
      return NextResponse.json({ ok: false, error: 'Módulo inválido' }, { status: 400 });
    }
    if (!row || !row.id) {
      return NextResponse.json({ ok: false, error: 'Fila sin ID' }, { status: 400 });
    }

    await exec(
      sql,
      `INSERT INTO sc_${mod} (id, payload, updated_at)
       VALUES ($1, $2::jsonb, NOW())
       ON CONFLICT (id) DO UPDATE SET payload = EXCLUDED.payload, updated_at = NOW()`,
      [String(row.id), JSON.stringify(row)]
    );

    if (mod !== 'cfg') {
      const firstVal = Object.entries(row).find(([k]) => k !== 'id')?.[1] ?? row.id;
      await exec(
        sql,
        `INSERT INTO sc_audit_log (accion, modulo, registro_id, detalle) VALUES ($1, $2, $3, $4)`,
        [acc || 'Guardó', modTitle || mod, String(row.id), String(firstVal)]
      );
    }

    return NextResponse.json({ ok: true });
  } catch (err: any) {
    return NextResponse.json({ ok: false, error: err.message || 'Error guardando en Neon' }, { status: 500 });
  }
}

export async function DELETE(req: NextRequest) {
  try {
    const sql = getSql();
    const { searchParams } = new URL(req.url);
    const mod = searchParams.get('mod') || '';
    const id = searchParams.get('id') || '';
    const modTitle = searchParams.get('title') || mod;
    const detail = searchParams.get('detail') || id;

    if (!isValidMod(mod) || mod === 'log' || !id) {
      return NextResponse.json({ ok: false, error: 'Parámetros inválidos' }, { status: 400 });
    }

    await exec(sql, `DELETE FROM sc_${mod} WHERE id = $1`, [id]);
    await exec(
      sql,
      `INSERT INTO sc_audit_log (accion, modulo, registro_id, detalle) VALUES ($1, $2, $3, $4)`,
      ['Eliminó', modTitle, id, detail]
    );

    return NextResponse.json({ ok: true });
  } catch (err: any) {
    return NextResponse.json({ ok: false, error: err.message || 'Error eliminando en Neon' }, { status: 500 });
  }
}

export async function PUT(req: NextRequest) {
  try {
    const sql = getSql();
    const body = await req.json();
    const { backup } = body;
    if (!backup || typeof backup !== 'object') {
      return NextResponse.json({ ok: false, error: 'Respaldo inválido' }, { status: 400 });
    }

    for (const m of MODS) {
      if (m === 'log' || !Array.isArray(backup[m])) continue;
      for (const row of backup[m]) {
        if (!row?.id) continue;
        await exec(
          sql,
          `INSERT INTO sc_${m} (id, payload, updated_at)
           VALUES ($1, $2::jsonb, NOW())
           ON CONFLICT (id) DO UPDATE SET payload = EXCLUDED.payload, updated_at = NOW()`,
          [String(row.id), JSON.stringify(row)]
        );
      }
    }

    await exec(
      sql,
      `INSERT INTO sc_audit_log (accion, modulo, registro_id, detalle) VALUES ($1, $2, $3, $4)`,
      ['Restauró copia', 'Configuración', 'bulk', 'Importación de respaldo JSON']
    );

    return NextResponse.json({ ok: true });
  } catch (err: any) {
    return NextResponse.json({ ok: false, error: err.message || 'Error restaurando copia' }, { status: 500 });
  }
}
