"""Módulo de compras: pedidos de materiales y órdenes de compra.

Flujo:
  1. Un residente (o cualquier usuario con el módulo "pedidos_materiales") crea un
     pedido de materiales para un proyecto y una partida, con su lista de ítems.
  2. El admin principal aprueba o rechaza el pedido (rechazar exige motivo).
  3. Un usuario con el módulo "ordenes_compra" genera la orden de compra a un
     proveedor del catálogo, partiendo del pedido aprobado (o sin pedido) y
     poniendo precios.
  4. La OC lleva dos aprobaciones: primero el admin principal y después el
     administrador financiero (usuario con el módulo "aprobacion_financiera").
     Tienen que ser dos personas distintas. Si el admin principal crea la OC,
     su aprobación va implícita y queda esperando al financiero.
  5. Cuando llega el material se marca la OC como recibida. Esto NO crea un
     gasto: el gasto se sigue registrando a mano en "Gastos" (decisión de Luis).

Se registra desde app.py con registrar_compras(app, get_db, get_proyectos).
"""
import io
from datetime import datetime, date
from decimal import Decimal

from flask import jsonify, request, session, send_file
from psycopg2.extras import RealDictCursor

MODULO_PEDIDOS = "pedidos_materiales"
MODULO_OC = "ordenes_compra"
MODULO_FIN = "aprobacion_financiera"

ESTADOS_PEDIDO = ("pendiente", "aprobado", "rechazado", "en_oc", "recibido", "cancelado")
# pendiente → (admin principal) → por_aprobar_fin → (administrador financiero) → aprobada → recibida
ESTADOS_OC = ("pendiente", "por_aprobar_fin", "aprobada", "rechazada", "recibida", "anulada")
OC_ACTIVAS = ("pendiente", "por_aprobar_fin", "aprobada", "recibida")
UNIDADES = ("unid", "m", "m2", "m3", "kg", "qq", "saco", "galón", "litro", "caja", "rollo", "lámina", "global")

SQL_TABLAS = [
    """
    CREATE TABLE IF NOT EXISTS proveedores (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(200) NOT NULL,
        cedula VARCHAR(50) DEFAULT '',
        contacto VARCHAR(150) DEFAULT '',
        telefono VARCHAR(50) DEFAULT '',
        email VARCHAR(150) DEFAULT '',
        notas TEXT DEFAULT '',
        activo BOOLEAN DEFAULT TRUE,
        creado_por VARCHAR(100),
        creado_en TIMESTAMP DEFAULT NOW()
    )
    """,
    "CREATE UNIQUE INDEX IF NOT EXISTS idx_proveedores_nombre ON proveedores (LOWER(nombre))",
    """
    CREATE TABLE IF NOT EXISTS pedidos_material (
        id SERIAL PRIMARY KEY,
        proyecto_codigo VARCHAR(50) NOT NULL,
        partida_codigo VARCHAR(50) NOT NULL,
        partida_nombre VARCHAR(200),
        solicitado_por VARCHAR(100),
        fecha_requerida DATE,
        prioridad VARCHAR(20) DEFAULT 'normal',
        notas TEXT DEFAULT '',
        estado VARCHAR(20) DEFAULT 'pendiente',
        motivo TEXT,
        revisado_por VARCHAR(100),
        revisado_en TIMESTAMP,
        creado_en TIMESTAMP DEFAULT NOW()
    )
    """,
    "CREATE INDEX IF NOT EXISTS idx_pedidos_proyecto ON pedidos_material (proyecto_codigo, estado)",
    """
    CREATE TABLE IF NOT EXISTS pedido_items (
        id SERIAL PRIMARY KEY,
        pedido_id INTEGER NOT NULL REFERENCES pedidos_material(id) ON DELETE CASCADE,
        descripcion TEXT NOT NULL,
        unidad VARCHAR(30) DEFAULT 'unid',
        cantidad NUMERIC(14,2) NOT NULL DEFAULT 0
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS ordenes_compra (
        id SERIAL PRIMARY KEY,
        numero VARCHAR(30) UNIQUE,
        proyecto_codigo VARCHAR(50) NOT NULL,
        partida_codigo VARCHAR(50) NOT NULL,
        partida_nombre VARCHAR(200),
        proveedor_id INTEGER NOT NULL REFERENCES proveedores(id),
        pedido_id INTEGER REFERENCES pedidos_material(id) ON DELETE SET NULL,
        fecha DATE DEFAULT CURRENT_DATE,
        fecha_entrega DATE,
        condiciones_pago VARCHAR(100) DEFAULT '',
        lugar_entrega TEXT DEFAULT '',
        notas TEXT DEFAULT '',
        subtotal NUMERIC(15,2) DEFAULT 0,
        iva_pct NUMERIC(5,2) DEFAULT 13,
        iva NUMERIC(15,2) DEFAULT 0,
        total NUMERIC(15,2) DEFAULT 0,
        estado VARCHAR(20) DEFAULT 'pendiente',
        motivo TEXT,
        creado_por VARCHAR(100),
        aprobado_por VARCHAR(100),
        aprobado_en TIMESTAMP,
        aprobado_fin_por VARCHAR(100),
        aprobado_fin_en TIMESTAMP,
        rechazado_por VARCHAR(100),
        recibido_por VARCHAR(100),
        recibido_en TIMESTAMP,
        nota_recepcion TEXT,
        creado_en TIMESTAMP DEFAULT NOW()
    )
    """,
    "ALTER TABLE ordenes_compra ADD COLUMN IF NOT EXISTS aprobado_fin_por VARCHAR(100)",
    "ALTER TABLE ordenes_compra ADD COLUMN IF NOT EXISTS aprobado_fin_en TIMESTAMP",
    "ALTER TABLE ordenes_compra ADD COLUMN IF NOT EXISTS rechazado_por VARCHAR(100)",
    "CREATE INDEX IF NOT EXISTS idx_oc_proyecto ON ordenes_compra (proyecto_codigo, estado)",
    """
    CREATE TABLE IF NOT EXISTS oc_items (
        id SERIAL PRIMARY KEY,
        oc_id INTEGER NOT NULL REFERENCES ordenes_compra(id) ON DELETE CASCADE,
        descripcion TEXT NOT NULL,
        unidad VARCHAR(30) DEFAULT 'unid',
        cantidad NUMERIC(14,2) NOT NULL DEFAULT 0,
        precio_unitario NUMERIC(15,2) NOT NULL DEFAULT 0,
        total NUMERIC(15,2) NOT NULL DEFAULT 0
    )
    """,
]


# ── Permisos ────────────────────────────────────────────────────
def es_admin_principal():
    return bool(session.get("admin")) and session.get("rol") == "admin_principal"


def tiene_modulo(modulo):
    if es_admin_principal():
        return True
    return bool(session.get("admin")) and modulo in (session.get("modulos") or [])


def tiene_compras():
    return tiene_modulo(MODULO_PEDIDOS) or tiene_modulo(MODULO_OC) or tiene_modulo(MODULO_FIN)


def puede_ver_proyecto(codigo):
    """Staff: proyectos asignados (lista vacía = todos). Clientes: nunca ven compras."""
    codigo = (codigo or "").strip().upper()
    if not codigo or not session.get("admin"):
        return False
    if es_admin_principal():
        return True
    asignados = [str(c).upper() for c in (session.get("proyectos_asignados") or [])]
    return not asignados or codigo in asignados


def usuario_actual():
    return session.get("admin_user") or "Admin"


def no_autorizado(msg="No autorizado"):
    return jsonify({"ok": False, "error": msg, "msg": msg}), 403


def error(msg, code=400):
    return jsonify({"ok": False, "msg": msg}), code


# ── Utilidades ──────────────────────────────────────────────────
def _num(v, campo="valor"):
    if v is None or v == "":
        return Decimal("0")
    try:
        return Decimal(str(v).replace(",", "").replace("₡", "").strip())
    except Exception:
        raise ValueError(f"{campo} inválido")


def _fecha(v):
    if not v:
        return None
    try:
        return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
    except ValueError:
        raise ValueError("Fecha inválida (use AAAA-MM-DD)")


def _json(row):
    out = {}
    for k, v in dict(row).items():
        if isinstance(v, Decimal):
            out[k] = float(v)
        elif isinstance(v, (datetime, date)):
            out[k] = v.isoformat()
        else:
            out[k] = v
    return out


def _limpiar_items(items, con_precio):
    if not isinstance(items, list) or not items:
        raise ValueError("Agregue al menos un material")
    limpios = []
    for i, it in enumerate(items, 1):
        desc = str((it or {}).get("descripcion", "")).strip()
        if not desc:
            continue
        cant = _num(it.get("cantidad"), f"Cantidad de la línea {i}")
        if cant <= 0:
            raise ValueError(f"La cantidad de la línea {i} debe ser mayor a 0")
        unidad = str(it.get("unidad") or "unid").strip()[:30] or "unid"
        item = {"descripcion": desc[:500], "unidad": unidad, "cantidad": cant}
        if con_precio:
            precio = _num(it.get("precio_unitario"), f"Precio de la línea {i}")
            if precio < 0:
                raise ValueError(f"El precio de la línea {i} no puede ser negativo")
            item["precio_unitario"] = precio
            item["total"] = (cant * precio).quantize(Decimal("0.01"))
        limpios.append(item)
    if not limpios:
        raise ValueError("Agregue al menos un material con descripción")
    return limpios


def registrar_compras(app, get_db, get_proyectos, crear_tablas=True):
    """Crea las tablas y registra los endpoints del módulo de compras."""

    def init_tablas():
        if not app.config.get("COMPRAS_DB_OK"):
            try:
                conn = get_db()
                cur = conn.cursor()
                for sql in SQL_TABLAS:
                    cur.execute(sql)
                conn.commit()
                cur.close(); conn.close()
                app.config["COMPRAS_DB_OK"] = True
                print("[COMPRAS] Tablas OK")
            except Exception as e:
                print(f"[COMPRAS] Error creando tablas: {e}")

    if crear_tablas:
        init_tablas()

    def partida_de(codigo, partida_codigo):
        p = get_proyectos().get(codigo)
        if not p:
            return None, None
        for pc, nombre, *_ in p.get("partidas", []):
            if str(pc) == str(partida_codigo):
                return pc, nombre
        return p, None

    def con_db(fn):
        """Abre conexión, hace commit si todo sale bien y rollback si falla."""
        conn = get_db()
        try:
            cur = conn.cursor(cursor_factory=RealDictCursor)
            res = fn(cur)
            conn.commit()
            return res
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    # ── Catálogo de proveedores ─────────────────────────────────
    @app.route("/api/compras/proveedores", methods=["GET"])
    def compras_listar_proveedores():
        if not tiene_compras():
            return no_autorizado()
        todos = request.args.get("todos") == "1"
        rows = con_db(lambda cur: (cur.execute(
            "SELECT * FROM proveedores WHERE %s OR activo ORDER BY LOWER(nombre)", (todos,)
        ), cur.fetchall())[1])
        return jsonify([_json(r) for r in rows])

    def _datos_proveedor(data):
        nombre = str(data.get("nombre", "")).strip()
        if not nombre:
            raise ValueError("El nombre del proveedor es obligatorio")
        return {
            "nombre": nombre[:200],
            "cedula": str(data.get("cedula", "")).strip()[:50],
            "contacto": str(data.get("contacto", "")).strip()[:150],
            "telefono": str(data.get("telefono", "")).strip()[:50],
            "email": str(data.get("email", "")).strip()[:150],
            "notas": str(data.get("notas", "")).strip(),
        }

    @app.route("/api/compras/proveedores", methods=["POST"])
    def compras_crear_proveedor():
        if not tiene_modulo(MODULO_OC):
            return no_autorizado()
        try:
            d = _datos_proveedor(request.json or {})

            def run(cur):
                cur.execute("SELECT id FROM proveedores WHERE LOWER(nombre) = LOWER(%s)", (d["nombre"],))
                if cur.fetchone():
                    raise ValueError(f"Ya existe un proveedor llamado '{d['nombre']}'")
                cur.execute("""
                    INSERT INTO proveedores (nombre, cedula, contacto, telefono, email, notas, creado_por)
                    VALUES (%(nombre)s, %(cedula)s, %(contacto)s, %(telefono)s, %(email)s, %(notas)s, %(u)s)
                    RETURNING id
                """, {**d, "u": usuario_actual()})
                return cur.fetchone()["id"]
            return jsonify({"ok": True, "id": con_db(run)})
        except ValueError as e:
            return error(str(e))
        except Exception as e:
            print(f"[COMPRAS] Error proveedor: {e}")
            return error(str(e), 500)

    @app.route("/api/compras/proveedores/<int:prov_id>", methods=["PUT"])
    def compras_actualizar_proveedor(prov_id):
        if not tiene_modulo(MODULO_OC):
            return no_autorizado()
        data = request.json or {}
        try:
            d = _datos_proveedor(data)
            activo = bool(data.get("activo", True))

            def run(cur):
                cur.execute("SELECT id FROM proveedores WHERE LOWER(nombre) = LOWER(%s) AND id <> %s",
                            (d["nombre"], prov_id))
                if cur.fetchone():
                    raise ValueError(f"Ya existe un proveedor llamado '{d['nombre']}'")
                cur.execute("""
                    UPDATE proveedores SET nombre=%(nombre)s, cedula=%(cedula)s, contacto=%(contacto)s,
                        telefono=%(telefono)s, email=%(email)s, notas=%(notas)s, activo=%(activo)s
                    WHERE id=%(id)s
                """, {**d, "activo": activo, "id": prov_id})
                return cur.rowcount
            if not con_db(run):
                return error("Proveedor no encontrado", 404)
            return jsonify({"ok": True})
        except ValueError as e:
            return error(str(e))
        except Exception as e:
            return error(str(e), 500)

    # ── Pedidos de materiales ───────────────────────────────────
    def _items_de(cur, tabla, campo, ids):
        if not ids:
            return {}
        cur.execute(f"SELECT * FROM {tabla} WHERE {campo} = ANY(%s) ORDER BY id", (list(ids),))
        out = {}
        for r in cur.fetchall():
            out.setdefault(r[campo], []).append(_json(r))
        return out

    @app.route("/api/compras/pedidos/<codigo>", methods=["GET"])
    def compras_listar_pedidos(codigo):
        codigo = codigo.upper()
        if not tiene_compras() or not puede_ver_proyecto(codigo):
            return no_autorizado()
        estado = request.args.get("estado", "")

        def run(cur):
            sql = "SELECT * FROM pedidos_material WHERE proyecto_codigo = %s"
            params = [codigo]
            if estado:
                sql += " AND estado = ANY(%s)"
                params.append(estado.split(","))
            cur.execute(sql + " ORDER BY creado_en DESC, id DESC", params)
            pedidos = [_json(r) for r in cur.fetchall()]
            items = _items_de(cur, "pedido_items", "pedido_id", [p["id"] for p in pedidos])
            ocs = {}
            if pedidos:
                cur.execute("""SELECT id, numero, pedido_id, estado FROM ordenes_compra
                               WHERE pedido_id = ANY(%s)""", ([p["id"] for p in pedidos],))
            for r in (cur.fetchall() if pedidos else []):
                ocs.setdefault(r["pedido_id"], []).append(_json(r))
            for p in pedidos:
                p["items"] = items.get(p["id"], [])
                p["ordenes"] = ocs.get(p["id"], [])
            return pedidos
        return jsonify(con_db(run))

    @app.route("/api/compras/pedidos", methods=["POST"])
    def compras_crear_pedido():
        data = request.json or {}
        codigo = str(data.get("proyecto_codigo", "")).strip().upper()
        if not (tiene_modulo(MODULO_PEDIDOS) or tiene_modulo(MODULO_OC)) or not puede_ver_proyecto(codigo):
            return no_autorizado()
        try:
            proy, partida_nombre = partida_de(codigo, data.get("partida_codigo"))
            if proy is None:
                return error("Proyecto no encontrado", 404)
            if partida_nombre is None:
                return error("Seleccione una partida válida del proyecto")
            items = _limpiar_items(data.get("items"), con_precio=False)
            prioridad = "urgente" if data.get("prioridad") == "urgente" else "normal"
            fecha_req = _fecha(data.get("fecha_requerida"))

            def run(cur):
                cur.execute("""
                    INSERT INTO pedidos_material (proyecto_codigo, partida_codigo, partida_nombre,
                        solicitado_por, fecha_requerida, prioridad, notas)
                    VALUES (%s, %s, %s, %s, %s, %s, %s) RETURNING id
                """, (codigo, str(data.get("partida_codigo")), partida_nombre, usuario_actual(),
                      fecha_req, prioridad, str(data.get("notas", "")).strip()))
                pid = cur.fetchone()["id"]
                for it in items:
                    cur.execute("""INSERT INTO pedido_items (pedido_id, descripcion, unidad, cantidad)
                                   VALUES (%s, %s, %s, %s)""",
                                (pid, it["descripcion"], it["unidad"], it["cantidad"]))
                return pid
            return jsonify({"ok": True, "id": con_db(run), "estado": "pendiente"})
        except ValueError as e:
            return error(str(e))
        except Exception as e:
            print(f"[COMPRAS] Error pedido: {e}")
            return error(str(e), 500)

    def _pedido(cur, pedido_id):
        cur.execute("SELECT * FROM pedidos_material WHERE id = %s FOR UPDATE", (pedido_id,))
        return cur.fetchone()

    @app.route("/api/compras/pedidos/<int:pedido_id>/revisar", methods=["POST"])
    def compras_revisar_pedido(pedido_id):
        """Solo el admin principal aprueba o rechaza. Rechazar exige motivo."""
        if not es_admin_principal():
            return no_autorizado("Solo el administrador principal aprueba pedidos")
        data = request.json or {}
        accion = data.get("accion")
        motivo = str(data.get("motivo", "")).strip()
        if accion not in ("aprobar", "rechazar"):
            return error("Acción inválida")
        if accion == "rechazar" and not motivo:
            return error("Indique el motivo del rechazo")
        try:
            def run(cur):
                p = _pedido(cur, pedido_id)
                if not p:
                    raise LookupError("Pedido no encontrado")
                if p["estado"] != "pendiente":
                    raise ValueError(f"El pedido ya está '{p['estado']}'")
                nuevo = "aprobado" if accion == "aprobar" else "rechazado"
                cur.execute("""UPDATE pedidos_material SET estado=%s, motivo=%s, revisado_por=%s,
                               revisado_en=NOW() WHERE id=%s""",
                            (nuevo, motivo or None, usuario_actual(), pedido_id))
                return nuevo
            return jsonify({"ok": True, "estado": con_db(run)})
        except LookupError as e:
            return error(str(e), 404)
        except ValueError as e:
            return error(str(e), 409)

    @app.route("/api/compras/pedidos/<int:pedido_id>/cancelar", methods=["POST"])
    def compras_cancelar_pedido(pedido_id):
        """Quien lo pidió (o el admin principal) puede cancelarlo mientras no tenga OC."""
        if not tiene_compras():
            return no_autorizado()
        try:
            def run(cur):
                p = _pedido(cur, pedido_id)
                if not p or not puede_ver_proyecto(p["proyecto_codigo"]):
                    raise LookupError("Pedido no encontrado")
                if not es_admin_principal() and p["solicitado_por"] != usuario_actual():
                    raise PermissionError()
                if p["estado"] not in ("pendiente", "aprobado"):
                    raise ValueError(f"No se puede cancelar un pedido '{p['estado']}'")
                cur.execute("""UPDATE pedidos_material SET estado='cancelado', motivo=%s WHERE id=%s""",
                            (str((request.json or {}).get("motivo", "")).strip() or None, pedido_id))
            con_db(run)
            return jsonify({"ok": True})
        except PermissionError:
            return no_autorizado("Solo quien hizo el pedido o el administrador puede cancelarlo")
        except LookupError as e:
            return error(str(e), 404)
        except ValueError as e:
            return error(str(e), 409)

    # ── Órdenes de compra ───────────────────────────────────────
    @app.route("/api/compras/ordenes/<codigo>", methods=["GET"])
    def compras_listar_ordenes(codigo):
        codigo = codigo.upper()
        if not tiene_compras() or not puede_ver_proyecto(codigo):
            return no_autorizado()

        def run(cur):
            cur.execute("""
                SELECT oc.*, pr.nombre AS proveedor_nombre
                FROM ordenes_compra oc JOIN proveedores pr ON pr.id = oc.proveedor_id
                WHERE oc.proyecto_codigo = %s ORDER BY oc.creado_en DESC, oc.id DESC
            """, (codigo,))
            ordenes = [_json(r) for r in cur.fetchall()]
            items = _items_de(cur, "oc_items", "oc_id", [o["id"] for o in ordenes])
            for o in ordenes:
                o["items"] = items.get(o["id"], [])
            return ordenes
        return jsonify(con_db(run))

    @app.route("/api/compras/ordenes", methods=["POST"])
    def compras_crear_orden():
        data = request.json or {}
        codigo = str(data.get("proyecto_codigo", "")).strip().upper()
        if not tiene_modulo(MODULO_OC) or not puede_ver_proyecto(codigo):
            return no_autorizado()
        try:
            pedido_id = data.get("pedido_id") or None
            partida_codigo = data.get("partida_codigo")
            items = _limpiar_items(data.get("items"), con_precio=True)
            iva_pct = _num(data.get("iva_pct", 13), "IVA")
            if iva_pct < 0 or iva_pct > 100:
                raise ValueError("IVA inválido")
            subtotal = sum((it["total"] for it in items), Decimal("0"))
            iva = (subtotal * iva_pct / 100).quantize(Decimal("0.01"))
            total = subtotal + iva
            if total <= 0:
                raise ValueError("La orden debe tener un monto mayor a 0")
            fecha_entrega = _fecha(data.get("fecha_entrega"))
            try:
                proveedor_id = int(data.get("proveedor_id") or 0)
            except (TypeError, ValueError):
                proveedor_id = 0
            auto = es_admin_principal()

            def run(cur):
                nonlocal partida_codigo
                if pedido_id:
                    p = _pedido(cur, int(pedido_id))
                    if not p or p["proyecto_codigo"] != codigo:
                        raise LookupError("Pedido no encontrado en este proyecto")
                    if p["estado"] != "aprobado":
                        raise ValueError(f"Solo se genera OC de pedidos aprobados (este está '{p['estado']}')")
                    partida_codigo = p["partida_codigo"]
                proy, partida_nombre = partida_de(codigo, partida_codigo)
                if proy is None:
                    raise LookupError("Proyecto no encontrado")
                if partida_nombre is None:
                    raise ValueError("Seleccione una partida válida del proyecto")
                cur.execute("SELECT id, activo FROM proveedores WHERE id = %s", (proveedor_id,))
                prov = cur.fetchone()
                if not prov or not prov["activo"]:
                    raise ValueError("Seleccione un proveedor activo del catálogo")
                cur.execute("""
                    INSERT INTO ordenes_compra (proyecto_codigo, partida_codigo, partida_nombre, proveedor_id,
                        pedido_id, fecha_entrega, condiciones_pago, lugar_entrega, notas,
                        subtotal, iva_pct, iva, total, estado, creado_por, aprobado_por, aprobado_en)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s, CASE WHEN %s THEN NOW() END)
                    RETURNING id, fecha
                """, (codigo, str(partida_codigo), partida_nombre, proveedor_id, pedido_id, fecha_entrega,
                      str(data.get("condiciones_pago", "")).strip()[:100],
                      str(data.get("lugar_entrega", "")).strip(),
                      str(data.get("notas", "")).strip(),
                      subtotal, iva_pct, iva, total,
                      "por_aprobar_fin" if auto else "pendiente", usuario_actual(),
                      usuario_actual() if auto else None, auto))
                row = cur.fetchone()
                numero = f"OC-{row['fecha'].year}-{row['id']:04d}"
                cur.execute("UPDATE ordenes_compra SET numero=%s WHERE id=%s", (numero, row["id"]))
                for it in items:
                    cur.execute("""INSERT INTO oc_items (oc_id, descripcion, unidad, cantidad, precio_unitario, total)
                                   VALUES (%s,%s,%s,%s,%s,%s)""",
                                (row["id"], it["descripcion"], it["unidad"], it["cantidad"],
                                 it["precio_unitario"], it["total"]))
                if pedido_id:
                    cur.execute("UPDATE pedidos_material SET estado='en_oc' WHERE id=%s", (int(pedido_id),))
                return {"id": row["id"], "numero": numero, "estado": "por_aprobar_fin" if auto else "pendiente",
                        "total": float(total)}
            return jsonify({"ok": True, **con_db(run)})
        except LookupError as e:
            return error(str(e), 404)
        except ValueError as e:
            return error(str(e))
        except Exception as e:
            print(f"[COMPRAS] Error OC: {e}")
            return error(str(e), 500)

    def _orden(cur, oc_id):
        cur.execute("SELECT * FROM ordenes_compra WHERE id = %s FOR UPDATE", (oc_id,))
        return cur.fetchone()

    def _liberar_pedido(cur, oc):
        """Si la OC se cae (rechazada/anulada), el pedido vuelve a 'aprobado' para otra OC."""
        if oc["pedido_id"]:
            cur.execute("""SELECT COUNT(*) AS n FROM ordenes_compra WHERE pedido_id=%s AND id<>%s
                           AND estado = ANY(%s)""", (oc["pedido_id"], oc["id"], list(OC_ACTIVAS)))
            if cur.fetchone()["n"] == 0:
                cur.execute("UPDATE pedidos_material SET estado='aprobado' WHERE id=%s AND estado='en_oc'",
                            (oc["pedido_id"],))

    def _accion_orden(oc_id, validar, aplicar):
        try:
            def run(cur):
                oc = _orden(cur, oc_id)
                if not oc or not puede_ver_proyecto(oc["proyecto_codigo"]):
                    raise LookupError("Orden no encontrada")
                validar(oc)
                return aplicar(cur, oc)
            return jsonify({"ok": True, **(con_db(run) or {})})
        except PermissionError as e:
            return no_autorizado(str(e) or "No autorizado")
        except LookupError as e:
            return error(str(e), 404)
        except ValueError as e:
            return error(str(e), 409)

    @app.route("/api/compras/ordenes/<int:oc_id>/revisar", methods=["POST"])
    def compras_revisar_orden(oc_id):
        """Dos aprobaciones: admin principal (pendiente → por_aprobar_fin) y luego
        administrador financiero (por_aprobar_fin → aprobada), personas distintas.
        Cualquiera de los dos puede rechazar en su paso, con motivo."""
        data = request.json or {}
        accion = data.get("accion")
        motivo = str(data.get("motivo", "")).strip()
        if accion not in ("aprobar", "rechazar"):
            return error("Acción inválida")
        if accion == "rechazar" and not motivo:
            return error("Indique el motivo del rechazo")
        if not (es_admin_principal() or tiene_modulo(MODULO_FIN)):
            return no_autorizado()

        def validar(oc):
            if oc["estado"] == "pendiente":
                if not es_admin_principal():
                    raise PermissionError("Primero la aprueba el administrador principal")
            elif oc["estado"] == "por_aprobar_fin":
                if not tiene_modulo(MODULO_FIN):
                    raise PermissionError("Esta orden espera la aprobación del administrador financiero")
                if accion == "aprobar" and oc["aprobado_por"] == usuario_actual():
                    raise PermissionError("La aprobación financiera la tiene que dar otra persona")
            else:
                raise ValueError(f"La orden ya está '{oc['estado']}'")

        def aplicar(cur, oc):
            if accion == "rechazar":
                cur.execute("UPDATE ordenes_compra SET estado='rechazada', motivo=%s, rechazado_por=%s WHERE id=%s",
                            (motivo, usuario_actual(), oc_id))
                _liberar_pedido(cur, oc)
                return {"estado": "rechazada"}
            if oc["estado"] == "pendiente":
                cur.execute("""UPDATE ordenes_compra SET estado='por_aprobar_fin', aprobado_por=%s, aprobado_en=NOW()
                               WHERE id=%s""", (usuario_actual(), oc_id))
                return {"estado": "por_aprobar_fin"}
            cur.execute("""UPDATE ordenes_compra SET estado='aprobada', aprobado_fin_por=%s, aprobado_fin_en=NOW()
                           WHERE id=%s""", (usuario_actual(), oc_id))
            return {"estado": "aprobada"}
        return _accion_orden(oc_id, validar, aplicar)

    @app.route("/api/compras/ordenes/<int:oc_id>/recibir", methods=["POST"])
    def compras_recibir_orden(oc_id):
        """Marca el material como recibido. No crea gasto: se registra a mano en Gastos."""
        if not (tiene_modulo(MODULO_OC) or tiene_modulo(MODULO_PEDIDOS)):
            return no_autorizado()
        nota = str((request.json or {}).get("nota", "")).strip()

        def validar(oc):
            if oc["estado"] != "aprobada":
                raise ValueError("Solo se reciben órdenes aprobadas")

        def aplicar(cur, oc):
            cur.execute("""UPDATE ordenes_compra SET estado='recibida', recibido_por=%s, recibido_en=NOW(),
                           nota_recepcion=%s WHERE id=%s""", (usuario_actual(), nota or None, oc_id))
            if oc["pedido_id"]:
                cur.execute("UPDATE pedidos_material SET estado='recibido' WHERE id=%s", (oc["pedido_id"],))
            return {"estado": "recibida"}
        return _accion_orden(oc_id, validar, aplicar)

    @app.route("/api/compras/ordenes/<int:oc_id>/anular", methods=["POST"])
    def compras_anular_orden(oc_id):
        if not es_admin_principal():
            return no_autorizado("Solo el administrador principal anula órdenes de compra")
        motivo = str((request.json or {}).get("motivo", "")).strip()
        if not motivo:
            return error("Indique el motivo de la anulación")

        def validar(oc):
            if oc["estado"] not in ("pendiente", "por_aprobar_fin", "aprobada"):
                raise ValueError(f"No se puede anular una orden '{oc['estado']}'")

        def aplicar(cur, oc):
            cur.execute("UPDATE ordenes_compra SET estado='anulada', motivo=%s WHERE id=%s", (motivo, oc_id))
            _liberar_pedido(cur, oc)
            return {"estado": "anulada"}
        return _accion_orden(oc_id, validar, aplicar)

    # ── Resumen por partida: presupuesto vs comprometido en OC ──
    @app.route("/api/compras/resumen/<codigo>", methods=["GET"])
    def compras_resumen(codigo):
        codigo = codigo.upper()
        if not tiene_compras() or not puede_ver_proyecto(codigo):
            return no_autorizado()
        proy = get_proyectos().get(codigo)
        if not proy:
            return error("Proyecto no encontrado", 404)

        def run(cur):
            cur.execute("""
                SELECT partida_codigo,
                       SUM(total) FILTER (WHERE estado = 'aprobada') AS por_recibir,
                       SUM(total) FILTER (WHERE estado = 'recibida') AS recibido,
                       SUM(total) FILTER (WHERE estado IN ('pendiente','por_aprobar_fin')) AS por_aprobar
                FROM ordenes_compra WHERE proyecto_codigo = %s GROUP BY partida_codigo
            """, (codigo,))
            oc = {r["partida_codigo"]: r for r in cur.fetchall()}
            cur.execute("""SELECT COUNT(*) FILTER (WHERE estado='pendiente') AS pedidos_pendientes,
                                  COUNT(*) FILTER (WHERE estado='aprobado') AS pedidos_sin_oc
                           FROM pedidos_material WHERE proyecto_codigo=%s""", (codigo,))
            cont = _json(cur.fetchone())
            cur.execute("""SELECT COUNT(*) FILTER (WHERE estado='pendiente') AS n,
                                  COUNT(*) FILTER (WHERE estado='por_aprobar_fin') AS fin
                           FROM ordenes_compra WHERE proyecto_codigo=%s""", (codigo,))
            r = cur.fetchone()
            cont["ordenes_por_aprobar"] = r["n"]
            cont["ordenes_por_aprobar_fin"] = r["fin"]
            return oc, cont
        oc, cont = con_db(run)
        partidas = []
        for pc, nombre, presup, *_ in proy["partidas"]:
            r = oc.get(str(pc)) or {}
            f = lambda k: float(r.get(k) or 0)
            partidas.append({"codigo": pc, "nombre": nombre, "presupuesto": float(presup or 0),
                             "por_aprobar": f("por_aprobar"), "por_recibir": f("por_recibir"),
                             "recibido": f("recibido"),
                             "comprometido": f("por_recibir") + f("recibido")})
        return jsonify({"partidas": partidas, **cont})

    # ── PDF de la orden de compra ───────────────────────────────
    @app.route("/api/compras/ordenes/<int:oc_id>/pdf", methods=["GET"])
    def compras_pdf_orden(oc_id):
        if not tiene_compras():
            return no_autorizado()

        def run(cur):
            cur.execute("""SELECT oc.*, pr.nombre AS prov_nombre, pr.cedula AS prov_cedula,
                                  pr.contacto AS prov_contacto, pr.telefono AS prov_telefono, pr.email AS prov_email
                           FROM ordenes_compra oc JOIN proveedores pr ON pr.id = oc.proveedor_id
                           WHERE oc.id = %s""", (oc_id,))
            oc = cur.fetchone()
            if not oc:
                return None, []
            cur.execute("SELECT * FROM oc_items WHERE oc_id = %s ORDER BY id", (oc_id,))
            return oc, cur.fetchall()
        oc, items = con_db(run)
        if not oc or not puede_ver_proyecto(oc["proyecto_codigo"]):
            return error("Orden no encontrada", 404)
        proy = get_proyectos().get(oc["proyecto_codigo"], {})
        pdf = generar_pdf_oc(oc, items, proy.get("nombre", oc["proyecto_codigo"]))
        return send_file(pdf, mimetype="application/pdf", as_attachment=False,
                         download_name=f"{oc['numero']}.pdf")


def _colones(n):
    """Mismo formato que los informes PDF (Helvetica no trae el símbolo ₡): C/1.234.567,50"""
    txt = f"{float(n or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return "C/" + (txt[:-3] if txt.endswith(",00") else txt)


def generar_pdf_oc(oc, items, proyecto_nombre, empresa=None):
    import os
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

    empresa = empresa or os.environ.get("EMPRESA_NOMBRE") or os.environ.get(
        "SENDGRID_FROM_NAME", "Vargas Ulloa Maquinaria S.A.")
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, leftMargin=1.8 * cm, rightMargin=1.8 * cm,
                            topMargin=1.5 * cm, bottomMargin=1.5 * cm,
                            title=oc["numero"] or "Orden de compra")
    ss = getSampleStyleSheet()
    normal = ParagraphStyle("n", parent=ss["Normal"], fontSize=9, leading=12)
    small = ParagraphStyle("s", parent=normal, fontSize=8, textColor=colors.HexColor("#555555"))
    titulo = ParagraphStyle("t", parent=ss["Title"], fontSize=16, alignment=0, spaceAfter=2)
    marca = colors.HexColor("#E8A020")
    oscuro = colors.HexColor("#2E2E2E")

    def esc(s):
        return (str(s or "")).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def fmtf(d):
        return d.strftime("%d/%m/%Y") if d else "—"

    estado = {"pendiente": "PENDIENTE DE APROBACIÓN", "por_aprobar_fin": "PENDIENTE DE APROBACIÓN FINANCIERA",
              "aprobada": "APROBADA", "recibida": "RECIBIDA",
              "rechazada": "RECHAZADA", "anulada": "ANULADA"}.get(oc["estado"], oc["estado"].upper())
    story = [
        Table([[Paragraph(f"<b>{esc(empresa)}</b>", ParagraphStyle("e", parent=normal, fontSize=12)),
                Paragraph(f"<b>ORDEN DE COMPRA</b><br/>{esc(oc['numero'])}",
                          ParagraphStyle("r", parent=normal, fontSize=12, alignment=2, leading=15))]],
              colWidths=[10 * cm, 8 * cm],
              style=[("LINEBELOW", (0, 0), (-1, 0), 2, marca), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]),
        Spacer(1, 10),
    ]
    info = [
        [Paragraph("<b>Proveedor</b>", normal), Paragraph("<b>Datos de la orden</b>", normal)],
        [Paragraph("<br/>".join(x for x in [
            f"<b>{esc(oc['prov_nombre'])}</b>",
            f"Cédula: {esc(oc['prov_cedula'])}" if oc["prov_cedula"] else "",
            f"Contacto: {esc(oc['prov_contacto'])}" if oc["prov_contacto"] else "",
            f"Tel: {esc(oc['prov_telefono'])}" if oc["prov_telefono"] else "",
            esc(oc["prov_email"]) if oc["prov_email"] else ""] if x), normal),
         Paragraph("<br/>".join(x for x in [
             f"Fecha: {fmtf(oc['fecha'])}",
             f"Proyecto: {esc(proyecto_nombre)} ({esc(oc['proyecto_codigo'])})",
             f"Partida: {esc(oc['partida_codigo'])} — {esc(oc['partida_nombre'])}",
             f"Entrega: {fmtf(oc['fecha_entrega'])}",
             f"Lugar de entrega: {esc(oc['lugar_entrega'])}" if oc["lugar_entrega"] else "",
             f"Condiciones de pago: {esc(oc['condiciones_pago'])}" if oc["condiciones_pago"] else "",
             f"Estado: <b>{estado}</b>"] if x), normal)],
    ]
    story.append(Table(info, colWidths=[9 * cm, 9 * cm], style=[
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F5F5F5")),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
        ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    story.append(Spacer(1, 12))

    filas = [["#", "Descripción", "Unidad", "Cantidad", "Precio unit.", "Total"]]
    for i, it in enumerate(items, 1):
        filas.append([str(i), Paragraph(esc(it["descripcion"]), normal), esc(it["unidad"]),
                      f"{float(it['cantidad']):g}", _colones(it["precio_unitario"]), _colones(it["total"])])
    n = len(filas)
    filas += [["", "", "", "", "Subtotal", _colones(oc["subtotal"])],
              ["", "", "", "", f"IVA {float(oc['iva_pct']):g}%", _colones(oc["iva"])],
              ["", "", "", "", "TOTAL", _colones(oc["total"])]]
    story.append(Table(filas, colWidths=[0.8 * cm, 7.6 * cm, 1.8 * cm, 2 * cm, 2.9 * cm, 2.9 * cm],
                       repeatRows=1, style=[
        ("BACKGROUND", (0, 0), (-1, 0), oscuro), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 9), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (3, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, n - 1), 0.4, colors.HexColor("#CCCCCC")),
        ("FONTNAME", (4, n), (-1, -1), "Helvetica-Bold"),
        ("LINEABOVE", (4, n + 2), (-1, n + 2), 1.2, marca)]))
    if oc["notas"]:
        story += [Spacer(1, 12), Paragraph(f"<b>Notas:</b> {esc(oc['notas'])}", normal)]
    story += [Spacer(1, 40), Table([["", "", ""], ["Elaborado por: " + esc(oc["creado_por"]),
                                                   "Aprobado por: " + esc(oc["aprobado_por"] or ""),
                                                   "Aprob. financiera: " + esc(oc["aprobado_fin_por"] or "")]],
                                   colWidths=[6 * cm, 6 * cm, 6 * cm], style=[
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black), ("LINEABOVE", (1, 1), (1, 1), 0.6, colors.black),
        ("LINEABOVE", (2, 1), (2, 1), 0.6, colors.black),
        ("FONTSIZE", (0, 0), (-1, -1), 9), ("LEFTPADDING", (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12)])]
    story += [Spacer(1, 16), Paragraph("Favor indicar el número de orden de compra en la factura.", small)]
    doc.build(story)
    buf.seek(0)
    return buf
