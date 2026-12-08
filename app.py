import os
import sqlite3
from datetime import datetime
from flask import Flask, jsonify, render_template_string, request, send_from_directory
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "clave-local-prueba")
DB_PATH = os.environ.get("DB_PATH", "datos.db")
EXCEL_DIR = os.environ.get("EXCEL_DIR", "reportes_excel")

os.makedirs(EXCEL_DIR, exist_ok=True)


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS registros (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                titulo TEXT NOT NULL,
                estado TEXT NOT NULL DEFAULT 'En línea',
                fecha_creacion TEXT NOT NULL
            )
            """
        )
        count = conn.execute("SELECT COUNT(*) AS total FROM registros").fetchone()["total"]
        if count == 0:
            ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn.executemany(
                "INSERT INTO registros (titulo, estado, fecha_creacion) VALUES (?, ?, ?)",
                [
                    ("Servicio API REST", "En línea", ahora),
                    ("Base de datos SQLite", "Conectada", ahora),
                    ("Demo en la nube", "Pendiente de URL", ahora),
                ],
            )
        conn.commit()


def generar_excel_registro(registro):
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    nombre_archivo = f"registro_{registro['id']}_{stamp}.xlsx"
    ruta_completa = os.path.join(EXCEL_DIR, nombre_archivo)

    wb = Workbook()
    ws = wb.active
    ws.title = "Registro Completo"

    encabezados = ["ID", "Título", "Estado", "Fecha de creación"]
    ws.append(encabezados)

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for col in range(1, len(encabezados) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font

    ws.append([
        registro["id"],
        registro["titulo"],
        registro["estado"],
        registro["fecha_creacion"],
    ])

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 22

    wb.save(ruta_completa)
    return nombre_archivo


HTML_PAGE = """
<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Demo Cloud - Excel por Registro</title>
  <style>
    body { font-family: Arial, sans-serif; max-width: 760px; margin: 40px auto; padding: 0 16px; background: #f5f7fa; color: #1f2937; }
    .card { background: #fff; border-radius: 10px; padding: 20px; box-shadow: 0 2px 8px rgba(0,0,0,0.08); margin-bottom: 16px; }
    h1 { margin-top: 0; font-size: 1.5rem; }
    .alert { background: #dcfce7; border: 1px solid #86efac; color: #166534; padding: 12px 14px; border-radius: 8px; margin-bottom: 16px; display: none; }
    form { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 16px; }
    input, select, button { padding: 8px 12px; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.95rem; }
    input { flex: 1; min-width: 200px; }
    button { background: #2563eb; color: #fff; border: none; cursor: pointer; }
    button:hover { background: #1d4ed8; }
    .btn-delete { background: #dc2626; }
    .btn-delete:hover { background: #b91c1c; }
    ul { list-style: none; padding: 0; margin: 0; }
    li { display: flex; justify-content: space-between; align-items: center; padding: 10px 0; border-bottom: 1px solid #e2e8f0; gap: 10px; }
    .badge { background: #e0f2fe; color: #0369a1; padding: 3px 10px; border-radius: 999px; font-size: 0.85rem; }
    .meta { font-size: 0.8rem; color: #64748b; display: block; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Aplicación Cloud — Excel al Momento</h1>
    <p>Cada registro que agregues se guarda en SQLite y genera su archivo <code>.xlsx</code> en <code>reportes_excel/</code>.</p>

    <div class="alert" id="alertaExcel"></div>

    <form id="itemForm">
      <input id="titulo" type="text" placeholder="Nuevo servicio o registro..." required />
      <select id="estado">
        <option value="En línea">En línea</option>
        <option value="En prueba">En prueba</option>
        <option value="Listo">Listo</option>
      </select>
      <button type="submit">Agregar</button>
    </form>

    <ul id="lista"></ul>
  </div>

  <script>
    function renderLista(items) {
      const ul = document.getElementById("lista");
      ul.innerHTML = "";
      items.forEach(item => {
        const li = document.createElement("li");
        li.innerHTML = `
          <div>
            <strong>#${item.id}</strong> ${item.titulo}
            <span class="meta">${item.fecha_creacion}</span>
          </div>
          <div style="display:flex; gap:8px; align-items:center;">
            <span class="badge">${item.estado}</span>
            <button type="button" class="btn-delete" onclick="borrarItem(${item.id})">Borrar</button>
          </div>
        `;
        ul.appendChild(li);
      });
    }

    async function cargarItems() {
      const res = await fetch("/api/items");
      const data = await res.json();
      renderLista(data);
    }

    async function borrarItem(id) {
      await fetch(`/api/items/${id}`, { method: "DELETE" });
      cargarItems();
    }

    document.getElementById("itemForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      const titulo = document.getElementById("titulo").value.trim();
      const estado = document.getElementById("estado").value;
      if (!titulo) return;

      const res = await fetch("/api/items", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ titulo, estado })
      });
      const result = await res.json();

      if (result.excel_generado) {
        const alerta = document.getElementById("alertaExcel");
        alerta.style.display = "block";
        alerta.innerHTML = `Guardado y exportado: <strong>${result.excel_generado}</strong> — <a href="/descargar/${result.excel_generado}" target="_blank">Descargar .xlsx</a>`;
      }

      document.getElementById("titulo").value = "";
      cargarItems();
    });

    cargarItems();
  </script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(HTML_PAGE)


@app.route("/descargar/<path:filename>")
def descargar_excel(filename):
    return send_from_directory(EXCEL_DIR, filename, as_attachment=True)


@app.route("/api/items", methods=["GET"])
def get_items():
    with get_db() as conn:
        rows = conn.execute(
            "SELECT id, titulo, estado, fecha_creacion FROM registros ORDER BY id DESC"
        ).fetchall()
    return jsonify([dict(row) for row in rows]), 200


@app.route("/api/items", methods=["POST"])
def create_item():
    payload = request.get_json(silent=True) or {}
    titulo = (payload.get("titulo") or "").strip()
    estado = (payload.get("estado") or "En línea").strip()
    if not titulo:
        return jsonify({"error": "El campo 'titulo' es obligatorio"}), 400

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with get_db() as conn:
        cur = conn.execute(
            "INSERT INTO registros (titulo, estado, fecha_creacion) VALUES (?, ?, ?)",
            (titulo, estado, ahora),
        )
        conn.commit()
        new_id = cur.lastrowid

    registro_nuevo = {
        "id": new_id,
        "titulo": titulo,
        "estado": estado,
        "fecha_creacion": ahora,
    }
    archivo_excel = generar_excel_registro(registro_nuevo)

    return jsonify({
        **registro_nuevo,
        "excel_generado": archivo_excel,
    }), 201


@app.route("/api/items/<int:item_id>", methods=["DELETE"])
def delete_item(item_id):
    with get_db() as conn:
        cur = conn.execute("DELETE FROM registros WHERE id = ?", (item_id,))
        conn.commit()
        if cur.rowcount == 0:
            return jsonify({"error": "Registro no encontrado"}), 404

    return jsonify({"deleted": True, "id": item_id}), 200


init_db()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)