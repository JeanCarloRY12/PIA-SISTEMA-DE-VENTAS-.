#!/usr/bin/env python3
# ventas_tienda.py
# Sistema de ventas con SQLite, historial y exportación a Excel
# Descuento del 30% en la primera compra
# Requisitos: pip install openpyxl

import sqlite3
from datetime import datetime
import openpyxl
from openpyxl.utils import get_column_letter


# =====================================
# CLASE DB: manejo de la base de datos
# =====================================
class DB:
    def __init__(self, db_file="tienda.db"):
        self.db_file = db_file
        self.crear_tablas()
        self.probar_conexion()

    def conectar(self):
        return sqlite3.connect(self.db_file)

    def probar_conexion(self):
        try:
            conn = self.conectar()
            print("Conexión con SQLite establecida correctamente.")
            conn.close()
        except Exception as e:
            print("Error al conectar con SQLite:", e)

    def crear_tablas(self):
        conn = self.conectar()
        c = conn.cursor()

        c.execute("""
        CREATE TABLE IF NOT EXISTS clientes(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT,
            email TEXT UNIQUE
        )
        """)

        c.execute("""
        CREATE TABLE IF NOT EXISTS productos(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT UNIQUE,
            nombre TEXT,
            categoria TEXT,
            precio REAL,
            stock INTEGER
        )
        """)

        c.execute("""
        CREATE TABLE IF NOT EXISTS ventas(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER,
            fecha TEXT,
            total REAL,
            descuento REAL,
            total_final REAL
        )
        """)

        c.execute("""
        CREATE TABLE IF NOT EXISTS venta_items(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            venta_id INTEGER,
            producto_id INTEGER,
            cantidad INTEGER,
            subtotal REAL
        )
        """)

        conn.commit()
        conn.close()

    def obtener_ventas_completas(self):
        conn = self.conectar()
        c = conn.cursor()

        c.execute("""
            SELECT v.id, v.fecha, c.nombre, c.email, v.total, v.descuento, v.total_final
            FROM ventas v
            JOIN clientes c ON v.cliente_id = c.id
            ORDER BY v.fecha DESC
        """)
        ventas = c.fetchall()

        data = []
        for venta in ventas:
            venta_id = venta[0]
            c.execute("""
                SELECT p.codigo, p.nombre, vi.cantidad, vi.subtotal
                FROM venta_items vi
                JOIN productos p ON vi.producto_id = p.id
                WHERE vi.venta_id = ?
            """, (venta_id,))
            items = c.fetchall()
            data.append((venta, items))

        conn.close()
        return data


# =====================================
# CLASE SistemaVentas
# =====================================
class SistemaVentas:
    def __init__(self, db):
        self.db = db
        self.cargar_productos_ejemplo()

    def cargar_productos_ejemplo(self):
        conn = self.db.conectar()
        c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM productos")
        if c.fetchone()[0] == 0:
            ejemplo = [
                ("CAM001", "Playera básica", "Playeras", 199.0, 20),
                ("PAN001", "Pantalón jean", "Pantalones", 599.0, 10),
                ("GOR001", "Gorra negra", "Accesorios", 149.0, 15)
            ]
            for codigo, nombre, cat, precio, stock in ejemplo:
                c.execute("INSERT INTO productos(codigo,nombre,categoria,precio,stock) VALUES (?,?,?,?,?)",
                          (codigo, nombre, cat, precio, stock))
            conn.commit()
            print("Productos de ejemplo cargados.")
        conn.close()

    def mostrar_catalogo(self):
        conn = self.db.conectar()
        c = conn.cursor()
        c.execute("SELECT id,codigo,nombre,categoria,precio,stock FROM productos")
        productos = c.fetchall()
        conn.close()

        if not productos:
            print("No hay productos registrados.")
        else:
            print("\n--- CATÁLOGO ---")
            print("ID | Código | Nombre | Categoría | Precio | Stock")
            print("-" * 65)
            for p in productos:
                print(f"{p[0]:<2} | {p[1]:<6} | {p[2]:<20} | {p[3]:<12} | ${p[4]:<6.2f} | {p[5]}")

    def registrar_venta(self):
        conn = self.db.conectar()
        c = conn.cursor()

        email = input("\nCorreo del cliente: ").strip()
        c.execute("SELECT id FROM clientes WHERE email = ?", (email,))
        row = c.fetchone()

        if not row:
            nombre = input("Nombre del cliente: ").strip()
            c.execute("INSERT INTO clientes(nombre,email) VALUES (?,?)", (nombre, email))
            conn.commit()
            cliente_id = c.lastrowid
            primera = True
            print("Cliente nuevo registrado.")
        else:
            cliente_id = row[0]
            primera = False
            print("Cliente existente.")

        carrito = []
        while True:
            self.mostrar_catalogo()
            pid = input("\nID del producto (0 para terminar): ").strip()
            if pid == "0":
                break

            try:
                cantidad = int(input("Cantidad: "))
            except ValueError:
                print("Cantidad inválida.")
                continue

            c.execute("SELECT precio,stock FROM productos WHERE id = ?", (pid,))
            prod = c.fetchone()
            if not prod:
                print("ID inválido.")
                continue

            precio, stock = prod
            if cantidad > stock:
                print("Stock insuficiente.")
                continue

            subtotal = cantidad * precio
            carrito.append((pid, cantidad, subtotal))
            c.execute("UPDATE productos SET stock = stock - ? WHERE id = ?", (cantidad, pid))
            conn.commit()
            print(f"{cantidad} unidades añadidas al carrito.")

        if not carrito:
            print("Venta cancelada (sin productos).")
            conn.close()
            return

        total = sum(item[2] for item in carrito)
        descuento = total * 0.30 if primera else 0.0
        total_final = total - descuento
        fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        c.execute("INSERT INTO ventas(cliente_id,fecha,total,descuento,total_final) VALUES (?,?,?,?,?)",
                  (cliente_id, fecha, total, descuento, total_final))
        conn.commit()
        venta_id = c.lastrowid

        for pid, cantidad, sub in carrito:
            c.execute("INSERT INTO venta_items(venta_id,producto_id,cantidad,subtotal) VALUES (?,?,?,?)",
                      (venta_id, pid, cantidad, sub))
        conn.commit()
        conn.close()

        print(f"\nVenta registrada con ID {venta_id}")
        print(f"Total: ${total:.2f} | Descuento: ${descuento:.2f} | Total final: ${total_final:.2f}")

    def mostrar_historial(self):
        data = self.db.obtener_ventas_completas()
        if not data:
            print("\nNo hay ventas registradas todavía.")
            return

        print("\n=== HISTORIAL DE VENTAS ===")
        for venta, items in data:
            venta_id, fecha, cliente, email, total, desc, final = venta
            print(f"\nVenta #{venta_id} - {fecha}")
            print(f"Cliente: {cliente} ({email})")
            print(f"Total: ${total:.2f} | Descuento: ${desc:.2f} | Total Final: ${final:.2f}")
            print("Productos:")
            for i in items:
                print(f"  - {i[1]} ({i[0]}) x{i[2]}  Subtotal: ${i[3]:.2f}")
            print("-" * 60)

    def exportar_excel(self, filename="Reporte_Ventas.xlsx"):
        print("\nGenerando reporte Excel...")
        data = self.db.obtener_ventas_completas()
        if not data:
            print("No hay ventas registradas.")
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ventas"

        headers = ["Venta ID", "Fecha", "Cliente", "Email", "Total", "Descuento", "Total Final", "Productos"]
        ws.append(headers)

        for venta, items in data:
            venta_id, fecha, cliente, email, total, desc, final = venta
            productos_txt = "; ".join([f"{i[0]} - {i[1]} x{i[2]}" for i in items])
            ws.append([venta_id, fecha, cliente, email, total, desc, final, productos_txt])

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max_len + 3, 50)

        wb.save(filename)
        print(f"Archivo '{filename}' generado correctamente.")

    def menu(self):
        while True:
            print("\n=== MENÚ PRINCIPAL ===")
            print("1) Ver catálogo")
            print("2) Registrar venta")
            print("3) Ver historial de ventas")
            print("4) Exportar ventas a Excel")
            print("5) Salir")

            opcion = input("Opción: ").strip()
            if opcion == "1":
                self.mostrar_catalogo()
            elif opcion == "2":
                self.registrar_venta()
            elif opcion == "3":
                self.mostrar_historial()
            elif opcion == "4":
                self.exportar_excel()
            elif opcion == "5":
                print("Saliendo del sistema...")
                break
            else:
                print("Opción inválida.")


# =====================================
# MAIN
# =====================================
if __name__ == "__main__":
    db = DB("tienda.db")
    sistema = SistemaVentas(db)
    sistema.menu()
