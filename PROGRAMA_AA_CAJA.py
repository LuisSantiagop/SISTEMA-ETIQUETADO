import atexit
import json  # <-- AGREGAR ESTO
import tkinter as tk
from tkinter import messagebox, ttk
from PIL import Image, ImageTk
import pyautogui, time
import win32gui, win32con
import sys
import os
import csv
from datetime import datetime
import pandas as pd
import re
import threading
import sqlite3
from fuzzywuzzy import process
import shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib.pagesizes import letter, A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from reportlab.lib.colors import HexColor
from PIL import ImageGrab
import tempfile
import win32gui
import win32print
from pynput import keyboard
import pyautogui
import signal

# ---------- FUNCIONES PARA STD PACK PERSISTENTE ----------
def guardar_std_pack_persistente(std_pack, parte_fija):
    """Guarda el STD Pack de forma persistente para reusar"""
    try:
        config_path = recurso_absoluto("config_std_pack.json")
        config_data = {}
        
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config_data = json.load(f)
        
        config_data[parte_fija] = {
            'std_pack': std_pack,
            'fecha_actualizacion': datetime.now().isoformat()
        }
        
        with open(config_path, 'w', encoding='utf-8') as f:
            json.dump(config_data, f, indent=2)
            
        print(f"💾 STD Pack guardado para {parte_fija}: {std_pack}")
        return True
    except Exception as e:
        print(f"❌ Error guardando STD Pack: {e}")
        return False

def cargar_std_pack_persistente(parte_fija):
    """Carga el STD Pack guardado para una parte fija"""
    try:
        config_path = recurso_absoluto("config_std_pack.json")
        
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config_data = json.load(f)
            
            if parte_fija in config_data:
                return config_data[parte_fija]['std_pack']
        
        return 0
    except Exception as e:
        print(f"❌ Error cargando STD Pack: {e}")
        return 0

# ---------- CLASE SISTEMA AUDITEK DB (NUEVA) ----------
class SistemaAuditekDB:
    """Gestor único de toda la base de datos del sistema - SINGLETON"""
    _instancia = None
    
    def __new__(cls):
        if cls._instancia is None:
            cls._instancia = super().__new__(cls)
            cls._instancia._inicializado = False
        return cls._instancia
    
    def __init__(self):
        if not self._inicializado:
            self.db_path = recurso_absoluto(ARCHIVO_DB_PRINCIPAL)
            self.crear_esquema_completo()
            self.actualizar_estructura_tablas()
            self.migrar_datos_existentes()
            self._inicializado = True
            print("✅ SISTEMA DE BD INICIALIZADO (Singleton)")
    
    def crear_esquema_completo(self):
        """Crea TODAS las tablas necesarias para el sistema - VERSIÓN COMPLETA"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            print("🔧 CREANDO ESQUEMA COMPLETO DE BASE DE DATOS...")
            
            # ===== TABLA 1: PRODUCTOS =====
            print("📊 Creando tabla: productos")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS productos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo_cliente TEXT UNIQUE NOT NULL,
                    descripcion TEXT,
                    std_pack INTEGER,
                    fecha_creacion TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    activo BOOLEAN DEFAULT 1
                )
            ''')
            
            # ===== TABLA 2: ESCANEOS =====
            print("📊 Creando tabla: escaneos")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS escaneos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT NOT NULL,
                    parte_fija TEXT,
                    sesion_id INTEGER,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT 'operador',
                    valido BOOLEAN DEFAULT 1,
                    duplicado BOOLEAN DEFAULT 0,
                    scrap BOOLEAN DEFAULT 0
                )
            ''')
            
            # ===== TABLA 3: SESIONES_COMPLETADAS =====
            print("📊 Creando tabla: sesiones_completadas")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS sesiones_completadas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    parte_fija TEXT,
                    meta_codigos INTEGER,
                    total_escaneados INTEGER,
                    fecha_inicio TIMESTAMP,
                    fecha_fin TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    estado TEXT DEFAULT 'completada'
                )
            ''')
            
            # ===== TABLA 4: SCRAP =====
            print("📊 Creando tabla: scrap_registros")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS scrap_registros (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo_pieza TEXT NOT NULL,
                    motivo_scrap TEXT NOT NULL,
                    motivo_otro TEXT,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    observaciones TEXT
                )
            ''')
            
            # ===== TABLA 5: CONTADOR_CAJAS =====
            print("📊 Creando tabla: contador_cajas")
            cursor.execute('DROP TABLE IF EXISTS contador_cajas')
            
            cursor.execute('''
                CREATE TABLE contador_cajas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    numero_caja INTEGER NOT NULL,
                    codigo_identificador TEXT UNIQUE,
                    parte_fija TEXT,
                    total_escaneados INTEGER,
                    fecha_completado TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    sesion_id INTEGER,
                    activa BOOLEAN DEFAULT 1
                )
            ''')
            
            # ===== TABLA 6: CAJA_VIRTUAL (NUEVA) =====
            print("📊 Creando tabla: caja_virtual")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS caja_virtual (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    id_caja INTEGER NOT NULL,
                    codigo TEXT NOT NULL,
                    parte_fija TEXT,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT 'operador',
                    FOREIGN KEY (id_caja) REFERENCES contador_cajas(id)
                )
            ''')
            
            conn.commit()
            
            # ===== CREAR ÍNDICES =====
            print("🔧 Creando índices para búsquedas rápidas...")
            
            try:
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_productos_codigo ON productos(codigo_cliente)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_codigo ON escaneos(codigo)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_fecha ON escaneos(fecha_hora)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_parte ON escaneos(parte_fija)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_duplicado ON escaneos(duplicado)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_scrap_codigo ON scrap_registros(codigo_pieza)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_identificador ON contador_cajas(codigo_identificador)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_numero ON contador_cajas(numero_caja)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_activa ON contador_cajas(activa)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_caja_virtual_id_caja ON caja_virtual(id_caja)')
                cursor.execute('CREATE INDEX IF NOT EXISTS idx_caja_virtual_codigo ON caja_virtual(codigo)')
            except Exception as e:
                print(f"⚠️ Error creando índices: {e}")
            
            conn.commit()
            conn.close()
            print("✅ Base de datos completa creada con todas las tablas")
            
        except Exception as e:
            print(f"❌ Error crítico creando esquema: {e}")
            import traceback
            traceback.print_exc()

    def actualizar_estructura_tablas(self):
        """Actualiza la estructura de las tablas existentes si es necesario"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='contador_cajas'")
            if cursor.fetchone():
                cursor.execute("PRAGMA table_info(contador_cajas)")
                columnas = [col[1] for col in cursor.fetchall()]
                
                if 'codigo_identificador' not in columnas:
                    print("🔧 Actualizando tabla contador_cajas: agregando columna codigo_identificador...")
                    cursor.execute('''
                        ALTER TABLE contador_cajas 
                        ADD COLUMN codigo_identificador TEXT UNIQUE
                    ''')
                
                if 'activa' not in columnas:
                    print("🔧 Actualizando tabla contador_cajas: agregando columna activa...")
                    cursor.execute('''
                        ALTER TABLE contador_cajas 
                        ADD COLUMN activa BOOLEAN DEFAULT 1
                    ''')
                
                cursor.execute('''
                    UPDATE contador_cajas 
                    SET codigo_identificador = 'PAR' || printf('%04d', numero_caja) || '_' || strftime('%y%m%d', fecha_completado),
                        activa = 1
                    WHERE codigo_identificador IS NULL
                ''')
            
            conn.commit()
            conn.close()
            print("✅ Estructura de tablas actualizada")
            
        except Exception as e:
            print(f"❌ Error actualizando estructura: {e}")

    def guardar_codigo_en_caja_virtual(self, codigo, id_caja, parte_fija=None, usuario='operador'):
        """Guarda un código en la caja virtual con un ID específico"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                INSERT INTO caja_virtual (id_caja, codigo, parte_fija, usuario)
                VALUES (?, ?, ?, ?)
            ''', (id_caja, codigo, parte_fija, usuario))
            
            conn.commit()
            conn.close()
            print(f"📦 Código guardado en caja virtual #{id_caja}: {codigo}")
            return True
            
        except Exception as e:
            print(f"❌ Error guardando en caja virtual: {e}")
            return False
    
    def obtener_codigos_por_id_caja(self, id_caja):
        """Obtiene todos los códigos de una caja virtual específica"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, fecha_hora, usuario 
                FROM caja_virtual 
                WHERE id_caja = ? 
                ORDER BY fecha_hora
            ''', (id_caja,))
            
            codigos = cursor.fetchall()
            conn.close()
            return codigos
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos de caja virtual: {e}")
            return []
    
    def eliminar_caja_virtual(self, id_caja):
        """Elimina todos los códigos de una caja virtual"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM caja_virtual WHERE id_caja = ?', (id_caja,))
            total = cursor.fetchone()[0]
            
            cursor.execute('DELETE FROM caja_virtual WHERE id_caja = ?', (id_caja,))
            
            conn.commit()
            conn.close()
            
            print(f"🗑️ Eliminada caja virtual #{id_caja}: {total} códigos")
            return total
            
        except Exception as e:
            print(f"❌ Error eliminando caja virtual: {e}")
            return 0

    def verificar_codigo_completo(self, codigo):
        """
        Verificación COMPLETA de un código antes de guardarlo.
        Retorna un dict con toda la información necesaria.
        """
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT e.codigo, e.fecha_hora, e.duplicado, e.scrap, e.parte_fija, e.usuario,
                    c.activa as caja_activa
                FROM escaneos e
                LEFT JOIN contador_cajas c ON e.sesion_id = c.id
                WHERE e.codigo = ? 
                ORDER BY e.fecha_hora DESC
            ''', (codigo,))
            
            resultados = cursor.fetchall()
            conn.close()
            
            if resultados:
                resultados_activos = [r for r in resultados if r[6] != 0]
                
                if not resultados_activos:
                    return {
                        'existe': False,
                        'total_veces': 0,
                        'es_duplicado': False,
                        'es_scrap': False,
                        'mensaje': '✅ Código NUEVO - Anteriormente en caja eliminada'
                    }
                
                resultados = resultados_activos
                ultimo = resultados[0]
                total_veces = len(resultados)
                
                es_duplicado = total_veces > 0
                es_scrap = any(r[3] == 1 for r in resultados)
                
                return {
                    'existe': True,
                    'total_veces': total_veces,
                    'es_duplicado': es_duplicado,
                    'es_scrap': es_scrap,
                    'primer_escaneo': resultados[-1][1] if resultados else None,
                    'ultimo_escaneo': ultimo[1],
                    'parte_fija': ultimo[4],
                    'todos_registros': resultados,
                    'mensaje': self.generar_mensaje_duplicado(codigo, resultados, es_scrap)
                }
            
            return {
                'existe': False,
                'total_veces': 0,
                'es_duplicado': False,
                'es_scrap': False,
                'mensaje': '✅ Código NUEVO - No encontrado en base de datos'
            }
            
        except Exception as e:
            print(f"❌ Error verificando código completo: {e}")
            return {
                'existe': False,
                'error': str(e),
                'mensaje': 'Error al verificar en base de datos'
            }

    def generar_mensaje_duplicado(self, codigo, registros, es_scrap):
        """Genera mensaje descriptivo sobre el estado del código"""
        if es_scrap:
            return f"🚫 Código marcado como SCRAP - No puede ser escaneado"
        
        total = len(registros)
        
        if total == 1:
            primer = registros[0]
            fecha = primer[1]
            return f"⚠️ Códivo escaneado 1 vez anteriormente ({fecha})"
        
        primer = registros[-1]
        ultimo = registros[0]
        
        return f"""🚫 CÓDIGO DUPLICADO
Total de veces escaneado: {total} veces
Primera vez: {primer[1]}
Última vez: {ultimo[1]}"""
    
    def guardar_escaneo(self, codigo, parte_fija=None, usuario='operador', sesion_id=None, es_duplicado_sesion=False):
        """
        Guarda un escaneo en la BD con lógica clara.
        es_duplicado_sesion = True si ya fue escaneado en ESTA sesión actual
        """
        try:
            info = self.verificar_codigo_completo(codigo)
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            duplicado_bd = info['existe']
            
            cursor.execute('''
                INSERT INTO escaneos (codigo, parte_fija, usuario, sesion_id, duplicado, scrap)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (
                codigo, 
                parte_fija, 
                usuario, 
                sesion_id,
                1 if (duplicado_bd or es_duplicado_sesion) else 0,
                1 if info['es_scrap'] else 0
            ))
            
            escaneo_id = cursor.lastrowid
            conn.commit()
            conn.close()
            
            print(f"📝 Escaneo guardado - ID: {escaneo_id}, "
                f"Sesión ID: {sesion_id}, "
                f"Duplicado BD: {duplicado_bd}, "
                f"Duplicado Sesión: {es_duplicado_sesion}")
            
            return escaneo_id, duplicado_bd or es_duplicado_sesion
            
        except Exception as e:
            print(f"❌ Error guardando escaneo: {e}")
            return None, False
    
    def buscar_codigo_producto(self, codigo):
        """Busca un código en la tabla de productos"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo_cliente, std_pack 
                FROM productos 
                WHERE codigo_cliente = ? 
                LIMIT 1
            ''', (codigo,))
            
            resultado = cursor.fetchone()
            
            if not resultado:
                cursor.execute('''
                    SELECT codigo_cliente, std_pack 
                    FROM productos 
                    WHERE codigo_cliente LIKE ? 
                    LIMIT 1
                ''', (f'%{codigo}%',))
                resultado = cursor.fetchone()
            
            conn.close()
            
            if resultado:
                return {
                    'codigo': resultado[0],
                    'std_pack': resultado[1]
                }
            return None
            
        except Exception as e:
            print(f"❌ Error buscando producto: {e}")
            return None
    
    def obtener_estadisticas(self):
        """Obtiene estadísticas básicas"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            stats = {}
            
            cursor.execute('SELECT COUNT(*) FROM productos')
            stats['total_productos'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 0 AND scrap = 0')
            stats['total_escaneos'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 1')
            stats['total_duplicados'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE scrap = 1')
            stats['total_scrap'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM sesiones_completadas')
            stats['total_sesiones'] = cursor.fetchone()[0]
            
            conn.close()
            return stats
            
        except Exception as e:
            print(f"❌ Error obteniendo estadísticas: {e}")
            return {}
    
    def eliminar_escaneo(self, codigo):
        """Elimina un escaneo de la BD"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE codigo = ?', (codigo,))
            total = cursor.fetchone()[0]
            
            cursor.execute('DELETE FROM escaneos WHERE codigo = ?', (codigo,))
            
            conn.commit()
            conn.close()
            
            print(f"🗑️ Eliminados {total} registros de: {codigo}")
            return total > 0
            
        except Exception as e:
            print(f"❌ Error eliminando escaneo: {e}")
            return False
    
    def migrar_datos_existentes(self):
        """MÉTODO SIMPLIFICADO - Solo productos por ahora"""
        try:
            print("🔍 Verificando si hay datos para migrar...")
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM escaneos')
            count = cursor.fetchone()[0]
            
            if count == 0:
                print("📦 Tabla productos vacía, intentando migrar...")
                self._migrar_productos_simple()
            else:
                print(f"✅ Ya hay {count} productos en la BD")
            
            conn.close()
            
        except Exception as e:
            print(f"⚠️ Error en migración: {e}")

    def _migrar_productos_simple(self):
        """Método interno para migrar productos - SOLO CSV"""
        try:
            archivo_csv = 'codigos_escaneados.csv'
            ruta_csv = recurso_absoluto(archivo_csv)
            
            if os.path.exists(ruta_csv):
                print(f"📁 Encontrado archivo CSV: {archivo_csv}")
                self._migrar_desde_csv(ruta_csv)
            else:
                print(f"📭 No se encontró: {archivo_csv}")
                print("⚠️ No se migrarán productos (archivo CSV no encontrado)")
                
        except Exception as e:
            print(f"❌ Error migrando desde CSV: {e}")

    def _migrar_desde_csv(self, ruta_csv):
        """Migra EXCLUSIVAMENTE desde codigos_escaneados.csv"""
        try:
            print(f"📊 Leyendo CSV: {ruta_csv}")
            
            df = pd.read_csv(ruta_csv)
            print(f"📊 Total filas en CSV: {len(df)}")
            print(f"📋 Columnas disponibles: {list(df.columns)}")
            
            if len(df) == 0:
                print("⚠️ CSV está vacío, no hay datos para migrar")
                return
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            columna_codigo = self._detectar_columna_codigo_csv(df)
            
            if not columna_codigo:
                print("❌ No se pudo detectar columna de códigos en CSV")
                conn.close()
                return
            
            print(f"🎯 Usando columna: '{columna_codigo}' para códigos")
            
            migrados = 0
            print("\n📥 Migrando códigos desde CSV...")
            
            for index, fila in df.iterrows():
                codigo = str(fila[columna_codigo]).strip()
                
                if not self._es_codigo_valido_csv(codigo):
                    continue
                
                try:
                    cursor.execute('''
                        INSERT OR IGNORE INTO escaneos (codigo)
                        VALUES (?)
                    ''', (codigo,))
                    
                    migrados += 1
                    
                    if migrados <= 5:
                        print(f"   ✅ Migrado: {codigo}")
                        
                except Exception as e:
                    pass
            
            conn.commit()
            conn.close()
            
            print(f"\n🎉 MIGRACIÓN CSV COMPLETADA")
            print(f"📊 Total códigos migrados: {migrados}")
            
            self._verificar_migracion_csv()
            
        except Exception as e:
            print(f"❌ ERROR en migración CSV: {e}")
            import traceback
            traceback.print_exc()

    def _detectar_columna_codigo_csv(self, df):
        """Detecta la columna que contiene códigos en CSV"""
        posibles_nombres = [
            'codigo', 'código', 'Codigo', 'Código', 'CODIGO',
            'codigo_cliente', 'Código Cliente', 'codigo_cliente',
            'SKU', 'Producto', 'producto', 'Item', 'item',
            'CódigoProducto', 'CodigoProducto', 'codigo_producto'
        ]
        
        for col in df.columns:
            col_lower = str(col).lower().strip()
            for posible in posibles_nombres:
                if posible.lower() == col_lower:
                    return col
                if posible.lower() in col_lower:
                    return col
        
        for col in df.columns:
            if 'codigo' in str(col).lower():
                return col
        
        for col in df.columns:
            if 'código' in str(col).lower():
                return col
        
        if len(df.columns) > 0:
            print(f"⚠️ No se detectó columna de códigos, usando primera columna: '{df.columns[0]}'")
            return df.columns[0]
        
        return None

    def _es_codigo_valido_csv(self, codigo):
        """Valida si un código es válido para migrar desde CSV"""
        if pd.isna(codigo):
            return False
        
        codigo_str = str(codigo).strip()
        
        if len(codigo_str) < 2:
            return False
        
        invalidos = ['nan', 'null', 'none', '', 'na', '#n/a', '#ref!', '-', 
                    'sin codigo', 'sin código', 'ninguno', 'null', 'undefined']
        
        if codigo_str.lower() in invalidos:
            return False
        
        if codigo_str.isdigit() and len(codigo_str) < 5:
            return False
        
        return True

    def _verificar_migracion_csv(self):
        """Verifica la migración desde CSV"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM codigos')
            total = cursor.fetchone()[0]
            
            cursor.execute('SELECT codigo_cliente FROM codigos LIMIT 10')
            ejemplos = cursor.fetchall()
            
            print(f"\n📊 VERIFICACIÓN MIGRACIÓN CSV:")
            print(f"   Total productos en base de datos: {total}")
            
            if total > 0:
                print(f"   Primeros {min(10, total)} códigos migrados:")
                for i, (codigo,) in enumerate(ejemplos, 1):
                    print(f"   {i}. {codigo}")
            else:
                print("   ⚠️ No se migraron códigos")
            
            conn.close()
            
        except Exception as e:
            print(f"❌ Error en verificación: {e}")

class ParcialesManager:
    def __init__(self, root, app_bloqueo):
        self.root = root
        self.app_bloqueo = app_bloqueo
        self.ventana_parciales = None
        self.ventana_detalle = None
        self.lista_cajas = None  # ✅ Añadir esta línea
        self.entry_codigo_scan = None  # ✅ Añadir también
        
    def mostrar_parciales(self):
        """Muestra la ventana principal de Parciales"""
        if self.ventana_parciales and self.ventana_parciales.winfo_exists():
            self.ventana_parciales.lift()
            self.ventana_parciales.focus_force()
            return
            
        self.ventana_parciales = tk.Toplevel(self.root)
        self.ventana_parciales.title("📦 GESTIÓN DE PARCIALES")
        self.ventana_parciales.geometry("600x500+500+200")
        self.ventana_parciales.configure(bg='#f5f5f5')
        self.ventana_parciales.resizable(False, False)
        self.ventana_parciales.attributes("-topmost", True)
        
        self.ventana_parciales.protocol("WM_DELETE_WINDOW", self.cerrar_ventana_parciales)
        
        main_frame = tk.Frame(self.ventana_parciales, bg='#f5f5f5', padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)
        
        titulo = tk.Label(main_frame, text="📦 GESTIÓN DE PARCIALES", 
                         font=("Segoe UI", 16, "bold"),
                         bg='#f5f5f5', fg='#2c3e50')
        titulo.pack(pady=(0, 20))
        
        instrucciones = tk.Label(main_frame, 
                               text="1. Escanea un código para ver su parcial\n2. Selecciona una caja para ver detalles\n3. Puedes eliminar cajas completas",
                               font=("Segoe UI", 11),
                               bg='#f5f5f5', fg='#333333',
                               justify="left")
        instrucciones.pack(pady=(0, 20))
        
        scan_frame = tk.Frame(main_frame, bg='#f5f5f5')
        scan_frame.pack(fill='x', pady=(0, 15))
        
        tk.Label(scan_frame, text="Escanear código:", 
                font=("Segoe UI", 11, "bold"),
                bg='#f5f5f5', fg='#333333').pack(anchor='w')
        
        self.entry_codigo_scan = tk.Entry(scan_frame, 
                                        font=("Segoe UI", 12),
                                        width=40)
        self.entry_codigo_scan.pack(fill='x', pady=(5, 0))
        self.entry_codigo_scan.bind('<Return>', self.buscar_por_codigo)
        
        btn_scan = tk.Button(scan_frame, text="🔍 Buscar Parcial", 
                           command=self.buscar_por_codigo,
                           font=("Segoe UI", 11),
                           bg="#2196F3", fg="white",
                           padx=15, pady=5)
        btn_scan.pack(pady=(10, 0))
        
        separator = ttk.Separator(main_frame, orient='horizontal')
        separator.pack(fill='x', pady=15)
        
        cajas_frame = tk.Frame(main_frame, bg='#f5f5f5')
        cajas_frame.pack(fill='both', expand=True, pady=(0, 15))
        
        tk.Label(cajas_frame, text="📋 CAJAS ACTIVAS:", 
                font=("Segoe UI", 11, "bold"),
                bg='#f5f5f5', fg='#333333').pack(anchor='w', pady=(0, 10))
        
        lista_frame = tk.Frame(cajas_frame, bg='white', relief='solid', borderwidth=1)
        lista_frame.pack(fill='both', expand=True)
        
        self.lista_cajas = tk.Listbox(lista_frame, 
                                    font=("Segoe UI", 10),
                                    height=8)
        self.lista_cajas.pack(side='left', fill='both', expand=True)
        
        scrollbar = tk.Scrollbar(lista_frame)
        scrollbar.pack(side='right', fill='y')
        self.lista_cajas.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.lista_cajas.yview)
        
        btn_frame = tk.Frame(main_frame, bg='#f5f5f5')
        btn_frame.pack(fill='x')
        
        btn_ver = tk.Button(btn_frame, text="👁️ Ver Detalles", 
                          command=self.ver_detalle_caja,
                          font=("Segoe UI", 11),
                          bg="#4CAF50", fg="white",
                          padx=15, pady=5)
        btn_ver.pack(side='left', padx=(0, 10))
        
        btn_eliminar = tk.Button(btn_frame, text="🗑️ Eliminar Caja", 
                               command=self.solicitar_eliminar_caja,
                               font=("Segoe UI", 11),
                               bg="#f44336", fg="white",
                               padx=15, pady=5)
        btn_eliminar.pack(side='left', padx=(0, 10))
        
        btn_refrescar = tk.Button(btn_frame, text="🔄 Refrescar", 
                                command=self.cargar_cajas_activas,
                                font=("Segoe UI", 11),
                                bg="#FF9800", fg="white",
                                padx=15, pady=5)
        btn_refrescar.pack(side='left')
        
        self.cargar_cajas_activas()
        
        self.ventana_parciales.grab_set()
        self.ventana_parciales.focus_force()
        self.entry_codigo_scan.focus()
        
        print("✅ Ventana de Parciales abierta")
    
    def cargar_cajas_activas(self):
        """Carga la lista de cajas activas"""
        try:
            # ✅ Verificación robusta
            if not hasattr(self, 'lista_cajas') or not self.lista_cajas:
                print("⚠️ lista_cajas no disponible")
                return
            
            if not self.lista_cajas.winfo_exists():
                print("⚠️ lista_cajas no existe en la ventana")
                return
            
            self.lista_cajas.delete(0, tk.END)
            
            cajas = self.app_bloqueo.contador_cajas.obtener_cajas_activas()
            
            if not cajas:
                self.lista_cajas.insert(tk.END, "📭 No hay cajas activas")
                return
            
            for caja in cajas:
                numero, codigo, parte, total, fecha = caja
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                texto = f"#{numero} - {codigo} - {parte} - {total} pzas - {fecha_corta}"
                self.lista_cajas.insert(tk.END, texto)
            
            print(f"📦 Cajas cargadas: {len(cajas)}")
            
        except Exception as e:
            print(f"❌ Error cargando cajas: {e}")
    
    def buscar_por_codigo(self, event=None):
        """Busca una caja por un código específico"""
        codigo = self.entry_codigo_scan.get().strip()
        
        if not codigo:
            messagebox.showwarning("Advertencia", "Ingresa un código para buscar")
            return
        
        print(f"🔍 Buscando caja con código: {codigo}")
        
        codigo_normalizado = self.app_bloqueo.normalizar_codigo(codigo)
        caja_info = self.app_bloqueo.contador_cajas.buscar_caja_por_codigo(codigo_normalizado)
        
        if caja_info:
            self.mostrar_detalle_caja(caja_info)
        else:
            messagebox.showinfo("No encontrado", 
                              f"No se encontró ninguna caja activa que contenga el código:\n\n{codigo}")
        
        self.entry_codigo_scan.delete(0, tk.END)
        self.entry_codigo_scan.focus()
    
    def ver_detalle_caja(self):
        """Muestra los detalles de la caja seleccionada"""
        seleccion = self.lista_cajas.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona una caja de la lista")
            return
        
        texto = self.lista_cajas.get(seleccion[0])
        
        if " - " in texto:
            partes = texto.split(" - ")
            if partes[0].startswith("#"):
                numero_caja = int(partes[0][1:])
                
                cajas = self.app_bloqueo.contador_cajas.obtener_cajas_activas()
                for caja in cajas:
                    if caja[0] == numero_caja:
                        caja_info = {
                            'numero_caja': caja[0],
                            'codigo_identificador': caja[1],
                            'parte_fija': caja[2],
                            'total_escaneados': caja[3],
                            'fecha_completado': caja[4]
                        }
                        self.mostrar_detalle_caja(caja_info)
                        return
        
        messagebox.showerror("Error", "No se pudo obtener información de la caja")
    
    def mostrar_detalle_caja(self, caja_info):
        """Muestra una ventana con los detalles de una caja"""
        if self.ventana_detalle and self.ventana_detalle.winfo_exists():
            self.ventana_detalle.destroy()
        
        self.ventana_detalle = tk.Toplevel(self.root)
        self.ventana_detalle.title(f"📦 DETALLE CAJA #{caja_info['numero_caja']}")
        self.ventana_detalle.geometry("800x600+400+150")
        self.ventana_detalle.configure(bg='#f5f5f5')
        self.ventana_detalle.resizable(True, True)
        self.ventana_detalle.attributes("-topmost", True)
        
        main_frame = tk.Frame(self.ventana_detalle, bg='#f5f5f5', padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)
        
        info_frame = tk.Frame(main_frame, bg='#e8f4fd', relief='solid', borderwidth=1, padx=15, pady=15)
        info_frame.pack(fill='x', pady=(0, 15))
        
        tk.Label(info_frame, text=f"📦 CAJA #{caja_info['numero_caja']}", 
                font=("Segoe UI", 14, "bold"),
                bg='#e8f4fd', fg='#2196F3').pack(anchor='w')
        
        tk.Label(info_frame, text=f"🔖 Código: {caja_info['codigo_identificador']}", 
                font=("Segoe UI", 11),
                bg='#e8f4fd', fg='#333333').pack(anchor='w', pady=(5, 0))
        
        tk.Label(info_frame, text=f"📋 Parte: {caja_info['parte_fija']}", 
                font=("Segoe UI", 11),
                bg='#e8f4fd', fg='#333333').pack(anchor='w')
        
        tk.Label(info_frame, text=f"📊 Total Piezas: {caja_info['total_escaneados']}", 
                font=("Segoe UI", 11),
                bg='#e8f4fd', fg='#333333').pack(anchor='w')
        
        tk.Label(info_frame, text=f"📅 Fecha: {caja_info['fecha_completado']}", 
                font=("Segoe UI", 11),
                bg='#e8f4fd', fg='#333333').pack(anchor='w')
        
        codigos_frame = tk.Frame(main_frame, bg='#f5f5f5')
        codigos_frame.pack(fill='both', expand=True, pady=(0, 15))
        
        tk.Label(codigos_frame, text=f"📋 CÓDIGOS ({caja_info['total_escaneados']}):", 
                font=("Segoe UI", 11, "bold"),
                bg='#f5f5f5', fg='#333333').pack(anchor='w', pady=(0, 10))
        
        columns = ('#', 'Código', 'Fecha/Hora')
        tree = ttk.Treeview(codigos_frame, columns=columns, show='headings', height=15)
        
        tree.heading('#', text='#')
        tree.heading('Código', text='CÓDIGO')
        tree.heading('Fecha/Hora', text='FECHA/HORA')
        
        tree.column('#', width=50, anchor='center')
        tree.column('Código', width=300)
        tree.column('Fecha/Hora', width=150)
        
        codigos = self.app_bloqueo.contador_cajas.obtener_codigos_por_caja(
            codigo_identificador=caja_info['codigo_identificador']
        )
        
        for i, (codigo, fecha, usuario) in enumerate(codigos, 1):
            tree.insert('', 'end', values=(i, codigo, fecha))
        
        vsb = ttk.Scrollbar(codigos_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(codigos_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        
        codigos_frame.grid_rowconfigure(0, weight=1)
        codigos_frame.grid_columnconfigure(0, weight=1)
        
        btn_frame = tk.Frame(main_frame, bg='#f5f5f5')
        btn_frame.pack(fill='x')
        
        btn_exportar = tk.Button(btn_frame, text="📤 Exportar a Excel", 
                               command=lambda: self.exportar_caja_excel(caja_info, codigos),
                               font=("Segoe UI", 11),
                               bg="#2196F3", fg="white",
                               padx=15, pady=5)
        btn_exportar.pack(side='left', padx=(0, 10))
        
        btn_eliminar = tk.Button(btn_frame, text="🗑️ Eliminar esta Caja", 
                               command=lambda: self.eliminar_caja_desde_detalle(caja_info),
                               font=("Segoe UI", 11),
                               bg="#f44336", fg="white",
                               padx=15, pady=5)
        btn_eliminar.pack(side='left', padx=(0, 10))
        
        btn_cerrar = tk.Button(btn_frame, text="Cerrar", 
                             command=self.ventana_detalle.destroy,
                             font=("Segoe UI", 11),
                               bg="#757575", fg="white",
                               padx=15, pady=5)
        btn_cerrar.pack(side='right')
        
        print(f"📋 Mostrando detalles de caja #{caja_info['numero_caja']} - {len(codigos)} códigos")
    
    def exportar_caja_excel(self, caja_info, codigos):
        """Exporta los códigos de una caja a Excel"""
        try:
            fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
            nombre_archivo = f"Caja_{caja_info['numero_caja']}_{caja_info['codigo_identificador']}_{fecha_actual}.xlsx"
            excel_path = recurso_absoluto(nombre_archivo)
            
            wb = Workbook()
            ws = wb.active
            ws.title = f"Caja #{caja_info['numero_caja']}"
            
            ws['A1'] = f"CAJA #{caja_info['numero_caja']}"
            ws['A1'].font = Font(bold=True, size=14)
            
            ws['A2'] = f"Código: {caja_info['codigo_identificador']}"
            ws['A3'] = f"Parte: {caja_info['parte_fija']}"
            ws['A4'] = f"Total Piezas: {caja_info['total_escaneados']}"
            ws['A5'] = f"Fecha: {caja_info['fecha_completado']}"
            ws['A6'] = f"Fecha Exportación: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
            
            headers = ['#', 'Código', 'Fecha/Hora', 'Usuario']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=8, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            
            for row_idx, (codigo, fecha, usuario) in enumerate(codigos, 9):
                ws.cell(row=row_idx, column=1, value=row_idx - 8)
                ws.cell(row=row_idx, column=2, value=codigo)
                ws.cell(row=row_idx, column=3, value=fecha)
                ws.cell(row=row_idx, column=4, value=usuario)
            
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            wb.save(excel_path)
            
            messagebox.showinfo("✅ Exportación Exitosa", 
                              f"Caja exportada exitosamente:\n\n{excel_path}")
            print(f"📤 Caja #{caja_info['numero_caja']} exportada a Excel")
            
        except Exception as e:
            messagebox.showerror("Error", f"❌ Error al exportar: {str(e)}")
            print(f"❌ Error exportando caja: {e}")
    
    def solicitar_eliminar_caja(self):
        """Solicita eliminar la caja seleccionada"""
        seleccion = self.lista_cajas.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona una caja para eliminar")
            return
        
        texto = self.lista_cajas.get(seleccion[0])
        
        if " - " in texto:
            partes = texto.split(" - ")
            if partes[0].startswith("#"):
                numero_caja = int(partes[0][1:])
                codigo_identificador = partes[1] if len(partes) > 1 else None
                
                if messagebox.askyesno("⚠️ CONFIRMAR ELIMINACIÓN", 
                                     f"¿Estás seguro de ELIMINAR esta caja?\n\n"
                                     f"📦 Caja: #{numero_caja}\n"
                                     f"🔖 Código: {codigo_identificador}\n\n"
                                     f"Esto liberará {partes[3]} códigos para poder ser\n"
                                     f"reutilizados en una nueva caja.\n\n"
                                     f"⚠️ Esta acción NO se puede deshacer."):
                    
                    if codigo_identificador:
                        eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                            codigo_identificador=codigo_identificador
                        )
                    else:
                        eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                            numero_caja=numero_caja
                        )
                    
                    if eliminado:
                        messagebox.showinfo("✅ ELIMINADA", 
                                          f"Caja #{numero_caja} eliminada exitosamente.\n\n"
                                          f"Los códigos han sido liberados y pueden\n"
                                          f"ser reutilizados en una nueva caja.")
                        
                        self.cargar_cajas_activas()
                        
                        if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                            self.ventana_detalle.destroy()
                    else:
                        messagebox.showerror("Error", "No se pudo eliminar la caja")

    def confirmar_eliminacion_caja_completa(self, caja_info, ventana_parent):
        """Confirma la eliminación completa de una caja"""
        ventana_parent.destroy()
        
        respuesta = messagebox.askyesno(
            "⚠️ ELIMINAR CAJA COMPLETA",
            f"¿Estás seguro de ELIMINAR esta caja COMPLETAMENTE?\n\n"
            f"📦 CAJA: #{caja_info['numero_caja']}\n"
            f"🔖 CÓDIGO: {caja_info['codigo_identificador']}\n"
            f"📊 TOTAL: {caja_info['total_escaneados']} piezas\n\n"
            f"Esta acción eliminará:\n"
            f"1. ❌ Todos los códigos de la caja virtual\n"
            f"2. ❌ El registro de la caja\n"
            f"3. ❌ Los códigos del historial\n\n"
            f"Los códigos quedarán LIBERADOS para ser reutilizados.\n\n"
            f"⚠️ ESTA ACCIÓN NO SE PUEDE DESHACER."
        )
        
        if respuesta:
            self.eliminar_caja_completa(caja_info)

    def eliminar_caja_completa(self, caja_info):
        """Elimina una caja completamente (versión mejorada)"""
        try:
            print(f"🔥 ELIMINACIÓN COMPLETA DE CAJA #{caja_info['numero_caja']}")
            
            # Usar el método mejorado de ContadorCajas
            eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                codigo_identificador=caja_info['codigo_identificador']
            )
            
            if eliminado:
                messagebox.showinfo(
                    "✅ CAJA ELIMINADA COMPLETAMENTE",
                    f"Caja #{caja_info['numero_caja']} eliminada:\n\n"
                    f"📦 Código: {caja_info['codigo_identificador']}\n"
                    f"📊 Total eliminado: {caja_info['total_escaneados']} códigos\n\n"
                    f"Todos los códigos han sido borrados de la base de datos."
                )
                
                # Actualizar la lista de cajas
                self.cargar_cajas_activas()
                
                # Cerrar ventana de detalle si está abierta
                if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                    self.ventana_detalle.destroy()
                    
            else:
                messagebox.showerror("Error", "No se pudo eliminar la caja completamente")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error al eliminar caja: {str(e)}")
            print(f"❌ Error en eliminar_caja_completa: {e}")    

    def eliminar_caja_desde_detalle(self, caja_info):
        """Elimina una caja desde la ventana de detalles"""
        if messagebox.askyesno("⚠️ CONFIRMAR ELIMINACIÓN", 
                             f"¿Estás seguro de ELIMINAR esta caja?\n\n"
                             f"📦 Caja: #{caja_info['numero_caja']}\n"
                             f"🔖 Código: {caja_info['codigo_identificador']}\n"
                             f"📊 Total: {caja_info['total_escaneados']} piezas\n\n"
                             f"Esto liberará todos los códigos para poder ser\n"
                             f"reutilizados en una nueva caja.\n\n"
                             f"⚠️ Esta acción NO se puede deshacer."):
            
            eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                codigo_identificador=caja_info['codigo_identificador']
            )
            
            if eliminado:
                messagebox.showinfo("✅ ELIMINADA", 
                                  f"Caja #{caja_info['numero_caja']} eliminada exitosamente.\n\n"
                                  f"Los {caja_info['total_escaneados']} códigos han sido\n"
                                  f"liberados y pueden ser reutilizados.")
                
                if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                    self.ventana_detalle.destroy()
                
                self.cargar_cajas_activas()
            else:
                messagebox.showerror("Error", "No se pudo eliminar la caja")
    
    def verificar_eliminacion_caja(self, codigo_identificador):
        """Verifica si una caja y sus códigos fueron eliminados"""
        try:
            conn = sqlite3.connect(self.app_bloqueo.sistema_db.db_path)
            cursor = conn.cursor()
            
            # Verificar si la caja existe
            cursor.execute('SELECT COUNT(*) FROM contador_cajas WHERE codigo_identificador = ?', 
                        (codigo_identificador,))
            caja_existe = cursor.fetchone()[0] > 0
            
            # Verificar códigos asociados
            cursor.execute('''
                SELECT COUNT(*) FROM escaneos e
                JOIN contador_cajas c ON e.sesion_id = c.id
                WHERE c.codigo_identificador = ?
            ''', (codigo_identificador,))
            codigos_existen = cursor.fetchone()[0]
            
            conn.close()
            
            print(f"🔍 VERIFICACIÓN ELIMINACIÓN:")
            print(f"   Caja {codigo_identificador} existe: {caja_existe}")
            print(f"   Códigos asociados: {codigos_existen}")
            
            return not caja_existe and codigos_existen == 0
            
        except Exception as e:
            print(f"❌ Error verificando eliminación: {e}")
            return False


    def mostrar_eliminacion_caja_por_codigo(self):
        """Muestra diálogo para eliminar caja por código escaneado"""
        ventana_eliminar = tk.Toplevel(self.root)
        ventana_eliminar.title("🗑️ ELIMINAR CAJA POR CÓDIGO")
        ventana_eliminar.geometry("500x300+500+300")
        ventana_eliminar.configure(bg='#f5f5f5')
        ventana_eliminar.attributes("-topmost", True)
        ventana_eliminar.resizable(False, False)
        
        ventana_eliminar.grab_set()
        ventana_eliminar.focus_force()
        
        main_frame = tk.Frame(ventana_eliminar, bg='#f5f5f5', padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)
        
        icono = tk.Label(main_frame, text="⚠️", font=("Arial", 24),
                        bg='#f5f5f5', fg='#f44336')
        icono.pack(pady=(0, 10))
        
        instrucciones = tk.Label(main_frame,
                               text="Escanea un código de la caja que deseas eliminar:",
                               font=("Segoe UI", 12),
                               bg='#f5f5f5', fg='#333333')
        instrucciones.pack(pady=(0, 15))
        
        entry_codigo = tk.Entry(main_frame, font=("Segoe UI", 14), width=30)
        entry_codigo.pack(pady=(0, 20))
        entry_codigo.focus()
        
        def buscar_y_eliminar():
            codigo = entry_codigo.get().strip()
            if not codigo:
                messagebox.showwarning("Advertencia", "Ingresa un código")
                return
            
            caja_info = self.app_bloqueo.contador_cajas.buscar_caja_por_codigo(codigo)
            
            if caja_info:
                self.confirmar_eliminacion_caja_completa(caja_info, ventana_eliminar)
            else:
                messagebox.showinfo("No encontrado",
                                  f"No se encontró ninguna caja con el código:\n\n{codigo}")
                entry_codigo.delete(0, tk.END)
                entry_codigo.focus()
        
        def confirmar_eliminacion_caja_completa(caja_info, ventana_parent):
            ventana_parent.destroy()
            
            respuesta = messagebox.askyesno(
                "⚠️ ELIMINAR CAJA COMPLETA",
                f"¿Estás seguro de ELIMINAR esta caja COMPLETAMENTE?\n\n"
                f"📦 CAJA: #{caja_info['numero_caja']}\n"
                f"🔖 CÓDIGO: {caja_info['codigo_identificador']}\n"
                f"📊 TOTAL: {caja_info['total_escaneados']} piezas\n\n"
                f"Esta acción eliminará:\n"
                f"1. ❌ Todos los códigos de la caja virtual\n"
                f"2. ❌ El registro de la caja\n"
                f"3. ❌ Los códigos del historial\n\n"
                f"Los códigos quedarán LIBERADOS para ser reutilizados.\n\n"
                f"⚠️ ESTA ACCIÓN NO SE PUEDE DESHACER."
            )
            
            if respuesta:
                self.eliminar_caja_completa(caja_info)
        
        def eliminar_caja_completa(caja_info):
            try:
                codigos_eliminados = self.app_bloqueo.sistema_db.eliminar_caja_virtual(
                    id_caja=caja_info['numero_caja']
                )
                
                eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                    codigo_identificador=caja_info['codigo_identificador']
                )
                
                if eliminado:
                    codigos_caja = self.app_bloqueo.contador_cajas.obtener_codigos_por_caja(
                        codigo_identificador=caja_info['codigo_identificador']
                    )
                    
                    for codigo, fecha, usuario in codigos_caja:
                        self.app_bloqueo.sistema_db.eliminar_escaneo(codigo)
                    
                    messagebox.showinfo(
                        "✅ CAJA ELIMINADA",
                        f"Caja #{caja_info['numero_caja']} eliminada completamente.\n\n"
                        f"📦 Códigos eliminados: {codigos_eliminados}\n"
                        f"🗑️ Registro de caja: Eliminado\n"
                        f"📋 Historial: Limpiado\n\n"
                        f"Los códigos ahora están LIBERADOS para reutilizar."
                    )
                    
                    self.cargar_cajas_activas()
                else:
                    messagebox.showerror("Error", "No se pudo eliminar la caja")
                    
            except Exception as e:
                messagebox.showerror("Error", f"Error al eliminar caja: {str(e)}")
        
        btn_buscar = tk.Button(main_frame, text="🔍 Buscar Caja",
                             command=buscar_y_eliminar,
                             font=("Segoe UI", 12),
                             bg="#2196F3", fg="white",
                             padx=15, pady=5)
        btn_buscar.pack(pady=(0, 10))
        
        entry_codigo.bind("<Return>", lambda e: buscar_y_eliminar())
        
        btn_cancelar = tk.Button(main_frame, text="Cancelar",
                               command=ventana_eliminar.destroy,
                               font=("Segoe UI", 12),
                               bg="#757575", fg="white",
                               padx=15, pady=5)
        btn_cancelar.pack()
    
    def cerrar_ventana_parciales(self):
        """Cierra la ventana de Parciales"""
        if self.ventana_parciales and self.ventana_parciales.winfo_exists():
            self.ventana_parciales.grab_release()
            self.ventana_parciales.destroy()
            self.ventana_parciales = None
            print("✅ Ventana de Parciales cerrada")

class ContadorCajas:
    def __init__(self, sistema_db):
        self.sistema_db = sistema_db
        self.numero_caja_actual = self.obtener_ultimo_numero_caja()
        
    def obtener_ultimo_numero_caja(self):
        """Obtiene el último número de caja registrado"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT MAX(numero_caja) FROM contador_cajas WHERE activa = 1')
            resultado = cursor.fetchone()
            conn.close()
            
            if resultado and resultado[0] is not None:
                return resultado[0]
            return 0
            
        except Exception as e:
            print(f"❌ Error obteniendo último número de caja: {e}")
            return 0
    
    def generar_codigo_identificador(self, numero_caja):
        """Genera un código identificador único para la caja"""
        fecha = datetime.now().strftime('%y%m%d')
        return f"PAR{str(numero_caja).zfill(4)}_{fecha}"
    
    def obtener_siguiente_numero_caja(self):
        """Obtiene el siguiente número de caja"""
        self.numero_caja_actual += 1
        return self.numero_caja_actual
    
    def registrar_caja_completada(self, parte_fija, total_escaneados, usuario='operador', sesion_id=None):
        """Registra una caja completada en la base de datos"""
        try:
            numero_caja = self.obtener_siguiente_numero_caja()
            codigo_identificador = self.generar_codigo_identificador(numero_caja)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            intentos = 0
            max_intentos = 5
            
            while intentos < max_intentos:
                try:
                    cursor.execute('''
                        INSERT INTO contador_cajas 
                        (numero_caja, codigo_identificador, parte_fija, total_escaneados, usuario, sesion_id, activa)
                        VALUES (?, ?, ?, ?, ?, ?, 1)
                    ''', (numero_caja, codigo_identificador, parte_fija, total_escaneados, usuario, sesion_id))
                    
                    conn.commit()
                    conn.close()
                    
                    print(f"📦 Caja #{numero_caja} registrada - Código: {codigo_identificador} - {total_escaneados} piezas")
                    
                    return numero_caja, codigo_identificador
                    
                except sqlite3.IntegrityError as e:
                    if "UNIQUE constraint" in str(e):
                        intentos += 1
                        print(f"⚠️ Código duplicado, generando nuevo... ({intentos}/{max_intentos})")
                        codigo_identificador = self.generar_codigo_identificador(numero_caja) + f"_{intentos}"
                    else:
                        raise e
            
            print(f"❌ No se pudo generar código único después de {max_intentos} intentos")
            return None, None
            
        except Exception as e:
            print(f"❌ Error registrando caja: {e}")
            import traceback
            traceback.print_exc()
        return None, None
    
    def obtener_cajas_activas(self):
        """Obtiene todas las cajas activas"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT numero_caja, codigo_identificador, parte_fija, total_escaneados, fecha_completado
                FROM contador_cajas 
                WHERE activa = 1
                ORDER BY numero_caja DESC
            ''')
            
            cajas = cursor.fetchall()
            conn.close()
            
            return cajas
            
        except Exception as e:
            print(f"❌ Error obteniendo cajas activas: {e}")
            return []
    
    def obtener_codigos_por_caja(self, numero_caja=None, codigo_identificador=None):
        """Obtiene todos los códigos escaneados para una caja específica"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            if codigo_identificador:
                cursor.execute('''
                    SELECT escaneos.codigo, escaneos.fecha_hora, escaneos.usuario
                    FROM escaneos
                    JOIN contador_cajas ON escaneos.sesion_id = contador_cajas.id
                    WHERE contador_cajas.codigo_identificador = ?
                    ORDER BY escaneos.fecha_hora
                ''', (codigo_identificador,))
            elif numero_caja:
                cursor.execute('''
                    SELECT escaneos.codigo, escaneos.fecha_hora, escaneos.usuario
                    FROM escaneos
                    JOIN contador_cajas ON escaneos.sesion_id = contador_cajas.id
                    WHERE contador_cajas.numero_caja = ?
                    ORDER BY escaneos.fecha_hora
                ''', (numero_caja,))
            else:
                return []
            
            codigos = cursor.fetchall()
            conn.close()
            
            return codigos
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos por caja: {e}")
            return []
    
    def eliminar_caja(self, numero_caja=None, codigo_identificador=None):
        """Elimina una caja COMPLETAMENTE (caja + códigos)"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            # Obtener información de la caja antes de eliminar
            if codigo_identificador:
                cursor.execute('''
                    SELECT id, numero_caja, total_escaneados 
                    FROM contador_cajas 
                    WHERE codigo_identificador = ? AND activa = 1
                ''', (codigo_identificador,))
            elif numero_caja:
                cursor.execute('''
                    SELECT id, numero_caja, total_escaneados 
                    FROM contador_cajas 
                    WHERE numero_caja = ? AND activa = 1
                ''', (numero_caja,))
            else:
                conn.close()
                return False
            
            caja_info = cursor.fetchone()
            
            if not caja_info:
                conn.close()
                print("❌ Caja no encontrada o ya eliminada")
                return False
            
            caja_id, caja_numero, total_escaneados = caja_info
            
            print(f"🗑️ Eliminando caja #{caja_numero} (ID: {caja_id}) con {total_escaneados} códigos...")
            
            # 1. ✅ ELIMINAR CÓDIGOS DE LA TABLA escaneos
            cursor.execute('DELETE FROM escaneos WHERE sesion_id = ?', (caja_id,))
            codigos_eliminados = cursor.rowcount
            
            print(f"🗑️ Eliminados {codigos_eliminados} códigos de la tabla escaneos")
            
            # 2. ✅ ELIMINAR CÓDIGOS DE LA TABLA caja_virtual
            cursor.execute('DELETE FROM caja_virtual WHERE id_caja = ?', (caja_id,))
            caja_virtual_eliminados = cursor.rowcount
            
            print(f"🗑️ Eliminados {caja_virtual_eliminados} códigos de caja_virtual")
            
            # 3. ✅ ELIMINAR LA CAJA
            cursor.execute('DELETE FROM contador_cajas WHERE id = ?', (caja_id,))
            
            conn.commit()
            conn.close()
            
            print(f"✅ Caja #{caja_numero} eliminada completamente")
            print(f"📊 Resumen eliminación:")
            print(f"   - Códigos eliminados de escaneos: {codigos_eliminados}")
            print(f"   - Códigos eliminados de caja_virtual: {caja_virtual_eliminados}")
            print(f"   - Registro de caja eliminado")
            
            return True
            
        except Exception as e:
            print(f"❌ Error eliminando caja completamente: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def buscar_caja_por_codigo(self, codigo_escaneado):
        """Busca una caja que contenga un código específico"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT c.codigo_identificador, c.numero_caja, c.parte_fija, c.total_escaneados, c.fecha_completado
                FROM contador_cajas c
                JOIN escaneos e ON c.id = e.sesion_id
                WHERE e.codigo = ? AND c.activa = 1
                LIMIT 1
            ''', (codigo_escaneado,))
            
            caja_info = cursor.fetchone()
            conn.close()
            
            if caja_info:
                return {
                    'codigo_identificador': caja_info[0],
                    'numero_caja': caja_info[1],
                    'parte_fija': caja_info[2],
                    'total_escaneados': caja_info[3],
                    'fecha_completado': caja_info[4]
                }
            
            return None
            
        except Exception as e:
            print(f"❌ Error buscando caja por código: {e}")
            return None

def cerrar_todo_al_salir():
    """Función que se ejecuta al salir del programa para cerrar todo correctamente"""
    print("🔴 FINALIZANDO PROGRAMA - CERRANDO TODO...")
    
    try:
        cerrar_nicelabel()
        time.sleep(1)
        
        if 'single_instance' in globals():
            single_instance.release_lock()
            
        os._exit(0)
    except Exception as e:
        print(f"❌ Error al cerrar: {e}")
        os._exit(1)

def verificar_instancia_unica():
    """Verifica que solo haya una instancia del programa ejecutándose"""
    
    try:
        lockfile_path = recurso_absoluto("auditek_etiquetas.lock")
        single_instance = SingleInstance(lockfile_path)
        
        if not single_instance.acquire_lock():
            mostrar_mensaje_instancia_duplicada()
            sys.exit(1)
        
        atexit.register(single_instance.release_lock)
        
        def limpieza_final():
            print("🔴 Realizando limpieza final...")
            cerrar_nicelabel()
            single_instance.release_lock()
        
        atexit.register(limpieza_final)
        
        print(f"✅ Instancia única verificada - PID: {os.getpid()}")
        return single_instance
        
    except Exception as e:
        print(f"⚠️ Advertencia en verificación: {e}")
        return None

def mostrar_mensaje_instancia_duplicada():
    """Muestra mensaje de instancia duplicada de forma segura"""
    try:
        import tkinter as tk
        from tkinter import messagebox
        
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Programa ya en ejecución",
            "❌ 'Auditek Etiquetas' ya está abierto.\n\n"
            "Busca la ventana en la barra de tareas o cierra la instancia anterior."
        )
        root.destroy()
    except:
        print("\n" + "="*60)
        print("🚫 ERROR: PROGRAMA YA ABIERTO")
        print("="*60)
        print("'Auditek Etiquetas' ya está ejecutándose.")
        print("\nSolución:")
        print("1. Busca el icono en la barra de tareas")
        print("2. Minimiza otras ventanas para encontrarlo")
        print("3. Cierra la instancia anterior si es necesario")
        print("="*60)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass
        
        time.sleep(5)

def verificar_nicelabel_abierto():
    """Verifica si NiceLabel ya está abierto y retorna su HWND"""
    try:
        hwnd_result = None
        def callback(hwnd, _):
            nonlocal hwnd_result
            if hwnd_result:
                return
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd).lower()
                    if "nicelabel print" in titulo:
                        hwnd_result = hwnd
            except:
                pass
        win32gui.EnumWindows(callback, None)
        return hwnd_result
    except Exception as e:
        print(f"❌ Error verificando NiceLabel: {e}")
        return None

def cerrar_nicelabel():
    """Cierra todas las ventanas de NiceLabel que estén abiertas"""
    try:
        print("🔴 Cerrando NiceLabel...")
        
        def callback(hwnd, hwnds):
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd).lower()
                    if "nicelabel" in titulo:
                        hwnds.append(hwnd)
            except:
                pass
        
        hwnds = []
        win32gui.EnumWindows(callback, hwnds)
        
        for hwnd in hwnds:
            try:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                print(f"✅ Enviado comando de cierre a ventana: {win32gui.GetWindowText(hwnd)}")
            except Exception as e:
                print(f"⚠️ Error cerrando ventana: {e}")
        
        time.sleep(2)
        
        hwnds_restantes = []
        win32gui.EnumWindows(callback, hwnds_restantes)
        
        if hwnds_restantes:
            print(f"⚠️ Algunas ventanas de NiceLabel no se cerraron: {len(hwnds_restantes)}")
            return False
        else:
            print("✅ NiceLabel cerrado completamente")
            return True
            
    except Exception as e:
        print(f"❌ Error cerrando NiceLabel: {e}")
        return False

def abrir_nicelabel_y_configurar():
    """Abre NiceLabel Print, espera y ejecuta configuración inicial"""
    try:
        print("🚀 INICIANDO PROGRAMA...")
        
        print("🔴 Verificando si NiceLabel ya está abierto para cerrarlo...")
        hwnd_existente = verificar_nicelabel_abierto()
        
        if hwnd_existente:
            print("✅ NiceLabel encontrado abierto. Cerrando...")
            cerrar_nicelabel()
            time.sleep(3)
        
        print("📋 Abriendo NiceLabel...")
        
        nicelabel_path = r"C:\Program Files\NiceLabel\NiceLabel 10\bin.net\NiceLabelPrint.exe"
        
        if os.path.exists(nicelabel_path):
            try:
                import subprocess
                process = subprocess.Popen([nicelabel_path], 
                                         shell=True,
                                         creationflags=subprocess.CREATE_NEW_CONSOLE)
                print(f"✅ NiceLabel abierto desde: {nicelabel_path}")
            except Exception as e:
                print(f"❌ Error abriendo NiceLabel: {e}")
                os.startfile(nicelabel_path)
        else:
            print(f"❌ No se encontró NiceLabel en: {nicelabel_path}")
            alt_paths = [
                r"C:\Program Files\NiceLabel\NiceLabel 10\NiceLabelPrint.exe",
                r"C:\Program Files (x86)\NiceLabel\NiceLabel 10\NiceLabelPrint.exe",
                "NiceLabelPrint.exe"
            ]
            
            for path in alt_paths:
                if os.path.exists(path):
                    try:
                        os.startfile(path)
                        print(f"✅ NiceLabel abierto desde: {path}")
                        break
                    except Exception as e:
                        print(f"❌ Error con ruta alternativa {path}: {e}")
        
        print("⏳ Esperando 7 segundos para que NiceLabel se cargue completamente...")
        
        hwnd_nice = None
        intentos = 0
        max_intentos = 30
        
        while intentos < max_intentos and not hwnd_nice:
            time.sleep(1)
            intentos += 1
            print(f"⏳ Esperando NiceLabel... {intentos}/{max_intentos} segundos")
            hwnd_nice = verificar_nicelabel_abierto()
        
        if not hwnd_nice:
            print("⚠️ NiceLabel no se abrió correctamente después de 15 segundos")
            return False
        
        print(f"✅ NiceLabel encontrado! HWND: {hwnd_nice}")
        
        try:
            if win32gui.IsIconic(hwnd_nice):
                win32gui.ShowWindow(hwnd_nice, win32con.SW_RESTORE)
            
            win32gui.ShowWindow(hwnd_nice, win32con.SW_MAXIMIZE)
            
            win32gui.SetForegroundWindow(hwnd_nice)
            win32gui.BringWindowToTop(hwnd_nice)
            win32gui.SetActiveWindow(hwnd_nice)
            
            win32gui.SetWindowPos(hwnd_nice, win32con.HWND_TOPMOST, 0, 0, 0, 0,
                                win32con.SWP_NOMOVE | win32con.SWP_NOSIZE)
            win32gui.SetWindowPos(hwnd_nice, win32con.HWND_NOTOPMOST, 0, 0, 0, 0,
                                win32con.SWP_NOMOVE | win32con.SWP_NOSIZE)
            
            time.sleep(0.5)
            win32gui.SetForegroundWindow(hwnd_nice)
            
            print("✅ Ventana de NiceLabel maximizada y enfocada AGRESIVAMENTE")
            time.sleep(0.8)
        except Exception as e:
            print(f"⚠️ Error maximizando/enfocando NiceLabel: {e}")
        
        print("🖱️ Moviendo ratón y presionando Enter...")
        
        x_coord, y_coord = 520, 230
        time.sleep(0.5)
        
        pyautogui.moveTo(x_coord, y_coord, duration=0.5)
        time.sleep(0.3)
        
        pyautogui.click()
        time.sleep(0.2)
        
        pyautogui.press('enter')
        time.sleep(0.5)
        
        print("✅ Configuración inicial de NiceLabel completada")
        return True
        
    except Exception as e:
        print(f"❌ Error en configuración inicial: {e}")
        import traceback
        traceback.print_exc()
        return False

class SingleInstance:
    """Clase para asegurar que solo se ejecute una instancia del programa"""
    
    def __init__(self, lockfile_name="programa_auditek.lock"):
        self.lockfile = recurso_absoluto(lockfile_name)
        self.lock_acquired = False
        
    def acquire_lock(self):
        """Intenta adquirir el bloqueo para esta instancia"""
        try:
            if os.path.exists(self.lockfile):
                with open(self.lockfile, 'r') as f:
                    pid = f.read().strip()
                
                if self.is_process_running(pid):
                    print(f"⚠️ El programa ya está ejecutándose (PID: {pid})")
                    return False
                else:
                    os.remove(self.lockfile)
                    print("🔄 Eliminado lockfile de proceso anterior")
            
            with open(self.lockfile, 'w') as f:
                f.write(str(os.getpid()))
            
            self.lock_acquired = True
            print(f"✅ Bloqueo adquirido (PID: {os.getpid()})")
            return True
            
        except Exception as e:
            print(f"❌ Error al adquirir bloqueo: {e}")
            return False
    
    def is_process_running(self, pid):
        """Verifica si un proceso con el PID dado está corriendo"""
        try:
            if sys.platform == 'win32':
                import ctypes
                PROCESS_QUERY_INFORMATION = 0x0400
                process = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_INFORMATION, False, int(pid))
                if process:
                    ctypes.windll.kernel32.CloseHandle(process)
                    return True
                return False
            else:
                import psutil
                return psutil.pid_exists(int(pid))
        except:
            return False
    
    def release_lock(self):
        """Libera el bloqueo al salir del programa"""
        try:
            if self.lock_acquired and os.path.exists(self.lockfile):
                with open(self.lockfile, 'r') as f:
                    current_pid = f.read().strip()
                
                if current_pid == str(os.getpid()):
                    os.remove(self.lockfile)
                    print("🔓 Bloqueo liberado")
        except Exception as e:
            print(f"⚠️ Error al liberar bloqueo: {e}")
    
    def cerrar_nicelabel_al_salir(self):
        """Cierra NiceLabel cuando se sale del programa"""
        print("🔴 Cerrando NiceLabel al salir del programa...")
        cerrar_nicelabel()
    
    def __enter__(self):
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        self.cerrar_nicelabel_al_salir()
        self.release_lock()

def mover_mouse_y_doble_clic():
    """Mueve el mouse a las coordenadas especificadas y hace doble clic"""
    try:
        temp_root = tk.Tk()
        temp_root.withdraw()
        letrero_temp = LetreroTemporal(temp_root)
        letrero_instance = letrero_temp.mostrar_letrero("🖱️ EJECUTANDO MOVIMIENTO DE MOUSE...", 1500)
        
        pyautogui.moveTo(206, 700, duration=0.2)
        time.sleep(0.2)
        pyautogui.click()
        time.sleep(0.2)
        pyautogui.click()
        time.sleep(0.2)
        print("✅ Mouse movido y doble clic ejecutado")
        
        temp_root.after(1600, lambda: [letrero_instance.cerrar_letrero(), temp_root.destroy()])
        
        return True
    except Exception as e:
        print(f"❌ Error moviendo mouse: {e}")
        return False

def encontrar_archivo_datos():
    """
    Busca automáticamente archivos de datos incluidos en el ejecutable
    """
    nombres_posibles = [
        'Etiqueta AUDI interna.xls',
        'Etiqueta AUDI interna.xlsx', 
        'Etiqueta AUDI interna.db',
        'Etiqueta AUDI interna.sqlite'
    ]
    
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    
    print(f"🔍 Buscando archivos de datos en: {base_dir}")
    
    for nombre in nombres_posibles:
        ruta = os.path.join(base_dir, nombre)
        if os.path.exists(ruta):
            print(f"✅ Archivo encontrado: {ruta}")
            return ruta
    
    if hasattr(sys, '_MEIPASS'):
        meipass_dir = sys._MEIPASS
        print(f"🔍 Buscando en _MEIPASS: {meipass_dir}")
        for nombre in nombres_posibles:
            ruta = os.path.join(meipass_dir, nombre)
            if os.path.exists(ruta):
                print(f"✅ Archivo encontrado en MEIPASS: {ruta}")
                return ruta
    
    print("❌ No se encontró ningún archivo de datos")
    print("📋 Archivos buscados:", nombres_posibles)
    return None

def recurso_absoluto(nombre_archivo):
    try:
        if getattr(sys, 'frozen', False):
            directorio_ejecutable = os.path.dirname(sys.executable)
            ruta_ejecutable = os.path.join(directorio_ejecutable, nombre_archivo)
            
            if os.path.exists(ruta_ejecutable):
                return ruta_ejecutable
            
            if hasattr(sys, '_MEIPASS'):
                ruta_meipass = os.path.join(sys._MEIPASS, nombre_archivo)
                if os.path.exists(ruta_meipass):
                    return ruta_meipass
            
            ruta_crear = os.path.join(directorio_ejecutable, nombre_archivo)
            return ruta_crear
        else:
            return nombre_archivo
    except Exception:
        return nombre_archivo

CONTRASENA_CORRECTA = "admin123"
ARCHIVO_DB_PRINCIPAL = "auditek_sistema.db"
ARCHIVO_SESION = "sesion_guardada.db"

class ReportePDF:
    def __init__(self):
        self.fecha_actual = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        
    def generar_reporte_etiqueta(self, numero_parte, codigos_escaneados, meta_total, numero_caja=0):
        """Genera un reporte PDF con información de la etiqueta impresa"""
        try:
            if numero_caja > 0:
                nombre_archivo = f"Reporte_Caja_{numero_caja}_{numero_parte}_{self.fecha_actual}.pdf"
            else:
                nombre_archivo = f"Reporte_Etiqueta_{numero_parte}_{self.fecha_actual}.pdf"
            
            archivo_path = recurso_absoluto(nombre_archivo)
            
            c = canvas.Canvas(archivo_path, pagesize=A4)
            ancho, alto = A4
            
            c.setFont("Helvetica-Bold", 20)
            c.setFillColor(HexColor("#2c3e50"))
            
            if numero_caja > 0:
                c.drawString(100, alto - 80, f"REPORTE DE CAJA #{numero_caja}")
            else:
                c.drawString(100, alto - 80, "REPORTE DE ETIQUETA IMPRESA")
            
            c.setStrokeColor(HexColor("#3498db"))
            c.setLineWidth(2)
            c.line(100, alto - 95, 500, alto - 95)
            
            c.setFont("Helvetica-Bold", 12)
            c.setFillColor(HexColor("#2c3e50"))
            info_y = alto - 130
            
            c.drawString(100, info_y, "Número de Parte:")
            c.drawString(100, info_y - 25, "Fecha de Impresión:")
            c.drawString(100, info_y - 50, "Meta de Escaneo:")
            c.drawString(100, info_y - 75, "Total Escaneado:")
            
            if numero_caja > 0:
                c.drawString(100, info_y - 100, "Número de Caja:")
            
            c.setFont("Helvetica", 12)
            c.setFillColor(HexColor("#34495e"))
            c.drawString(250, info_y, f"{numero_parte}")
            c.drawString(250, info_y - 25, f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            c.drawString(250, info_y - 50, f"{meta_total} códigos")
            c.drawString(250, info_y - 75, f"{len(codigos_escaneados)} códigos")
            
            if numero_caja > 0:
                c.drawString(250, info_y - 100, f"#{numero_caja}")
            
            porcentaje = (len(codigos_escaneados) / meta_total * 100) if meta_total > 0 else 0
            c.drawString(250, info_y - 100, f"{porcentaje:.1f}%")
            
            y_position = alto - 180
            
            y_position -= 40
            
            c.setFont("Helvetica-Bold", 11)
            c.setFillColor(HexColor("#ecf0f1"))
            c.rect(100, y_position - 20, 450, 20, fill=True, stroke=True)
            c.setFillColor(HexColor("#2c3e50"))
            c.drawString(110, y_position - 15, "#")
            c.drawString(140, y_position - 15, "CÓDIGO ESCANEADO")
            c.drawString(350, y_position - 15, "FECHA/HORA")
            
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#2c3e50"))
            
            max_codigos_mostrar = 20
            codigos_a_mostrar = codigos_escaneados[-max_codigos_mostrar:] if len(codigos_escaneados) > max_codigos_mostrar else codigos_escaneados
            
            for i, codigo_info in enumerate(codigos_a_mostrar):
                if y_position - 50 < 100:
                    c.showPage()
                    y_position = alto - 100
                
                if i % 2 == 0:
                    c.setFillColor(HexColor("#f8f9fa"))
                else:
                    c.setFillColor(HexColor("#ffffff"))
                
                c.rect(100, y_position - 45, 450, 25, fill=True, stroke=False)
                
                c.setFillColor(HexColor("#2c3e50"))
                c.drawString(115, y_position - 35, f"{len(codigos_escaneados) - len(codigos_a_mostrar) + i + 1:02d}.")
                
                codigo = str(codigo_info.get('codigo', 'N/A'))
                if len(codigo) > 25:
                    codigo = codigo[:22] + "..."
                c.drawString(140, y_position - 35, codigo)
                
                fecha = codigo_info.get('fecha', 'N/A')
                if fecha != 'N/A':
                    try:
                        fecha_dt = datetime.fromisoformat(fecha.replace('Z', '+00:00'))
                        fecha = fecha_dt.strftime('%H:%M:%S')
                    except:
                        pass
                
                c.drawString(350, y_position - 35, fecha)
                
                y_position -= 45
            
            if len(codigos_escaneados) > max_codigos_mostrar:
                c.setFont("Helvetica", 9)
                c.setFillColor(HexColor("#7f8c8d"))
                c.drawString(100, y_position - 20, 
                            f"Nota: Mostrando los últimos {max_codigos_mostrar} de {len(codigos_escaneados)} códigos totales.")
                y_position -= 30
            
            try:
                captura_path = self.capturar_nicelabel()
                if captura_path:
                    c.showPage()
                    c.setFont("Helvetica-Bold", 16)
                    c.setFillColor(HexColor("#2c3e50"))
                    c.drawString(100, alto - 80, "ETIQUETA DE NICELABEL")
                    
                    c.setStrokeColor(HexColor("#3498db"))
                    c.setLineWidth(2)
                    c.line(100, alto - 95, 500, alto - 95)
                    
                    c.setFont("Helvetica", 10)
                    c.setFillColor(HexColor("#7f8c8d"))
                    c.drawString(100, alto - 130, f"Captura tomada: {datetime.now().strftime('%H:%M:%S')}")
                    
                    img = ImageReader(captura_path)
                    
                    img_width = 400
                    img_height = 300
                    
                    img_y = alto - 450
                    c.drawImage(img, 100, img_y, width=img_width, height=img_height, preserveAspectRatio=True)
                    
                    c.setFont("Helvetica", 9)
                    c.setFillColor(HexColor("#e74c3c"))
                    c.drawString(100, img_y - 20, "Nota: Captura de la Eiqueta")
                    
                    import os
                    os.remove(captura_path)
            except Exception as e:
                print(f"⚠️ No se pudo capturar pantalla: {e}")
            
            c.showPage()
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#95a5a6"))
            
            c.setStrokeColor(HexColor("#bdc3c7"))
            c.setLineWidth(1)
            c.line(50, 120, 550, 120)
            
            c.drawString(100, 100, f"Reporte generado automáticamente por Sistema de Escaneo Audi")
            c.drawString(100, 85, f"© {datetime.now().year} Luis Enrique Santiago Pérez. Todos los derechos reservados.")
            
            c.setFont("Helvetica", 8)
            c.drawString(100, 65, f"Archivo: {nombre_archivo} | Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            
            c.save()
            
            print(f"✅ Reporte PDF generado: {archivo_path}")
            print(f"📊 Mostrando {len(codigos_a_mostrar)} de {len(codigos_escaneados)} códigos totales")
            
            return archivo_path
            
        except Exception as e:
            print(f"❌ Error generando reporte PDF: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def capturar_nicelabel(self):
        """Captura la ventana de NiceLabel O el área de la ventana transparente"""
        try:
            x = 760
            y = 234
            width = 1180
            height = 860
            
            x_end = x + width
            y_end = y + height
            
            screenshot = ImageGrab.grab(bbox=(x, y, x_end, y_end))
            
            temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            screenshot.save(temp_file.name, 'PNG')
            
            print(f"📸 Captura tomada del área: ({x},{y}) a ({x_end},{y_end})")
            return temp_file.name
            
        except Exception as e:
            print(f"❌ Error capturando área específica: {e}")
            
            try:
                def callback(hwnd, windows):
                    if win32gui.IsWindowVisible(hwnd):
                        title = win32gui.GetWindowText(hwnd).lower()
                        if "nicelabel" in title:
                            windows.append(hwnd)
                
                windows = []
                win32gui.EnumWindows(callback, windows)
                
                if windows:
                    hwnd = windows[0]
                    rect = win32gui.GetWindowRect(hwnd)
                    x, y, width, height = rect
                    
                    x = max(0, x)
                    y = max(0, y)
                    width = min(width - x, 800)
                    height = min(height - y, 600)
                    
                    screenshot = ImageGrab.grab(bbox=(x, y, x + width, y + height))
                    temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
                    screenshot.save(temp_file.name, 'PNG')
                    return temp_file.name
                
                return None
                
            except Exception as e2:
                print(f"❌ Error en fallback de captura: {e2}")
                return None
    
    def obtener_codigos_con_fechas(self):
        """Obtiene los códigos escaneados con sus fechas de la base de datos"""
        try:
            sistema_db = SistemaAuditekDB()
            
            conn = sqlite3.connect(sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, fecha_hora 
                FROM escaneos 
                WHERE duplicado = 0 
                ORDER BY fecha_hora DESC 
                LIMIT 20
            ''')
            
            codigos_con_fechas = []
            for codigo, fecha in cursor.fetchall():
                codigos_con_fechas.append({
                    'codigo': codigo,
                    'fecha': fecha
                })
            
            conn.close()
            return codigos_con_fechas
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos con fechas: {e}")
            return []

class LetreroTemporal:
    def __init__(self, parent):
        self.parent = parent
        self.ventana = None
        self.progress = None
        
    def mostrar_letrero(self, mensaje, duracion=3000):
        """Muestra un letrero grande temporal sobre todas las ventanas"""
        if self.ventana and hasattr(self.ventana, 'winfo_exists') and self.ventana.winfo_exists():
            self.cerrar_letrero()
            
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.title("Procesando...")
        
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.95)
        self.ventana.overrideredirect(True)
        self.ventana.configure(bg='#2c3e50', bd=2, relief=tk.RAISED)
        
        ancho = 1900
        alto = 900
        pantalla_ancho = self.ventana.winfo_screenwidth()
        pantalla_alto = self.ventana.winfo_screenheight()
        x = (pantalla_ancho - ancho) // 2
        y = (pantalla_alto - alto) // 2
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        
        frame_principal = tk.Frame(self.ventana, bg='#2c3e50', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(
            frame_principal, 
            text="⏳", 
            font=("Arial", 24),
            bg='#2c3e50', 
            fg='#ecf0f1'
        )
        icono_label.pack(pady=(0, 10))
        
        mensaje_label = tk.Label(
            frame_principal, 
            text=mensaje,
            font=("Segoe UI", 16, "bold"),
            bg='#2c3e50', 
            fg='#ecf0f1',
            wraplength=600,
            justify="center"
        )
        mensaje_label.pack(pady=5)
        
        self.progress = ttk.Progressbar(
            frame_principal, 
            mode='indeterminate',
            length=400
        )
        self.progress.pack(pady=15)
        self.progress.start()
        
        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.update()
        
        if duracion > 0:
            if hasattr(self.ventana, 'after'):
                self.ventana.after(duracion, self.cerrar_letrero)
            else:
                print("⚠️ Advertencia: No se pudo programar cierre automático del letrero")
                threading.Timer(3, self.cerrar_letrero).start()
            
        return self
    
    def cerrar_letrero(self):
        """Cierra el letrero temporal"""
        if self.ventana and hasattr(self.ventana, 'winfo_exists') and self.ventana.winfo_exists():
            try:
                if self.progress:
                    self.progress.stop()
                self.ventana.destroy()
            except Exception as e:
                print(f"⚠️ Error cerrando letrero: {e}")
        
        self.ventana = None
        self.progress = None

class BloqueadorPantalla:
    def __init__(self, root):
        self.root = root
        self.ventana_bloqueo = None
        self.activo = False
        
    def mostrar_bloqueador(self):
        if self.activo:
            self.ocultar_bloqueador()
            return
            
        self.ventana_bloqueo = tk.Toplevel(self.root)
        self.ventana_bloqueo.title("Bloqueador de Pantalla")
        self.ventana_bloqueo.attributes("-fullscreen", True)
        self.ventana_bloqueo.configure(bg="black")
        self.ventana_bloqueo.attributes("-topmost", True)
        self.ventana_bloqueo.overrideredirect(True)
        
        frame_central = tk.Frame(self.ventana_bloqueo, bg="black")
        frame_central.place(relx=0.5, rely=0.5, anchor="center")
        
        mensaje = tk.Label(frame_central, 
                          text="🔒 PANTALLA BLOQUEADA\n\nIngresa la contraseña para desbloquear",
                          font=("Segoe UI", 24, "bold"),
                          fg="white", 
                          bg="black",
                          justify="center")
        mensaje.pack(pady=20)
        
        self.entry_pass_bloqueo = ttk.Entry(frame_central, 
                                           show="*", 
                                           font=("Segoe UI", 16),
                                           width=20)
        self.entry_pass_bloqueo.pack(pady=10)
        self.entry_pass_bloqueo.focus()
        self.entry_pass_bloqueo.bind("<Return>", self.validar_desbloqueo)
        
        btn_desbloquear = ttk.Button(frame_central, 
                                    text="Desbloquear", 
                                    command=self.validar_desbloqueo)
        btn_desbloquear.pack(pady=10)
        
        self.activo = True
        
    def validar_desbloqueo(self, event=None):
        if self.entry_pass_bloqueo.get() == CONTRASENA_CORRECTA:
            self.ocultar_bloqueador()
        else:
            messagebox.showerror("Error", "Contraseña incorrecta")
            self.entry_pass_bloqueo.delete(0, tk.END)
            self.entry_pass_bloqueo.focus()
            
    def ocultar_bloqueador(self):
        if self.ventana_bloqueo and self.ventana_bloqueo.winfo_exists():
            self.ventana_bloqueo.destroy()
        self.activo = False

class ControlVisibilidad:
    def __init__(self, root):
        self.root = root
        self.ventana_control = None
        
    def mostrar_control_visibilidad(self):
        self.solicitar_contrasena(self.crear_ventana_control)
    
    def solicitar_contrasena(self, callback):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
        
    def toggle_ventana_blanca(self):
        if hasattr(self, 'ventana_blanca') and self.ventana_blanca:
            if self.var_blanca.get():
                self.ventana_blanca.mostrar()
            else:
                self.ventana_blanca.ocultar()
    
    def toggle_ventana_blanca2(self):
        if hasattr(self, 'ventana_blanca2') and self.ventana_blanca2:
            if self.var_blanca2.get():
                self.ventana_blanca2.mostrar()
            else:
                self.ventana_blanca2.ocultar()
    
    def toggle_ventana_transparente(self):
        if hasattr(self, 'ventana_transparente') and self.ventana_transparente:
            if self.var_transparente.get():
                self.ventana_transparente.mostrar()
            else:
                self.ventana_transparente.ocultar()
    
    def toggle_ventana_principal(self):
        if hasattr(self, 'app_bloqueo'):
            if self.var_principal.get():
                self.app_bloqueo.root.deiconify()
            else:
                self.app_bloqueo.root.withdraw()
    
    def toggle_ventana_mouse(self):
        if hasattr(self, 'mouse_app'):
            if self.var_mouse.get():
                self.mouse_app.root_mouse.deiconify()
            else:
                self.mouse_app.root_mouse.withdraw()
    
    def mostrar_bloqueador_pantalla(self):
        if hasattr(self, 'bloqueador_pantalla'):
            self.bloqueador_pantalla.mostrar_bloqueador()
    
    def actualizar_posicion(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            x = self.root.winfo_x() + self.root.winfo_width() - 320
            y = self.root.winfo_y() + 50
            self.ventana_control.geometry(f"+{x}+{y}")
    
    def ocultar_control(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            self.ventana_control.destroy()
    
    def set_apps(self, app_bloqueo, mouse_app, bloqueador_pantalla, ventana_blanca=None, ventana_blanca2=None, ventana_transparente=None, ventana_pequena=None):
        self.app_bloqueo = app_bloqueo
        self.mouse_app = mouse_app
        self.bloqueador_pantalla = bloqueador_pantalla
        self.ventana_blanca = ventana_blanca
        self.ventana_blanca2 = ventana_blanca2
        self.ventana_transparente = ventana_transparente
        self.ventana_pequena = ventana_pequena

class BuscadorCodigos:
    def __init__(self, root, app_bloqueo):
        self.root = root
        self.app_bloqueo = app_bloqueo
        self.sistema_db = SistemaAuditekDB()
        self.ventana_buscador = None
        
    def mostrar_buscador(self):
        """Muestra el buscador de códigos"""
        self.solicitar_contrasena(self.crear_ventana_buscador)
    
    def solicitar_contrasena(self, callback):
        """Solicita contraseña para acceder al buscador"""
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
        
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
        
        ventana_pass.protocol("WM_DELETE_WINDOW", lambda: ventana_pass.destroy())
    
    def crear_ventana_buscador(self):
        """Crea la ventana del buscador simple"""
        if self.ventana_buscador and self.ventana_buscador.winfo_exists():
            self.ventana_buscador.lift()
            self.ventana_buscador.focus_force()
            return
        
        self.ventana_buscador = tk.Toplevel(self.root)
        self.ventana_buscador.title("🔍 Buscar y Eliminar Códigos")
        self.ventana_buscador.geometry("1000x700+400+150")
        self.ventana_buscador.configure(bg='#f5f5f5')
        self.ventana_buscador.resizable(True, True)
        self.ventana_buscador.attributes("-topmost", True)
        
        self.ventana_buscador.protocol("WM_DELETE_WINDOW", self.cerrar_ventana_buscador)
        
        main_frame = ttk.Frame(self.ventana_buscador)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill="both", expand=True)
        
        frame_sesion_actual = ttk.Frame(notebook)
        notebook.add(frame_sesion_actual, text="🔄 Sesión Actual")
        
        frame_historial = ttk.Frame(notebook)
        notebook.add(frame_historial, text="📋 Historial Completo")
        
        self.configurar_pestana_sesion_actual(frame_sesion_actual)
        self.configurar_pestana_historial(frame_historial)
        
        self.ventana_buscador.update_idletasks()
        
        loading_label = ttk.Label(self.ventana_buscador, text="🔄 Cargando historial...", font=("Segoe UI", 12))
        loading_label.place(relx=0.5, rely=0.5, anchor="center")
        self.ventana_buscador.update()
        
        def cargar_datos_background():
            try:
                self.cargar_sesion_actual()
                self.cargar_historial_completo()
                loading_label.place_forget()
            except Exception as e:
                loading_label.config(text=f"❌ Error cargando datos: {str(e)}", foreground="red")
                print(f"❌ Error cargando datos en background: {e}")
        
        threading.Thread(target=cargar_datos_background, daemon=True).start()
        
        self.ventana_buscador.grab_set()
        self.ventana_buscador.focus_force()
        
        print("✅ Ventana de búsqueda abierta - Cargando datos...")
    
    def configurar_pestana_sesion_actual(self, parent):
        """Configura la pestaña de sesión actual"""
        info_frame = ttk.Frame(parent)
        info_frame.pack(fill="x", pady=(0, 10))
        
        if hasattr(self.app_bloqueo, 'parte_fija') and self.app_bloqueo.parte_fija:
            parte_info = f"Parte Fija: {self.app_bloqueo.parte_fija}"
        else:
            parte_info = "Sin parte fija"
        
        if hasattr(self.app_bloqueo, 'meta'):
            meta_info = f"Meta: {self.app_bloqueo.meta}"
            faltantes = self.app_bloqueo.meta - len(self.app_bloqueo.codigos)
            faltantes_info = f"Faltantes: {faltantes}"
        else:
            meta_info = "Meta: No establecida"
            faltantes_info = ""
        
        info_text = f"Códigos en sesión: {len(self.app_bloqueo.codigos)} | {meta_info} | {faltantes_info} | {parte_info}"
        
        info_label = ttk.Label(info_frame, text=info_text, font=("Segoe UI", 11, "bold"))
        info_label.pack(side="left")
        
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar en sesión:").pack(side="left", padx=(0, 10))
        
        self.entry_busqueda_sesion = ttk.Entry(search_frame, font=("Segoe UI", 11))
        self.entry_busqueda_sesion.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.entry_busqueda_sesion.bind("<KeyRelease>", self.buscar_en_sesion)
        
        btn_limpiar = ttk.Button(search_frame, text="Limpiar", command=self.limpiar_busqueda_sesion)
        btn_limpiar.pack(side="left")
        
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.lista_sesion = tk.Listbox(list_frame, font=("Segoe UI", 11), height=20)
        self.lista_sesion.pack(side="left", fill="both", expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.lista_sesion.yview)
        scrollbar.pack(side="right", fill="y")
        self.lista_sesion.config(yscrollcommand=scrollbar.set)
        
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x")
        
        btn_eliminar_sesion = ttk.Button(btn_frame, text="🗑 Eliminar de Sesión", 
                                       command=self.eliminar_de_sesion,
                                       style="Danger.TButton")
        btn_eliminar_sesion.pack(side="left", padx=(0, 10))
        
        btn_eliminar_completo = ttk.Button(btn_frame, text="🗑 Eliminar Completamente", 
                                         command=self.eliminar_completamente,
                                         style="Danger.TButton")
        btn_eliminar_completo.pack(side="left", padx=(0, 10))
        
        btn_cerrar = ttk.Button(btn_frame, text="Cerrar", 
                               command=self.cerrar_ventana_buscador)
        btn_cerrar.pack(side="right")
        
        self.cargar_sesion_actual()
    
    def configurar_pestana_historial(self, parent):
        """Configura la pestaña de historial completo"""
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar en historial:").pack(side="left", padx=(0, 10))
        
        self.entry_busqueda_historial = ttk.Entry(search_frame, font=("Segoe UI", 11))
        self.entry_busqueda_historial.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.entry_busqueda_historial.bind("<KeyRelease>", self.buscar_en_historial)
        
        btn_limpiar = ttk.Button(search_frame, text="Limpiar", command=self.limpiar_busqueda_historial)
        btn_limpiar.pack(side="left")
        
        stats_frame = ttk.Frame(parent)
        stats_frame.pack(fill="x", pady=(0, 10))
        
        self.stats_label = ttk.Label(stats_frame, text="Cargando estadísticas...", font=("Segoe UI", 10))
        self.stats_label.pack(side="left")
        
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.lista_historial = tk.Listbox(list_frame, font=("Segoe UI", 11), height=20)
        self.lista_historial.pack(side="left", fill="both", expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.lista_historial.yview)
        scrollbar.pack(side="right", fill="y")
        self.lista_historial.config(yscrollcommand=scrollbar.set)
        
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x")
        
        btn_eliminar_historial = ttk.Button(btn_frame, text="🗑 Eliminar del Historial", 
                                          command=self.eliminar_de_historial,
                                          style="Danger.TButton")
        btn_eliminar_historial.pack(side="left", padx=(0, 10))
        
        btn_exportar = ttk.Button(btn_frame, text="📤 Exportar a Excel", 
                                 command=self.exportar_historial_excel)
        btn_exportar.pack(side="left", padx=(0, 10))
        
        self.cargar_historial_completo()
    
    def cargar_sesion_actual(self):
        """Carga los códigos de la sesión actual"""
        try:
            self.lista_sesion.delete(0, tk.END)
            
            if hasattr(self.app_bloqueo, 'codigos') and self.app_bloqueo.codigos:
                for i, codigo in enumerate(self.app_bloqueo.codigos, 1):
                    self.lista_sesion.insert(tk.END, f"{i}. {codigo}")
                
                print(f"✅ Sesión actual cargada: {len(self.app_bloqueo.codigos)} códigos")
            else:
                print("ℹ️ No hay códigos en la sesión actual")
                
        except Exception as e:
            print(f"❌ Error cargando sesión actual: {e}")
    
    def cargar_historial_completo(self):
        """Carga TODOS los escaneos desde la BD"""
        try:
            self.lista_historial.delete(0, tk.END)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM escaneos')
            total = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 1')
            duplicados = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE scrap = 1')
            scrap = cursor.fetchone()[0]
            
            self.stats_label.config(text=f"Total: {total} | Válidos: {total - duplicados - scrap} | Duplicados: {duplicados} | Scrap: {scrap}")
            
            cursor.execute('''
                SELECT codigo, parte_fija, fecha_hora, usuario
                FROM escaneos 
                ORDER BY fecha_hora DESC
            ''')
            
            count = 0
            for codigo, parte_fija, fecha, usuario in cursor.fetchall():
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                self.lista_historial.insert(tk.END, f"{fecha_corta} | {codigo} | Parte: {parte_fija or 'N/A'}")
                count += 1
            
            conn.close()
            print(f"✅ Historial COMPLETO cargado: {count} registros")
            
        except Exception as e:
            print(f"❌ Error cargando historial completo: {e}")
            messagebox.showerror("Error", f"No se pudieron cargar los datos: {str(e)}")
    
    def buscar_en_sesion(self, event=None):
        """Busca en los códigos de la sesión actual"""
        texto = self.entry_busqueda_sesion.get().strip().upper()
        
        try:
            self.lista_sesion.delete(0, tk.END)
            
            if not hasattr(self.app_bloqueo, 'codigos') or not self.app_bloqueo.codigos:
                return
            
            if texto:
                for i, codigo in enumerate(self.app_bloqueo.codigos, 1):
                    if texto in codigo.upper():
                        self.lista_sesion.insert(tk.END, f"{i}. {codigo}")
            else:
                self.cargar_sesion_actual()
            
        except Exception as e:
            print(f"❌ Error buscando en sesión: {e}")
    
    def buscar_en_historial(self, event=None):
        """Busca en el historial completo"""
        texto = self.entry_busqueda_historial.get().strip()
        
        try:
            self.lista_historial.delete(0, tk.END)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            if texto:
                cursor.execute('''
                    SELECT codigo, parte_fija, fecha_hora, usuario
                    FROM escaneos 
                    WHERE codigo LIKE ? OR parte_fija LIKE ?
                    ORDER BY fecha_hora DESC
                ''', (f'%{texto}%', f'%{texto}%'))
            else:
                cursor.execute('''
                    SELECT codigo, parte_fija, fecha_hora, usuario
                    FROM escaneos 
                    ORDER BY fecha_hora DESC
                ''')
            
            count = 0
            for codigo, parte_fija, fecha, usuario in cursor.fetchall():
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                self.lista_historial.insert(tk.END, f"{fecha_corta} | {codigo} | Parte: {parte_fija or 'N/A'}")
                count += 1
            
            conn.close()
            
            if texto:
                self.stats_label.config(text=f"Resultados: {count} registros encontrados")
            
        except Exception as e:
            print(f"❌ Error buscando historial: {e}")
    
    def eliminar_de_sesion(self):
        """Elimina el código seleccionado de la sesión actual Y de la base de datos"""
        seleccion = self.lista_sesion.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
        
        item_text = self.lista_sesion.get(seleccion[0])
        
        partes = item_text.split('. ', 1)
        if len(partes) != 2:
            messagebox.showerror("Error", "Formato de código inválido")
            return
        
        indice = int(partes[0]) - 1
        codigo = partes[1]
        
        if messagebox.askyesno("Confirmar Eliminación", 
                            f"¿Estás seguro de eliminar este código?\n\n"
                            f"Código: {codigo}\n\n"
                            f"Esto eliminará el código:\n"
                            f"1. ❌ De la sesión actual\n"
                            f"2. ❌ De la base de datos (historial)\n\n"
                            f"⚠️ El contador de faltantes aumentará en 1."):
            try:
                eliminado_bd = self.sistema_db.eliminar_escaneo(codigo)
                
                if 0 <= indice < len(self.app_bloqueo.codigos):
                    codigo_eliminar = self.app_bloqueo.codigos[indice]
                    
                    self.app_bloqueo.codigos.pop(indice)
                    
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            self.app_bloqueo.meta, 
                            len(self.app_bloqueo.codigos)
                        )
                    
                    self.app_bloqueo.guardar_sesion_actual()
                    
                    self.cargar_sesion_actual()
                    self.cargar_historial_completo()
                    
                    messagebox.showinfo("Éxito", 
                                    f"✅ Código eliminado completamente:\n\n"
                                    f"📋 Código: {codigo_eliminar}\n"
                                    f"📊 Códigos en sesión: {len(self.app_bloqueo.codigos)}\n"
                                    f"🗑️ Base de datos: {'❌ Eliminado' if eliminado_bd else '⚠️ No encontrado'}\n"
                                    f"🎯 Faltantes aumentó en: 1")
                    
                else:
                    messagebox.showerror("Error", "Índice fuera de rango")
                    
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar: {str(e)}")
                print(f"❌ Error eliminando: {e}")
    
    def eliminar_completamente(self):
        """Elimina el código de la BD y de la sesión actual"""
        seleccion = self.lista_sesion.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
        
        item_text = self.lista_sesion.get(seleccion[0])
        
        partes = item_text.split('. ', 1)
        if len(partes) != 2:
            messagebox.showerror("Error", "Formato de código inválido")
            return
        
        indice = int(partes[0]) - 1
        codigo = partes[1]
        
        if messagebox.askyesno("Confirmar Eliminación TOTAL", 
                            f"⚠️ ELIMINACIÓN COMPLETA ⚠️\n\n"
                            f"¿Estás seguro de eliminar este código COMPLETAMENTE?\n\n"
                            f"Código: {codigo}\n\n"
                            f"Esto eliminará el código:\n"
                            f"1. ❌ De la sesión actual\n"
                            f"2. ❌ De la base de datos (historial)\n\n"
                            f"⚠️ El contador de faltantes aumentará en 1."):
            try:
                eliminado_bd = self.sistema_db.eliminar_escaneo(codigo)
                
                codigo_eliminar = None
                if 0 <= indice < len(self.app_bloqueo.codigos):
                    codigo_eliminar = self.app_bloqueo.codigos[indice]
                    
                    self.app_bloqueo.codigos.pop(indice)
                    
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            self.app_bloqueo.meta, 
                            len(self.app_bloqueo.codigos)
                        )
                    
                    self.app_bloqueo.guardar_sesion_actual()
                
                self.cargar_sesion_actual()
                self.cargar_historial_completo()
                
                messagebox.showinfo("Éxito", 
                                f"✅ Código ELIMINADO COMPLETAMENTE:\n\n"
                                f"📋 Código: {codigo_eliminar}\n"
                                f"🗑️ Sesión actual: ❌ Removido\n"
                                f"🗑️ Base de datos: {'❌ Eliminado' if eliminado_bd else '⚠️ No encontrado'}\n"
                                f"📊 Códigos faltantes: ↗️ Aumentó en 1")
                
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar completamente: {str(e)}")
                print(f"❌ Error eliminando completamente: {e}")
    
    def eliminar_de_historial(self):
        """Elimina el código seleccionado del historial"""
        seleccion = self.lista_historial.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un registro para eliminar")
            return
        
        item_text = self.lista_historial.get(seleccion[0])
        
        partes = item_text.split(' | ')
        if len(partes) < 2:
            messagebox.showerror("Error", "Formato de registro inválido")
            return
        
        codigo = partes[1].strip()
        
        if messagebox.askyesno("Confirmar Eliminación", 
                             f"¿Estás seguro de eliminar este registro del historial?\n\n"
                             f"Código: {codigo}\n\n"
                             f"⚠️ Esta acción no se puede deshacer."):
            try:
                eliminado = self.sistema_db.eliminar_escaneo(codigo)
                
                if eliminado:
                    if hasattr(self.app_bloqueo, 'codigos') and codigo in self.app_bloqueo.codigos:
                        self.app_bloqueo.codigos.remove(codigo)
                        self.app_bloqueo.lista.delete(0, tk.END)
                        for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                            self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                        
                        if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                            self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                                self.app_bloqueo.meta, 
                                len(self.app_bloqueo.codigos)
                            )
                        
                        self.cargar_sesion_actual()
                    
                    self.cargar_historial_completo()
                    
                    messagebox.showinfo("Éxito", f"✅ Registro eliminado:\nCódigo: {codigo}")
                    
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar el registro: {str(e)}")
                print(f"❌ Error eliminando registro: {e}")
    
    def exportar_historial_excel(self):
        """Exporta el historial a Excel"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, parte_fija, fecha_hora, usuario,
                       CASE 
                         WHEN duplicado = 1 THEN 'DUPLICADO'
                         WHEN scrap = 1 THEN 'SCRAP'
                         ELSE 'VÁLIDO'
                       END as estado
                FROM escaneos 
                ORDER BY fecha_hora DESC
            ''')
            
            datos = cursor.fetchall()
            conn.close()
            
            if not datos:
                messagebox.showinfo("Información", "No hay datos para exportar")
                return
            
            fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
            nombre_archivo = f"historial_escaneos_{fecha_actual}.xlsx"
            excel_path = recurso_absoluto(nombre_archivo)
            
            wb = Workbook()
            ws = wb.active
            ws.title = "Historial de Escaneos"
            
            headers = ['Código', 'Parte Fija', 'Fecha/Hora', 'Usuario', 'Estado']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            
            for row_idx, registro in enumerate(datos, 2):
                for col_idx, valor in enumerate(registro, 1):
                    ws.cell(row=row_idx, column=col_idx, value=valor)
            
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            wb.save(excel_path)
            
            messagebox.showinfo("✅ Exportación Exitosa", 
                              f"Historial exportado exitosamente:\n\n{excel_path}")
            print(f"📤 Historial exportado a Excel: {excel_path}")
            
        except Exception as e:
            messagebox.showerror("Error", f"❌ Error al exportar: {str(e)}")
            print(f"❌ Error exportando historial: {e}")
    
    def limpiar_busqueda_sesion(self):
        """Limpia la búsqueda de sesión"""
        self.entry_busqueda_sesion.delete(0, tk.END)
        self.cargar_sesion_actual()
    
    def limpiar_busqueda_historial(self):
        """Limpia la búsqueda de historial"""
        self.entry_busqueda_historial.delete(0, tk.END)
        self.cargar_historial_completo()
    
    def cerrar_ventana_buscador(self):
        """Cierra la ventana del buscador"""
        if self.ventana_buscador and self.ventana_buscador.winfo_exists():
            self.ventana_buscador.grab_release()
            self.ventana_buscador.destroy()
            self.ventana_buscador = None
            print("✅ Ventana de búsqueda cerrada")

def crear_tabla_sesion_db():
    """Crea la tabla de sesión en la base de datos si no existe"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        conn.commit()
        conn.close()
        print("✅ Tabla de sesión creada/verificada en la base de datos")
    except Exception as e:
        print(f"❌ Error creando tabla de sesión: {e}")

def guardar_sesion_actual(codigos, parte_fija, meta):
    """Guarda la sesión actual en la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        cursor.execute('DELETE FROM sesion_actual')
        
        fecha_guardado = datetime.now().isoformat()
        for i, codigo in enumerate(codigos):
            cursor.execute(
                'INSERT INTO sesion_actual (codigo, parte_fija, meta, fecha_guardado, orden) VALUES (?, ?, ?, ?, ?)',
                (codigo, parte_fija, meta, fecha_guardado, i)
            )
        
        conn.commit()
        conn.close()
        
        print(f"💾 Sesión guardada en DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return True
    except Exception as e:
        print(f"❌ Error guardando sesión en DB: {e}")
        return False

def cargar_sesion_guardada():
    """Carga la sesión guardada desde la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("📭 No existe archivo de sesión en DB")
            return None, None, 0
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_existe = cursor.fetchone()
        
        if not tabla_existe:
            conn.close()
            print("📭 No existe tabla de sesión en DB")
            return None, None, 0
        
        cursor.execute('SELECT DISTINCT parte_fija, meta FROM sesion_actual LIMIT 1')
        info_sesion = cursor.fetchone()
        
        if not info_sesion:
            conn.close()
            print("📭 No hay datos de sesión en DB")
            return None, None, 0
        
        parte_fija, meta = info_sesion
        
        cursor.execute('SELECT codigo FROM sesion_actual ORDER BY orden')
        filas = cursor.fetchall()
        codigos = [fila[0] for fila in filas if fila[0]]
        
        conn.close()
        
        print(f"📂 Sesión cargada desde DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return codigos, parte_fija, meta
        
    except Exception as e:
        print(f"❌ Error cargando sesión desde DB: {e}")
        return None, None, 0

def eliminar_sesion_guardada():
    """Elimina la sesión guardada de la base de datos"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if os.path.exists(archivo_path):
            conn = sqlite3.connect(archivo_path)
            cursor = conn.cursor()
            
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
            tabla_existe = cursor.fetchone()
            
            if tabla_existe:
                cursor.execute('DELETE FROM sesion_actual')
                conn.commit()
                print("🗑️ Sesión eliminada de la base de datos")
            
            conn.close()
            return True
    except Exception as e:
        print(f"❌ Error eliminando sesión de DB: {e}")
    return False

def verificar_contenido_sesion_db():
    """Función de diagnóstico para verificar el contenido de la sesión en DB"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("🔍 DIAGNÓSTICO: No existe archivo de sesión DB")
            return False
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tablas = cursor.fetchall()
        print(f"🔍 DIAGNÓSTICO: Tablas en DB: {tablas}")
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_sesion = cursor.fetchone()
        
        if not tabla_sesion:
            print("🔍 DIAGNÓSTICO: No existe tabla 'sesion_actual'")
            conn.close()
            return False
        
        cursor.execute('SELECT COUNT(*) FROM sesion_actual')
        count = cursor.fetchone()[0]
        print(f"🔍 DIAGNÓSTICO: {count} registros en tabla 'sesion_actual'")
        
        if count > 0:
            cursor.execute('SELECT codigo, parte_fija, meta FROM sesion_actual LIMIT 5')
            registros = cursor.fetchall()
            print(f"🔍 DIAGNÓSTICO: Primeros registros: {registros}")
        
        conn.close()
        return count > 0
        
    except Exception as e:
        print(f"❌ Error en diagnóstico DB: {e}")
        return False

def buscar_reseteos_en_codigo():
    """Busca en el código dónde se podría estar reseteando la sesión"""
    puntos_reseteo = [
        "Función: resetear_sesion_completo",
        "Función: resetear",
        "Función: eliminar_sesion_guardada",
        "Llamada a os.remove",
        "DELETE FROM sesion_actual",
        "codigos.clear()",
    ]
    
    print("🔍 PUNTOS DONDE SE PODRÍA ESTAR RESETEANDO LA SESIÓN:")
    for punto in puntos_reseteo:
        print(f"   - {punto}")

class MouseApp:
    def __init__(self, parent=None, control_visibilidad=None):
        self.sistema_db = SistemaAuditekDB()
        self.control_visibilidad = control_visibilidad
        self.letrero_temporal = None
        
        # VARIABLE NUEVA: Controlar si ya se buscó una etiqueta
        self.etiqueta_cargada = False
        self.etiqueta_actual = None
        
        # NUEVAS VARIABLES PARA PARPADEO DE BORDES
        self.parpadeando = False
        self.parpadeo_activo = False
        self.colores_borde_mouse = ['#2196F3', '#2196F3']
        self.grosor_borde_mouse = [4, 10]
        
        self.inicializar_datos()
        self.crear_ventana_mouse(parent)
        self.letrero_temporal = LetreroTemporal(self.root_mouse)
        self.texto_original = "¡ESCANEA EL NÚMERO DE PARTE A TRABAJAR!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Parte Cargado"
        self._mutex_activo = False
        self._ultimo_codigo = None
        self._ultimo_tiempo = 0.0
        self.deshabilitar_entrada_inicial()
        
        self.root_mouse.after(500, self.iniciar_parpadeo_mouse)

    def resetear_etiqueta_completo(self):
        """Resetea completamente la etiqueta para permitir buscar una nueva"""
        self.etiqueta_cargada = False
        self.etiqueta_actual = None
        self.resetear_etiqueta_principal()
        print("✅ Etiqueta reseteada - Listo para buscar nueva etiqueta")
    
    def mostrar_mensaje_etiqueta_ya_cargada(self):
        """Muestra mensaje cuando ya hay una etiqueta cargada"""
        ventana_info = tk.Toplevel(self.root_mouse)
        ventana_info.title("⚠️ ETIQUETA YA CARGADA")
        ventana_info.geometry("400x200+500+400")
        ventana_info.configure(bg='#fff3e0')
        ventana_info.attributes("-topmost", True)
        ventana_info.resizable(False, False)
        
        ventana_info.grab_set()
        ventana_info.focus_force()
        
        frame_principal = tk.Frame(ventana_info, bg='#fff3e0', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono = tk.Label(frame_principal, text="ℹ️", font=("Arial", 24), 
                        bg='#fff3e0', fg='#f57c00')
        icono.pack(pady=(0, 10))
        
        mensaje = tk.Label(frame_principal, 
                         text="Ya hay una etiqueta cargada para trabajar.\n\n"
                              "Si necesitas cambiar de etiqueta,\n"
                              "usa el botón '🔄 Restablecer' en la ventana principal.",
                         font=("Segoe UI", 12),
                         bg='#fff3e0', fg='#333333',
                         justify="center")
        mensaje.pack(pady=(0, 20))
        
        def cerrar():
            ventana_info.destroy()
            self.entrada_mouse.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO",
                         command=cerrar,
                         font=("Segoe UI", 11),
                         bg="#f57c00", fg="white",
                         padx=20, pady=8)
        btn_ok.pack()
        btn_ok.focus()
        
        ventana_info.bind("<Return>", lambda e: cerrar())

    def deshabilitar_entrada_inicial(self):
        """Deshabilita la entrada de MOUSE por 7 segundos al inicio - VERSIÓN SIMPLE"""
        print("⏳ Deshabilitando MOUSE por 7 segundos para carga inicial...")
        
        self.ventana_bloqueo = tk.Toplevel(self.root_mouse)
        self.ventana_bloqueo.title("Cargando...")
        self.ventana_bloqueo.geometry("780x585+0+420")
        self.ventana_bloqueo.configure(bg='gray')
        self.ventana_bloqueo.overrideredirect(True)
        self.ventana_bloqueo.attributes("-topmost", True)
        
        self.ventana_bloqueo.grab_set()
        
        self.entrada_mouse.config(state="disabled")
        
        frame_msg = tk.Frame(self.ventana_bloqueo, bg='yellow', bd=3, relief='ridge')
        frame_msg.place(relx=0.5, rely=0.5, anchor='center', width=400, height=150)
        
        tk.Label(
            frame_msg,
            text="⏳ INICIALIZANDO NICELABEL",
            font=("Segoe UI", 16, "bold"),
            bg='yellow',
            fg='black'
        ).pack(pady=(20, 10))
        
        def parpadear(label):
            color = label.cget("bg")
            nuevo = "yellow" if color == "orange" else "orange"
            label.config(bg=nuevo)
            label.after(500, parpadear, label)

        lbl = tk.Label(
            frame_msg,
            text="¡¡.. ESPERE POR FAVOR ..!!",
            font=("Segoe UI", 14, "bold"),
            bg="yellow",
            fg="black",
            padx=10,
            pady=5
        )
        lbl.pack()

        parpadear(lbl)

        
        self.contador = 15
        self.label_contador = tk.Label(
            frame_msg,
            text=f"Tiempo restante: {self.contador}s",
            font=("Segoe UI", 14, "bold"),
            bg='yellow',
            fg='red'
        )
        self.label_contador.pack(pady=10)
        
        self.detener_parpadeo_mouse()
        
        letrero = self.mostrar_letrero_mouse("⏳ CARGANDO NICELABEL...", 3000)
        
        self.iniciar_cuenta_regresiva()
        
        self.root_mouse.after(15000, self.habilitar_entrada_inicial_simple)

    def iniciar_cuenta_regresiva(self):
        """Actualiza el contador regresivo"""
        if self.contador > 0:
            self.contador -= 1
            if hasattr(self, 'label_contador') and self.label_contador:
                if self.contador > 0:
                    self.label_contador.config(text=f"Tiempo restante: {self.contador}s")
                    self.root_mouse.after(1000, self.iniciar_cuenta_regresiva)
                else:
                    self.label_contador.config(text="¡LISTO!")

    def habilitar_entrada_inicial_simple(self):
        """Habilita la entrada de MOUSE - VERSIÓN CORREGIDA PARA MANTENER EL FOCO"""
        print("✅ Habilitando MOUSE después de carga inicial")
        
        if hasattr(self, 'ventana_bloqueo') and self.ventana_bloqueo:
            try:
                self.ventana_bloqueo.grab_release()
                self.ventana_bloqueo.destroy()
                delattr(self, 'ventana_bloqueo')
            except:
                pass
        
        self.entrada_mouse.config(state="normal")
        
        self.iniciar_parpadeo_mouse()
        
        def establecer_foco_despues():
            self.root_mouse.lift()
            self.root_mouse.focus_force()
            
            self.entrada_mouse.focus_set()
            self.entrada_mouse.icursor(tk.END)
            
            self.root_mouse.attributes('-topmost', True)
            
            self.root_mouse.after(1000, self.verificar_sesion_al_habilitar_mouse)
            
            print("🎯 FOCO ESTABLECIDO EN MOUSE")
        
        self.root_mouse.after(100, establecer_foco_despues)

    def verificar_sesion_al_habilitar_mouse(self):
        """Verifica si hay sesión guardada cuando se habilita MOUSE"""
        print("🔍 VERIFICANDO SESIÓN DESPUÉS DE HABILITAR MOUSE...")
        
        if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
            self.app_bloqueo.verificar_sesion_disponible()
        else:
            print("⚠️ No se puede acceder a app_bloqueo para verificar sesión")

    def iniciar_parpadeo_mouse(self):
        """Inicia el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo:
            self.parpadeo_activo = True
            self.parpadeando = True
            self.ejecutar_parpadeo_mouse()
            print("🖱️ INICIANDO PARPADEO DE BORDE EN MOUSE")

    def detener_parpadeo_mouse(self):
        """Detiene el efecto de parpadeo para el borde de MOUSE"""
        self.parpadeo_activo = False
        self.parpadeando = False
        try:
            self.entrada_mouse.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN MOUSE")
        except:
            pass

    def ejecutar_parpadeo_mouse(self):
        """Ejecuta el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo or not self.entrada_mouse.winfo_exists():
            return

        if self.parpadeando:
            color = self.colores_borde_mouse[0]
            grosor = self.grosor_borde_mouse[1]
        else:
            color = self.colores_borde_mouse[1]
            grosor = self.grosor_borde_mouse[0]
        
        self.entrada_mouse.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando = not self.parpadeando
        self.root_mouse.after(500, self.ejecutar_parpadeo_mouse)

    def mostrar_letrero_mouse(self, mensaje, duracion=2500):
        """Muestra letrero temporal para operaciones de mouse"""
        if not self.root_mouse or not hasattr(self.root_mouse, 'winfo_exists') or not self.root_mouse.winfo_exists():
            print("⚠️ No se puede mostrar letrero: ventana raíz no disponible")
            return None
        
        if not self.letrero_temporal:
            try:
                self.letrero_temporal = LetreroTemporal(self.root_mouse)
            except Exception as e:
                print(f"❌ Error creando letrero temporal: {e}")
                return None
        
        try:
            return self.letrero_temporal.mostrar_letrero(mensaje, duracion)
        except Exception as e:
            print(f"❌ Error mostrando letrero: {e}")
            return None
        
    def inicializar_datos(self):
        """SIMPLIFICAR - La BD ya se inicializa sola"""
        try:
            # ✅ REEMPLAZA TODO EL CÓDIGO DE ESTE MÉTODO CON ESTO:
            stats = self.sistema_db.obtener_estadisticas()
            print(f"✅ Base de datos lista. Productos: {stats.get('total_productos', 0)}")
            
            # Esto ya no es necesario, pero lo dejamos por compatibilidad
            self.lista_codigos = []
            
        except Exception as e:
            print(f"Error inicializando datos desde BD: {e}")
            import traceback
            traceback.print_exc()

            print(f"📁 Cargando archivo: {db_path}")

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                self.lista_codigos = self.df[self.columna_codigos].astype(str).tolist()
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []

    def crear_ventana_mouse(self, parent):
        self.root_mouse = tk.Toplevel(parent)
        self.root_mouse.title("MOUSE SCAN APP")
        self.root_mouse.geometry("780x585+0+420")
        self.root_mouse.overrideredirect(True)
        self.root_mouse.attributes("-topmost", True)
        self.root_mouse.protocol("WM_DELETE_WINDOW", self.intentar_cerrar_mouse)
        self.root_mouse.resizable(False, False)
        self.root_mouse.configure(bg="SystemButtonFace")
        
        self.texto_original = "¡ESCANEA EL NÚMERO DE PARTE A TRABAJAR!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Parte Cargado"


        frame_instruccion = tk.Frame(self.root_mouse, bg="SystemButtonFace")
        frame_instruccion.pack(pady=60)

        self.etiqueta_principal = ttk.Label(
            frame_instruccion,
            text=self.texto_original,
            font=("Segoe UI", 22, "bold"),
            foreground="#d32f2f",
            background="SystemButtonFace",
            justify="center"
        )
        self.etiqueta_principal.pack(side="top", pady=(0, 10))

        self.label_icono = ttk.Label(
            frame_instruccion,
            text="👇",
            font=("Segoe UI", 40),
            background="SystemButtonFace"
        )
        self.label_icono.pack(side="top")

        self.entrada_mouse = tk.Entry(
            self.root_mouse, 
            font=("Consolas", 30),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entrada_mouse.pack(ipady=5, padx=20, fill="x", pady=(20, 0))
        self.entrada_mouse.focus()
        self.entrada_mouse.focus_force()
        self.entrada_mouse.bind("<Return>", self.procesar_codigo)

        self.resultado_mouse = ttk.Label(self.root_mouse, text="", font=("Segoe UI", 30), foreground="blue")
        self.resultado_mouse.pack(pady=10)

        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

    def procesar_codigo(self, event=None):
        # ✅ VERIFICAR SI YA SE CARGÓ UNA ETIQUETA
        if self.etiqueta_cargada:
            self.mostrar_mensaje_etiqueta_ya_cargada()
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
            return
        
        codigo = self.entrada_mouse.get().strip()
        if not codigo:
            return
        
        print(f"📥 Código recibido para buscar etiqueta: '{codigo}'")
        
        self.entrada_mouse.delete(0, tk.END)
        self.entrada_mouse.config(state="disabled")
        
        self.detener_parpadeo_mouse()
        
        letrero_instance = self.mostrar_letrero_mouse("🔍 PROCESANDO CÓDIGO ESCANEADO...")
        
        self.ocultar_ventana_pequena()
        
        def procesar_en_hilo():
            try:
                codigo_limpio = self.limpiar_codigo(codigo)
                codigo_formateado = self.formatear_codigo(codigo_limpio)
                print(f"🔄 Código limpiado: '{codigo_limpio}', formateado: '{codigo_formateado}'")
                
                self.verificar_posiciones(codigo_formateado)
                
                numero = self.buscar_mejor_codigo(codigo_formateado)
                
                if letrero_instance:
                    letrero_instance.cerrar_letrero()

                self.root_mouse.after(0, lambda: self.finalizar_procesamiento(numero, codigo))
            except Exception as e:
                self.root_mouse.after(0, lambda: self.rehabilitar_entrada_y_mostrar_error(e))
                
        def rehabilitar_entrada_y_mostrar_error(error):
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.focus()
            print(f"❌ Error procesando código: {error}")
            self.mostrar_ventana_pequena()
        
        threading.Thread(target=procesar_en_hilo, daemon=True).start()

    def mostrar_alerta_parte_no_encontrada(self, codigo):
        """Muestra alerta cuando no se encuentra el código de parte en la base de datos"""
        ventana_alerta = tk.Toplevel(self.root_mouse)
        ventana_alerta.title("❌ CÓDIGO NO ENCONTRADO")
        ventana_alerta.geometry("600x400+500+300")
        ventana_alerta.configure(bg='#fff3cd')
        ventana_alerta.attributes("-topmost", True)
        ventana_alerta.resizable(False, False)
        
        ventana_alerta.grab_set()
        ventana_alerta.focus_force()
        
        frame_principal = tk.Frame(ventana_alerta, bg='#fff3cd', padx=25, pady=25)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 32), 
                              bg='#fff3cd', fg='#856404')
        icono_label.pack(pady=(0, 15))
        
        titulo_label = tk.Label(frame_principal, text="CÓDIGO NO ENCONTRADO", 
                              font=("Segoe UI", 18, "bold"), 
                              bg='#fff3cd', fg='#856404')
        titulo_label.pack(pady=(0, 20))
        
        mensaje_label = tk.Label(frame_principal, 
                               text=f"No se encontró el código en la base de datos:\n\n"
                                    f"📋 CÓDIGO ESCANEADO: {codigo}\n\n"
                                    f"🔍 El código no existe en la base de datos 'Etiqueta AUDI interna.xls'\n\n"
                                    f"📝 Verifique que el código sea correcto o contacte al administrador.",
                               font=("Segoe UI", 12), 
                               bg='#fff3cd', fg='#333333',
                               justify="left", wraplength=500)
        mensaje_label.pack(pady=(0, 25))
        
        def cerrar_alerta():
            ventana_alerta.destroy()
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO", 
                         command=cerrar_alerta,
                         font=("Segoe UI", 12, "bold"),
                         bg="#856404", fg="white",
                         padx=30, pady=10,
                         relief="flat")
        btn_ok.pack(pady=10)
        btn_ok.focus()
        
        ventana_alerta.bind("<Return>", lambda e: cerrar_alerta())
        ventana_alerta.lift()
        ventana_alerta.attributes('-topmost', True)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    def limpiar_codigo(self, texto):
        texto = texto.upper()
        
        patron_codigo = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron_codigo, texto)
        
        if match:
            codigo_correcto = match.group(1)
            print(f"✅ Código limpio exacto: {codigo_correcto}")
            return codigo_correcto
        
        texto_sin_espacios = texto.replace(" ", "")
        match_sin_espacios = re.search(patron_codigo, texto_sin_espacios)
        if match_sin_espacios:
            codigo_correcto = match_sin_espacios.group(1)
            print(f"✅ Código limpio exacto (sin espacios): {codigo_correcto}")
            return codigo_correcto
        
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, texto_sin_espacios)
        if match_flexible:
            codigo_flexible = match_flexible.group(1)
            if len(codigo_flexible) > 12:
                codigo_flexible = codigo_flexible[:12]
            print(f"✅ Código limpio flexible: {codigo_flexible}")
            return codigo_flexible
        
        fallback = re.findall(r'8M[A-Z0-9]{9,}', texto_sin_espacios)
        if fallback:
            codigo_fallback = fallback[0][:12]
            print(f"✅ Código limpio fallback: {codigo_fallback}")
            return codigo_fallback
        
        return texto_sin_espacios

    def formatear_codigo(self, codigo):
        if ' ' in codigo:
            return codigo
            
        pattern = re.match(r'(8M[ABCMS])(\d{3})(\d{3})([A-Z0-9]{2,5})', codigo)
        if pattern:
            partes = list(filter(None, pattern.groups()))
            if len(partes) == 4:
                return f"{partes[0]} {partes[1]} {partes[2]} {partes[3]}"
            elif len(partes) == 3:
                return f"{partes[0]} {partes[1]} {partes[2]}"
            else:
                return ' '.join(partes)
        return codigo

    def buscar_mejor_codigo(self, codigo_formateado):
        try:
            codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_formateado)
            print(f"🔍 Buscando en Excel: '{codigo_busqueda}'")
            
            # Buscar en el DataFrame (archivo Excel)
            if not hasattr(self, 'df') or self.df.empty:
                print("❌ DataFrame no cargado")
                return None
            
            # Buscar en la columna de códigos
            if not hasattr(self, 'columna_codigos'):
                print("❌ Columna de códigos no identificada")
                return None
            
            # Buscar coincidencia exacta
            coincidencias = []
            for i, codigo_lista in enumerate(self.lista_codigos):
                if codigo_busqueda == codigo_lista:
                    print(f"✅ Coincidencia EXACTA encontrada en posición {i}: '{codigo_lista}'")
                    return self.procesar_coincidencia(i)
                elif codigo_busqueda in codigo_lista:
                    coincidencias.append((i, codigo_lista))
            
            # Si no hay coincidencia exacta, usar la primera parcial
            if coincidencias:
                print(f"✅ Coincidencia PARCIAL encontrada en posición {coincidencias[0][0]}: '{coincidencias[0][1]}'")
                return self.procesar_coincidencia(coincidencias[0][0])
            
            # Si no hay nada, usar fuzzy matching
            if self.lista_codigos:
                from fuzzywuzzy import process
                resultado = process.extractOne(codigo_busqueda, self.lista_codigos)
                if resultado and resultado[1] > 80:  # Umbral del 80%
                    mejor_match, score = resultado
                    print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
                    
                    for i, codigo_lista in enumerate(self.lista_codigos):
                        if codigo_lista == mejor_match:
                            print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                            return self.procesar_coincidencia(i)
            
            print(f"❌ Código no encontrado en Excel: {codigo_busqueda}")
            
            # Mostrar los códigos disponibles para diagnóstico
            print(f"📋 Códigos disponibles en Excel ({len(self.lista_codigos)}):")
            for i, cod in enumerate(self.lista_codigos[:10]):  # Mostrar primeros 10
                print(f"   {i+1}. {cod}")
            
            return None
                
        except Exception as e:
            print(f"❌ Error buscando en Excel: {e}")
            import traceback
            traceback.print_exc()
            return None

    def normalizar_codigo_para_busqueda(self, codigo):
        codigo_limpio = re.sub(r'\s+', '', str(codigo).upper())
        return codigo_limpio

    def procesar_coincidencia(self, index):
        try:
            if index < 0 or index >= len(self.df):
                print(f"❌ Índice inválido: {index}")
                return None
                
            print(f"📊 Procesando fila {index+1} del DataFrame")
            print(f"📋 DataFrame tiene {len(self.df)} filas")
            
            std_pack = None
            try:
                std_pack_raw = self.df.iloc[index]['STD Pack']
                if pd.isna(std_pack_raw):
                    std_pack = None
                    print(f"⚠️ STD Pack está vacío en fila {index+1}")
                else:
                    try:
                        std_pack = int(std_pack_raw)
                        print(f"📦 STD Pack encontrado: {std_pack}")
                    except Exception as e:
                        std_pack = std_pack_raw
                        print(f"📦 STD Pack (no numérico): {std_pack}")
            except Exception as e:
                print(f"⚠️ Error obteniendo STD Pack: {e}")
                std_pack = None

            try:
                if std_pack is not None:
                    meta_path = recurso_absoluto("meta_value.txt")
                    with open(meta_path, "w", encoding="utf-8") as f:
                        f.write(str(std_pack))
                    print(f"💾 STD Pack guardado: {std_pack}")
                else:
                    if os.path.exists("meta_value.txt"):
                        os.remove("meta_value.txt")
                        print("📦 STD Pack removido (no disponible)")
            except Exception as e:
                print(f"⚠️ Error guardando meta value: {e}")

            return index + 1
            
        except Exception as e:
            print(f"❌ Error procesando coincidencia: {e}")
            return None

    def extraer_parte_principal(self, codigo):
        patron = r'(8M[ABCMS]\d{6})'
        match = re.match(patron, codigo)
        if match:
            return match.group(1)
        
        if len(codigo) >= 9:
            return codigo[:9]
        
        return codigo

    def verificar_posiciones(self, codigo_buscado):
        codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_buscado)
        parte_principal = self.extraer_parte_principal(codigo_busqueda)
        
        print(f"🔍 VERIFICACIÓN DE POSICIONES:")
        print(f"   Código buscado: '{codigo_buscado}'")
        print(f"   Código normalizado: '{codigo_busqueda}'")
        print(f"   Parte principal: '{parte_principal}'")
        
        coincidencias = []
        for i, codigo_lista in enumerate(self.lista_codigos):
            parte_lista = self.extraer_parte_principal(codigo_lista)
            if parte_principal == parte_lista:
                coincidencias.append((i, codigo_lista))
        
        print(f"   Coincidencias encontradas: {len(coincidencias)}")
        for pos, codigo in coincidencias:
            print(f"     Posición {pos}: '{codigo}' (fila {pos+1})")
        
        return coincidencias

    def buscar_por_parte_fija(self, parte_fija):
        try:
            if not parte_fija or not self.lista_codigos:
                print("❌ No hay parte fija o lista de códigos vacía")
                return None
                
            parte_fija_normalizada = self.normalizar_codigo_para_busqueda(parte_fija)
            print(f"🔍 Buscando por parte fija: '{parte_fija}' -> '{parte_fija_normalizada}'")
            
            for i, codigo_lista in enumerate(self.lista_codigos):
                if parte_fija_normalizada in codigo_lista:
                    print(f"✅ Coincidencia encontrada en posición {i}: '{codigo_lista}'")
                    return self.procesar_coincidencia(i)
            
            resultado = process.extractOne(parte_fija_normalizada, self.lista_codigos)
            if resultado and resultado[1] > 90:
                mejor_match, score = resultado
                print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
                
                for i, codigo_lista in enumerate(self.lista_codigos):
                    if codigo_lista == mejor_match:
                        print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                        return self.procesar_coincidencia(i)
            
            print(f"❌ No se encontró coincidencia para parte fija: {parte_fija}")
            return None
            
        except Exception as e:
            print(f"❌ Error en buscar_por_parte_fija: {e}")
            return None

    def procesar_parte_fija_cargada(self, parte_fija):
        print(f"🔄 PROCESANDO PARTE FIJA CARGADA: {parte_fija}")
        
        letrero_instance = self.mostrar_letrero_mouse("🔍 BUSCANDO PARTE FIJA EN BASE DE DATOS...")
        
        self.ocultar_ventana_pequena()
        
        self.detener_parpadeo_mouse()
        
        numero = self.buscar_por_parte_fija(parte_fija)
        
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        
        if numero is not None:
            print(f"🎯 Número encontrado para parte fija: Fila {numero}")
            
            self.actualizar_etiqueta_principal("✅ Número de Parte Cargado")
            
            self.establecer_parte_cargada()
            
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
                return True
            else:
                self.resultado_mouse.config(text="❌ No se pudo cargar la etiqueta", foreground="red")
                self.iniciar_parpadeo_mouse()
                self.mostrar_ventana_pequena()
                return False
        else:
            print(f"❌ No se encontró la parte fija en la base de datos: {parte_fija}")
            self.resultado_mouse.config(text="❌ Parte fija no encontrada en BD", foreground="red")
            self.iniciar_parpadeo_mouse()
            self.mostrar_ventana_pequena()
            return False

    def actualizar_etiqueta_principal(self, nuevo_texto):
        try:
            if hasattr(self, 'etiqueta_principal'):
                self.etiqueta_principal.config(text=nuevo_texto)
                print(f"✅ Texto actualizado a: {nuevo_texto}")
        except Exception as e:
            print(f"❌ Error actualizando etiqueta principal: {e}")

    def establecer_parte_cargada(self, etiqueta_info=None):
        """Establece el texto de parte cargada y cambia el icono a bien hecho"""
        try:
            if hasattr(self, 'etiqueta_principal') and hasattr(self, 'texto_parte_cargada'):
                self.etiqueta_principal.config(text=self.texto_parte_cargada)
            
            if hasattr(self, 'label_icono'):
                self.label_icono.config(text="👍", foreground="#4CAF50")
            
            self.detener_parpadeo_mouse()
            
            # ✅ MARCAR QUE YA SE CARGÓ UNA ETIQUETA
            self.etiqueta_cargada = True
            if etiqueta_info:
                self.etiqueta_actual = etiqueta_info
            
            print("✅ Etiqueta cargada - Marcada como 'ya cargada'")
        except Exception as e:
            print(f"❌ Error estableciendo parte cargada: {e}")

    def resetear_etiqueta_principal(self):
        """Vuelve a mostrar el texto original de escaneo y el icono de mano abajo"""
        try:
            if hasattr(self, 'etiqueta_principal') and hasattr(self, 'texto_original'):
                self.etiqueta_principal.config(text=self.texto_original)
            
            if hasattr(self, 'label_icono'):
                self.label_icono.config(text="👇", foreground="black")
            
            self.iniciar_parpadeo_mouse()
            print("✅ Texto e icono resetados a estado inicial - Parpadeo reiniciado")
        except Exception as e:
            print(f"❌ Error reseteando etiqueta principal: {e}")

    def finalizar_procesamiento(self, numero, codigo_original):
        if numero is not None:
            print(f"🎯 Número final enviado a NiceLabel: {numero}")
            
            letrero_nice = self.mostrar_letrero_mouse("🖱️ ENVIANDO A NICELABEL...")
            
            ok = self.enviar_a_nicelabel(numero)
            
            if letrero_nice:
                letrero_nice.cerrar_letrero()
            
            if ok:
                self.establecer_parte_cargada()
                
                parte_fija = self.detectar_parte_fija(codigo_original)
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                    self.app_bloqueo.establecer_parte_fija_desde_mouse(parte_fija)
                
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
            else:
                self.resultado_mouse.config(text="❌ No se pudo enviar el código, Abre NiceLabel", foreground="red")
                self.entrada_mouse.config(state="normal")
                self.entrada_mouse.focus()
                self.resetear_etiqueta_principal()
                self.mostrar_ventana_pequena()
        else:
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.focus()
            self.resetear_etiqueta_principal()
            self.mostrar_ventana_pequena()
            self.mostrar_alerta_parte_no_encontrada(codigo_original)

    def get_std_pack_from_file(self):
        """Obtiene el STD Pack del archivo meta_value.txt"""
        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                with open(meta_path, 'r', encoding='utf-8') as f:
                    content = f.read().strip()
                    if content:
                        return int(float(content))
        except:
            pass
        return 0

    def inicializar_datos(self):
        try:
            db_path = recurso_absoluto('Etiqueta AUDI interna.xls')
            
            # Verificar si el archivo existe
            if not os.path.exists(db_path):
                # Intentar con diferentes extensiones
                archivos_posibles = [
                    'Etiqueta AUDI interna.xls',
                    'Etiqueta AUDI interna.xlsx', 
                    'Etiqueta AUDI interna.db',
                    'Etiqueta AUDI interna.sqlite'
                ]
                
                for archivo in archivos_posibles:
                    ruta_alternativa = recurso_absoluto(archivo)
                    if os.path.exists(ruta_alternativa):
                        db_path = ruta_alternativa
                        print(f"✅ Archivo encontrado: {db_path}")
                        break
                else:
                    print("Advertencia: No se encontró ningún archivo de datos")
                    self.df = pd.DataFrame()
                    self.lista_codigos = []
                    return

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente', 'Código Cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                # Normalizar todos los códigos para búsqueda
                self.lista_codigos = [self.normalizar_codigo_para_busqueda(str(codigo)) 
                                    for codigo in self.df[self.columna_codigos]]
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
                print(f"📋 Códigos disponibles: {self.lista_codigos}")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []



    def detectar_parte_fija(self, codigo):
        codigo_limpio = self.limpiar_codigo(codigo)
        print(f"🎯 Detectando parte fija de: '{codigo}' -> '{codigo_limpio}'")
        
        patron = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron, codigo_limpio)
        
        if match:
            parte_fija = match.group(1)
            print(f"🎯 Parte fija detectada en MOUSE: {parte_fija}")
            return parte_fija
        
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, codigo_limpio)
        
        if match_flexible:
            parte_fija = match_flexible.group(1)
            print(f"🎯 Parte fija flexible detectada: {parte_fija}")
            return parte_fija
        
        patron_principal = r'(8M[ABCMS]\d{6})'
        match_principal = re.search(patron_principal, codigo_limpio)
        
        if match_principal:
            parte_principal = match_principal.group(1)
            print(f"🎯 Parte principal detectada (fallback): {parte_principal}")
            return parte_principal
        
        if len(codigo_limpio) >= 12:
            parte_fija = codigo_limpio[:12]
            print(f"🎯 Parte fija fallback (12 chars): {parte_fija}")
            return parte_fija
        
        print(f"🎯 Parte fija usando código completo limpio: {codigo_limpio}")
        return codigo_limpio

    def ocultar_ventana_pequena(self):
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.mostrar()

    def obtener_hwnd_nicelabel(self):
        hwnd_result = None
        def callback(hwnd, _):
            nonlocal hwnd_result
            if hwnd_result:
                return
            if not win32gui.IsWindowVisible(hwnd):
                return
            titulo = win32gui.GetWindowText(hwnd).lower()
            if "nicelabel print" in titulo:
                hwnd_result = hwnd
        win32gui.EnumWindows(callback, None)
        return hwnd_result

    def enfocar_nicelabel(self):
        hwnd = self.obtener_hwnd_nicelabel()
        if hwnd:
            try:
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd)
                win32gui.BringWindowToTop(hwnd)
                time.sleep(0.5)
                return True
            except Exception:
                pass
        return False

    def enviar_con_doble_clic(self, numero):
        import pyautogui
        import signal
        import time

        pyautogui.FAILSAFE = False
        pyautogui.PAUSE = 0
        pyautogui.MINIMUM_DURATION = 0
        pyautogui.MINIMUM_SLEEP = 0

        VENTANA_DOBLE_ESCANEO = 0.25

        if self._mutex_activo:
            return False

        ahora = time.perf_counter()

        if (
            self._ultimo_codigo == numero and
            (ahora - self._ultimo_tiempo) < VENTANA_DOBLE_ESCANEO
        ):
            return False

        self._mutex_activo = True
        self._ultimo_codigo = numero
        self._ultimo_tiempo = ahora

        signal.signal(signal.SIGINT, signal.SIG_IGN)

        atomic_ok = False
        letrero = None

        try:
            letrero = self.mostrar_letrero_mouse("⚡")

            if not self.enfocar_nicelabel():
                return False

            pyautogui.click(206, 1006, clicks=2, interval=0)

            pyautogui.hotkey('ctrl', 'a')
            pyautogui.press('delete')
            pyautogui.press('delete')

            pyautogui.write(str(numero), interval=0)
            pyautogui.press('enter')
            pyautogui.press('tab')

            atomic_ok = True

        finally:
            if not atomic_ok:
                try:
                    pyautogui.hotkey('ctrl', 'a')
                    pyautogui.press('delete')
                except:
                    pass

            if letrero:
                letrero.cerrar_letrero()

            self._mutex_activo = False
            signal.signal(signal.SIGINT, signal.default_int_handler)

        return atomic_ok

    def enviar_a_nicelabel(self, numero):
        resultado = self.enviar_con_doble_clic(numero)
        
        if resultado:
            self.root_mouse.after(1000, self.mostrar_ventana_pequena)
        else:
            self.mostrar_ventana_pequena()
            
        return resultado

    def enfocar_ventana_bloqueo(self):
        def callback(hwnd, _):
            if "Escáner de Códigos" in win32gui.GetWindowText(hwnd):
                try:
                    if win32gui.IsIconic(hwnd):
                        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                    win32gui.SetForegroundWindow(hwnd)
                    win32gui.BringWindowToTop(hwnd)
                except Exception:
                    pass
        win32gui.EnumWindows(callback, None)

    def observar_estado_bloqueo(self):
        ruta = "estado_bloqueo.txt"
        estado_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()

                    if estado != estado_anterior:
                        estado_anterior = estado

                        if estado == "IMPRESION_ACTIVA":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._desactivar_entrada_mouse)

                        elif estado == "MOUSE_ACTIVO":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._activar_entrada_mouse)
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="disabled")
        except Exception:
            pass

    def _activar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="normal")
            self.root_mouse.configure(bg="SystemButtonFace")
        except Exception:
            pass

    def intentar_cerrar_mouse(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                print("🔴 CERRANDO MOUSE APP...")
                
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo and self.app_bloqueo.codigos:
                    print(f"💾 Guardando sesión desde MOUSE: {len(self.app_bloqueo.codigos)} códigos")
                    guardar_sesion_actual(self.app_bloqueo.codigos, self.app_bloqueo.parte_fija, self.app_bloqueo.meta)
                
                self.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                
                self.root_mouse.destroy()
                
                if not hasattr(self, 'app_bloqueo') or not self.app_bloqueo.root.winfo_exists():
                    cerrar_todo_al_salir()
                    
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root_mouse)
        ventana_cierre.title("Cerrar MOUSE")
        ventana_cierre.geometry("330x150+600+400")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar la Aplicacion:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

def _titulo(hwnd):
    try:
        return win32gui.GetWindowText(hwnd)
    except:
      return ""

def ventana_nicelabel():
    hwnd_result = None
    def callback(hwnd, _):
        nonlocal hwnd_result
        if hwnd_result: return
        if not win32gui.IsWindowVisible(hwnd): return
        titulo = _titulo(hwnd).lower()
        if "nicelabel print" in titulo:
            hwnd_result = hwnd
    win32gui.EnumWindows(callback, None)
    return hwnd_result

def enfocar(hwnd):
    try:
        if hwnd:
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            win32gui.BringWindowToTop(hwnd)
            return True
    except Exception:
        pass
    return False

def imprimir_en_nicelabel(ventana_escaner=None):
    temp_root = tk.Tk()
    temp_root.withdraw()
    letrero_temp = LetreroTemporal(temp_root)
    letrero_instance = letrero_temp.mostrar_letrero("🖨️ PREPARANDO IMPRESIÓN EN NICELABEL...", 3000)
    
    hwnd_nice = ventana_nicelabel()
    if hwnd_nice and enfocar(hwnd_nice):
        pyautogui.press('tab', presses=1, interval=0.1)
        time.sleep(0.2)
        pyautogui.press('enter')
        time.sleep(0.4)
        pyautogui.press('tab', presses=13, interval=0.1)
        time.sleep(0.2)
        
        mover_mouse_y_doble_clic()

        if ventana_escaner:
            hwnd_escaner = ventana_escaner.winfo_id()
            try:
                win32gui.ShowWindow(hwnd_escaner, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd_escaner)
                win32gui.BringWindowToTop(hwnd_escaner)
            except Exception:
                pass
        
        temp_root.after(3100, lambda: [letrero_instance.cerrar_letrero(), temp_root.destroy()])
        return True
    else:
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        temp_root.destroy()
        messagebox.showerror("Error", "No se encontró la ventana de NiceLabel abierta")
        return False

class VentanaBlanca:
    def __init__(self, parent):
        self.parent = parent
        self.total_meta = 0
        self.actual_contador = 0
        self.crear_ventana_blanca()
        
    def crear_ventana_blanca(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("780x199+0+220")
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        self.frame_contadores = tk.Frame(main_frame, bg='white')
        self.frame_contadores.pack(fill="x", pady=(0, 15))

        self.frame_contadores.grid_columnconfigure(0, weight=1)
        self.frame_contadores.grid_columnconfigure(1, weight=1)
        self.frame_contadores.grid_rowconfigure(0, weight=1)

        self.frame_total = tk.Frame(self.frame_contadores, bg='#2e7d32', bd=2, relief=tk.RIDGE)
        self.frame_total.grid(row=0, column=0, sticky="nsew", padx=(10, 5), pady=5)

        self.label_total = tk.Label(
            self.frame_total,
            text="TOTAL CODIGOS A ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.label_total.pack(pady=(20,5))

        self.contador_total = tk.Label(
            self.frame_total,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.contador_total.pack(pady=(5,20))

        self.frame_faltantes = tk.Frame(self.frame_contadores, bg='white', bd=2, relief=tk.RIDGE)
        self.frame_faltantes.grid(row=0, column=1, sticky="nsew", padx=(5,10), pady=5)

        self.label_faltantes = tk.Label(
            self.frame_faltantes, 
            text="FALTAN CODIGOS POR ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.label_faltantes.pack(pady=(20,5))

        self.contador_faltantes = tk.Label(
            self.frame_faltantes,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.contador_faltantes.pack(pady=(5,20))

        self.ventana.deiconify()
        self.ventana.lift()
    
    def actualizar_contador(self, total_meta, actual_escaneados):
        self.total_meta = total_meta
        self.actual_contador = actual_escaneados
        faltantes = total_meta - actual_escaneados

        if faltantes < 0:
            faltantes = 0

        self.contador_faltantes.config(text=str(faltantes))

        self.contador_total.config(text=str(total_meta))

        self.label_total.config(text="TOTAL CODIGOS A ESCANEAR:")

        if faltantes == 0:
            self.contador_faltantes.config(fg='#d32f2f')
            self.label_faltantes.config(text="TOTAL CODIGOS POR ESCANEAR:", fg='#d32f2f')
        elif faltantes > 0:
            self.contador_faltantes.config(fg='#d32f2f')
            self.label_faltantes.config(text="FALTAN CODIGOS POR ESCANEAR:", fg='#d32f2f')
        else:
            self.contador_faltantes.config(fg='#FF9800')
            self.label_faltantes.config(text="ESTADO INCONSISTENTE", fg='#FF9800')
        
        print(f"📊 Contador actualizado: Meta={total_meta}, Escaneados={actual_escaneados}, Faltantes={faltantes}")

class VentanaBlanca2:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_blanca2()
        
    def mantener_arriba_sin_foco(self):
        if self.ventana.winfo_exists():
            self.ventana.lift()
            self.ventana.attributes("-topmost", True)
            self.ventana.after(500, self.mantener_arriba_sin_foco)

    def crear_ventana_blanca2(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1920x80+0+1020")
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)

        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=30, pady=30)

        info_frame = tk.Frame(main_frame, bg='white')
        info_frame.pack(fill="both", expand=True)

        label_footer = tk.Label(
            main_frame, 
            text="© 2025 Luis Enrique Santiago Pérez. Todos los derechos reservados.", 
            font=("Arial", 10, "bold"), 
            fg="gray",
            bg='white'
        )
        label_footer.pack(side="bottom", pady=0)

        self.actualizar_informacion()

        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.attributes("-topmost", True)
        self.mantener_arriba_sin_foco()
        
    def actualizar_informacion(self):
        try:
            self.ventana.after(5000, self.actualizar_informacion)
            
        except Exception:
            pass
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()

class VentanaTransparente:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_transparente()
        
    def crear_ventana_transparente(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1180x860+760+234")
        self.ventana.configure(bg='black')
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.2)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        self.configurar_click_through()
        
        self.ventana.deiconify()
        
    def configurar_click_through(self):
        try:
            import ctypes
            from ctypes import wintypes
            
            hwnd = ctypes.windll.user32.GetParent(self.ventana.winfo_id())
            
            GWL_EXSTYLE = -20
            WS_EX_LAYERED = 0x00080000
            WS_EX_TRANSPARENT = 0x00000020
            
            ex_style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            
            nuevo_style = ex_style | WS_EX_LAYERED | WS_EX_TRANSPARENT
            
            ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, nuevo_style)
            
            ctypes.windll.user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0020)
            
            print("✅ Ventana configurada correctamente para pasar clics")
            
        except Exception as e:
            print(f"❌ Error configurando click-through: {e}")
            self.ventana.attributes("-alpha", 0.0)
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()

class VentanaPequena:
    def __init__(self, parent):
        self.parent = parent
        self.visible = False
        self.crear_ventana_pequena()
        
        self.mostrar_inmediato()
        
    def crear_ventana_pequena(self):
        self.ventana = tk.Toplevel(self.parent)
        
        ancho = 1000
        alto = 100
        x = 150 + (260 - ancho) // 2
        y = 234 + (1600 - alto) // 2
        
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.ventana.configure(bg='white')
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white', padx=10, pady=10)
        main_frame.pack(fill="both", expand=True)
        
        self.mensaje = tk.Label(
            main_frame,
            text="🖱️ ESCANEA EN MOUSE",
            font=("Segoe UI", 14, "bold"),
            bg='white',
            fg='#2c3e50'
        )
        self.mensaje.pack(expand=True)
        
        print("✅ Ventana pequeña creada")
    
    def mostrar_inmediato(self):
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA (inmediato)")
    
    def mostrar(self):
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA")
    
    def ocultar(self):
        if self.ventana.winfo_exists() and self.visible:
            self.ventana.withdraw()
            self.visible = False
            print("👁️ Ventana pequeña OCULTADA")

class AppBloqueo:
    def __init__(self, root, cantidad=5, control_visibilidad=None):
        self.root = root
        self.codigos = []
        
        # ✅ VARIABLES NUEVAS PARA CAJA VIRTUAL
        self.caja_virtual_id = None
        self.std_pack_guardado = 0
        
        self.sistema_db = SistemaAuditekDB()
        self.contador_cajas = ContadorCajas(self.sistema_db)
        self.numero_caja_actual = self.contador_cajas.obtener_ultimo_numero_caja()
        self.caja_id_actual = None
        
        self.parciales_manager = ParcialesManager(root, self)
        self.meta = 0
        self.parte_fija = None
        self.control_visibilidad = control_visibilidad
        self.sesion_cargada = False
        
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        self.colores_borde_escanero = ['#2196F3', '#2196F3']
        self.grosor_borde_escanero = [4, 10]
        
        self.letrero_temporal = LetreroTemporal(self.root)

        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                os.remove(meta_path)
                print("🗑️ Archivo meta_value.txt eliminado para empezar en 0")
        except:
            pass
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)

        self.root.title("Escáner de Códigos")
        self.root.geometry("1922x235+0+0")  
        self.root.configure(bg="#f5f5f5")
        self.root.attributes("-topmost", True)
        self.root.overrideredirect(True)
        self.root.protocol("WM_DELETE_WINDOW", self.intentar_cerrar)

        style = ttk.Style()
        style.configure("TButton", font=("Segoe UI", 11), padding=6)
        style.configure("TEntry", font=("Segoe UI", 12))
        style.configure("TLabel", font=("Segoe UI", 12), background="#f5f5f5")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")

        main_frame = tk.Frame(self.root, bg="#f5f5f5", padx=20, pady=10)
        main_frame.pack(expand=True, fill="both")

        self.bloque_frame = tk.Frame(main_frame, bg="#ffffff", width=400, relief=tk.RIDGE, bd=2)
        self.bloque_frame.pack(side="left", fill="y", padx=(0, 20), pady=5)

        try:
            img = Image.open(recurso_absoluto("logo.png"))
            img = img.resize((200, 80), Image.Resampling.LANCZOS)
            self.logo_img = ImageTk.PhotoImage(img)
            lbl_logo = tk.Label(self.bloque_frame, image=self.logo_img, bg="white")
            lbl_logo.pack(pady=(15, 10))
            
            btn_cerrar_programa = ttk.Button(
                self.bloque_frame, 
                text="❌ Cerrar Programa", 
                command=self.intentar_cerrar,
                style="Danger.TButton"
            )
            btn_cerrar_programa.pack(pady=(0, 5))
            
        except Exception:
            btn_cerrar_programa = ttk.Button(
                self.bloque_frame, 
                text="❌ Cerrar Programa", 
                command=self.intentar_cerrar,
                style="Danger.TButton"
            )
            btn_cerrar_programa.pack(pady=(20, 5))

        self.escaner_frame = tk.Frame(main_frame, bg="#f5f5f5")
        self.escaner_frame.pack(side="left", expand=True, fill="both", padx=15, pady=5)

        self.frame_parte_fija = tk.Frame(
            self.escaner_frame,
            bg="#e8f4fd",
            relief=tk.RIDGE,
            bd=2,
            height=60
        )
        self.frame_parte_fija.pack(fill="x", pady=(0, 5))
        self.frame_parte_fija.pack_propagate(False)

        self.frame_parte_fija.grid_rowconfigure(0, weight=0)
        self.frame_parte_fija.grid_rowconfigure(1, weight=1)
        self.frame_parte_fija.grid_columnconfigure(0, weight=1)

        self.label_instruccion = ttk.Label(
            self.frame_parte_fija,
            text="🔍 Esperando Número de Parte...",
            font=("Segoe UI", 10, "bold"),
            background="#e8f4fd",
            anchor="w"
        )
        self.label_instruccion.grid(row=0, column=0, sticky="nw", padx=10, pady=(2, 0))

        self.label_parte_fija = ttk.Label(
            self.frame_parte_fija,
            text="NINGUNO",
            font=("Consolas", 68, "bold"),
            foreground="red",
            background="#e8f4fd",
            anchor="center"
        )
        self.label_parte_fija.grid(row=0, column=0, sticky="nsew", padx=500, pady=(0, 0))

        top_section_frame = tk.Frame(self.escaner_frame, bg="#f5f5f5", height=50)
        top_section_frame.pack(fill="x", pady=(0, 0))
        top_section_frame.pack_propagate(False)

        letrero_frame = tk.Frame(top_section_frame, bg="#fff3cd")
        letrero_frame.pack(side="left", fill="both", expand=True, padx=(1, 1), pady=1)

        self.icono_manita_escanero = tk.Label(
            letrero_frame,
            text="",
            font=("Segoe UI", 24),
            bg="#fff3cd",
            fg="#000000"
        )
        self.icono_manita_escanero.pack(side="left", padx=(10, 5))

        letrero_zona = tk.Label(
            letrero_frame,
            text="⚠️ ZONA DE ESCANEO DE CÓDIGOS A CONTAR ⚠️",
            font=("Segoe UI", 20, "bold"),
            bg="#fff3cd",
            fg="#856404",
            relief=tk.RIDGE,
            bd=1,
            padx=1,
            pady=1
        )
        letrero_zona.pack(side="left", fill="both", expand=True)

        botones_derecha = tk.Frame(top_section_frame, bg="#f5f5f5")
        botones_derecha.pack(side="right")        
        
        # 🔴 BOTÓN ACTUALIZADO: Ahora dice "🗑️ Eliminar Caja"
        btn_eliminar_caja = ttk.Button(botones_derecha, text="🗑️ Eliminar Caja", 
                                    command=self.mostrar_parciales, 
                                    style="Danger.TButton")
        btn_eliminar_caja.pack(side="left", padx=(0, 5))
        
        btn_buscar = ttk.Button(botones_derecha, text="🔍 Buscar/Eliminar", 
                              command=self.mostrar_buscador, style="Warning.TButton")
        btn_buscar.pack(side="left", padx=(0, 5))
        
        btn_resetear = ttk.Button(botones_derecha, text="🔄 Restablecer", 
                                command=self.solicitar_resetear_sesion, style="Warning.TButton")
        btn_resetear.pack(side="left", padx=(0, 5))

        self.entry = tk.Entry(
            self.escaner_frame, 
            font=("Segoe UI", 15),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entry.pack(fill="x", pady=(0, 0), ipady=8)
        self.entry.focus()
        self.entry.bind("<Return>", self.agregar_codigo)

        self.lista = tk.Listbox(self.escaner_frame, height=4, font=("Segoe UI", 10))
        self.lista.pack(fill="both", expand=True, pady=(0, 5))

        style.configure("Warning.TButton", background="#f0ad4e", foreground="black")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")
        
        threading.Thread(target=self.observar_cambios_meta, daemon=True).start()
        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

        self.letrero_temporal = None
        try:
            self.letrero_temporal = LetreroTemporal(self.root)
        except Exception as e:
            print(f"⚠️ Error creando letrero temporal principal: {e}")
            self.letrero_temporal = None

        self.root.after(1000, self.ejecutar_mouse_inicio)
        self.root.after(2000, self.verificar_inicio_parpadeo)

    def verificar_asociacion_codigos_caja(self, numero_caja):
        """Verifica que los códigos estén correctamente asociados a una caja"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT id FROM contador_cajas WHERE numero_caja = ?', (numero_caja,))
            caja_id = cursor.fetchone()
            
            if caja_id:
                cursor.execute('SELECT COUNT(*) FROM escaneos WHERE sesion_id = ?', (caja_id[0],))
                count = cursor.fetchone()[0]
                
                cursor.execute('SELECT codigo FROM escaneos WHERE sesion_id = ? LIMIT 5', (caja_id[0],))
                ejemplos = cursor.fetchall()
                
                conn.close()
                
                print(f"🔍 VERIFICACIÓN CAJA #{numero_caja}:")
                print(f"   ID de caja: {caja_id[0]}")
                print(f"   Códigos asociados: {count}")
                if count > 0:
                    print(f"   Primeros 5 códigos:")
                    for i, (codigo,) in enumerate(ejemplos, 1):
                        print(f"   {i}. {codigo}")
                return count
            else:
                print(f"❌ Caja #{numero_caja} no encontrada")
                return 0
                
        except Exception as e:
            print(f"❌ Error verificando asociación: {e}")
            return 0

    def mostrar_parciales(self):
        """Muestra la ventana de gestión de parciales"""
        self.parciales_manager.mostrar_eliminacion_caja_por_codigo()

    def mostrar_letrero_seguro(self, mensaje, duracion=3000):
        if not self.letrero_temporal:
            try:
                self.letrero_temporal = LetreroTemporal(self.root)
            except Exception as e:
                print(f"❌ No se pudo crear letrero temporal: {e}")
                return None
        
        try:
            return self.letrero_temporal.mostrar_letrero(mensaje, duracion)
        except Exception as e:
            print(f"❌ Error mostrando letrero: {e}")
            return None

    def eliminar_sesion_sin_cargar(self, codigos):
        if codigos:
            print(f"🔥 Eliminando {len(codigos)} códigos de la base de datos...")
            for codigo in codigos:
                try:
                    self.sistema_db.eliminar_escaneo(codigo)
                    print(f"✅ Código eliminado de BD: {codigo}")
                except Exception as e:
                    print(f"❌ ERROR eliminando {codigo} de BD: {e}")

        eliminar_sesion_guardada()

    def intentar_cerrar(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                print("🔴 CERRANDO APLICACIÓN COMPLETA...")
                
                if self.codigos:
                    print(f"💾 Guardando sesión antes de cerrar: {len(self.codigos)} códigos")
                    guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
                
                if hasattr(self, 'mouse_app') and self.mouse_app:
                    self.mouse_app.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                
                self.root.quit()
                self.root.destroy()
                
                cerrar_todo_al_salir()
                
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root)
        ventana_cierre.title("Cerrar Programa")
        ventana_cierre.geometry("330x150+90+400")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar la Aplicacion:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

    def mostrar_opciones_caja_detectada(self, caja_info, codigo_escaneado):
        """Muestra opciones cuando se detecta que un código pertenece a una caja existente"""
        ventana_opciones = tk.Toplevel(self.root)
        ventana_opciones.title("⚠️ CÓDIGO PERTENECE A CAJA EXISTENTE")
        ventana_opciones.geometry("600x500+500+300")
        ventana_opciones.configure(bg='#fff3cd')
        ventana_opciones.attributes("-topmost", True)
        ventana_opciones.resizable(False, False)
        
        ventana_opciones.grab_set()
        ventana_opciones.focus_force()
        
        main_frame = tk.Frame(ventana_opciones, bg='#fff3cd', padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)
        
        icono = tk.Label(main_frame, text="⚠️", font=("Arial", 32),
                        bg='#fff3cd', fg='#f57c00')
        icono.pack(pady=(0, 15))
        
        info_text = f"""📦 **CÓDIGO PERTENECE A CAJA EXISTENTE**

🔖 CÓDIGO ESCANEADO: {codigo_escaneado}
📦 CAJA: #{caja_info['numero_caja']}
🔢 IDENTIFICADOR: {caja_info['codigo_identificador']}
📋 PARTE: {caja_info['parte_fija']}
📊 TOTAL PIEZAS: {caja_info['total_escaneados']}
📅 FECHA: {caja_info['fecha_completado']}

¿Qué deseas hacer?"""
        
        info = tk.Label(main_frame, text=info_text,
                       font=("Segoe UI", 11),
                       bg='#fff3cd', fg='#333333',
                       justify="left")
        info.pack(pady=(0, 25))
        
        def ver_detalles():
            ventana_opciones.destroy()
            self.parciales_manager.mostrar_detalle_caja(caja_info)
        
        def eliminar_caja():
            ventana_opciones.destroy()
            self.parciales_manager.eliminar_caja_desde_detalle(caja_info)
        
        def continuar():
            ventana_opciones.destroy()
            self.entry.delete(0, tk.END)
            self.entry.focus()
            messagebox.showinfo("Continuar", 
                              "Puedes continuar escaneando normalmente.\n"
                              "Este código no será agregado ya que pertenece a una caja existente.")
        
        btn_frame = tk.Frame(main_frame, bg='#fff3cd')
        btn_frame.pack(fill='x', pady=(0, 15))
        
        btn_detalles = tk.Button(btn_frame, text="👁️ Ver Detalles",
                               command=ver_detalles,
                               font=("Segoe UI", 11),
                               bg="#2196F3", fg="white",
                               padx=15, pady=8,
                               width=15)
        btn_detalles.pack(side='left', padx=(0, 10))
        
        btn_eliminar = tk.Button(btn_frame, text="🗑️ Eliminar Caja",
                               command=eliminar_caja,
                               font=("Segoe UI", 11),
                               bg="#f44336", fg="white",
                               padx=15, pady=8,
                               width=15)
        btn_eliminar.pack(side='left', padx=(0, 10))
        
        btn_continuar = tk.Button(main_frame, text="Continuar Escaneando",
                                command=continuar,
                                font=("Segoe UI", 11, "bold"),
                                bg="#4CAF50", fg="white",
                                padx=20, pady=8)
        btn_continuar.pack()
        btn_continuar.focus()
        
        ventana_opciones.bind("<Return>", lambda e: continuar())

    def iniciar_parpadeo_escanero(self):
        """Inicia el efecto de parpadeo para el borde de ESCANEO"""
        if not self.parpadeo_escanero_activo:
            self.parpadeo_escanero_activo = True
            self.parpadeando_escanero = True
            self.ejecutar_parpadeo_escanero()
            # MOSTRAR MANITA AL INICIAR PARPADEO
            self.mostrar_manita_escanero()  # <-- Esto debe llamar al método definido
            print("🎯 INICIANDO PARPADEO DE BORDE EN ESCANEO")

    def detener_parpadeo_escanero(self):
        """Detiene el efecto de parpadeo para el borde de ESCANEO"""
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        # Restaurar borde normal
        try:
            self.entry.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            # OCULTAR MANITA AL DETENER PARPADEO
            self.ocultar_manita_escanero()  # <-- Esto debe llamar al método definido
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN ESCANEO")
        except:
            pass

    def mostrar_manita_escanero(self):
        """Muestra el icono de manita en el escaneo"""
        if hasattr(self, 'icono_manita_escanero'):
            try:
                self.icono_manita_escanero.config(text="👇")
                print("✅ Manita mostrada en escaneo")
            except Exception as e:
                print(f"⚠️ Error mostrando manita: {e}")

    def ocultar_manita_escanero(self):
        """Oculta el icono de manita en el escaneo"""
        if hasattr(self, 'icono_manita_escanero'):
            try:
                self.icono_manita_escanero.config(text="")
                print("✅ Manita ocultada en escaneo")
            except Exception as e:
                print(f"⚠️ Error ocultando manita: {e}")


    def ejecutar_parpadeo_escanero(self):
        """Ejecuta el efecto de parpadeo para el borde de ESCANEO"""
        if not self.parpadeo_escanero_activo or not self.entry.winfo_exists():
            return

        if self.parpadeando_escanero:
            # Estado 1 - borde verde grueso
            color = self.colores_borde_escanero[0]  # Verde
            grosor = self.grosor_borde_escanero[1]  # 8px (grueso)
        else:
            # Estado 2 - borde naranja menos grueso
            color = self.colores_borde_escanero[1]  # Naranja
            grosor = self.grosor_borde_escanero[0]  # 4px (menos grueso)
        
        # Aplicar borde con efecto de parpadeo
        self.entry.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando_escanero = not self.parpadeando_escanero
        # Parpadeo más rápido (500ms = medio segundo)
        self.root.after(500, self.ejecutar_parpadeo_escanero)

    def ejecutar_mouse_inicio(self):
        """Ejecuta el movimiento del mouse al iniciar el programa"""
        print("🖱️ Ejecutando movimiento de mouse al inicio...")
        # Mostrar letrero durante la operación
        self.letrero_temporal.mostrar_letrero("🖱️ INICIALIZANDO POSICIÓN DE MOUSE...", 1500)
        #mover_mouse_y_doble_clic()

    def mostrar_ventana_pequena_despues_reset(self):
        """Muestra la ventana pequeña después de resetear"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()
            
        # ✅ Asegurar que el mouse esté enfocado
        if hasattr(self, 'mouse_app') and self.mouse_app:
            try:
                self.mouse_app.root_mouse.lift()
                self.mouse_app.root_mouse.focus_force()
                self.mouse_app.entrada_mouse.focus()
                print("✅ Mouse enfocado después de mostrar ventana pequeña")
            except Exception as e:
                print(f"⚠️ Error enfocando mouse: {e}")
    def guardar_sesion_actual(self):
        """Guarda la sesión actual llamando a la función externa"""
        try:
            success = guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
            if success:
                print(f"💾 Sesión guardada: {len(self.codigos)} códigos, parte: {self.parte_fija}")
            else:
                print("❌ Error al guardar sesión")
        except Exception as e:
            print(f"❌ Error en guardar_sesion_actual: {e}")

    def verificar_sesion_disponible(self, forzar_ahora=False):
        """Verifica si hay una sesión guardada disponible al iniciar el programa"""
        print("🔍 EJECUTANDO VERIFICACIÓN DE SESIÓN AL INICIAR...")
        
        # Verificar si MOUSE está habilitado antes de mostrar el diálogo
        if not forzar_ahora:
            if hasattr(self, 'mouse_app'):
                try:
                    # Verificar si el campo de MOUSE está deshabilitado (todavía en carga)
                    if self.mouse_app.entrada_mouse.cget('state') == 'disabled':
                        print("⏳ MOUSE aún deshabilitado, esperando...")
                        # Intentar nuevamente en 2 segundos
                        self.root.after(2000, self.verificar_sesion_disponible)
                        return
                except Exception as e:
                    print(f"⚠️ Error verificando estado de MOUSE: {e}")
        
        # Diagnóstico adicional
        verificar_contenido_sesion_db()
        
        codigos, parte_fija, meta = cargar_sesion_guardada()
        
        print(f"🔍 RESULTADO CARGA SESIÓN: {len(codigos) if codigos else 0} códigos, parte: {parte_fija}, meta: {meta}")
        
        if codigos and len(codigos) > 0:
            # ✅ OCULTAR VENTANA PEQUEÑA MIENTRAS SE PREGUNTA AL USUARIO
            # self.ocultar_ventana_pequena()
            
            # ✅ MOSTRAR ALERTA EN PRIMER PLANO CON MÁS OPCIONES
            respuesta = self.mostrar_dialogo_sesion_guardada(len(codigos), parte_fija, meta)
            
            if respuesta == "cargar":
                self.cargar_sesion_en_programa(codigos, parte_fija, meta)
            elif respuesta == "eliminar_sin_cargar":
                self.eliminar_sesion_sin_cargar(codigos)
            else:  # "eliminar"
                print("🔍 Usuario decidió solo eliminar el archivo de sesión")
                eliminar_sesion_guardada()
                # ✅ MOSTRAR VENTANA PEQUEÑA SI EL USUARIO DECIDIÓ NO CARGAR
                self.mostrar_ventana_pequena()
        else:
            print("🔍 No se encontró sesión para cargar al iniciar")
            # ✅ MOSTRAR VENTANA PEQUEÑA SI NO HAY SESIÓN
            self.mostrar_ventana_pequena()

    def mostrar_dialogo_sesion_guardada(self, cantidad_codigos, parte_fija, meta):
        """Muestra el diálogo de sesión guardada con mejor manejo de foco"""
        # Crear ventana de diálogo
        dialogo = tk.Toplevel(self.root)
        dialogo.title("📂 SESIÓN GUARDADA DISPONIBLE")
        dialogo.geometry("550x500+500+300")  # Más alto para incluir nueva opción
        dialogo.configure(bg='#e8f4fd')
        dialogo.attributes("-topmost", True)
        dialogo.resizable(False, False)
        
        # Centrar en la pantalla
        dialogo.update_idletasks()
        width = dialogo.winfo_width()
        height = dialogo.winfo_height()
        x = (dialogo.winfo_screenwidth() // 2) - (width // 2)
        y = (dialogo.winfo_screenheight() // 2) - (height // 2)
        dialogo.geometry(f'{width}x{height}+{x}+{y}')
        
        # Hacerla modal
        dialogo.grab_set()
        dialogo.focus_force()
        dialogo.lift()
        
        frame_principal = tk.Frame(dialogo, bg='#FFD700', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        # Icono
        icono = tk.Label(frame_principal, text="📂", font=("Arial", 32), 
                        bg='#FFD700', fg='#2196F3')
        icono.pack(pady=(0, 10))
        
        # Título
        titulo = tk.Label(frame_principal, text="!! SESION DE CAJA PARCIAL \n NO BORRADA HA SIDO ENCONTRADA!!", 
                        font=("Segoe UI", 20, "bold"), 
                        bg='#FFD700', fg='#f32121')
        titulo.pack(pady=(0, 15))
        
        # Información
        info_text = f"• {cantidad_codigos} códigos escaneados\n"
        if parte_fija:
            info_text += f"• Parte fija: {parte_fija}\n"
        info_text += f"• Meta: {meta}\n\n"
        info_text += "¿Qué deseas hacer?\n\n"
        
        info = tk.Label(frame_principal, text=info_text, 
                        font=("Segoe UI", 11), 
                        bg='#FFD700', fg='#333333',
                        justify="left")
        info.pack(pady=(0, 25))
        
        respuesta = [None]  # Usar lista para modificar desde funciones internas
        
        def cargar_sesion():
            respuesta[0] = "cargar"
            dialogo.destroy()
        
        def eliminar_sin_cargar():
            respuesta[0] = "eliminar_sin_cargar"
            dialogo.destroy()
        
        # Frame para botones
        frame_botones = tk.Frame(frame_principal, bg='#e8f4fd')
        frame_botones.pack()
        
        # Botón 1: Cargar sesión
        btn_cargar = tk.Button(frame_botones, text="SÍ, CARGAR", 
                            command=cargar_sesion,
                            font=("Segoe UI", 11, "bold"),
                            bg="#4CAF50", fg="white",
                            padx=20, pady=8,
                            relief="flat",
                            width=15)
        btn_cargar.grid(row=0, column=0, padx=(0, 10), pady=5)
        
        # Botón 2: Eliminar sin cargar
        btn_eliminar_sc = tk.Button(frame_botones, text="NO, ELIMINAR CÓDIGOS", 
                                command=eliminar_sin_cargar,
                            font=("Segoe UI", 11),
                            bg="#f44336", fg="white",
                            padx=20, pady=8,
                            relief="flat",
                            width=15)
        btn_eliminar_sc.grid(row=0, column=1, padx=(0, 10), pady=5)
        
        # Configurar atajos de teclado
        dialogo.bind('<Return>', lambda e: cargar_sesion())
        dialogo.bind('<Escape>', lambda e: eliminar_sesion())
        
        # Traer al frente y mantener foco
        dialogo.lift()
        #dialogo.focus_force()
        
        # Esperar a que se cierre el diálogo
        dialogo.wait_window()
        
        return respuesta[0]

    def cargar_sesion_en_programa(self, codigos, parte_fija, meta):
        """Carga la sesión en el programa con el proceso secuencial correcto"""
        print("🔄 INICIANDO CARGA SECUENCIAL DE SESIÓN...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A CARGAR SESIÓN
        self.ocultar_ventana_pequena()
        self.root.after(2000, self.verificar_inicio_parpadeo)
        
        # PASO 1: PRIMERO PROCESAR LA PARTE FIJA EN MOUSE
        if parte_fija and hasattr(self, 'mouse_app'):
            print(f"📤 PASO 1: Enviando parte fija a MOUSE: {parte_fija}")
            
            # DETENER PARPADEO DE MOUSE ANTES DE PROCESAR
            self.mouse_app.detener_parpadeo_mouse()
            
            # Procesar la parte fija en MOUSE
            resultado_mouse = self.mouse_app.procesar_parte_fija_cargada(parte_fija)
            
            if not resultado_mouse:
                # ✅ MOSTRAR VENTANA PEQUEÑA SI HUBO ERROR
                self.mostrar_ventana_pequena()
                # REINICIAR PARPADEO DE MOUSE SI HUBO ERROR
                self.mouse_app.iniciar_parpadeo_mouse()
                messagebox.showerror("Error", 
                                f"No se pudo cargar la etiqueta para la parte fija:\n\n"
                                f"📋 {parte_fija}\n\n"
                                f"Verifique que la parte exista en la base de datos.")
                return
            else:
                # ✅ PARTE FIJA PROCESADA EXITOSAMENTE - CAMBIAR ICONO A 👍
                print("✅ Parte fija procesada exitosamente - Cambiando icono a 'bien hecho'")
        
        # PASO 2: LIMPIAR SESIÓN ANTERIOR Y CARGAR NUEVA
        print(f"📥 PASO 2: Cargando {len(codigos)} códigos en la sesión")
        
        # Limpiar sesión actual completamente
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # Cargar nueva sesión
        self.codigos = codigos.copy()
        self.parte_fija = parte_fija
        self.meta = meta
        self.sesion_cargada = True

        # Actualizar interfaz
        for i, codigo in enumerate(self.codigos, 1):
            self.lista.insert(tk.END, f"{i}. {codigo}")
        
        # Actualizar letrero de parte fija
        if self.parte_fija:
            self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
            self.label_parte_fija.config(text=self.parte_fija, foreground="green")
        else:
            self.label_instruccion.config(text="🔍 Esperando Número de Parte...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
        
        # PASO 3: ELIMINAR SESIÓN GUARDADA (PERO NO LOS CÓDIGOS DEL HISTORIAL)
        print("🗑️ PASO 3: Eliminando sesión guardada...")
        
        # Eliminar sesión guardada de la base de datos
        eliminar_sesion_guardada()
        
        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))
        
        # ✅ VERIFICAR SI EL ICONO SE CAMBIÓ CORRECTAMENTE
        if parte_fija and hasattr(self, 'mouse_app'):
            # Verificar si el icono está en estado "bien hecho"
            if (hasattr(self.mouse_app, 'label_icono') and 
                self.mouse_app.label_icono.cget('text') != "👍"):
                print("⚠️ Icono no cambió correctamente, forzando cambio...")
                self.mouse_app.establecer_parte_cargada()
        
        # ✅ MANEJO DE PARPADEO SEGÚN ESTADO DE LA SESIÓN
        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            # SI YA ESTÁ COMPLETA, DETENER PARPADEO DE ESCANEO Y REINICIAR MOUSE
            self.detener_parpadeo_escanero()
            self.mouse_app.iniciar_parpadeo_mouse()
            # Mostrar ventana pequeña inmediatamente
            self.mostrar_ventana_pequena()
            messagebox.showinfo("Sesión Cargada", 
                            f"Sesión cargada exitosamente.\n"
                            f"Ya se alcanzó la meta de {self.meta} códigos.\n"
                            f"Presiona 'Restablecimiento de sesión' si deseas empezar de nuevo.")
        else:
            self.entry.config(state=tk.NORMAL)
            # SI NO ESTÁ COMPLETA, ESCANEO DEBE SEGUIR PARPADEANDO
            self.iniciar_parpadeo_escanero()
            print("✅ Sesión cargada - Escaneo listo para continuar")
        
        print("✅ CARGA SECUENCIAL COMPLETADA")

    def normalizar_codigo(self, codigo):
        """
        Normaliza código para comparación consistente
        - Convierte a mayúsculas
        - Elimina TODOS los espacios
        - Elimina TODOS los caracteres especiales (guiones, puntos, etc.)
        - Mantiene solo letras y números
        """
        if not codigo:
            return ""
        
        # Convertir a mayúsculas y eliminar espacios
        codigo_normalizado = str(codigo).upper().replace(" ", "")
        
        # Eliminar TODOS los caracteres no alfanuméricos
        codigo_normalizado = re.sub(r'[^A-Z0-9]', '', codigo_normalizado)
        
        print(f"🔧 NORMALIZACIÓN: '{codigo}' -> '{codigo_normalizado}'")
        return codigo_normalizado


    def establecer_parte_fija_desde_mouse(self, parte_fija):
        """Establece la parte fija detectada por MOUSE y la muestra en el letrero"""
        if len(parte_fija) > 12:
            parte_fija = parte_fija[:12]
        
        self.parte_fija = parte_fija
        
        print(f"✅ PARTE FIJA ESTABLECIDA: {parte_fija}")
        
        self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
        self.label_parte_fija.config(text=parte_fija, foreground="green")
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # INICIAR PARPADEO EN ESCANEO CUANDO SE ESTABLECE LA PARTE FIJA
        self.iniciar_parpadeo_escanero()
        
        # Guardar sesión actual
        self.guardar_sesion_actual()

    def validar_contra_parte_fija(self, codigo_normalizado):
        """Valida que el código normalizado contenga la parte fija establecida"""
        if not self.parte_fija:
            return False, "No se ha detectado formato desde MOUSE.\n\nPrimero escanee un código en la ventana MOUSE para detectar el formato."
        
        # Normalizar también la parte fija para comparación
        parte_fija_normalizada = self.normalizar_codigo(self.parte_fija)
        
        if parte_fija_normalizada in codigo_normalizado:
            return True, "OK"
        else:
            mensaje = f"""EL CÓDIGO ESCANEADO NO COINCIDE CON EL FORMATO REQUERIDO

📋 FORMATO ESPERADO: {self.parte_fija}
🔧 FORMATO NORMALIZADO: {parte_fija_normalizada}
📥 CÓDIGO RECIBIDO: {codigo_normalizado}

🚫 SOLO SE ACEPTAN CÓDIGOS QUE CONTENGAN: {self.parte_fija}

Por favor, escanee únicamente códigos que correspondan al formato detectado."""
            return False, mensaje

    def solicitar_resetear_sesion(self):
        """Solicita contraseña para reestablecer COMPLETAMENTE y buscar nueva etiqueta"""
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                self.resetear_sesion_completo()  # ✅ Este SÍ transfiere a MOUSE
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)

    def resetear_sesion_completo(self):
        """Reseteo COMPLETO - Solo se ejecuta con el botón 'Reestablecer'"""
        print("🔄 RESETEANDO COMPLETAMENTE - BUSCAR NUEVA ETIQUETA...")
        
        # Mostrar letrero
        letrero = self.letrero_temporal.mostrar_letrero("🔄 BUSCANDO NUEVA ETIQUETA...", 2000)
        
        # ✅ CORREGIDO: DETENER PARPADEO DE ESCANEO
        self.detener_parpadeo_escanero()
        
        # 1. Eliminar códigos de la base de datos (opcional)
        codigos_a_eliminar = self.codigos.copy()
        if codigos_a_eliminar:
            print(f"🗑️ Eliminando {len(codigos_a_eliminar)} códigos de BD...")
            for codigo in codigos_a_eliminar:
                self.sistema_db.eliminar_escaneo(codigo)
        
        # 2. Limpiar sesión actual COMPLETAMENTE
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        self.entry.config(state=tk.DISABLED)  # ✅ DESHABILITAR ESCANEO
        self.entry.delete(0, tk.END)
        
        # ✅ CRÍTICO: Resetear parte fija y meta
        self.parte_fija = None
        self.meta = 0
        self.sesion_cargada = False
        
        # 3. Actualizar interfaz
        self.label_instruccion.config(text="🔍 Esperando Número de Parte...")
        self.label_parte_fija.config(text="NINGUNO", foreground="red")
        
        # 4. ✅ TRANSFERIR CONTROL A MOUSE
        if hasattr(self, 'mouse_app') and self.mouse_app:
            # Resetear etiqueta en MOUSE
            self.mouse_app.resetear_etiqueta_principal()
            
            # ✅ HABILITAR MOUSE
            self.mouse_app.entrada_mouse.config(state="normal")
            self.mouse_app.entrada_mouse.delete(0, tk.END)
            
            # ✅ INICIAR PARPADEO EN MOUSE
            self.mouse_app.iniciar_parpadeo_mouse()
            
            # ✅ ENFOCAR MOUSE
            self.mouse_app.root_mouse.lift()
            self.mouse_app.root_mouse.focus_force()
            self.mouse_app.entrada_mouse.focus()
            
            print("✅ MOUSE habilitado para buscar nueva etiqueta")
        
        # 5. Resetear contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)
        
        # 6. Eliminar sesión guardada
        eliminar_sesion_guardada()
        
        # 7. ✅ ESTABLECER ESTADO "MOUSE_ACTIVO"
        with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
            f.write("MOUSE_ACTIVO")
        
        # 8. Ejecutar movimiento de mouse
        print("🖱️ Ejecutando movimiento de mouse...")
        mover_mouse_y_doble_clic()
        
        # 9. ✅ Mostrar ventana pequeña (indica que MOUSE está activo)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()
        
        # 10. ✅ Ocultar manita del escaneo
        self.ocultar_manita_escanero()
        
        print("✅ RESETEO COMPLETO - MOUSE ACTIVO PARA NUEVA ETIQUETA")
        

    def mostrar_buscador(self):
        """Muestra la ventana de búsqueda usando el buscador_codigos"""
        if hasattr(self, 'buscador_codigos') and self.buscador_codigos:
            self.buscador_codigos.mostrar_buscador()
        else:
            print("❌ Error: Buscador no inicializado")
            messagebox.showerror("Error", "El buscador de códigos no está disponible")
    
    def mostrar_control(self):
        if hasattr(self, 'control_visibilidad'):
            self.control_visibilidad.mostrar_control_visibilidad()

    def observar_estado_bloqueo(self):
        ruta_estado = "estado_bloqueo.txt"
        while True:
            try:
                archivo_path = recurso_absoluto(ruta_estado)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()
                    
                    if estado == "MOUSE_ACTIVO":
                        if self.root.winfo_exists():
                            self.root.after(0, self._desactivar_entrada)
                    elif estado == "IMPRESION_ACTIVA":
                        if self.root.winfo_exists():
                            self.root.after(0, self._activar_entrada)
                            
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada(self):
        try:
            self.entry.config(state=tk.DISABLED)
        except Exception:
            pass

    def _activar_entrada(self):
        try:
            self.entry.config(state=tk.NORMAL)
            self.entry.focus()
        except Exception:
            pass

    def observar_cambios_meta(self):
        ruta_meta = "meta_value.txt"
        tiempo_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta_meta)
                if os.path.exists(archivo_path):
                    tiempo_mod = os.path.getmtime(archivo_path)
                    if tiempo_anterior is None or tiempo_mod != tiempo_anterior:
                        tiempo_anterior = tiempo_mod

                        with open(archivo_path, "r", encoding="utf-8") as f:
                            contenido = f.read().strip()
                        
                        if contenido:
                            try:
                                nueva_meta = int(float(contenido))
                                if nueva_meta != self.meta:
                                    self.meta = nueva_meta
                                    if self.root.winfo_exists():
                                        self.root.after(0, self._actualizar_label_meta)
                                    if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                                        self.control_visibilidad.ventana_blanca.actualizar_contador(nueva_meta, len(self.codigos))
                                    self.guardar_sesion_actual()
                            except ValueError:
                                pass
            except Exception:
                pass

            time.sleep(1)

    def _actualizar_label_meta(self):
        pass

    def validar_contrasena(self, event=None):
        if self.entry_pass.get() == CONTRASENA_CORRECTA:
            self.root.destroy()
            os._exit(0)
        else:
            messagebox.showerror("Contraseña incorrecta", "La contraseña ingresada no es válida.")
            self.entry_pass.delete(0, tk.END)
            self.entry_pass.focus()

    def verificar_inicio_parpadeo(self):
        """Verifica si debe iniciar el parpadeo al cargar sesión"""
        if self.parte_fija and len(self.codigos) < self.meta:
            self.iniciar_parpadeo_escanero()
            print("✅ Iniciando parpadeo por sesión cargada")


   # ---------- MODIFICAR EL MÉTODO agregar_codigo EN AppBloqueo ----------
# ---------- MODIFICAR EL MÉTODO agregar_codigo EN AppBloqueo ----------
    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # 1. NORMALIZAR
        codigo_normalizado = self.normalizar_codigo(codigo)
        
        print(f"🔍 CÓDIGO NORMALIZADO: '{codigo_normalizado}'")

        # 2. VERIFICAR PARTE FIJA
        if not hasattr(self, 'parte_fija') or not self.parte_fija:
            print("⚠️ No hay parte fija establecida")
            self.mostrar_mensaje_emergente("ESPERANDO MOUSE", 
                                        "Primero escanea un código en la ventana MOUSE para detectar el formato.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 3. VALIDAR CONTRA PARTE FIJA
        es_valido, mensaje = self.validar_contra_parte_fija(codigo_normalizado)
        
        if not es_valido:
            self.mostrar_mensaje_emergente("CÓDIGO INVÁLIDO", mensaje)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 4. VERIFICAR DUPLICADO EN SESIÓN ACTUAL
        codigos_sesion_normalizados = [self.normalizar_codigo(c) for c in self.codigos]
        
        es_duplicado_sesion = codigo_normalizado in codigos_sesion_normalizados
        
        if es_duplicado_sesion:
            self.mostrar_mensaje_emergente("CÓDIGO DUPLICADO EN SESIÓN", 
                                        f"Este código ya fue escaneado en esta sesión actual.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 5. VERIFICAR EN BASE DE DATOS
        print(f"🔍 Verificando en BD: '{codigo}'...")
        
        info_bd = self.sistema_db.verificar_codigo_completo(codigo)
        
        if info_bd['existe']:
            # ⚠️ BLOQUEAR CUALQUIER CÓDIGO DUPLICADO DE LA BD
            # Si el código ya existe en la base de datos (incluso si no es scrap)
            # NO DEJARLO AGREGAR NUEVAMENTE
            
            mensaje_bloqueo = f"""🚫 CÓDIGO YA REGISTRADO EN HISTORIAL - NO SE PUEDE ESCANEAR

📋 CÓDIGO: {codigo}
📊 TOTAL DE VECES ESCANEADO: {info_bd['total_veces']} veces

ℹ️ INFORMACIÓN DEL HISTORIAL:"""

            # Agregar información del historial
            if info_bd['primer_escaneo']:
                try:
                    fecha_primer = datetime.fromisoformat(info_bd['primer_escaneo'].replace('Z', '+00:00'))
                    fecha_primer_str = fecha_primer.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_primer_str = info_bd['primer_escaneo']
                
                mensaje_bloqueo += f"\n📅 PRIMER ESCANEO: {fecha_primer_str}"
            
            if info_bd['ultimo_escaneo']:
                try:
                    fecha_ultimo = datetime.fromisoformat(info_bd['ultimo_escaneo'].replace('Z', '+00:00'))
                    fecha_ultimo_str = fecha_ultimo.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_ultimo_str = info_bd['ultimo_escaneo']
                
                mensaje_bloqueo += f"\n📅 ÚLTIMO ESCANEO: {fecha_ultimo_str}"
            
            if info_bd['es_scrap']:
                mensaje_bloqueo += "\n\n⚠️ ESTE CÓDIGO ESTÁ MARCADO COMO SCRAP"
            
            mensaje_bloqueo += "\n\n❌ **ESTE CÓDIGO NO PUEDE SER ESCANEADO NUEVAMENTE**"
            
            self.mostrar_mensaje_emergente("CÓDIGO BLOQUEADO - YA REGISTRADO", mensaje_bloqueo)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 6. GUARDAR CÓDIGO (solo si no existe en ninguna parte)
    # 6. GUARDAR CÓDIGO (solo si no existe en ninguna parte)
        print(f"✅ Código NUEVO ACEPTADO: {codigo}")
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # Obtener ID de la caja actual si existe
        sesion_id = None
        if hasattr(self, 'caja_id_actual') and self.caja_id_actual:
            sesion_id = self.caja_id_actual
        
        # Guardar en BD como nuevo registro
        escaneo_id, es_duplicado_bd = self.sistema_db.guardar_escaneo(
            codigo, 
            self.parte_fija, 
            'operador', 
            sesion_id,  # NUEVO: pasar sesion_id
            es_duplicado_sesion=False
        )
            
        # Guardar sesión
        self.guardar_sesion_actual()
        
        self.entry.delete(0, tk.END)
        self.entry.focus()

        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # Verificar si se alcanzó la meta
        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            self.detener_parpadeo_escanero()
            self.imprimir_automatico()

    def mostrar_mensaje_duplicado_detallado(self, codigo, info_bd):
        """Muestra mensaje detallado de duplicado en BD"""
        mensaje = f"""📋 CÓDIGO: {codigo}
    📊 TOTAL DE VECES ESCANEADO: {info_bd['total_veces']} veces

    📅 HISTORIAL:
    """
        
        if 'todos_registros' in info_bd:
            for i, registro in enumerate(info_bd['todos_registros'], 1):
                cod_reg, fecha_reg, dup_reg, scrap_reg, parte_reg, usuario_reg = registro
                
                estado = []
                if dup_reg == 1:
                    estado.append("DUPLICADO")
                if scrap_reg == 1:
                    estado.append("SCRAP")
                if not estado:
                    estado.append("VÁLIDO")
                
                try:
                    fecha_dt = datetime.fromisoformat(fecha_reg.replace('Z', '+00:00'))
                    fecha_str = fecha_dt.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_str = fecha_reg
                
                mensaje += f"\n{i}. {fecha_str} - {'/'.join(estado)} - Parte: {parte_reg}"
        
        self.mostrar_mensaje_emergente("HISTORIAL DE CÓDIGO", mensaje)

    def mostrar_mensaje_emergente(self, titulo, mensaje):
        ventana_mensaje = tk.Toplevel(self.root)
        ventana_mensaje.title(titulo)
        ventana_mensaje.geometry("500x300+500+300")
        ventana_mensaje.configure(bg='#ffebee')
        ventana_mensaje.attributes("-topmost", True)
        ventana_mensaje.overrideredirect(False)
        ventana_mensaje.resizable(False, False)
        
        ventana_mensaje.grab_set()
        ventana_mensaje.focus_force()
        
        frame_principal = tk.Frame(ventana_mensaje, bg='#ffebee', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 24), 
                            bg='#ffebee', fg='#d32f2f')
        icono_label.pack(pady=(0, 10))
        
        titulo_label = tk.Label(frame_principal, text=titulo, 
                            font=("Segoe UI", 16, "bold"), 
                            bg='#ffebee', fg='#d32f2f')
        titulo_label.pack(pady=(0, 15))
        
        mensaje_label = tk.Label(frame_principal, text=mensaje, 
                                font=("Segoe UI", 12), 
                                bg='#ffebee', fg='#333333',
                                justify="left", wraplength=400)
        mensaje_label.pack(pady=(0, 20))
        
        def cerrar_mensaje():
            ventana_mensaje.destroy()
            self.entry.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO", 
                        command=cerrar_mensaje,
                        font=("Segoe UI", 12, "bold"),
                        bg="#d32f2f", fg="white",
                        padx=30, pady=10,
                        relief="flat")
        btn_ok.pack(pady=10)
        btn_ok.focus()
        
        ventana_mensaje.bind("<Return>", lambda e: cerrar_mensaje())
        ventana_mensaje.lift()
        ventana_mensaje.attributes('-topmost', True)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    # MODIFICAR ESTE MÉTODO EN LA CLASE AppBloqueo
    def imprimir_automatico(self):
        # Mostrar letrero de preparación de impresión
        letrero = self.letrero_temporal.mostrar_letrero("🖨️ INICIANDO PROCESO DE IMPRESIÓN AUTOMÁTICA...", 0)
        
        def cuenta(seg):
            if seg > 0:
                letrero.mostrar_letrero(f"🖨️ IMPRIMIENDO EN {seg} SEGUNDOS...", 0)
                self.root.after(1000, cuenta, seg - 1)
            else:
                letrero.cerrar_letrero()
                
                # ✅ REGISTRAR CAJA COMPLETADA
                if self.parte_fija and len(self.codigos) >= self.meta:
                    resultado = self.contador_cajas.registrar_caja_completada(
                        parte_fija=self.parte_fija,
                        total_escaneados=len(self.codigos),
                        usuario='operador',
                        sesion_id=None
                    )
                    
                    if resultado:
                        numero_caja, codigo_identificador = resultado
                        
                        # Obtener el ID de la caja recién creada
                        if codigo_identificador:
                            conn = sqlite3.connect(self.sistema_db.db_path)
                            cursor = conn.cursor()
                            cursor.execute('SELECT id FROM contador_cajas WHERE codigo_identificador = ?', 
                                        (codigo_identificador,))
                            caja_id = cursor.fetchone()
                            conn.close()
                            
                            if caja_id:
                                self.caja_id_actual = caja_id[0]
                                
                                # ✅ CORREGIDO: Actualizar todos los códigos escaneados con el sesion_id de la caja
                                for codigo in self.codigos:
                                    conn = sqlite3.connect(self.sistema_db.db_path)
                                    cursor = conn.cursor()
                                    
                                    # Buscar el ID del escaneo de este código
                                    cursor.execute('SELECT id FROM escaneos WHERE codigo = ? ORDER BY id DESC LIMIT 1', (codigo,))
                                    escaneo_id = cursor.fetchone()
                                    
                                    if escaneo_id:
                                        # Actualizar el escaneo con el sesion_id de la caja
                                        cursor.execute('''
                                            UPDATE escaneos 
                                            SET sesion_id = ? 
                                            WHERE id = ?
                                        ''', (self.caja_id_actual, escaneo_id[0]))
                                    
                                    conn.commit()
                                    conn.close()
                            
                            print(f"✅ Caja #{numero_caja} registrada con ID {self.caja_id_actual}")
                            print(f"   📦 {len(self.codigos)} códigos asociados a la caja")
                
                # ✅ GENERAR REPORTE PDF ANTES DE IMPRIMIR
                if self.parte_fija:
                    print("📄 GENERANDO REPORTE PDF...")
                    reporte = ReportePDF()
                    
                    # Pasar número de caja al reporte
                    numero_caja_report = numero_caja if 'numero_caja' in locals() else 0
                    
                    # Obtener códigos con fechas para el reporte
                    codigos_con_fechas = []
                    for codigo in self.codigos:
                        codigos_con_fechas.append({
                            'codigo': codigo,
                            'fecha': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        })
                    
                    # Generar reporte con número de caja
                    pdf_path = reporte.generar_reporte_etiqueta(
                        numero_parte=self.parte_fija,
                        codigos_escaneados=codigos_con_fechas,
                        meta_total=self.meta,
                        numero_caja=numero_caja_report
                    )
                    
                    if pdf_path:
                        print(f"✅ Reporte PDF guardado en: {pdf_path}")
                        
                        # Mostrar mensaje informativo
                        info_letrero = self.letrero_temporal.mostrar_letrero(
                            f"📄 REPORTE GENERADO - CAJA #{numero_caja_report}", 
                            2000
                        )
                
                # Ejecutar impresión
                imprimir_en_nicelabel(ventana_escaner=self.root)
                
                # ✅ DESPUÉS DE IMPRIMIR:
                print("✅ IMPRESIÓN COMPLETADA - PREPARANDO NUEVA CAJA (MISMA PARTE)")
                
                # ✅ NO usar resetear() - usar nuevo método para nueva caja
                self.preparar_nueva_caja()
                
                # Ejecutar movimiento de mouse
                mover_mouse_y_doble_clic()
                
                # ✅ MANTENER ESTADO "IMPRESION_ACTIVA"
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                print("✅ Listo para escanear nueva caja de la misma parte")
                
                self.enfocar_mouse_despues_impresion()

        cuenta(2)

    def preparar_nueva_caja(self):
        """Prepara una nueva caja manteniendo la misma parte fija"""
        print(f"📦 PREPARANDO NUEVA CAJA - Parte: {self.parte_fija}")
        
        # Limpiar códigos pero mantener parte fija
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # Mantener escaneo habilitado
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        
        # Mantener parpadeo de escaneo activo
        if self.parte_fija:
            self.iniciar_parpadeo_escanero()
        
        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)
        
        # Mantener MOUSE deshabilitado
        if hasattr(self, 'mouse_app') and self.mouse_app:
            self.mouse_app.entrada_mouse.config(state="disabled")
            self.mouse_app.detener_parpadeo_mouse()
        
        # Ocultar ventana pequeña
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
        
        print(f"✅ Nueva caja lista - Escanee códigos para {self.parte_fija}")

    def enfocar_mouse_despues_impresion(self):
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'mouse_app'):
            def enfocar():
                try:
                    self.control_visibilidad.mouse_app.root_mouse.lift()
                    self.control_visibilidad.mouse_app.root_mouse.focus_force()
                    self.control_visibilidad.mouse_app.entrada_mouse.focus()
                except Exception:
                    pass
            
            self.root.after(500, enfocar)

    def resetear(self):
        print("🔄 RESETEANDO SESIÓN PARA NUEVA CAJA (MISMA PARTE)...")
        
        # ✅ MANTENER PARTE FIJA (NO resetear)
        print(f"✅ Manteniendo parte fija: {self.parte_fija}")
        
        # Limpiar solo los códigos escaneados
        codigos_anteriores = len(self.codigos)
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # ✅ IMPORTANTE: Mantener ESCANEO HABILITADO
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        
        # ✅ MANTENER PARPADEO DE ESCANEO ACTIVO
        if self.parte_fija:
            self.iniciar_parpadeo_escanero()
        
        # Actualizar contador a 0 (pero manteniendo la meta original)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)
        
        # ✅ NO cambiar estado a "MOUSE_ACTIVO" - mantener "IMPRESION_ACTIVA"
        with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
            f.write("IMPRESION_ACTIVA")
        
        # ✅ NO habilitar MOUSE - mantenerlo deshabilitado
        if hasattr(self, 'mouse_app') and self.mouse_app:
            self.mouse_app.entrada_mouse.config(state="disabled")
            self.mouse_app.detener_parpadeo_mouse()
        
        # ✅ Ocultar ventana pequeña (no es necesaria)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
        
        print(f"✅ Listo para nueva caja - Parte: {self.parte_fija}, Meta: {self.meta}")
        print(f"🗑️ Códigos anteriores eliminados: {codigos_anteriores}")

    def ocultar_ventana_pequena(self):
        """Oculta la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        """Muestra la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

# ---------- INICIALIZACIÓN ----------
    def mostrar_estadisticas_cajas(self):
        """Muestra las estadísticas de cajas completadas"""
        try:
            stats = self.contador_cajas.obtener_estadisticas_cajas()
            
            ventana_stats = tk.Toplevel(self.root)
            ventana_stats.title("📊 ESTADÍSTICAS DE CAJAS")
            ventana_stats.geometry("400x300+500+300")
            ventana_stats.configure(bg='#f5f5f5')
            ventana_stats.attributes("-topmost", True)
            
            main_frame = tk.Frame(ventana_stats, bg='#f5f5f5', padx=20, pady=20)
            main_frame.pack(fill="both", expand=True)
            
            # Título
            titulo = tk.Label(main_frame, text="📊 ESTADÍSTICAS DE CAJAS", 
                            font=("Segoe UI", 16, "bold"),
                            bg='#f5f5f5', fg='#2c3e50')
            titulo.pack(pady=(0, 20))
            
            # Estadísticas
            stats_frame = tk.Frame(main_frame, bg='#f5f5f5')
            stats_frame.pack(fill="x", pady=10)
            
            tk.Label(stats_frame, text=f"📦 Total de cajas completadas:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   {stats['total_cajas']} cajas", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            tk.Label(stats_frame, text=f"📊 Total de piezas escaneadas:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   {stats['total_piezas']} piezas", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            tk.Label(stats_frame, text=f"🔢 Última caja registrada:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   Caja #{stats['ultima_caja']}", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            # Botón Cerrar
            btn_cerrar = tk.Button(main_frame, text="Cerrar", 
                                command=ventana_stats.destroy,
                                font=("Segoe UI", 12),
                                bg="#2196F3", fg="white",
                                padx=20, pady=5)
            btn_cerrar.pack(pady=(20, 0))
            
        except Exception as e:
            print(f"❌ Error mostrando estadísticas: {e}")

def establecer_estado_inicial():
    estado_path = recurso_absoluto("estado_bloqueo.txt")
    with open(estado_path, "w", encoding="utf-8") as f:
        f.write("MOUSE_ACTIVO")

if __name__ == "__main__":
    try:
        print("🚀 INICIANDO PROGRAMA...")
        print("=" * 50)
        
        # ✅ INICIALIZAR BASE DE DATOS
        print("=== INICIALIZANDO BASE DE DATOS ===")
        sistema_db = SistemaAuditekDB()  # Esto crea/migra automáticamente
        
        # ===== FASE 0: VERIFICAR INSTANCIA ÚNICA =====
        print("=== FASE 0: VERIFICANDO INSTANCIA ÚNICA ===")
        single_instance = verificar_instancia_unica()
        # Registrar función para cerrar todo al salir
        atexit.register(cerrar_todo_al_salir)
        
        # ===== CONTINUAR CON EL RESTO DEL CÓDIGO ORIGINAL =====
        print("=== FASE 1: CONFIGURACIÓN DE NICELABEL ===")
        
        # Configurar NiceLabel (cerrar cualquier existente y abrir nuevo)
        config_ok = abrir_nicelabel_y_configurar()
        
        if not config_ok:
            respuesta = messagebox.askyesno(
                "Configuración de NiceLabel",
                "No se pudo configurar NiceLabel automáticamente.\n\n"
                "¿Deseas continuar igual con la aplicación?\n\n"
                "Sí: Continuar sin NiceLabel\n"
                "No: Salir y configurar manualmente"
            )
            
            if not respuesta:
                print("👋 Usuario decidió salir")
                cerrar_nicelabel()
                single_instance.release_lock()
                sys.exit(0)
        
        print("=" * 50)
        print("=== FASE 2: INICIANDO APLICACIÓN PRINCIPAL ===")
        establecer_estado_inicial()
        
        # Crear tabla de sesión al inicio
        crear_tabla_sesion_db()
        
        root = tk.Tk()
        root.withdraw()
        
        # Crear letrero temporal global
        global letrero_temporal
        letrero_temporal = LetreroTemporal(root)
        
        control_visibilidad = ControlVisibilidad(root)
        bloqueador_pantalla = BloqueadorPantalla(root)
        
        app_bloqueo = AppBloqueo(root, cantidad=5, control_visibilidad=control_visibilidad)
        mouse_app = MouseApp(root, control_visibilidad=control_visibilidad)
        
        # 🔴 NUEVO: Ahora MOUSE ya estará deshabilitado por 7 segundos automáticamente
        # No necesitamos enfocar inmediatamente, se enfocará después de 7 segundos
        
        buscador_codigos = BuscadorCodigos(root, app_bloqueo)
        app_bloqueo.buscador_codigos = buscador_codigos
        
        # CREAR TODAS LAS VENTANAS
        print("🔄 Creando ventana blanca...")
        ventana_blanca = VentanaBlanca(root)

        print("🔄 Creando ventana blanca 2...")
        ventana_blanca2 = VentanaBlanca2(root)

        print("🔄 Creando ventana transparente...")
        ventana_transparente = VentanaTransparente(root)

        print("🔄 Creando ventana pequeña...")
        ventana_pequena = VentanaPequena(root)

        print("✅ TODAS las ventanas creadas exitosamente")
        
        # CONEXIÓN BIDIRECCIONAL
        mouse_app.app_bloqueo = app_bloqueo
        app_bloqueo.mouse_app = mouse_app
        
        # CONECTAR TODAS LAS VENTANAS AL CONTROL DE VISIBILIDAD
        control_visibilidad.set_apps(app_bloqueo, mouse_app, bloqueador_pantalla, 
                                   ventana_blanca, ventana_blanca2, ventana_transparente, ventana_pequena)
        app_bloqueo.control_visibilidad = control_visibilidad
        
        # INICIALIZAR CONTADOR EN 0 AL INICIAR EL PROGRAMA
        ventana_blanca.actualizar_contador(0, 0)
        
        root.deiconify()
        
        # 🔴 MODIFICADO: Mostrar ventana pequeña después de que se habilite MOUSE
        root.after(8000, ventana_pequena.mostrar)
        
        # Mostrar letrero de inicio
        letrero_temporal.mostrar_letrero("🚀 SISTEMA INICIADO - LISTO EN 7 SEGUNDOS", 3000)
        
        # 🔴 MODIFICADO: El mouse ya se enfocará automáticamente después de 7 segundos
        # No necesitamos enfocarlo manualmente aquí
        
        def on_closing():
            """Función que se ejecuta cuando se cierra la ventana principal"""
            print("🔴 Cerrando NiceLabel (ventana principal cerrada)...")
            cerrar_nicelabel()
            root.destroy()
        
        root.protocol("WM_DELETE_WINDOW", on_closing)
        
        root.mainloop()
        
    except Exception as e:
        print(f"Error: {e}")
        cerrar_todo_al_salir()