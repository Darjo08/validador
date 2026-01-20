import time
import os
import shutil
import sys
import subprocess
import json
import re
import platform
import fitz  # PyMuPDF para soporte PDF
import zipfile
import io
from docx import Document
import docx.shared
from docx.shared import Pt
from PIL import Image
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLineEdit, QFileDialog, QTextEdit, QLabel, QListWidget,
    QListWidgetItem, QDialog, QFormLayout, QMessageBox, QAbstractItemView,
    QComboBox, QMenu, QScrollArea, QCheckBox, QSplitter, QTabWidget,
    QInputDialog, QTreeWidget, QTreeWidgetItem, QAction, QDialogButtonBox,QSpinBox,QTableWidget,
    QTableWidgetItem, QHeaderView, QMenu, QAction
)
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QPropertyAnimation, QSize, QRect, QMimeData, QEvent, QSettings
from PyQt5.QtGui import QBrush, QColor, QIcon, QPixmap, QImage, QTransform

items_data = []

def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    else:
        return os.path.join(os.path.abspath("."), relative_path)

class ValidacionThread(QThread):
    log_signal = pyqtSignal(str)
    error_signal = pyqtSignal(str)
    finalizado_signal = pyqtSignal()

    def __init__(self, directorio_origen, marcaciones_validas, nit_validacion, pestana_nombre):
        super().__init__()
        self.directorio_origen = directorio_origen
        self.cancelar_flag = False
        self.archivos_invalidos_por_directorio = {}
        self.obligatorios_faltantes_por_directorio = {}
        self.marcaciones_validas = marcaciones_validas
        self.Nit = nit_validacion
        self.pestana_nombre = pestana_nombre

    def run(self):
        try:
            self.log_signal.emit("Iniciando validación de directorio...")
            self.archivos_invalidos_por_directorio, self.obligatorios_faltantes_por_directorio = self.validar_directorio(self.directorio_origen)
            if not self.cancelar_flag:
                self.log_signal.emit("Validación de directorios finalizada.")
            self.finalizado_signal.emit()
        except Exception as e:
            error_msg = f"Error durante la validación: {str(e)}"
            self.error_signal.emit(error_msg)
            self.log_signal.emit(error_msg)
            self.finalizado_signal.emit()

    def cancelar(self):
        self.cancelar_flag = True

    def validar_directorio(self, directorio_origen):
        self.log_signal.emit(f"Iniciando validación del directorio: '{directorio_origen}'")
        archivos_invalidos_por_directorio = {}
        obligatorios_faltantes_por_directorio = {}
        marcaciones_validas = self.marcaciones_validas
        Nit = self.Nit

        if not directorio_origen or not os.path.isdir(directorio_origen):
            self.log_signal.emit(f"Error: Directorio '{directorio_origen}' no válido.")
            return {}, {}

        # Obtener todos los directorios a validar
        directorios_a_validar = [directorio_origen]
        for root, dirs, _ in os.walk(directorio_origen):
            directorios_a_validar.extend(os.path.join(root, d) for d in dirs)
        self.log_signal.emit(f"Directorios a validar: {len(directorios_a_validar)}")

        for directorio in directorios_a_validar:
            # Inicializar marcaciones obligatorias
            marcaciones_obligatorias_encontradas = {marc["codigo"]: False for marc in marcaciones_validas if marc.get("obligatorio", False)}
            self.log_signal.emit(f"Directorio: '{directorio}', Obligatorias: {list(marcaciones_obligatorias_encontradas.keys())}")
            archivos_en_directorio = os.listdir(directorio) if os.path.exists(directorio) else []

            for file in archivos_en_directorio:
                if self.cancelar_flag:
                    self.log_signal.emit("Validación cancelada por el usuario.")
                    return {}, {}
                ruta_completa_archivo = os.path.join(directorio, file)
                if not os.path.isfile(ruta_completa_archivo):
                    continue
                nombre_archivo = os.path.basename(file)
                nombre_directorio = os.path.basename(directorio)
                nombre_archivo_valido = False
                self.log_signal.emit(f"Validando archivo: '{nombre_archivo}' en '{nombre_directorio}'")

                # Caso especial para ASMED SALUD
                if self.pestana_nombre == "ASMED SALUD":
                    nombre_base, extension = os.path.splitext(nombre_archivo)
                    if nombre_base == nombre_directorio and extension.lower() == '.pdf':
                        nombre_archivo_valido = True
                        if "NUMERO DE FACTURA" in marcaciones_obligatorias_encontradas:
                            marcaciones_obligatorias_encontradas["NUMERO DE FACTURA"] = True
                            self.log_signal.emit(f"ASMED SALUD: '{nombre_archivo}' válido para 'NUMERO DE FACTURA'")
                        continue

                # Validación estándar
                for marcacion in marcaciones_validas:
                    if nombre_archivo.startswith(marcacion["codigo"]):
                        resto_del_nombre = nombre_archivo[len(marcacion["codigo"]):]
                        if resto_del_nombre.startswith(Nit):
                            identificador = os.path.splitext(resto_del_nombre[len(Nit):])[0]
                            if identificador == nombre_directorio:
                                nombre_archivo_valido = True
                                if marcacion.get("obligatorio", False):
                                    marcaciones_obligatorias_encontradas[marcacion["codigo"]] = True
                                    self.log_signal.emit(f"Archivo válido: '{nombre_archivo}' para '{marcacion['codigo']}'")
                                break

                if not nombre_archivo_valido:
                    if directorio not in archivos_invalidos_por_directorio:
                        archivos_invalidos_por_directorio[directorio] = []
                    archivos_invalidos_por_directorio[directorio].append(nombre_archivo)
                    self.log_signal.emit(f"Archivo inválido: '{nombre_archivo}' en '{directorio}'")

            # Registrar archivos obligatorios faltantes
            for marcacion in marcaciones_validas:
                if marcacion.get("obligatorio", False) and not marcaciones_obligatorias_encontradas[marcacion["codigo"]]:
                    if directorio not in obligatorios_faltantes_por_directorio:
                        obligatorios_faltantes_por_directorio[directorio] = []
                    obligatorios_faltantes_por_directorio[directorio].append(f"Archivo '{marcacion['codigo']}' obligatorio no existe")
                    self.log_signal.emit(f"Falta obligatorio: '{marcacion['codigo']}' en '{directorio}'")

        # Resumen de resultados
        if not (archivos_invalidos_por_directorio or obligatorios_faltantes_por_directorio):
            self.log_signal.emit("Validación finalizada. No se encontraron problemas ni faltan soportes obligatorios.")
        else:
            if archivos_invalidos_por_directorio:
                self.log_signal.emit(f"Se encontraron {sum(len(v) for v in archivos_invalidos_por_directorio.values())} archivos con marcación incorrecta.")
            if obligatorios_faltantes_por_directorio:
                self.log_signal.emit(f"Se encontraron {sum(len(v) for v in obligatorios_faltantes_por_directorio.values())} archivos obligatorios faltantes.")

        return archivos_invalidos_por_directorio, obligatorios_faltantes_por_directorio

class ValidacionDialog(QDialog):

    def __init__(self, parent=None, codigo="", descripcion="", title="Añadir Validación"):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setModal(True)

        layout = QFormLayout()
        self.codigo_edit = QLineEdit(codigo)
        self.descripcion_edit = QLineEdit(descripcion)
        layout.addRow("Código de Validación:", self.codigo_edit)
        layout.addRow("Descripción:", self.descripcion_edit)

        self.boton_aceptar = QPushButton("Aceptar")
        self.boton_aceptar.clicked.connect(self.accept)
        self.boton_cancelar = QPushButton("Cancelar")
        self.boton_cancelar.clicked.connect(self.reject)

        botones_layout = QHBoxLayout()
        botones_layout.addWidget(self.boton_aceptar)
        botones_layout.addWidget(self.boton_cancelar)

        layout.addRow(botones_layout)
        self.setLayout(layout)

    def get_validacion(self):
        return self.codigo_edit.text(), self.descripcion_edit.text()

class RenombrarMasivoDialog(QDialog):

    def __init__(self, parent, archivos_seleccionados, marcaciones_validas, nit):
        super().__init__(parent)
        self.setWindowTitle("Renombrar Archivos Seleccionados (Personalizado)")
        self.setModal(True)
        self.archivos_seleccionados = archivos_seleccionados
        self.marcaciones_validas = marcaciones_validas
        self.nit = nit

        layout = QVBoxLayout()
        
        self.validaciones = []
        for item in archivos_seleccionados:
            ruta = item.data(Qt.UserRole)
            nombre_actual = os.path.basename(ruta)
            directorio = os.path.dirname(ruta)
            nombre_directorio = os.path.basename(directorio)
            _, extension = os.path.splitext(nombre_actual)

            sublayout = QHBoxLayout()
            label = QLabel(f"Archivo: {nombre_actual}")
            combo = QComboBox()
            for validacion in marcaciones_validas:
                combo.addItem(f"{validacion['codigo']} = {validacion['descripcion']}", validacion['codigo'])
            nuevo_nombre = QLineEdit(f"{marcaciones_validas[0]['codigo']}{nit}{nombre_directorio}")
            combo.currentIndexChanged.connect(lambda index, cb=combo, le=nuevo_nombre, n=nit, d=nombre_directorio: le.setText(f"{cb.itemData(index)}{n}{d}"))
            
            sublayout.addWidget(label)
            sublayout.addWidget(combo)
            sublayout.addWidget(nuevo_nombre)
            layout.addLayout(sublayout)
            self.validaciones.append((ruta, combo, nuevo_nombre, extension))

        botones_layout = QHBoxLayout()
        self.boton_aceptar = QPushButton("Renombrar")
        self.boton_aceptar.clicked.connect(self.accept)
        self.boton_cancelar = QPushButton("Cancelar")
        self.boton_cancelar.clicked.connect(self.reject)
        botones_layout.addWidget(self.boton_aceptar)
        botones_layout.addWidget(self.boton_cancelar)

        layout.addLayout(botones_layout)
        self.setLayout(layout)

    def get_nuevos_nombres(self):
        return [(ruta, f"{nuevo_nombre.text()}{extension}") for ruta, _, nuevo_nombre, extension in self.validaciones]
    
class ComprimirDialog(QDialog):
    
    def __init__(self, parent, directorio_origen):
        super().__init__(parent)
        self.setWindowTitle("Comprimir Archivos en ZIP")
        self.setModal(True)
        self.directorio_origen = directorio_origen
        print(f"DEBUG: directorio_origen='{directorio_origen}'")

        # Encontrar el subdirectorio con archivos
        directorios_con_archivos = []
        for root, _, files in os.walk(self.directorio_origen):
            if files:
                directorios_con_archivos.append(root)

        # Seleccionar el primer subdirectorio con archivos, o el directorio_origen si no hay subdirectorios
        if directorios_con_archivos:
            subdirectorio = directorios_con_archivos[0]
            self.nombre_directorio = os.path.basename(os.path.normpath(subdirectorio))
        else:
            self.nombre_directorio = os.path.basename(os.path.normpath(directorio_origen))
        print(f"DEBUG: nombre_directorio='{self.nombre_directorio}'")

        # Configurar el layout principal
        layout = QVBoxLayout()

        # Etiqueta de instrucción
        self.label_seleccion = QLabel("Selecciona los archivos para comprimir (un ZIP por directorio):")
        layout.addWidget(self.label_seleccion)

        # Área de desplazamiento para la lista de archivos
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.files_widget = QWidget()
        self.files_layout = QVBoxLayout(self.files_widget)

        self.checkboxes = {}
        directorios = {}
        
        # Obtener directorios y archivos (excluyendo ZIPs)
        for root, _, files in os.walk(self.directorio_origen):
            if files:
                directorios[root] = [f for f in files if not f.lower().endswith('.zip')]

        # Crear widgets para cada directorio y sus archivos
        for directorio, archivos in sorted(directorios.items()):
            dir_widget = QWidget()
            dir_layout = QHBoxLayout(dir_widget)
            dir_label = QLabel(os.path.basename(directorio) or self.nombre_directorio)
            dir_label.setStyleSheet("font-weight: bold; margin-top: 10px;")
            dir_checkbox = QCheckBox("Seleccionar todo")
            dir_checkbox.stateChanged.connect(lambda state, d=directorio: self.toggle_directorio(d, state))
            dir_layout.addWidget(dir_label)
            dir_layout.addWidget(dir_checkbox)
            dir_layout.addStretch()
            self.files_layout.addWidget(dir_widget)
            
            for file in sorted(archivos):
                ruta_completa = os.path.join(directorio, file)
                checkbox = QCheckBox(file)
                self.files_layout.addWidget(checkbox)
                self.checkboxes[ruta_completa] = checkbox

        self.files_layout.addStretch()
        self.scroll_area.setWidget(self.files_widget)
        layout.addWidget(self.scroll_area)

        # Checkbox para activar/desactivar renombramiento
        self.checkbox_renombrar = QCheckBox("Activar renombramiento personalizado de ZIP")
        self.checkbox_renombrar.setChecked(True)  # Activado por defecto
        self.checkbox_renombrar.stateChanged.connect(self.actualizar_vista_previa)
        layout.addWidget(self.checkbox_renombrar)

        # Checkbox para guardar en raíz
        self.checkbox_guardar_raiz = QCheckBox("Guardar en raíz")
        self.checkbox_guardar_raiz.setChecked(False)  # Inactivo por defecto (guarda en prueba/6645325)
        layout.addWidget(self.checkbox_guardar_raiz)

        # Campos para prefijo y sufijo
        prefijo_sufijo_layout = QHBoxLayout()
        self.label_prefijo = QLabel("Prefijo:")
        self.lineEdit_prefijo = QLineEdit()
        self.lineEdit_prefijo.setPlaceholderText("Ej: DOC_")
        self.lineEdit_prefijo.setText("")  # Limpiar campo
        self.lineEdit_prefijo.textChanged.connect(self.actualizar_vista_previa)
        self.label_sufijo = QLabel("Sufijo:")
        self.lineEdit_sufijo = QLineEdit()
        self.lineEdit_sufijo.setPlaceholderText("Ej: _directorio")
        self.lineEdit_sufijo.setText("")  # Limpiar campo
        self.lineEdit_sufijo.textChanged.connect(self.actualizar_vista_previa)
        prefijo_sufijo_layout.addWidget(self.label_prefijo)
        prefijo_sufijo_layout.addWidget(self.lineEdit_prefijo)
        prefijo_sufijo_layout.addWidget(self.label_sufijo)
        prefijo_sufijo_layout.addWidget(self.lineEdit_sufijo)
        layout.addLayout(prefijo_sufijo_layout)

        # Vista previa del nombre del ZIP
        self.vista_previa_zip = QLabel(f"Ejemplo: {self.nombre_directorio}.zip")
        layout.addWidget(self.vista_previa_zip)

        # Botón para seleccionar/deseleccionar todos
        self.boton_seleccionar_todos = QPushButton("Seleccionar Todos")
        self.boton_seleccionar_todos.clicked.connect(self.seleccionar_todos)
        layout.addWidget(self.boton_seleccionar_todos)

        # Botones de acción
        botones_layout = QHBoxLayout()
        self.boton_comprimir = QPushButton("Comprimir")
        self.boton_comprimir.clicked.connect(self.comprimir)
        self.boton_cancelar = QPushButton("Cancelar")
        self.boton_cancelar.clicked.connect(self.reject)
        botones_layout.addWidget(self.boton_comprimir)
        botones_layout.addWidget(self.boton_cancelar)
        layout.addLayout(botones_layout)

        self.setLayout(layout)
        self.actualizar_vista_previa()  # Mostrar vista previa inicial

    def toggle_directorio(self, directorio, state):
        for ruta, checkbox in self.checkboxes.items():
            if os.path.dirname(ruta) == directorio:
                checkbox.setChecked(state == Qt.Checked)

    def seleccionar_todos(self):
        # Verificar si todos los checkboxes están marcados
        todos_marcados = all(checkbox.isChecked() for checkbox in self.checkboxes.values())
        # Alternar estado: desmarcar si todos están marcados, marcar si no
        nuevo_estado = not todos_marcados
        for checkbox in self.checkboxes.values():
            checkbox.setChecked(nuevo_estado)
        # Actualizar texto del botón
        self.boton_seleccionar_todos.setText("Deseleccionar Todos" if nuevo_estado else "Seleccionar Todos")

    def actualizar_vista_previa(self):
        # Limpiar sufijo antes de actualizar para evitar valores residuales
        if not self.lineEdit_sufijo.text().strip():
            self.lineEdit_sufijo.setText("")
        if self.checkbox_renombrar.isChecked():
            prefijo = self.validar_texto(self.lineEdit_prefijo.text().strip()) if self.lineEdit_prefijo.text().strip() else ""
            sufijo = self.validar_texto(self.lineEdit_sufijo.text().strip()) if self.lineEdit_sufijo.text().strip() else ""
            ejemplo = f"{prefijo}{self.nombre_directorio}{sufijo}.zip"
            print(f"DEBUG: actualizar_vista_previa: prefijo='{prefijo}', sufijo='{sufijo}', ejemplo='{ejemplo}'")
        else:
            ejemplo = f"{self.nombre_directorio}.zip"
            print(f"DEBUG: actualizar_vista_previa: ejemplo='{ejemplo}' (renombrar desactivado)")
        self.vista_previa_zip.setText(f"Ejemplo: {ejemplo}")

    def validar_texto(self, texto):
        """Elimina caracteres inválidos para nombres de archivo."""
        caracteres_invalidos = r'[<>:"/\\|?*]'
        return re.sub(caracteres_invalidos, '', texto)

    def get_seleccion(self):
        seleccionados = [path for path, checkbox in self.checkboxes.items() if checkbox.isChecked()]
        prefijo = self.validar_texto(self.lineEdit_prefijo.text().strip()) if self.lineEdit_prefijo.text().strip() else ""
        sufijo = self.validar_texto(self.lineEdit_sufijo.text().strip()) if self.lineEdit_sufijo.text().strip() else ""
        print(f"DEBUG: get_seleccion: prefijo='{prefijo}', sufijo='{sufijo}', checkbox_renombrar={self.checkbox_renombrar.isChecked()}")
        
        agregar_subdirectorio = True
        return seleccionados, prefijo, sufijo, agregar_subdirectorio

    def comprimir(self):
        seleccionados, prefijo, sufijo, _ = self.get_seleccion()
        if not seleccionados:
            QMessageBox.warning(self, "Advertencia", "No se han seleccionado archivos para comprimir.")
            print("DEBUG: No se seleccionaron archivos para comprimir")
            return

        print(f"DEBUG: prefijo='{prefijo}', sufijo='{sufijo}'")

        # Agrupar archivos por directorio
        directorios = set(os.path.dirname(ruta) for ruta in seleccionados)
        print(f"DEBUG: directorios={directorios}")

        # Determinar directorio de salida base según el checkbox
        directorio_salida = self.directorio_origen if self.checkbox_guardar_raiz.isChecked() else None
        print(f"DEBUG: directorio_origen='{self.directorio_origen}'")
        print(f"DEBUG: directorio_salida='{directorio_salida}', guardar_en_raiz={self.checkbox_guardar_raiz.isChecked()}")

        for directorio in directorios:
            # Obtener archivos seleccionados para este directorio
            archivos_directorio = [ruta for ruta in seleccionados if os.path.dirname(ruta) == directorio]
            if not archivos_directorio:
                print(f"DEBUG: No hay archivos para directorio '{directorio}'")
                continue

            # Generar nombre personalizado basado en el directorio
            nombre_base = os.path.basename(directorio)
            nombre_personalizado = f"{prefijo}{nombre_base}{sufijo}" if (prefijo or sufijo) else nombre_base
            print(f"DEBUG: nombre_personalizado='{nombre_personalizado}' para directorio='{directorio}'")

            # Usar directorio_salida si está definido, o el directorio de los archivos
            destino_zip = directorio_salida if directorio_salida else directorio
            ruta_zip = os.path.join(destino_zip, f"{nombre_personalizado}.zip")
            print(f"DEBUG: Generando ZIP: '{ruta_zip}'")

            # Asegurarse de que el directorio de salida exista
            os.makedirs(destino_zip, exist_ok=True)

            # Comprimir archivos
            try:
                with zipfile.ZipFile(ruta_zip, 'w', zipfile.ZIP_DEFLATED) as zipf:
                    for archivo in archivos_directorio:
                        arcname = os.path.basename(archivo)  # Guardar solo el nombre del archivo en el ZIP
                        zipf.write(archivo, arcname)
                        print(f"DEBUG: Comprimiendo: '{archivo}'")
                print(f"DEBUG: ZIP creado exitosamente: '{ruta_zip}'")
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Error al comprimir: {str(e)}")
                print(f"DEBUG: Error al comprimir: {str(e)}")
                return

        # Mostrar mensaje de éxito
        QMessageBox.information(self, "Éxito", "Compresión finalizada.")
        print("DEBUG: Compresión finalizada")
        self.accept()  # Cerrar el diálogo tras completar


class ValidadorMarcacionVentana(QMainWindow):
    log_signal = pyqtSignal(str)
    error_signal = pyqtSignal(str)
    finalizado_signal = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Validador de Marcación de Directorios")
        self.setGeometry(100, 100, 1000, 700)

        self.setWindowIcon(QIcon(resource_path("icons/app_icon.png")))

        # Configuración de QSettings para guardar preferencias
        self.settings = QSettings("xAI", "ValidadorMarcacion")

        self.directorio_origen = ""
        self.cancelar_flag = False
        self.ruta_archivo_seleccionado_para_renombrar = None
        self.orden_directorio_ascendente = True
        self.orden_por = "directorio"
        self.orden_nombre_ascendente = True
        self.tema_oscuro = False
        self.zoom_factor = 1.0
        self.pdf_doc = None
        self.ultima_validacion_seleccionada = None

        self.validaciones_base = [
            {"codigo": "FV_", "descripcion": "Factura de Venta en salud", "obligatorio": False},
            {"codigo": "HEV_", "descripcion": "Resumen de atencion u hoja de evolucion", "obligatorio": False},
            {"codigo": "EPI_", "descripcion": "Epicrisis", "obligatorio": False},
            {"codigo": "PDX_", "descripcion": "Resultado de los procedimientos de apoyo diagnostico", "obligatorio": False},
            {"codigo": "DQX_", "descripcion": "Descripción quirúrgica", "obligatorio": False},
            {"codigo": "RAN_", "descripcion": "Registro de anestesia", "obligatorio": False},
            {"codigo": "CRC_", "descripcion": "Comprobante de recibido del usuario", "obligatorio": False},
            {"codigo": "TAP_", "descripcion": "Traslado asistencial de pacientes", "obligatorio": False},
            {"codigo": "TNA_", "descripcion": "Transporte no asistencial ambulatorio de la persona", "obligatorio": False},
            {"codigo": "FAT_", "descripcion": "Factura de venta por el cobro a la aseguradora", "obligatorio": False},
            {"codigo": "FMO_", "descripcion": "Factura de venta del material de osteosíntesis expedida por el proveedor", "obligatorio": False},
            {"codigo": "OPF_", "descripcion": "Orden o prescripción facultativa", "obligatorio": False},
            {"codigo": "LDP_", "descripcion": "Lista de precios", "obligatorio": False},
            {"codigo": "HAU_", "descripcion": "Hoja de atención de urgencia", "obligatorio": False},
            {"codigo": "HAO_", "descripcion": "Hoja de atención odontología ", "obligatorio": False},
            {"codigo": "HAM_", "descripcion": "Hoja de administración de medicamentos", "obligatorio": False},
            {"codigo": "PDE_", "descripcion": "Evidencia del envió del trámite respectivo", "obligatorio": False}
        ]

        self.validaciones_por_pestana = {}
        self.Nit = "900959048_"

        self.cargar_validaciones()
        if not self.validaciones_por_pestana:
            # Pestaña 1: COMPENSAR (mismas validaciones base)
            self.validaciones_por_pestana["COMPENSAR"] = self.validaciones_base.copy()

            # Pestaña 2: FAMISANAR (FV_ por DTL_, agrega OTR_ y AUT_)
            famisanar = [v.copy() for v in self.validaciones_base]
            for v in famisanar:
                if v["codigo"] == "FV_":
                    v["codigo"] = "DTL_"
            famisanar.append({"codigo": "OTR_", "descripcion": "Soportes administrativos", "obligatorio": False})
            famisanar.append({"codigo": "AUT_", "descripcion": "Autorizaciones", "obligatorio": False})
            self.validaciones_por_pestana["FAMISANAR"] = famisanar

            # Pestaña 3: CAPITAL  (FV_ por FVS__, PDE_ por OTR_)
            capital = [v.copy() for v in self.validaciones_base]
            for v in capital:
                if v["codigo"] == "FV_":
                    v["codigo"] = "FVS_"
                elif v["codigo"] == "PDE_":
                    v["codigo"] = "OTR_"
            self.validaciones_por_pestana["CAPITAL"] = capital

            # Pestaña 4: NUEVA EPS (FV_ por FVS_, PDE_ por OTR_)
            nueva_eps = [v.copy() for v in self.validaciones_base]
            for v in nueva_eps:
                if v["codigo"] == "FV_":
                    v["codigo"] = "FVS_"
                elif v["codigo"] == "PDE_":
                    v["codigo"] = "OTR_"
                    v["descripcion"] = "Comprobador de derechos, MIPRES y dispensación, autorizaciones, anexos y envíos, notas de enfermería"
            self.validaciones_por_pestana["NUEVA EPS"] = nueva_eps

            # Pestaña 5: ASMED SALUD (FV_ por "NUMERO DE FACTURA", CRC_ obligatorio)
            asmed_salud = [v.copy() for v in self.validaciones_base]
            for v in asmed_salud:
                if v["codigo"] == "FV_":
                    v["codigo"] = "NUMERO DE FACTURA"
                elif v["codigo"] == "CRC_":
                    v["obligatorio"] = True
            self.validaciones_por_pestana["ASMED SALUD"] = asmed_salud

            # Pestaña 6: FAMILIAR DE COLOMBIA (FV_ por FEV, FEV_,CRC_,PDE_,OPF_ obligatorio)
            familiar_colombia = [v.copy() for v in self.validaciones_base]
            for v in familiar_colombia:
                if v["codigo"] == "FV_":
                    v["codigo"] = "FEV"
                    v["obligatorio"] = True
                elif v["codigo"] == "CRC_":
                    v["obligatorio"] = True
                elif v["codigo"] == "PDE_":
                    v["obligatorio"] = True
                elif v["codigo"] == "OPF_":
                    v["obligatorio"] = True
                  
            self.validaciones_por_pestana["FAMILIAR DE COLOMBIA"] = familiar_colombia

            # Pestaña 7: SANITAS/SALUDTOTAL/MALLAMAS (FV_ por FEV_)
            GENERALES2 = [v.copy() for v in self.validaciones_base]
            for v in GENERALES2:
                if v["codigo"] == "FV_":
                    v["codigo"] = "FEV_"
            self.validaciones_por_pestana["GENERALES1"] = GENERALES2

            # Pestaña 8: GENERALES (FV_ por FVS_, con tooltip actualizado)
            generales = [v.copy() for v in self.validaciones_base]
            for v in generales:
                if v["codigo"] == "FV_":
                    v["codigo"] = "FVS_"
            self.validaciones_por_pestana["GENERALES2"] = generales

        self.directorio_origen = ""
        self.cancelar_flag = False
        self.ruta_archivo_seleccionado_para_renombrar = None
        self.orden_directorio_ascendente = True
        self.tema_oscuro = False
        self.zoom_factor = 1.0
        self.pdf_doc = None
        self.ultima_validacion_seleccionada = None

        self.initUI()
        self.aplicar_tema()
        self.load_preferences()

    def initUI(self):
        self.centralwidget = QWidget(self)
        self.setCentralWidget(self.centralwidget)
        self.layout_principal = QHBoxLayout(self.centralwidget)

        self.panel_izquierdo = QWidget()
        self.layout_izquierdo = QVBoxLayout(self.panel_izquierdo)

        self.layout_origen = QHBoxLayout()
        self.label_origen = QLabel("Directorio de Origen:")
        self.lineEdit_origen = QLineEdit()
        self.lineEdit_origen.editingFinished.connect(self.validar_desde_texto)
        self.boton_seleccionar_origen = QPushButton("Seleccionar...")
        self.boton_seleccionar_origen.setIcon(QIcon(resource_path("icons/folder.png")))
        self.boton_seleccionar_origen.clicked.connect(self.seleccionar_directorio_origen)
        self.layout_origen.addWidget(self.label_origen)
        self.layout_origen.addWidget(self.lineEdit_origen)
        self.layout_origen.addWidget(self.boton_seleccionar_origen)
        self.layout_izquierdo.addLayout(self.layout_origen)

        self.layout_nit = QHBoxLayout()
        self.label_nit = QLabel("NIT Subred Sur Occidente")
        self.lineEdit_nit = QLineEdit()
        self.lineEdit_nit.setText(self.Nit)
        self.lineEdit_nit.editingFinished.connect(self.actualizar_nit_desde_ui)
        self.lineEdit_nit.setMaximumWidth(100)
        self.layout_nit.addWidget(self.label_nit)
        self.layout_nit.addWidget(self.lineEdit_nit)
        self.layout_izquierdo.addLayout(self.layout_nit)

        self.boton_validar = QPushButton("Validar Directorio")
        self.boton_validar.setIcon(QIcon(resource_path("icons/check.png")))
        self.boton_validar.clicked.connect(self.iniciar_validacion)
        self.layout_izquierdo.addWidget(self.boton_validar)

        self.boton_tema = QPushButton("Activar Tema Oscuro" if not self.tema_oscuro else "Desactivar Tema Oscuro")
        self.boton_tema.setIcon(QIcon(resource_path("icons/theme.png")))
        self.boton_tema.clicked.connect(self.alternar_tema)
        self.layout_izquierdo.addWidget(self.boton_tema)

        self.boton_comprimir = QPushButton("Comprimir en ZIP")
        self.boton_comprimir.setIcon(QIcon(resource_path("icons/zip.png")))
        self.boton_comprimir.clicked.connect(self.comprimir_archivos)
        self.layout_izquierdo.addWidget(self.boton_comprimir)

        self.boton_herramientas_pdf = QPushButton("Herramientas PDF")
        self.boton_herramientas_pdf.setIcon(QIcon(resource_path("icons/pdf_tools.png")))
        self.boton_herramientas_pdf.clicked.connect(self.abrir_herramientas_pdf)
        self.layout_izquierdo.addWidget(self.boton_herramientas_pdf)

        self.boton_renombrar_directorios = QPushButton("Renombrar Directorios")
        self.boton_renombrar_directorios.setIcon(QIcon(resource_path("icons/rename_folder.png")))  # Asegúrate de tener un ícono adecuado
        self.boton_renombrar_directorios.clicked.connect(self.abrir_renombrar_directorios)
        self.layout_izquierdo.addWidget(self.boton_renombrar_directorios)

        self.layout_tabs_control = QHBoxLayout()
        self.boton_nueva_pestana = QPushButton("Nueva Pestaña")
        self.boton_nueva_pestana.setIcon(QIcon(resource_path("icons/add.png")))
        self.boton_nueva_pestana.clicked.connect(self.agregar_nueva_pestana)
        self.boton_renombrar_pestana = QPushButton("Renombrar Pestaña")
        self.boton_renombrar_pestana.setIcon(QIcon(resource_path("icons/edit.png")))
        self.boton_renombrar_pestana.clicked.connect(self.renombrar_pestana)
        self.layout_tabs_control.addWidget(self.boton_nueva_pestana)
        self.layout_tabs_control.addWidget(self.boton_renombrar_pestana)
        self.layout_izquierdo.addLayout(self.layout_tabs_control)

        self.layout_listas_horizontal = QHBoxLayout()
        self.layout_archivos_vertical = QVBoxLayout()

        # Splitter para las listas de archivos
        self.archivos_splitter = QSplitter(Qt.Vertical)

        # Widget para "Archivos con Marcación INCORRECTA"
        self.invalidos_widget = QWidget()
        self.invalidos_layout = QVBoxLayout(self.invalidos_widget)
        self.label_archivos_invalidos = QLabel("Archivos con Marcación INCORRECTA: (0)")
        self.listWidget_archivos_invalidos = QListWidget()
        self.listWidget_archivos_invalidos.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.listWidget_archivos_invalidos.setContextMenuPolicy(Qt.CustomContextMenu)
        self.listWidget_archivos_invalidos.customContextMenuRequested.connect(self.mostrar_menu_contextual_archivos_invalidos)
        self.listWidget_archivos_invalidos.itemClicked.connect(self.seleccionar_archivo_invalido)
        self.listWidget_archivos_invalidos.itemSelectionChanged.connect(self.actualizar_contador_seleccionados)
        self.invalidos_layout.addWidget(self.label_archivos_invalidos)
        self.invalidos_layout.addWidget(self.listWidget_archivos_invalidos)

        # Añadir botones de ordenamiento en un QHBoxLayout
        self.layout_ordenamiento = QHBoxLayout()
        self.boton_ordenar_directorio = QPushButton("Ordenar Directorio A-Z")
        self.boton_ordenar_directorio.clicked.connect(self.ordenar_por_directorio)
        self.boton_ordenar_nombre = QPushButton("Ordenar Nombre A-Z")
        self.boton_ordenar_nombre.clicked.connect(self.ordenar_por_nombre)
        self.layout_ordenamiento.addWidget(self.boton_ordenar_directorio)
        self.layout_ordenamiento.addWidget(self.boton_ordenar_nombre)
        self.invalidos_layout.addLayout(self.layout_ordenamiento)

        # Widget para "Archivos Obligatorios Faltantes"
        self.faltantes_widget = QWidget()
        self.faltantes_layout = QVBoxLayout(self.faltantes_widget)
        self.label_obligatorios_faltantes = QLabel("Archivos Obligatorios Faltantes: (0)")
        self.listWidget_obligatorios_faltantes = QListWidget()
        self.listWidget_obligatorios_faltantes.setContextMenuPolicy(Qt.CustomContextMenu)
        self.listWidget_obligatorios_faltantes.customContextMenuRequested.connect(self.mostrar_menu_contextual_obligatorios_faltantes)
        self.faltantes_layout.addWidget(self.label_obligatorios_faltantes)
        self.faltantes_layout.addWidget(self.listWidget_obligatorios_faltantes)

        # Añadir widgets al splitter
        self.archivos_splitter.addWidget(self.invalidos_widget)
        self.archivos_splitter.addWidget(self.faltantes_widget)
        self.archivos_splitter.setSizes([250, 250])

        # Añadir el splitter y label de seleccionados al layout vertical
        self.layout_archivos_vertical.addWidget(self.archivos_splitter)
        self.label_seleccionados = QLabel("Archivos seleccionados: 0")
        self.layout_archivos_vertical.addWidget(self.label_seleccionados)

        self.layout_listas_horizontal.addLayout(self.layout_archivos_vertical)

        self.tabs = QTabWidget()
        self.tabs.setMaximumWidth(400)
        self.tabs.setMovable(True)
        self.tabs.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tabs.customContextMenuRequested.connect(self.mostrar_menu_contextual_pestanas)
        self.tabs.setStyleSheet("""
            QTabBar::tab {
                padding: 5px;
            }
            QTabBar::tab:selected {
                font-weight: bold;
                background: #d0d0d0;  /* Color de fondo para tema claro */
            }
        """)

        self.layout_validaciones_vertical = QVBoxLayout()
        self.label_validaciones = QLabel("Validaciones Correctas:")
        self.tabs.currentChanged.connect(self.tab_changed) 
        # Añadir checkbox para controlar los botones
        self.check_gestion_validaciones = QCheckBox("Habilitar Gestión de Validaciones")
        self.check_gestion_validaciones.stateChanged.connect(self.toggle_gestion_validaciones)

        self.boton_agregar_validacion = QPushButton("Añadir Validación")
        self.boton_agregar_validacion.setIcon(QIcon(resource_path("icons/add.png")))
        self.boton_agregar_validacion.clicked.connect(self.agregar_validacion)
        self.boton_editar_validacion = QPushButton("Editar Validación")
        self.boton_editar_validacion.setIcon(QIcon(resource_path("icons/edit.png")))
        self.boton_editar_validacion.clicked.connect(self.editar_validacion)
        self.boton_editar_validacion.setEnabled(False)
        self.boton_eliminar_validacion = QPushButton("Eliminar Validación")
        self.boton_eliminar_validacion.setIcon(QIcon(resource_path("icons/delete.png")))
        self.boton_eliminar_validacion.clicked.connect(self.eliminar_validacion)
        self.boton_eliminar_validacion.setEnabled(False)
        
        self.layout_validaciones_vertical.addWidget(self.label_validaciones)
        self.layout_validaciones_vertical.addWidget(self.tabs)
        self.layout_validaciones_vertical.addWidget(self.check_gestion_validaciones)
        self.layout_validaciones_vertical.addWidget(self.boton_agregar_validacion)
        self.layout_validaciones_vertical.addWidget(self.boton_editar_validacion)
        self.layout_validaciones_vertical.addWidget(self.boton_eliminar_validacion)
        self.layout_listas_horizontal.addLayout(self.layout_validaciones_vertical)
        self.layout_izquierdo.addLayout(self.layout_listas_horizontal)

        self.layout_modificacion_nombre = QHBoxLayout()
        self.label_nombre_actual = QLabel("Nombre Actual:")
        self.lineEdit_nombre_actual = QLineEdit()
        self.lineEdit_nombre_actual.setReadOnly(True)
        self.label_nuevo_nombre = QLabel("Nuevo Nombre:")
        self.lineEdit_nuevo_nombre = QLineEdit()
        self.boton_renombrar = QPushButton("Renombrar Individual")
        self.boton_renombrar.setIcon(QIcon(resource_path("icons/rename.png")))
        self.boton_renombrar.setEnabled(False)
        self.boton_renombrar.clicked.connect(self.renombrado_individual)
        self.boton_renombrar_seleccionados = QPushButton("Renombrar Personalizado")
        self.boton_renombrar_seleccionados.setIcon(QIcon(resource_path("icons/rename_multiple.png")))
        self.boton_renombrar_seleccionados.setEnabled(False)
        self.boton_renombrar_seleccionados.setToolTip("Renombra los archivos con varias validaciones")
        self.boton_renombrar_seleccionados.clicked.connect(self.renombrado_masivo)
        self.boton_renombrar_uniforme = QPushButton("Renombrar Masivo")
        self.boton_renombrar_uniforme.setIcon(QIcon(resource_path("icons/rename_stack.png")))
        self.boton_renombrar_uniforme.setEnabled(False)
        self.boton_renombrar_uniforme.setToolTip("Renombra todos los archivos con una sola validación")
        self.boton_renombrar_uniforme.clicked.connect(self.renombrar_archivos_uniforme)
        self.layout_modificacion_nombre.addWidget(self.label_nombre_actual)
        self.layout_modificacion_nombre.addWidget(self.lineEdit_nombre_actual)
        self.layout_modificacion_nombre.addWidget(self.label_nuevo_nombre)
        self.layout_modificacion_nombre.addWidget(self.lineEdit_nuevo_nombre)
        self.layout_modificacion_nombre.addWidget(self.boton_renombrar)
        self.layout_modificacion_nombre.addWidget(self.boton_renombrar_seleccionados)
        self.layout_modificacion_nombre.addWidget(self.boton_renombrar_uniforme)
        self.layout_izquierdo.addLayout(self.layout_modificacion_nombre)

        self.boton_cancelar = QPushButton("Cancelar")
        self.boton_cancelar.setIcon(QIcon(resource_path("icons/cancel.png")))
        self.boton_cancelar.clicked.connect(self.cancelar_validacion)
        self.boton_cancelar.setEnabled(False)
        self.layout_izquierdo.addWidget(self.boton_cancelar)

        self.label_creador = QLabel("Creado por: Armando Villa Garcia")
        self.label_contacto = QLabel("Contacto: 3158171343")
        self.label_creador.setAlignment(Qt.AlignRight | Qt.AlignBottom)
        self.label_contacto.setAlignment(Qt.AlignRight | Qt.AlignBottom)
        self.layout_info_creador = QHBoxLayout()
        self.layout_info_creador.addStretch(1)
        self.layout_info_creador.addWidget(self.label_creador)
        self.layout_info_creador.addWidget(self.label_contacto)
        self.layout_izquierdo.addLayout(self.layout_info_creador)

        self.panel_derecho = QWidget()
        self.layout_derecho = QVBoxLayout(self.panel_derecho)

        self.splitter = QSplitter(Qt.Vertical)

        self.vista_previa_container = QWidget()
        self.vista_previa_layout = QVBoxLayout(self.vista_previa_container)
        self.label_vista_previa = QLabel("Vista Previa")
        self.page_counter_label = QLabel("Páginas: 0")
        self.page_counter_label.setAlignment(Qt.AlignCenter)
        self.vista_previa_scroll = QScrollArea()
        self.vista_previa_scroll.setWidgetResizable(True)
        self.preview_content = QWidget()
        self.preview_layout = QVBoxLayout(self.preview_content)
        welcome_label = QLabel("Selecciona un archivo para ver su vista previa.")
        welcome_label.setAlignment(Qt.AlignCenter)
        self.preview_layout.addWidget(welcome_label)
        self.vista_previa_scroll.setWidget(self.preview_content)
        self.vista_previa_scroll.viewport().installEventFilter(self)
        self.vista_previa_layout.addWidget(self.label_vista_previa)
        self.vista_previa_layout.addWidget(self.page_counter_label)
        self.vista_previa_layout.addWidget(self.vista_previa_scroll)
        self.vista_previa_container.setMinimumHeight(400)

        self.log_container = QWidget()
        self.log_layout = QVBoxLayout(self.log_container)
        self.label_log = QLabel("Log de Validación:")
        self.log_text_edit = QTextEdit()
        self.log_text_edit.setReadOnly(True)
        self.log_text_edit.setMaximumHeight(150)
        self.log_layout.addWidget(self.label_log)
        self.log_layout.addWidget(self.log_text_edit)

        self.splitter.addWidget(self.vista_previa_container)
        self.splitter.addWidget(self.log_container)
        self.splitter.setSizes([500, 200])
        self.layout_derecho.addWidget(self.splitter)

        self.layout_principal.addWidget(self.panel_izquierdo, stretch=1)
        self.layout_principal.addWidget(self.panel_derecho, stretch=1)

        self.log_signal.connect(self.actualizar_log)
        self.error_signal.connect(self.mostrar_error)
        self.finalizado_signal.connect(self.validacion_finalizada)

        # Mover la creación de pestañas al final
        for nombre in self.validaciones_por_pestana.keys():
            self.crear_pestana(nombre)
        for i in range(self.tabs.count()):
            tab_name = self.tabs.tabText(i)
            if tab_name == "GENERALES1":
                self.tabs.setTabToolTip(i, "SANITAS\nSALUD TOTAL\nMALLAMAS\nCAPRESOCA\nPIJAOS")
            elif tab_name == "GENERALES2":
                self.tabs.setTabToolTip(i, "Emsanar\nASEGURADORAS\nCOMFACHOCO\nMUTUALSER\nCOOSALUD\nAIC\nFFDS")
                self.agregar_animaciones()

    def abrir_herramientas_pdf(self):
         dialog = PDFToolsDialog(self)
    # Cargar automáticamente el directorio de origen
         if self.directorio_origen:
            dialog.cargar_directorio(self.directorio_origen)
         dialog.exec_()    

    def abrir_renombrar_directorios(self):
        if not self.directorio_origen:
            self.mostrar_error("Por favor, selecciona un directorio de origen primero.")
            self.log_signal.emit("Error: No se ha seleccionado un directorio de origen.")
            return

        dialog = RenombrarDirectoriosDialog(self, self.directorio_origen)
        if dialog.exec_():
            self.log_signal.emit("Renombrado de directorios completado.")
            self.iniciar_validacion()

    def abrir_ubicacion_archivo(self):
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if not items_seleccionados:
            self.mostrar_error("No hay archivo seleccionado.")
            return

        item = items_seleccionados[0]
        ruta_archivo = item.data(Qt.UserRole)
        
        # Validar que ruta_archivo sea una cadena
        if not isinstance(ruta_archivo, (str, bytes, os.PathLike)):
            self.mostrar_error(f"Error: La ruta del archivo es inválida ({ruta_archivo}).")
            return

        # Obtener el directorio del archivo
        try:
            directorio_destino = os.path.dirname(ruta_archivo)
            if not os.path.exists(directorio_destino):
                self.mostrar_error(f"El directorio {directorio_destino} no existe.")
                return

            # Abrir el directorio en el explorador de archivos
            import subprocess
            if os.name == 'nt':  # Windows
                subprocess.run(['explorer', os.path.normpath(directorio_destino)])
            elif os.name == 'posix':  # macOS o Linux
                subprocess.run(['xdg-open', directorio_destino])
        except Exception as e:
            self.mostrar_error(f"Error al abrir la ubicación del archivo: {str(e)}")

    def abrir_ubicacion_directorio(self, directorio):
        if os.path.exists(directorio):
            if sys.platform.startswith('win'):
                try:
                    directorio = os.path.realpath(directorio)
                    subprocess.Popen(['explorer', directorio.replace('/', '\\')], shell=True)
                except Exception as e:
                    self.mostrar_error(f"Error al abrir el explorador de archivos: {str(e)}")
            elif sys.platform.startswith('linux') or sys.platform.startswith('darwin'):
                subprocess.Popen(['xdg-open', directorio])
            else:
                self.mostrar_error("Sistema operativo no soportado para abrir directorios automáticamente.")
        else:
            self.mostrar_error(f"El directorio de destino '{directorio}' no existe.")

    def actualizar_botones_validaciones(self):
        pestana_actual = self.tabs.currentWidget()
        list_widget = pestana_actual.findChild(QListWidget)
        item_seleccionado = list_widget.currentItem() if list_widget else None
        self.boton_eliminar_validacion.setEnabled(bool(item_seleccionado and item_seleccionado.data(Qt.UserRole)))
        self.boton_editar_validacion.setEnabled(bool(item_seleccionado and item_seleccionado.data(Qt.UserRole)))

    def actualizar_contador_seleccionados(self):
        seleccionados = len(self.listWidget_archivos_invalidos.selectedItems())
        self.label_seleccionados.setText(f"Archivos seleccionados: {seleccionados}")

    def actualizar_lista_archivos_invalidos_ui(self):
        self.listWidget_archivos_invalidos.clear()  # Limpiar la lista
        self.log_signal.emit("Actualizando lista de archivos inválidos...")
        
        archivos_invalidos = getattr(self.thread_validacion, 'archivos_invalidos_por_directorio', {})
        if not archivos_invalidos:
            self.label_archivos_invalidos.setText("Archivos con Marcación INCORRECTA: (0)")
            self.log_signal.emit("No se encontraron archivos inválidos.")
            return

        items = []
        total_invalidos = 0
        for directorio, archivos in archivos_invalidos.items():
            for archivo in archivos:
                if archivo.lower().endswith('.zip'):  # Excluir archivos ZIP
                    continue
                total_invalidos += 1
                texto = f"- Directorio: {os.path.basename(directorio)}, Archivo: {archivo}"
                item = QListWidgetItem(texto)
                item.setForeground(QColor(255, 0, 0))  # Rojo explícito
                item.setData(Qt.UserRole, os.path.join(directorio, archivo))
                items.append((directorio, archivo, item))
                self.log_signal.emit(f"Agregando ítem inválido: {texto}")

        # Ordenar ítems
        if self.orden_por == "directorio":
            items.sort(key=lambda x: x[0].lower(), reverse=not self.orden_directorio_ascendente)
        else:
            items.sort(key=lambda x: x[1].lower(), reverse=not self.orden_nombre_ascendente)

        # Agregar ítems ordenados
        for _, _, item in items:
            self.listWidget_archivos_invalidos.addItem(item)

        self.label_archivos_invalidos.setText(f"Archivos con Marcación INCORRECTA: ({total_invalidos})")
        self.log_signal.emit(f"Lista de inválidos actualizada: {total_invalidos} ítems.") 

    def actualizar_lista_obligatorios_faltantes_ui(self):
        self.listWidget_obligatorios_faltantes.clear()
        if hasattr(self.thread_validacion, 'obligatorios_faltantes_por_directorio'):
            items = []
            total_faltantes = 0
            obligatorios_faltantes_dict = self.thread_validacion.obligatorios_faltantes_por_directorio
            for directorio, archivos in obligatorios_faltantes_dict.items():
                nombre_directorio_solo = os.path.basename(directorio)
                for archivo_nombre in archivos:
                    total_faltantes += 1
                    texto_item = f"- Directorio: {nombre_directorio_solo}, {archivo_nombre}"
                    item = QListWidgetItem(texto_item)
                    item.setData(Qt.UserRole, directorio)
                    item.setData(Qt.UserRole + 2, nombre_directorio_solo)
                    item.setForeground(QBrush(QColor(255, 165, 0)))
                    items.append(item)

            items.sort(key=lambda x: x.data(Qt.UserRole + 2), reverse=not self.orden_directorio_ascendente)
            for item in items:
                self.listWidget_obligatorios_faltantes.addItem(item)
            self.label_obligatorios_faltantes.setText(f"Archivos Obligatorios Faltantes: ({total_faltantes})")
        else:
            self.label_obligatorios_faltantes.setText("Archivos Obligatorios Faltantes: (0)")

    def actualizar_lista_validaciones_ui(self, pestana_nombre, list_widget):
        """Actualiza la lista de validaciones en la UI para una pestaña específica."""
        if pestana_nombre not in self.validaciones_por_pestana:
            self.validaciones_por_pestana[pestana_nombre] = self.validaciones_base.copy()
        list_widget.clear()

        # Configurar el list_widget para barras de desplazamiento
        list_widget.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        list_widget.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)

        # Encabezado
        header_widget = QWidget()
        header_layout = QHBoxLayout(header_widget)
        header_layout.setContentsMargins(5, 0, 5, 0)
        header_layout.setSpacing(10)
        oblig_label = QLabel("Oblig.")
        oblig_label.setAlignment(Qt.AlignCenter)
        oblig_label.setFixedWidth(50)
        validacion_label = QLabel("Validación")
        validacion_label.setFixedWidth(80)
        descripcion_label = QLabel("Descripción")
        header_layout.addWidget(oblig_label)
        header_layout.addWidget(validacion_label)
        header_layout.addWidget(descripcion_label)
        header_layout.addStretch()

        header_item = QListWidgetItem(list_widget)
        header_item.setSizeHint(header_widget.sizeHint())
        list_widget.setItemWidget(header_item, header_widget)

        # Elementos de validación
        for validacion in self.validaciones_por_pestana[pestana_nombre]:
            item_widget = QWidget()
            item_layout = QHBoxLayout(item_widget)
            item_layout.setContentsMargins(5, 0, 5, 0)
            item_layout.setSpacing(10)

            checkbox = QCheckBox()
            checkbox.setChecked(validacion["obligatorio"])
            checkbox.stateChanged.connect(lambda state, v=validacion, pn=pestana_nombre: self.toggle_obligatorio(v, state, pn))
            checkbox.setFixedWidth(50)
            checkbox.setStyleSheet("QCheckBox::indicator { width: 20px; height: 20px; }")

            codigo_label = QLabel(validacion["codigo"])
            codigo_label.setFixedWidth(80)
            codigo_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            descripcion_label = QLabel(validacion["descripcion"])
            descripcion_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            item_layout.addWidget(checkbox)
            item_layout.addWidget(codigo_label)
            item_layout.addWidget(descripcion_label)
            item_layout.addStretch()

            item = QListWidgetItem(list_widget)
            item.setSizeHint(item_widget.sizeHint())
            list_widget.setItemWidget(item, item_widget)
            item.setData(Qt.UserRole, validacion)

        # Actualizar estado de los botones
        self.update_validation_buttons()

    def actualizar_log(self, mensaje):
        self.log_text_edit.append(mensaje)
        self.log_text_edit.ensureCursorVisible()

    def actualizar_nit_desde_ui(self):
            nuevo_nit = self.lineEdit_nit.text()
            self.Nit = nuevo_nit
            self.log_signal.emit(f"Valor de NIT actualizado a: {self.Nit}")
            self.guardar_validaciones()
            if self.directorio_origen:  # Revalidar al cambiar NIT
                self.iniciar_validacion()

    def actualizar_nombre_por_validacion(self):
        self.log_signal.emit("Ejecutando actualizar_nombre_por_validacion...")
        if not self.ruta_archivo_seleccionado_para_renombrar:
            self.log_signal.emit("No hay archivo seleccionado para renombrar.")
            return
        self.log_signal.emit(f"Archivo seleccionado para renombrar: '{self.ruta_archivo_seleccionado_para_renombrar}'")
        
        pestana_actual = self.tabs.tabText(self.tabs.currentIndex())
        marcaciones_validas = self.validaciones_por_pestana.get(pestana_actual, self.validaciones_base)
        self.log_signal.emit(f"Pestaña actual: '{pestana_actual}', validaciones disponibles: {len(marcaciones_validas)}")
        
        pestana_widget = self.tabs.currentWidget()
        list_widget = pestana_widget.findChild(QListWidget)
        if not list_widget:
            self.log_signal.emit("Error: No se encontró QListWidget en la pestaña actual.")
            return
        if list_widget.currentItem() and list_widget.currentRow() > 0:
            validacion = list_widget.currentItem().data(Qt.UserRole)
            codigo_validacion = validacion["codigo"]
            nuevo_nombre = self.obtener_nombre_validado(self.ruta_archivo_seleccionado_para_renombrar, codigo_validacion)
            self.lineEdit_nuevo_nombre.setText(nuevo_nombre)
            self.log_signal.emit(f"Validación seleccionada: '{codigo_validacion}', nuevo nombre generado: '{nuevo_nombre}'")
        else:
            self.log_signal.emit("No hay validación seleccionada en el QListWidget.")
            if marcaciones_validas:
                codigo_validacion = marcaciones_validas[0]["codigo"]
                nuevo_nombre = self.obtener_nombre_validado(self.ruta_archivo_seleccionado_para_renombrar, codigo_validacion)
                self.lineEdit_nuevo_nombre.setText(nuevo_nombre)
                self.log_signal.emit(f"Usando validación por defecto: '{codigo_validacion}', nuevo nombre generado: '{nuevo_nombre}'")
            else:
                self.lineEdit_nuevo_nombre.setText("")
                self.log_signal.emit("No hay validaciones disponibles en la pestaña actual.")

    def agregar_animaciones(self):
        botones = [
            self.boton_seleccionar_origen, self.boton_validar, self.boton_tema,
            self.boton_renombrar, self.boton_renombrar_seleccionados, self.boton_renombrar_uniforme,
            self.boton_cancelar, self.boton_agregar_validacion, self.boton_editar_validacion,
            self.boton_eliminar_validacion, self.boton_comprimir, self.boton_nueva_pestana,
            self.boton_renombrar_pestana
        ]
        for boton in botones:
            animacion = QPropertyAnimation(boton, b"styleSheet", self)
            animacion.setDuration(200)
            boton.enterEvent = lambda event, b=boton, a=animacion: self.animar_boton(b, a, True)
            boton.leaveEvent = lambda event, b=boton, a=animacion: self.animar_boton(b, a, False)

    def agregar_archivo_a_lista(self, list_widget, ruta_archivo):
        item = QListWidgetItem(os.path.basename(ruta_archivo))
        item.setData(Qt.UserRole, ruta_archivo)
        list_widget.addItem(item)
        self.log_signal.emit(f"Archivo añadido a lista: '{ruta_archivo}' en {'inválidos' if list_widget == self.listWidget_archivos_invalidos else 'válidos'}")

    def agregar_nueva_pestana(self):
        nombre_pestana, ok = QInputDialog.getText(self, "Nueva Pestaña", "Nombre de la nueva pestaña:")
        if ok and nombre_pestana:
            if nombre_pestana not in self.validaciones_por_pestana:
                self.validaciones_por_pestana[nombre_pestana] = self.validaciones_base.copy()
                self.crear_pestana(nombre_pestana)
                self.guardar_validaciones()
            else:
                self.mostrar_error("Error: Ya existe una pestaña con ese nombre.")

    def agregar_validacion(self):
        """Añade una nueva validación a la pestaña actual."""
        pestana_actual = self.tabs.currentWidget()
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        dialog = ValidacionDialog(self, title="Añadir Validación")
        if dialog.exec_():
            codigo, descripcion = dialog.get_validacion()
            if codigo and descripcion:
                nueva_validacion = {"codigo": codigo, "descripcion": descripcion, "obligatorio": False}
                if nueva_validacion not in self.validaciones_por_pestana[pestana_nombre]:
                    self.validaciones_por_pestana[pestana_nombre].append(nueva_validacion)
                    self.actualizar_lista_validaciones_ui(pestana_nombre, pestana_actual.findChild(QListWidget))
                    self.guardar_validaciones()
                    self.log_signal.emit(f"Validación añadida: {codigo} en '{pestana_nombre}'")
                else:
                    self.mostrar_error("Error: La validación ya existe en esta pestaña.")
            else:
                self.mostrar_error("Error: Debes completar ambos campos.") 

    def alternar_tema(self):
        self.tema_oscuro = not self.tema_oscuro
        self.aplicar_tema()
        self.guardar_validaciones()

    def animar_boton(self, boton, animacion, entrar):
        if self.tema_oscuro:
            color_base = "#404040"
            color_hover = "#505050"
        else:
            color_base = "#f0f0f0"
            color_hover = "#e0e0e0"

        if entrar:
            animacion.setStartValue(f"background-color: {color_base}; border: 1px solid #606060; padding: 5px;")
            animacion.setEndValue(f"background-color: {color_hover}; border: 1px solid #606060; padding: 5px;")
        else:
            animacion.setStartValue(f"background-color: {color_hover}; border: 1px solid #606060; padding: 5px;")
            animacion.setEndValue(f"background-color: {color_base}; border: 1px solid #606060; padding: 5px;")
        animacion.start()

    def aplicar_tema(self):
        if self.tema_oscuro:
            self.setStyleSheet("""
                QWidget {
                    background-color: #2b2b2b;
                    color: #ffffff;
                }
                QPushButton {
                    background-color: #404040;
                    border: 1px solid #606060;
                    padding: 5px;
                }
                QPushButton:hover {
                    background-color: #505050;
                }
                QLineEdit, QTextEdit {
                    background-color: #353535;
                    border: 1px solid #606060;
                    color: #ffffff;
                }
                QListWidget {
                    background-color: #353535;
                    border: 1px solid #606060;
                }
                QScrollArea {
                    background-color: #353535;
                    border: 1px solid #606060;
                }
                QTabWidget::pane {
                    border: 1px solid #606060;
                    background: #2b2b2b;
                }
                QTabBar::tab {
                    background: #404040;
                    color: #ffffff;
                    padding: 5px;
                }
                QTabBar::tab:selected {
                    font-weight: bold;
                    background: #606060;  /* Color de fondo para tema oscuro */
                }
                QLabel {
                    color: #d0d0d0;
                }
                QCheckBox {
                    color: #d0d0d0;
                }
                QSplitter::handle {
                    background-color: #606060;
                }
            """)
            self.boton_tema.setText("Desactivar Tema Oscuro")
        else:
            self.setStyleSheet("""
                QTabBar::tab {
                    padding: 5px;
                }
                QTabBar::tab:selected {
                    font-weight: bold;
                    background: #d0d0d0;  /* Color de fondo para tema claro */
                }
                QSplitter::handle {
                    background-color: #A0A0A0;
                }
            """)
            self.boton_tema.setText("Activar Tema Oscuro")

    def cancelar_validacion(self):
        self.cancelar_flag = True
        self.log_signal.emit("Validación cancelada por el usuario.")
        self.validacion_finalizada()

    def cargar_validaciones(self):
        try:
            with open("validaciones.json", "r", encoding="utf-8") as f:
                config = json.load(f)
                self.validaciones_por_pestana = config.get("validaciones_por_pestana", {})
                self.Nit = config.get("nit", self.Nit)
                self.tema_oscuro = config.get("tema_oscuro", False)
                self.orden_por = config.get("orden_por", "directorio")
                self.orden_directorio_ascendente = config.get("orden_directorio_ascendente", True)
                self.orden_nombre_ascendente = config.get("orden_nombre_ascendente", True)
                # Actualizar texto de los botones según los valores cargados
                self.boton_ordenar_directorio.setText(
                    "Ordenar Directorio A-Z" if self.orden_directorio_ascendente else "Ordenar Directorio Z-A"
                )
                self.boton_ordenar_nombre.setText(
                    "Ordenar Nombre A-Z" if self.orden_nombre_ascendente else "Ordenar Nombre Z-A"
                )
                # Aplicar resaltado según el criterio de ordenamiento
                if self.orden_por == "directorio":
                    self.boton_ordenar_directorio.setStyleSheet("background-color: #d0d0d0;")
                    self.boton_ordenar_nombre.setStyleSheet("")
                else:
                    self.boton_ordenar_nombre.setStyleSheet("background-color: #d0d0d0;")
                    self.boton_ordenar_directorio.setStyleSheet("")
            self.log_signal.emit("Validaciones cargadas desde el archivo.")
        except FileNotFoundError:
            self.log_signal.emit("No se encontró archivo de validaciones, usando valores por defecto.")
            self.guardar_validaciones()
        except Exception as e:
            self.mostrar_error(f"Error al cargar validaciones: {str(e)}")
            self.guardar_validaciones()

    def comprimir_archivos(self):
        if not self.directorio_origen:
            self.mostrar_error("Por favor, selecciona un directorio de origen primero.")
            self.log_signal.emit("Error: No se ha seleccionado un directorio de origen.")
            return

        self.log_signal.emit(f"Abriendo ComprimirDialog para directorio: '{self.directorio_origen}'")

        # Crear y mostrar el diálogo ComprimirDialog
        dialog = ComprimirDialog(self, self.directorio_origen)
        if dialog.exec_():
            self.log_signal.emit("Compresión completada desde ComprimirDialog.")
        else:
            self.log_signal.emit("Compresión cancelada por el usuario desde el diálogo.")

    def crear_pestana(self, nombre):
        pestana_widget = QWidget()
        layout = QVBoxLayout(pestana_widget)
        list_widget = QListWidget()
        list_widget.setSelectionMode(QAbstractItemView.SingleSelection)
        list_widget.itemSelectionChanged.connect(self.actualizar_nombre_por_validacion)
        self.log_signal.emit(f"Pestaña '{nombre}' creada, conectando itemSelectionChanged a actualizar_nombre_por_validacion.")
        layout.addWidget(list_widget)
        self.tabs.addTab(pestana_widget, nombre)
        self.actualizar_lista_validaciones_ui(nombre, list_widget)

    def duplicar_archivo(self):
        import shutil
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if not items_seleccionados:
            return

        # Solo procesar el primer archivo seleccionado
        item = items_seleccionados[0]
        ruta_archivo = item.data(Qt.UserRole)
        if not os.path.exists(ruta_archivo):
            self.mostrar_error(f"El archivo {ruta_archivo} no existe.")
            return

        directorio = os.path.dirname(ruta_archivo)
        nombre_base, extension = os.path.splitext(os.path.basename(ruta_archivo))
        copia_nombre = f"{nombre_base} - copia{extension}"
        ruta_copia = os.path.join(directorio, copia_nombre)

        # Manejar nombres duplicados
        contador = 1
        while os.path.exists(ruta_copia):
            copia_nombre = f"{nombre_base} - copia ({contador}){extension}"
            ruta_copia = os.path.join(directorio, copia_nombre)
            contador += 1

        try:
            # Duplicar el archivo preservando metadatos
            shutil.copy2(ruta_archivo, ruta_copia)
            self.log_signal.emit(f"Archivo duplicado: {ruta_copia}")

            # Preguntar si desea renombrar
            respuesta = QMessageBox.question(
                self,
                "Renombrar Archivo",
                f"¿Desea renombrar el archivo duplicado '{copia_nombre}'?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes
            )

            if respuesta == QMessageBox.Yes:
                # Verificar que el widget de pestañas exista
                if not hasattr(self, 'tabs'):
                    self.mostrar_error("No se encontró el widget de pestañas de validaciones.")
                    return

                # Obtener validaciones de la pestaña activa
                indice_pestana = self.tabs.currentIndex()
                if indice_pestana < 0:
                    self.mostrar_error("No hay pestañas de validaciones disponibles.")
                    return

                nombre_pestana = self.tabs.tabText(indice_pestana)
                validaciones_seleccionadas = self.validaciones_por_pestana.get(nombre_pestana, [])

                if not validaciones_seleccionadas:
                    self.mostrar_error("No hay validaciones seleccionadas en la pestaña activa.")
                    return

                # Extraer los códigos de las validaciones
                codigos_validaciones = [v["codigo"] for v in validaciones_seleccionadas]

                # Crear diálogo para seleccionar validación
                dialogo = QDialog(self)
                dialogo.setWindowTitle("Seleccionar Validación para Renombrar")
                layout = QVBoxLayout(dialogo)
                
                label = QLabel("Seleccione una validación para renombrar el archivo:")
                layout.addWidget(label)
                
                combo = QComboBox()
                combo.addItems(codigos_validaciones)
                layout.addWidget(combo)
                
                botones = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
                botones.accepted.connect(dialogo.accept)
                botones.rejected.connect(dialogo.reject)
                layout.addWidget(botones)
                
                if dialogo.exec() == QDialog.Accepted:
                    validacion_seleccionada = combo.currentText()
                    # Obtener nombre validado según la validación seleccionada
                    nuevo_nombre = self.obtener_nombre_validado(ruta_copia, validacion_seleccionada)
                    if nuevo_nombre:
                        nueva_ruta = os.path.join(directorio, nuevo_nombre)
                        try:
                            os.rename(ruta_copia, nueva_ruta)
                            self.log_signal.emit(f"Archivo renombrado: {nueva_ruta}")
                        except Exception as e:
                            self.mostrar_error(f"Error al renombrar el archivo: {str(e)}")
                    else:
                        self.mostrar_error("No se pudo generar un nombre válido para la validación seleccionada.")
                else:
                    self.log_signal.emit("Renombramiento cancelado.")
        except Exception as e:
            self.mostrar_error(f"Error al duplicar el archivo: {str(e)}")

    def editar_validacion(self):
        """Edita la validación seleccionada en la pestaña actual."""
        pestana_actual = self.tabs.currentWidget()
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        list_widget = pestana_actual.findChild(QListWidget)
        if not list_widget.currentItem():
            self.mostrar_error("Error: Selecciona una validación para editar.")
            return
        if list_widget.currentRow() == 0:  # Encabezado
            self.mostrar_error("Error: No puedes editar el encabezado.")
            return
        validacion = list_widget.currentItem().data(Qt.UserRole)
        dialog = ValidacionDialog(self, validacion["codigo"], validacion["descripcion"], title="Editar Validación")
        if dialog.exec_():
            codigo, descripcion = dialog.get_validacion()
            if codigo and descripcion:
                validacion["codigo"] = codigo
                validacion["descripcion"] = descripcion
                self.actualizar_lista_validaciones_ui(pestana_nombre, list_widget)
                self.guardar_validaciones()
                self.log_signal.emit(f"Validación editada: {codigo} en '{pestana_nombre}'")
            else:
                self.mostrar_error("Error: Debes completar ambos campos.")

    def eliminar_archivo(self, ruta_archivo):
        if os.path.exists(ruta_archivo):
            reply = QMessageBox.question(self, 'Eliminar Archivo', f"¿Está seguro de que desea eliminar '{os.path.basename(ruta_archivo)}'?",
                                         QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply == QMessageBox.Yes:
                try:
                    os.remove(ruta_archivo)
                    self.log_signal.emit(f"Archivo eliminado: {ruta_archivo}")
                    self.iniciar_validacion()  # Revalidar después de eliminar
                except Exception as e:
                    self.mostrar_error(f"Error al eliminar el archivo: {str(e)}")
        else:
            self.mostrar_error(f"El archivo '{ruta_archivo}' no existe.")

    def eliminar_archivo_invalido(self):
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if not items_seleccionados:
            return
        item = items_seleccionados[0]
        ruta_archivo = item.data(Qt.UserRole)
        try:
            os.remove(ruta_archivo)
            self.log_signal.emit(f"Archivo eliminado: {ruta_archivo}")
            self.iniciar_validacion()  # Revalidar para actualizar la lista
        except Exception as e:
            self.mostrar_error(f"Error al eliminar el archivo: {str(e)}")

    def eliminar_pestana(self, index):
        if index >= 0 and index < self.tabs.count():
            nombre_pestana = self.tabs.tabText(index)
            reply = QMessageBox.question(self, 'Eliminar Pestaña', f"¿Estás seguro de que deseas eliminar la pestaña '{nombre_pestana}'?",
                                         QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply == QMessageBox.Yes:
                del self.validaciones_por_pestana[nombre_pestana]
                self.tabs.removeTab(index)
                self.guardar_validaciones()
                self.log_signal.emit(f"Pestaña '{nombre_pestana}' eliminada.")

    def eliminar_validacion(self):
        """Elimina la validación seleccionada en la pestaña actual."""
        pestana_actual = self.tabs.currentWidget()
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        list_widget = pestana_actual.findChild(QListWidget)
        if not list_widget.currentItem():
            self.mostrar_error("Error: Selecciona una validación para eliminar.")
            return
        if list_widget.currentRow() == 0:  # Encabezado
            self.mostrar_error("Error: No puedes eliminar el encabezado.")
            return
        validacion = list_widget.currentItem().data(Qt.UserRole)
        reply = QMessageBox.question(
            self, "Confirmar Eliminación",
            f"¿Estás seguro de eliminar la validación '{validacion['codigo']}'?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            self.validaciones_por_pestana[pestana_nombre].remove(validacion)
            self.actualizar_lista_validaciones_ui(pestana_nombre, list_widget)
            self.guardar_validaciones()
            self.log_signal.emit(f"Validación eliminada: {validacion['codigo']} en '{pestana_nombre}'")

    def eventFilter(self, obj, event):
        if obj == self.vista_previa_scroll.viewport() and event.type() == event.Wheel:
            if event.modifiers() & Qt.ControlModifier:  # Ctrl + rueda para zoom
                delta = event.angleDelta().y()
                if delta > 0:
                    self.zoom_factor *= 1.1
                else:
                    self.zoom_factor /= 1.1
                self.zoom_factor = max(0.1, min(self.zoom_factor, 5.0))
                self.log_signal.emit(f"Zoom ajustado a: {self.zoom_factor}")
                if self.ruta_archivo_seleccionado_para_renombrar:
                    self.mostrar_vista_previa(self.ruta_archivo_seleccionado_para_renombrar)
                return True
            else:  # Rueda sola para desplazamiento
                return False
        return super().eventFilter(obj, event)

    def guardar_validaciones(self):
        try:
            config = {
                "validaciones_por_pestana": self.validaciones_por_pestana,
                "nit": self.Nit,
                "tema_oscuro": self.tema_oscuro,
                "orden_por": self.orden_por,
                "orden_directorio_ascendente": self.orden_directorio_ascendente,
                "orden_nombre_ascendente": self.orden_nombre_ascendente
            }
            with open("validaciones.json", "w", encoding="utf-8") as f:
                json.dump(config, f, ensure_ascii=False, indent=4)
            self.log_signal.emit("Validaciones y preferencias guardadas correctamente.")
        except Exception as e:
            self.mostrar_error(f"Error al guardar validaciones: {str(e)}")

    def iniciar_validacion(self):
        if not self.directorio_origen:
            self.mostrar_error("Error: No se ha seleccionado un directorio de origen.")
            return

        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        self.thread_validacion = ValidacionThread(
            self.directorio_origen,
            self.validaciones_por_pestana[pestana_nombre],
            self.Nit,
            pestana_nombre  # Pasar el nombre de la pestaña
        )
        self.thread_validacion.log_signal.connect(self.actualizar_log)
        self.thread_validacion.error_signal.connect(self.mostrar_error)
        self.thread_validacion.finalizado_signal.connect(self.validacion_finalizada)
        self.thread_validacion.start()

        self.boton_validar.setEnabled(False)
        self.boton_cancelar.setEnabled(True)
        self.log_signal.emit("Iniciando validación...")

    def load_preferences(self):
        """Carga las preferencias guardadas con QSettings."""
        # Cargar estado del checkbox
        gestion_enabled = self.settings.value("gestion_validaciones_enabled", True, type=bool)
        self.check_gestion_validaciones.setChecked(gestion_enabled)
        self.toggle_gestion_validaciones(gestion_enabled)
        self.log_signal.emit(f"Cargada preferencia: Gestión de validaciones {'habilitada' if gestion_enabled else 'deshabilitada'}")

    def mostrar_error(self, mensaje_error):
        self.log_signal.emit(f"Error: {mensaje_error}")

    def mostrar_menu_contextual_archivos_invalidos(self, posicion):
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if items_seleccionados:
            menu = QMenu()
            accion_abrir_ubicacion = QAction("Abrir Ubicación del Archivo", self)
            accion_abrir_ubicacion.setIcon(QIcon(resource_path("icons/folder-open.png")))
            accion_abrir_ubicacion.triggered.connect(self.abrir_ubicacion_archivo)
            menu.addAction(accion_abrir_ubicacion)
            
            accion_eliminar = QAction("Eliminar Archivo", self)
            accion_eliminar.setIcon(QIcon(resource_path("icons/delete.png")))
            accion_eliminar.triggered.connect(self.eliminar_archivo_invalido)
            menu.addAction(accion_eliminar)
            
            accion_duplicar = QAction("Duplicar Archivo", self)
            accion_duplicar.setIcon(QIcon(resource_path("icons/copy.png")))
            accion_duplicar.triggered.connect(self.duplicar_archivo)
            menu.addAction(accion_duplicar)
            
            menu.exec(self.listWidget_archivos_invalidos.mapToGlobal(posicion))

    def mostrar_menu_contextual_obligatorios_faltantes(self, posicion):
        indice = self.listWidget_obligatorios_faltantes.indexAt(posicion)
        if indice.isValid():
            item = self.listWidget_obligatorios_faltantes.item(indice.row())
            directorio = item.data(Qt.UserRole)  # Ruta del directorio donde falta el archivo
            menu_contextual = QMenu(self)
            abrir_ubicacion_accion = menu_contextual.addAction("Abrir ubicación del destino")
            abrir_ubicacion_accion.triggered.connect(lambda: self.abrir_ubicacion_directorio(directorio))
            menu_contextual.exec_(self.listWidget_obligatorios_faltantes.viewport().mapToGlobal(posicion))

    def mostrar_menu_contextual_pestanas(self, posicion):
        if self.tabs.count() == 0:
            return
        # Obtener el índice de la pestaña bajo la posición del clic
        index = self.tabs.tabBar().tabAt(posicion)
        if index >= 0:  # Solo mostrar el menú si se hizo clic sobre una pestaña válida
            menu_contextual = QMenu(self)
            eliminar_accion = menu_contextual.addAction("Eliminar Pestaña")
            eliminar_accion.triggered.connect(lambda: self.eliminar_pestana(index))
            menu_contextual.exec_(self.tabs.mapToGlobal(posicion))

    def mostrar_vista_previa(self, archivo_path):
        # Cerrar cualquier documento PDF abierto previamente
        if self.pdf_doc is not None:
            try:
                self.pdf_doc.close()
            except Exception as e:
                self.log_signal.emit(f"Error al cerrar el PDF anterior: {str(e)}")
            self.pdf_doc = None

        # Limpiar el contenido existente del preview_layout
        while self.preview_layout.count():
            item = self.preview_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        scroll_width = self.vista_previa_scroll.viewport().width()
        scroll_height = self.vista_previa_scroll.viewport().height()
        max_size = min(scroll_width, scroll_height) - 20
        
        extension = os.path.splitext(archivo_path)[1].lower()
        
        if extension == '.pdf':
            try:
                self.pdf_doc = fitz.open(archivo_path)
                total_paginas = self.pdf_doc.page_count
                self.page_counter_label.setText(f"Páginas: {total_paginas}")

                for pagina in range(total_paginas):
                    pix = self.pdf_doc.load_page(pagina).get_pixmap(matrix=fitz.Matrix(3 * self.zoom_factor, 3 * self.zoom_factor))
                    img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                    pixmap = QPixmap.fromImage(img)
                    scaled_pixmap = pixmap.scaled(int(max_size * self.zoom_factor), int(max_size * self.zoom_factor), Qt.KeepAspectRatio, Qt.SmoothTransformation)
                    label = QLabel()
                    label.setPixmap(scaled_pixmap)
                    label.setAlignment(Qt.AlignCenter)
                    self.preview_layout.addWidget(label)

                self.pdf_doc.close()
                self.pdf_doc = None
            except Exception as e:
                self.preview_layout.addWidget(QLabel(f"Error al cargar el PDF: {str(e)}"), alignment=Qt.AlignCenter)
                self.page_counter_label.setText("Páginas: 0")
                self.log_signal.emit(f"Error al cargar el PDF: {str(e)}")
        else:
            self.page_counter_label.setText("Páginas: N/A")
            if extension in ['.txt', '.json']:
                try:
                    with open(archivo_path, 'r', encoding='utf-8') as f:
                        contenido = f.read()
                    text_edit = QTextEdit()
                    text_edit.setReadOnly(True)
                    text_edit.setText(contenido)
                    self.preview_layout.addWidget(text_edit)
                except Exception as e:
                    self.preview_layout.addWidget(QLabel(f"Error al leer el archivo: {str(e)}"), alignment=Qt.AlignCenter)
                    self.log_signal.emit(f"Error al leer el archivo de texto: {str(e)}")
            elif extension in ['.png', '.jpg', '.jpeg']:
                try:
                    pixmap = QPixmap(archivo_path)
                    if pixmap.isNull():
                        raise ValueError("No se pudo cargar la imagen")
                    label = QLabel()
                    scaled_pixmap = pixmap.scaled(int(max_size * self.zoom_factor), int(max_size * self.zoom_factor), Qt.KeepAspectRatio, Qt.SmoothTransformation)
                    label.setPixmap(scaled_pixmap)
                    label.setAlignment(Qt.AlignCenter)
                    self.preview_layout.addWidget(label)
                except Exception as e:
                    self.preview_layout.addWidget(QLabel(f"Error al cargar la imagen: {str(e)}"), alignment=Qt.AlignCenter)
                    self.log_signal.emit(f"Error al cargar la imagen: {str(e)}")
            else:
                self.preview_layout.addWidget(QLabel("Vista previa no disponible para este tipo de archivo."), alignment=Qt.AlignCenter)
                self.log_signal.emit(f"Vista previa no disponible para: {archivo_path}")

        # Forzar refresco completo del QScrollArea
        self.vista_previa_scroll.verticalScrollBar().setValue(0)  # Resetear scroll a la parte superior
        self.vista_previa_scroll.update()
        self.vista_previa_scroll.viewport().update()
        self.vista_previa_scroll.repaint()
        QApplication.processEvents()

        # Forzar refresco completo del QScrollArea
        self.vista_previa_scroll.verticalScrollBar().setValue(0)  # Resetear scroll a la parte superior
        self.vista_previa_scroll.update()
        self.vista_previa_scroll.viewport().update()
        self.vista_previa_scroll.repaint()
        QApplication.processEvents()
        self.log_signal.emit("Vista previa refrescada y eventos procesados.")

    def obtener_nombre_validado(self, ruta_archivo, validacion):
        nombre_base = os.path.basename(ruta_archivo)
        directorio = os.path.dirname(ruta_archivo)
        extension = os.path.splitext(nombre_base)[1]
        self.log_signal.emit(f"Procesando archivo: '{nombre_base}', extensión: '{extension}'")
        
        nombre_directorio = os.path.basename(directorio)
        self.log_signal.emit(f"Directorio: '{directorio}', nombre_directorio: '{nombre_directorio}'")
        
        self.log_signal.emit(f"Validación recibida: '{validacion}'")
        
        if (self.tabs.tabText(self.tabs.currentIndex()) == "ASMED SALUD" and 
            validacion == "NUMERO DE FACTURA"):
            nombre_generado = f"{nombre_directorio}{extension}"
            self.log_signal.emit(f"Nombre generado para ASMED SALUD, NUMERO DE FACTURA: '{nombre_generado}'")
            return nombre_generado
        
        # Usar validacion completa y eliminar guion bajo explícito
        nombre_generado = f"{validacion}{self.Nit}{nombre_directorio}{extension}"
        self.log_signal.emit(f"Nombre generado: validación='{validacion}', nit='{self.Nit}', nombre_directorio='{nombre_directorio}', nombre='{nombre_generado}'")
        return nombre_generado

    def ordenar_por_nombre(self):
        self.orden_por = "nombre_archivo"
        self.orden_nombre_ascendente = not self.orden_nombre_ascendente
        self.boton_ordenar_nombre.setText("Ordenar Nombre A-Z" if self.orden_nombre_ascendente else "Ordenar Nombre Z-A")
        self.boton_ordenar_nombre.setStyleSheet("background-color: #d0d0d0;")
        self.boton_ordenar_directorio.setStyleSheet("")
        # Solo actualizar si hay datos para ordenar
        if hasattr(self, 'thread_validacion') and hasattr(self.thread_validacion, 'archivos_invalidos_por_directorio'):
            self.actualizar_lista_archivos_invalidos_ui()

    def ordenar_por_directorio(self):
        self.orden_por = "directorio"
        self.orden_directorio_ascendente = not self.orden_directorio_ascendente
        self.boton_ordenar_directorio.setText("Ordenar Directorio A-Z" if self.orden_directorio_ascendente else "Ordenar Directorio Z-A")
        self.boton_ordenar_directorio.setStyleSheet("background-color: #d0d0d0;")
        self.boton_ordenar_nombre.setStyleSheet("")
        # Solo actualizar si hay datos para ordenar
        if hasattr(self, 'thread_validacion') and hasattr(self.thread_validacion, 'archivos_invalidos_por_directorio'):
            self.actualizar_lista_archivos_invalidos_ui()

    def renombrado_individual(self):
        if not self.ruta_archivo_seleccionado_para_renombrar:
            self.mostrar_error("Por favor, selecciona un archivo para renombrar.")
            self.log_signal.emit("Error: No hay archivo seleccionado para renombrar.")
            return
        pestana_actual = self.tabs.tabText(self.tabs.currentIndex())
        marcaciones_validas = self.validaciones_por_pestana.get(pestana_actual, self.validaciones_base)
        if not marcaciones_validas:
            self.mostrar_error("No hay validaciones disponibles en la pestaña actual.")
            self.log_signal.emit("Error: No hay validaciones disponibles en la pestaña actual.")
            return
        directorio = os.path.dirname(self.ruta_archivo_seleccionado_para_renombrar)
        nombre_actual = os.path.basename(self.ruta_archivo_seleccionado_para_renombrar)
        nuevo_nombre = self.lineEdit_nuevo_nombre.text().strip()
        pestana_widget = self.tabs.currentWidget()
        list_widget = pestana_widget.findChild(QListWidget)
        if not list_widget or not list_widget.currentItem() or list_widget.currentRow() == 0:
            self.mostrar_error("Por favor, selecciona una validación en la pestaña actual.")
            self.log_signal.emit("Error: No hay validación seleccionada en la pestaña actual.")
            return
        validacion = list_widget.currentItem().data(Qt.UserRole)
        codigo_validacion = validacion["codigo"]
        self.log_signal.emit(f"Intentando renombrar '{nombre_actual}' con validación '{codigo_validacion}'")
        
        if not nuevo_nombre:
            nuevo_nombre = self.obtener_nombre_validado(self.ruta_archivo_seleccionado_para_renombrar, codigo_validacion)
            self.log_signal.emit(f"No se proporcionó nuevo nombre, usando generado: '{nuevo_nombre}'")
        elif not nuevo_nombre.startswith(codigo_validacion) and not (
            pestana_actual == "ASMED SALUD" and codigo_validacion == "NUMERO DE FACTURA"
        ):
            self.mostrar_error(f"El nuevo nombre debe comenzar con '{codigo_validacion}'.")
            self.log_signal.emit(f"Error: El nuevo nombre '{nuevo_nombre}' no comienza con '{codigo_validacion}'.")
            return
        
        nueva_ruta = os.path.join(directorio, nuevo_nombre)
        self.log_signal.emit(f"Verificando existencia de '{nueva_ruta}'")
        if os.path.exists(nueva_ruta) and nueva_ruta != self.ruta_archivo_seleccionado_para_renombrar:
            self.mostrar_error(f"El archivo '{nuevo_nombre}' ya existe en el directorio.")
            self.log_signal.emit(f"Error: El archivo '{nuevo_nombre}' ya existe en '{directorio}'.")
            return
        
        try:
            os.rename(self.ruta_archivo_seleccionado_para_renombrar, nueva_ruta)
            self.log_signal.emit(f"Archivo renombrado exitosamente de '{nombre_actual}' a '{nuevo_nombre}'")
            self.lineEdit_nombre_actual.clear()
            self.lineEdit_nuevo_nombre.clear()
            self.boton_renombrar.setEnabled(False)
            self.ruta_archivo_seleccionado_para_renombrar = None
            self.iniciar_validacion()
            if hasattr(self, 'current_directory'):
                expanded_dirs = self.get_expanded_directories()
                self.tree_widget.clear()
                self.poblar_arbol(self.current_directory)
                self.restore_expanded_directories(expanded_dirs)
        except Exception as e:
            self.mostrar_error(f"Error al renombrar el archivo: {str(e)}")
            self.log_signal.emit(f"Error al renombrar: {str(e)}")

    def renombrado_masivo(self):
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if not items_seleccionados:
            self.mostrar_error("Error: No se han seleccionado archivos para renombrar masivamente.")
            return

        cantidad_archivos = len(items_seleccionados)
        dialog = RenombrarMasivoDialog(self, items_seleccionados, self.validaciones_por_pestana[pestana_nombre], self.Nit)
        if dialog.exec_():
            nuevos_nombres = dialog.get_nuevos_nombres()
            ejemplo_validacion = nuevos_nombres[0][1].split(self.Nit)[0] if nuevos_nombres else "N/A"
            mensaje = f"Está a punto de renombrar {cantidad_archivos} archivo(s) con validaciones como '{ejemplo_validacion}'. ¿Desea continuar?"
            reply = QMessageBox.question(self, 'Confirmar Renombrado Masivo', mensaje,
                                        QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply == QMessageBox.Yes:
                archivos_renombrados_exitosamente = 0
                archivos_con_error = 0

                for ruta_archivo_invalido, nuevo_nombre_completo in nuevos_nombres:
                    directorio_archivo_invalido = os.path.dirname(ruta_archivo_invalido)
                    nombre_directorio = os.path.basename(directorio_archivo_invalido)
                    nombre_archivo_actual_solo = os.path.basename(ruta_archivo_invalido)
                    extension = os.path.splitext(nombre_archivo_actual_solo)[1]
                    
                    if (pestana_nombre == "ASMED SALUD" and 
                        nuevo_nombre_completo.startswith("NUMERO DE FACTURA")):
                        nuevo_nombre_completo = f"{nombre_directorio}{extension}"
                    
                    nueva_ruta_completa = os.path.join(directorio_archivo_invalido, nuevo_nombre_completo)
                    try:
                        os.rename(ruta_archivo_invalido, nueva_ruta_completa)
                        archivos_renombrados_exitosamente += 1
                        self.log_signal.emit(f"Archivo renombrado masivamente:\n  Antiguo nombre: {nombre_archivo_actual_solo}\n  Nuevo nombre: {nuevo_nombre_completo}")
                    except Exception as e:
                        archivos_con_error += 1
                        self.mostrar_error(f"Error al renombrar archivo '{nombre_archivo_actual_solo}': {str(e)}")

                self.log_signal.emit(f"\n--- Renombrado masivo finalizado. ---")
                self.log_signal.emit(f"Archivos renombrados exitosamente: {archivos_renombrados_exitosamente}")
                if archivos_con_error > 0:
                    self.log_signal.emit(f"Archivos con error al renombrar: {archivos_con_error}")
                self.lineEdit_nombre_actual.clear()
                self.lineEdit_nuevo_nombre.clear()
                self.boton_renombrar.setEnabled(False)
                self.boton_renombrar_seleccionados.setEnabled(False)
                self.boton_renombrar_uniforme.setEnabled(False)
                self.ruta_archivo_seleccionado_para_renombrar = None
                while self.preview_layout.count():
                    item = self.preview_layout.takeAt(0)
                    if item.widget():
                        item.widget().deleteLater()
                welcome_label = QLabel("Selecciona un archivo para ver su vista previa.")
                welcome_label.setAlignment(Qt.AlignCenter)
                self.preview_layout.addWidget(welcome_label)
                self.page_counter_label.setText("Páginas: 0")
                self.iniciar_validacion()

    def renombrar_archivos_uniforme(self):
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        items_seleccionados = self.listWidget_archivos_invalidos.selectedItems()
        if not items_seleccionados:
            self.mostrar_error("Error: No se han seleccionado archivos para renombrar uniformemente.")
            return

        pestana_actual = self.tabs.currentWidget()
        list_widget = pestana_actual.findChild(QListWidget)
        validacion_seleccionada_item = list_widget.currentItem()
        if not validacion_seleccionada_item or not validacion_seleccionada_item.data(Qt.UserRole):
            self.mostrar_error("Error: Por favor, selecciona una validación correcta antes de renombrar uniformemente.")
            return

        validacion_seleccionada = validacion_seleccionada_item.data(Qt.UserRole)
        codigo_validacion_seleccionado = validacion_seleccionada["codigo"]
        nit_validacion = self.Nit
        
        cantidad_archivos = len(items_seleccionados)
        mensaje = f"Está a punto de renombrar {cantidad_archivos} archivo(s) con la validación '{codigo_validacion_seleccionado}'. ¿Desea continuar?"
        reply = QMessageBox.question(self, 'Confirmar Renombrado Masivo Uniforme', mensaje,
                                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.Yes:
            archivos_renombrados_exitosamente = 0
            archivos_con_error = 0

            for item in items_seleccionados:
                ruta_archivo_invalido = item.data(Qt.UserRole)
                directorio_archivo_invalido = os.path.dirname(ruta_archivo_invalido)
                nombre_directorio_archivo = os.path.basename(directorio_archivo_invalido)
                nombre_archivo_actual_solo = os.path.basename(ruta_archivo_invalido)
                nombre_base_actual, extension_actual = os.path.splitext(nombre_archivo_actual_solo)
                
                if (pestana_nombre == "ASMED SALUD" and 
                    codigo_validacion_seleccionado == "NUMERO DE FACTURA"):
                    nuevo_nombre_completo = f"{nombre_directorio_archivo}{extension_actual}"
                else:
                    nuevo_nombre_completo = f"{codigo_validacion_seleccionado}{nit_validacion}{nombre_directorio_archivo}{extension_actual}"
                
                nueva_ruta_completa = os.path.join(directorio_archivo_invalido, nuevo_nombre_completo)
                try:
                    os.rename(ruta_archivo_invalido, nueva_ruta_completa)
                    archivos_renombrados_exitosamente += 1
                    self.log_signal.emit(f"Archivo renombrado uniformemente:\n  Antiguo nombre: {nombre_archivo_actual_solo}\n  Nuevo nombre: {nuevo_nombre_completo}")
                except Exception as e:
                    archivos_con_error += 1
                    self.mostrar_error(f"Error al renombrar archivo '{nombre_archivo_actual_solo}': {str(e)}")

            self.log_signal.emit(f"\n--- Renombrado uniforme finalizado. ---")
            self.log_signal.emit(f"Archivos renombrados exitosamente: {archivos_renombrados_exitosamente}")
            if archivos_con_error > 0:
                self.log_signal.emit(f"Archivos con error al renombrar: {archivos_con_error}")
            self.lineEdit_nombre_actual.clear()
            self.lineEdit_nuevo_nombre.clear()
            self.boton_renombrar.setEnabled(False)
            self.boton_renombrar_seleccionados.setEnabled(False)
            self.boton_renombrar_uniforme.setEnabled(False)
            self.ruta_archivo_seleccionado_para_renombrar = None
            while self.preview_layout.count():
                item = self.preview_layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
            welcome_label = QLabel("Selecciona un archivo para ver su vista previa.")
            welcome_label.setAlignment(Qt.AlignCenter)
            self.preview_layout.addWidget(welcome_label)
            self.page_counter_label.setText("Páginas: 0")
            self.iniciar_validacion()

    def renombrar_pestana(self):
        indice_actual = self.tabs.currentIndex()
        if indice_actual >= 0:
            nombre_actual = self.tabs.tabText(indice_actual)
            nuevo_nombre, ok = QInputDialog.getText(self, "Renombrar Pestaña", "Nuevo nombre:", text=nombre_actual)
            if ok and nuevo_nombre and nuevo_nombre != nombre_actual:
                if nuevo_nombre not in self.validaciones_por_pestana:
                    self.validaciones_por_pestana[nuevo_nombre] = self.validaciones_por_pestana.pop(nombre_actual)
                    self.tabs.setTabText(indice_actual, nuevo_nombre)
                    self.guardar_validaciones()
                else:
                    self.mostrar_error("Error: Ya existe una pestaña con ese nombre.")

    def resizeEvent(self, event):
        if self.ruta_archivo_seleccionado_para_renombrar:
            self.mostrar_vista_previa(self.ruta_archivo_seleccionado_para_renombrar)
        super().resizeEvent(event)
    
    def seleccionar_archivo_invalido(self, item):
        self.ruta_archivo_seleccionado_para_renombrar = item.data(Qt.UserRole)
        nombre_archivo = os.path.basename(self.ruta_archivo_seleccionado_para_renombrar)
        self.lineEdit_nombre_actual.setText(nombre_archivo)
        pestana_actual = self.tabs.tabText(self.tabs.currentIndex())
        marcaciones_validas = self.validaciones_por_pestana.get(pestana_actual, self.validaciones_base)
        self.log_signal.emit(f"Archivo seleccionado: '{nombre_archivo}', ruta: '{self.ruta_archivo_seleccionado_para_renombrar}'")

        # Cargar vista previa
        try:
            self.mostrar_vista_previa(self.ruta_archivo_seleccionado_para_renombrar)
            self.log_signal.emit(f"Vista previa cargada para: '{self.ruta_archivo_seleccionado_para_renombrar}'")
        except Exception as e:
            self.log_signal.emit(f"Error al cargar vista previa: {str(e)}")
            self.mostrar_error(f"Error al cargar vista previa: {str(e)}")

        # Actualizar nombre propuesto y validaciones
        pestana_widget = self.tabs.currentWidget()
        list_widget = pestana_widget.findChild(QListWidget)
        if list_widget and list_widget.currentItem() and list_widget.currentRow() > 0:
            validacion = list_widget.currentItem().data(Qt.UserRole)
            codigo_validacion = validacion["codigo"]
            nuevo_nombre = self.obtener_nombre_validado(self.ruta_archivo_seleccionado_para_renombrar, codigo_validacion)
            self.lineEdit_nuevo_nombre.setText(nuevo_nombre)
            self.log_signal.emit(f"Validación seleccionada: '{codigo_validacion}', nuevo nombre generado: '{nuevo_nombre}'")
        else:
            if marcaciones_validas:
                codigo_validacion = marcaciones_validas[0]["codigo"]
                nuevo_nombre = self.obtener_nombre_validado(self.ruta_archivo_seleccionado_para_renombrar, codigo_validacion)
                self.lineEdit_nuevo_nombre.setText(nuevo_nombre)
                self.log_signal.emit(f"No se seleccionó validación, usando por defecto: '{codigo_validacion}', nuevo nombre generado: '{nuevo_nombre}'")
            else:
                self.lineEdit_nuevo_nombre.setText("")
                self.log_signal.emit("No hay validaciones disponibles en la pestaña actual.")

        self.boton_renombrar.setEnabled(True)
        self.boton_renombrar_seleccionados.setEnabled(len(self.listWidget_archivos_invalidos.selectedItems()) > 0)
        self.boton_renombrar_uniforme.setEnabled(len(self.listWidget_archivos_invalidos.selectedItems()) > 0)
        self.actualizar_contador_seleccionados()

    def seleccionar_directorio_origen(self):
        directorio = QFileDialog.getExistingDirectory(self, "Seleccionar Directorio de Origen")
        if directorio:
            self.directorio_origen = directorio
            self.lineEdit_origen.setText(self.directorio_origen)
            self.iniciar_validacion()

    def seleccionar_validacion_en_lista(self, item):
        self.actualizar_botones_validaciones()
        if not item.data(Qt.UserRole):  # Ignorar clics en el encabezado
            return
        pestana_actual = self.tabs.currentWidget()
        list_widget = pestana_actual.findChild(QListWidget)
        pestana_nombre = self.tabs.tabText(self.tabs.currentIndex())
        items_seleccionados_invalidos = self.listWidget_archivos_invalidos.selectedItems()
        validacion_seleccionada = item.data(Qt.UserRole)
        self.ultima_validacion_seleccionada = validacion_seleccionada["codigo"]
        
        if len(items_seleccionados_invalidos) > 1:
            self.lineEdit_nuevo_nombre.clear()
            self.boton_renombrar.setEnabled(False)
            self.boton_renombrar_seleccionados.setEnabled(True)
            self.boton_renombrar_uniforme.setEnabled(True)
        elif len(items_seleccionados_invalidos) == 1:
            self.boton_renombrar_seleccionados.setEnabled(True)
            self.boton_renombrar_uniforme.setEnabled(True)
            self.boton_renombrar.setEnabled(True)
            codigo_validacion_seleccionado = validacion_seleccionada["codigo"]
            directorio_archivo_invalido = os.path.dirname(self.ruta_archivo_seleccionado_para_renombrar)
            nombre_directorio_archivo = os.path.basename(directorio_archivo_invalido)
            
            if (pestana_nombre == "ASMED SALUD" and 
                codigo_validacion_seleccionado == "NUMERO DE FACTURA"):
                nuevo_nombre_base = nombre_directorio_archivo
            else:
                nuevo_nombre_base = f"{codigo_validacion_seleccionado}{self.Nit}{nombre_directorio_archivo}"
            
            self.lineEdit_nuevo_nombre.setText(nuevo_nombre_base)
        else:
            self.lineEdit_nuevo_nombre.clear()
            self.boton_renombrar.setEnabled(False)
            self.boton_renombrar_seleccionados.setEnabled(False)
            self.boton_renombrar_uniforme.setEnabled(False)

    def tab_changed(self, index):
        self.actualizar_botones_validaciones()
        pestana_nombre = self.tabs.tabText(index)
        if hasattr(self, 'thread_validacion') and self.thread_validacion and self.thread_validacion.isRunning():
            self.log_signal.emit(f"Validación en curso, ignorando cambio a pestaña '{pestana_nombre}'")
            return
        if self.directorio_origen:
            self.log_signal.emit(f"Cambiando a pestaña '{pestana_nombre}', iniciando validación para '{self.directorio_origen}'")
            self.iniciar_validacion()
        else:
            self.log_signal.emit(f"Cambiando a pestaña '{pestana_nombre}', no hay directorio de origen definido")

    def toggle_gestion_validaciones(self, checked):
        """Habilita o deshabilita los botones de gestión según el estado del checkbox."""
        self.boton_agregar_validacion.setEnabled(checked)
        # Los botones de editar y eliminar dependen también de la selección de una validación
        self.update_validation_buttons()
        # Guardar la preferencia
        self.settings.setValue("gestion_validaciones_enabled", checked)
        self.log_signal.emit(f"Gestión de validaciones {'habilitada' if checked else 'deshabilitada'}")

    def toggle_obligatorio(self, validacion, state, pestana_nombre):
        validacion["obligatorio"] = bool(state)
        self.guardar_validaciones()
        self.log_signal.emit(f"Soporte '{validacion['codigo']}' en '{pestana_nombre}' marcado como {'obligatorio' if state else 'no obligatorio'}.")
        pestana_actual = self.tabs.currentWidget()
        if pestana_actual:
            list_widget = pestana_actual.findChild(QListWidget)
            if list_widget:
                self.actualizar_lista_validaciones_ui(pestana_nombre, list_widget)

    def update_validation_buttons(self):
        """Actualiza el estado de los botones de editar y eliminar según el checkbox y la selección."""
        gestion_enabled = self.check_gestion_validaciones.isChecked()
        pestana_actual = self.tabs.currentWidget()
        has_selection = False
        if pestana_actual:
            list_widget = pestana_actual.findChild(QListWidget)
            if list_widget and list_widget.currentItem():
                # Ignorar el encabezado (primer ítem)
                if list_widget.currentRow() > 0:
                    has_selection = True
        self.boton_editar_validacion.setEnabled(gestion_enabled and has_selection)
        self.boton_eliminar_validacion.setEnabled(gestion_enabled and has_selection)

    def validacion_finalizada(self):
        self.listWidget_archivos_invalidos.clear()
        self.log_signal.emit("Procesando resultados de validación...")
        self.boton_validar.setEnabled(True)
        self.boton_cancelar.setEnabled(False)
        self.actualizar_lista_archivos_invalidos_ui()
        self.actualizar_lista_obligatorios_faltantes_ui()  # Asegurar que se llama
        self.log_signal.emit("Validación completada.")
        self.actualizar_contador_seleccionados()
        self.boton_validar.setEnabled(True)
        self.boton_cancelar.setEnabled(False)
        self.log_signal.emit(f"Validación finalizada: {self.listWidget_archivos_invalidos.count()} archivos inválidos")
   
    def validar_desde_texto(self):
        nueva_ruta = self.lineEdit_origen.text().strip()
        if nueva_ruta and nueva_ruta != self.directorio_origen:
            self.directorio_origen = nueva_ruta
            self.iniciar_validacion()
        
class SplitPDFDialog(QDialog):
    def __init__(self, parent, ruta=None, modo="personalizado"):
        super().__init__(parent)
        self.setWindowTitle("Dividir PDF")
        self.ruta = ruta  # Puede ser None si se selecciona desde el árbol
        self.modo = modo
        self.rangos = []

        # Habilitar botones de maximizar, minimizar y cerrar
        self.setWindowFlags(Qt.Window | Qt.WindowMinMaxButtonsHint | Qt.WindowCloseButtonHint)

        # Obtener número total de páginas
        try:
            if self.ruta:
                self.pdf = fitz.open(self.ruta)
                self.total_paginas = self.pdf.page_count
                self.parent().log_text.append(f"Total de páginas detectadas: {self.total_paginas}")
            else:
                self.total_paginas = 0
        except Exception as e:
            self.total_paginas = 0
            self.parent().log_text.append(f"Error al abrir PDF para división: {str(e)}")
            QMessageBox.critical(self, "Error", f"No se pudo abrir el PDF: {str(e)}")
            return

        self.init_ui()

    def init_ui(self):
        main_layout = QHBoxLayout()

        # PDF completo a la izquierda con barra de desplazamiento
        self.left_layout = QVBoxLayout()
        self.pdf_scroll = QScrollArea()
        self.pdf_scroll.setWidgetResizable(True)
        self.pdf_content = QWidget()
        self.pdf_layout = QVBoxLayout(self.pdf_content)
        self.pdf_scroll.setWidget(self.pdf_content)
        self.left_layout.addWidget(self.pdf_scroll)

        # Generar miniaturas de todas las páginas al inicio si hay ruta
        if self.ruta:
            self.update_all_pdf_previews()
        main_layout.addLayout(self.left_layout)

        # Rangos y vistas previas a la derecha con barra de desplazamiento
        self.right_layout = QVBoxLayout()
        self.scroll_area = QScrollArea()
        self.scroll_widget = QWidget()
        self.scroll_content = QVBoxLayout(self.scroll_widget)
        self.rango_widgets = []
        self.spin_boxes = []

        if self.modo == "personalizado":
            self.add_rango_widget()
            # Agrupar botones "+ Añadir Rango", "OK" y "Cancelar"
            self.button_layout = QHBoxLayout()
            self.add_button = QPushButton("+ Añadir Rango")
            self.add_button.clicked.connect(self.add_rango_widget)
            self.button_layout.addWidget(self.add_button)

            self.dialog_buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            self.dialog_buttons.accepted.connect(self.validate_and_accept)
            self.dialog_buttons.rejected.connect(self.reject)
            self.button_layout.addWidget(self.dialog_buttons)

            self.scroll_content.addLayout(self.button_layout)
        else:  # modo "fijo"
            label = QLabel(f"Dividir el PDF de {self.total_paginas} páginas en segmentos de:")
            self.paginas_spin = QSpinBox()
            self.paginas_spin.setRange(1, self.total_paginas)
            self.paginas_spin.setValue(min(5, self.total_paginas))
            self.scroll_content.addWidget(label)
            self.scroll_content.addWidget(self.paginas_spin)

            buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            buttons.accepted.connect(self.validate_and_accept)
            buttons.rejected.connect(self.reject)
            self.scroll_content.addWidget(buttons)

        self.scroll_widget.setLayout(self.scroll_content)
        self.scroll_area.setWidget(self.scroll_widget)
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.right_layout.addWidget(self.scroll_area)

        main_layout.addLayout(self.right_layout)
        self.setLayout(main_layout)

    def add_rango_widget(self):
        # Remover el layout de botones para reposicionarlo al final si ya existe
        if hasattr(self, 'button_layout') and self.button_layout in [self.scroll_content.itemAt(i).layout() for i in range(self.scroll_content.count())]:
            for i in reversed(range(self.scroll_content.count())):
                if self.scroll_content.itemAt(i).layout() == self.button_layout:
                    self.scroll_content.removeItem(self.button_layout)
                    break

        rango_idx = len(self.rango_widgets) + 1
        container = QWidget()
        main_layout = QHBoxLayout(container)

        # Controles de rango a la izquierda
        rango_layout = QHBoxLayout()
        label = QLabel(f"Rango {rango_idx}")
        rango_layout.addWidget(label)

        from_spin = QSpinBox()
        from_spin.setRange(1, self.total_paginas)
        if rango_idx == 1:
            from_spin.setValue(1)
        else:
            last_to_spin = self.spin_boxes[-1][1]
            next_start = min(last_to_spin.value() + 1, self.total_paginas)
            from_spin.setValue(next_start)

        to_spin = QSpinBox()
        to_spin.setRange(from_spin.value(), self.total_paginas)
        to_spin.setValue(min(from_spin.value() + 5, self.total_paginas))

        # Forzar actualización del rango inicial
        to_spin.setMaximum(self.total_paginas)
        to_spin.setValue(min(to_spin.value(), self.total_paginas))

        # Actualizar rango de to_spin al cambiar from_spin
        def update_to_spin_range(val):
            to_spin.blockSignals(True)
            to_spin.setRange(val, self.total_paginas)
            current_value = to_spin.value()
            new_value = max(val, min(current_value, self.total_paginas))
            to_spin.setValue(new_value)
            to_spin.blockSignals(False)
            self.parent().log_text.append(f"Actualizado to_spin: rango {val}-{self.total_paginas}, valor {new_value}, máximo permitido: {to_spin.maximum()}")

        from_spin.valueChanged.connect(update_to_spin_range)

        rango_layout.addWidget(QLabel("de la página"))
        rango_layout.addWidget(from_spin)
        rango_layout.addWidget(QLabel("a la página"))
        rango_layout.addWidget(to_spin)

        main_layout.addLayout(rango_layout)

        # Vista previa a la derecha del rango
        preview_scroll = QScrollArea()
        preview_scroll.setWidgetResizable(True)
        preview_scroll.setFixedWidth(200)
        preview_scroll.setFixedHeight(200)
        preview_content = QWidget()
        preview_layout = QVBoxLayout(preview_content)
        preview_scroll.setWidget(preview_content)
        main_layout.addWidget(preview_scroll)

        self.rango_widgets.append(container)
        self.spin_boxes.append((from_spin, to_spin))
        self.scroll_content.addWidget(container)

        # Re-añadir el layout de botones al final
        if hasattr(self, 'button_layout'):
            self.scroll_content.addLayout(self.button_layout)

        # Actualizar vista previa al cambiar los valores
        from_spin.valueChanged.connect(lambda val: self.update_preview(from_spin, to_spin, preview_content))
        to_spin.valueChanged.connect(lambda val: self.update_preview(from_spin, to_spin, preview_content))
        self.update_preview(from_spin, to_spin, preview_content)

        # Forzar actualización de todos los rangos
        self.update_all_spin_ranges()
        for from_spin, to_spin in self.spin_boxes:
            to_spin.setValue(min(to_spin.value(), self.total_paginas))
            self.parent().log_text.append(f"Valor final de to_spin para rango: {to_spin.value()} de {from_spin.value()} a {self.total_paginas}, máximo: {to_spin.maximum()}")

        self.parent().log_text.append(f"Rango {rango_idx} configurado: de {from_spin.value()} a {to_spin.value()}, total páginas: {self.total_paginas}")

    def update_all_spin_ranges(self):
        """Actualiza los rangos de todos los QSpinBox para asegurar que reflejen el total de páginas."""
        for from_spin, to_spin in self.spin_boxes:
            from_spin.blockSignals(True)
            to_spin.blockSignals(True)
            from_value = from_spin.value()
            from_spin.setRange(1, self.total_paginas)
            to_spin.setRange(from_value, self.total_paginas)
            to_spin.setMaximum(self.total_paginas)
            to_spin.setValue(max(from_value, min(to_spin.value(), self.total_paginas)))
            from_spin.blockSignals(False)
            to_spin.blockSignals(False)
            self.parent().log_text.append(f"Revisado rango: de {from_value} a {to_spin.value()}, rango permitido: 1-{self.total_paginas}")

    def update_all_pdf_previews(self):
        if not self.ruta:
            return
        for i in reversed(range(self.pdf_layout.count())):
            widget = self.pdf_layout.itemAt(i).widget()
            if widget:
                widget.deleteLater()

        max_width = 500
        for page_num in range(self.total_paginas):
            page_label = QLabel(f"Página {page_num + 1}")
            page_label.setAlignment(Qt.AlignCenter)
            page_label.setStyleSheet("font-weight: bold; color: #333;")
            self.pdf_layout.addWidget(page_label)

            pix = self.pdf.load_page(page_num).get_pixmap(matrix=fitz.Matrix(1, 1))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            pixmap = QPixmap.fromImage(img).scaled(max_width, max_width, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            label = QLabel()
            label.setPixmap(pixmap)
            label.setAlignment(Qt.AlignCenter)
            self.pdf_layout.addWidget(label)
            self.parent().log_text.append(f"Vista previa generada para página {page_num + 1} del PDF completo")

    def update_preview(self, from_spin, to_spin, preview_content):
        if not self.ruta:
            return
        for i in reversed(range(preview_content.layout().count())):
            widget = preview_content.layout().itemAt(i).widget()
            if widget:
                widget.deleteLater()
        
        inicio = from_spin.value() - 1
        fin = to_spin.value() - 1
        if inicio <= fin and fin < self.total_paginas:
            for pagina in range(inicio, fin + 1):
                pix = self.pdf.load_page(pagina).get_pixmap(matrix=fitz.Matrix(0.5, 0.5))
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                pixmap = QPixmap.fromImage(img).scaled(180, 180, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                label = QLabel()
                label.setPixmap(pixmap)
                label.setAlignment(Qt.AlignCenter)
                preview_content.layout().addWidget(label)
                self.parent().log_text.append(f"Vista previa generada para página {pagina + 1} del rango {inicio + 1}-{fin + 1}")

    def validate_and_accept(self):
        if self.modo == "personalizado":
            self.rangos = []
            for from_spin, to_spin in self.spin_boxes:
                inicio = from_spin.value() - 1
                fin = to_spin.value() - 1
                if inicio > fin or fin >= self.total_paginas:
                    QMessageBox.warning(self, "Error", f"Rango inválido: {inicio + 1}-{fin + 1}")
                    return
                self.rangos.append((inicio, fin))
            
            # Verificar solapamientos, permitiendo rangos consecutivos
            solapamiento = False
            for i, (inicio1, fin1) in enumerate(self.rangos):
                for j, (inicio2, fin2) in enumerate(self.rangos):
                    if i != j:
                        no_solapamiento = (fin1 < inicio2) or (fin2 < inicio1) or (fin1 + 1 == inicio2) or (fin2 + 1 == inicio1)
                        self.parent().log_text.append(f"Comparando rangos {i+1} ({inicio1+1}-{fin1+1}) y {j+1} ({inicio2+1}-{fin2+1}): no solapamiento = {no_solapamiento}")
                        if not no_solapamiento:
                            solapamiento = True
                            break
                if solapamiento:
                    break
            
            if solapamiento:
                reply = QMessageBox.question(self, "Solapamiento Detectado", "Los rangos se solapan. ¿Desea ajustarlos automáticamente?",
                                           QMessageBox.Yes | QMessageBox.No)
                if reply == QMessageBox.Yes:
                    # Ajustar rangos automáticamente (dividir equitativamente)
                    self.rangos = []
                    paginas_por_rango = self.total_paginas // len(self.spin_boxes)
                    for i in range(len(self.spin_boxes)):
                        inicio = i * paginas_por_rango
                        fin = min((i + 1) * paginas_por_rango - 1, self.total_paginas - 1)
                        self.rangos.append((inicio, fin))
                        self.spin_boxes[i][0].setValue(inicio + 1)
                        self.spin_boxes[i][1].setValue(fin + 1)
                    self.update_previews_for_all_ranges()
                else:
                    return  # No continuar
            
            if not self.rangos:
                QMessageBox.warning(self, "Error", "Debe definir al menos un rango")
                return
        else:  # modo "fijo"
            paginas_por_segmento = self.paginas_spin.value()
            self.rangos = []
            for i in range(0, self.total_paginas, paginas_por_segmento):
                inicio = i
                fin = min(i + paginas_por_segmento - 1, self.total_paginas - 1)
                self.rangos.append((inicio, fin))

        # No mostrar vista previa final (eliminada según solicitud)
        if not self.ruta:
            QMessageBox.warning(self, "Error", "Seleccione un PDF desde el árbol antes de dividir.")
            return

        # Realizar la división
        self.accept()

    def update_previews_for_all_ranges(self):
        if not self.ruta:
            return
        for i, (container, (from_spin, to_spin)) in enumerate(zip(self.rango_widgets, self.spin_boxes)):
            preview_scroll = container.findChild(QScrollArea)
            if preview_scroll:
                preview_content = preview_scroll.widget()
                if preview_content:
                    self.update_preview(from_spin, to_spin, preview_content)

    def get_rangos(self):
        return self.rangos

    def resizeEvent(self, event):
        # Ajustar el tamaño de las miniaturas del PDF completo
        if self.ruta:
            max_width_pdf = int(self.width() * 0.4)
            max_width_pdf = max(500, max_width_pdf)
            for i in range(self.pdf_layout.count()):
                widget = self.pdf_layout.itemAt(i).widget()
                if widget and isinstance(widget, QLabel) and widget.pixmap():
                    pixmap = widget.pixmap()
                    scaled_pixmap = pixmap.scaled(max_width_pdf, max_width_pdf, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                    widget.setPixmap(scaled_pixmap)

        # Ajustar el tamaño de las miniaturas de los rangos
        base_size = 180
        scale_factor = 1 + (self.width() - 800) / 800 * 0.2
        scale_factor = max(1, min(scale_factor, 1.2))
        new_size = int(base_size * scale_factor)

        for container, (from_spin, to_spin) in zip(self.rango_widgets, self.spin_boxes):
            preview_scroll = container.findChild(QScrollArea)
            if preview_scroll:
                preview_content = preview_scroll.widget()
                if preview_content:
                    inicio = from_spin.value() - 1
                    fin = to_spin.value() - 1
                    if inicio <= fin and fin < self.total_paginas:
                        for i in reversed(range(preview_content.layout().count())):
                            widget = preview_content.layout().itemAt(i).widget()
                            if widget:
                                widget.deleteLater()
                        for pagina in range(inicio, fin + 1):
                            pix = self.pdf.load_page(pagina).get_pixmap(matrix=fitz.Matrix(0.5, 0.5))
                            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                            pixmap = QPixmap.fromImage(img).scaled(new_size, new_size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                            label = QLabel()
                            label.setPixmap(pixmap)
                            label.setAlignment(Qt.AlignCenter)
                            preview_content.layout().addWidget(label)

        super().resizeEvent(event)

    def closeEvent(self, event):
        if hasattr(self, 'pdf'):
            self.pdf.close()
        event.accept()


class PDFToolsDialog(QDialog):

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Herramientas PDF")
        self.setGeometry(200, 200, 1200, 600)
        self.setWindowFlags(self.windowFlags() | Qt.WindowMinMaxButtonsHint)
        self.parent = parent
        self.current_directory = None
        self.clipboard = None
        self.ultimo_item_clicado = None
        self.preview_label = QLabel("Selecciona un archivo PDF para ver su vista previa")
        self.preview_label.setAlignment(Qt.AlignCenter)

        self.main_layout = QVBoxLayout()

        # Layout para el directorio (similar al validador)
        self.layout_directorio = QHBoxLayout()
        self.label_directorio = QLabel("Directorio Seleccionado:")
        self.lineEdit_directorio = QLineEdit()
        self.lineEdit_directorio.setReadOnly(True)
        self.boton_seleccionar_directorio = QPushButton("Seleccionar...")
        self.boton_seleccionar_directorio.setIcon(QIcon(":/icons/folder.png"))  # Asegúrate de que el ícono esté disponible
        self.boton_seleccionar_directorio.clicked.connect(self.cargar_directorio_manualmente)
        self.layout_directorio.addWidget(self.label_directorio)
        self.layout_directorio.addWidget(self.lineEdit_directorio)
        self.layout_directorio.addWidget(self.boton_seleccionar_directorio)
        self.main_layout.addLayout(self.layout_directorio)

        # Inicializar directorio y log
        if self.parent and hasattr(self.parent, 'directorio') and self.parent.directorio:
            self.current_directory = self.parent.directorio
            self.lineEdit_directorio.setText(self.current_directory)
            self.log_text = QTextEdit()
            self.log_text.setReadOnly(True)
            self.log_text.append(f"Usando directorio del validador: {self.current_directory}")
            self.cargar_directorio(self.current_directory)
        else:
            self.current_directory = None
            self.lineEdit_directorio.setText("No se ha seleccionado un directorio")
            self.log_text = QTextEdit()
            self.log_text.setReadOnly(True)
            self.log_text.append("No se encontró directorio del validador, selecciona uno manualmente")

        self.splitter = QSplitter(Qt.Horizontal)
        self.tree_container = QWidget()
        self.tree_layout = QVBoxLayout(self.tree_container)
        self.label_tree = QLabel("Directorios y Archivos PDF")
        self.label_tree.setFixedHeight(20)

        self.tab_combo = QComboBox()
        self.tab_combo.setMaximumWidth(200)
        self.tab_combo.currentIndexChanged.connect(self.on_tab_combo_changed)
        self.tree_layout.addWidget(QLabel("Pestaña Activa:"))
        self.tree_layout.addWidget(self.tab_combo)

        self.tree_widget = QTreeWidget()
        self.tree_widget.setHeaderHidden(True)
        self.tree_widget.setSelectionMode(QTreeWidget.ExtendedSelection)
        self.tree_widget.setDragEnabled(True)
        self.tree_widget.itemClicked.connect(self.on_item_clicked)
        self.tree_widget.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree_widget.customContextMenuRequested.connect(self.show_tree_context_menu)
        self.tree_layout.addWidget(self.label_tree)
        self.tree_layout.addWidget(self.tree_widget)
        self.splitter.addWidget(self.tree_container)

        self.work_area_container = QWidget()
        self.work_area_layout = QVBoxLayout(self.work_area_container)
        self.label_work_area = QLabel("Área de Trabajo")
        self.label_work_area.setFixedHeight(20)
        self.work_area = QListWidget()
        self.work_area.setAcceptDrops(True)
        self.work_area.setDragEnabled(True)
        self.work_area.setDropIndicatorShown(True)
        self.work_area.setIconSize(QSize(100, 100))
        self.work_area.setViewMode(QListWidget.IconMode)
        self.work_area.setMovement(QListWidget.Snap)
        self.work_area.setDragDropMode(QListWidget.InternalMove)
        self.work_area.setDefaultDropAction(Qt.MoveAction)
        self.work_area.setResizeMode(QListWidget.Adjust)
        self.work_area.setSelectionMode(QListWidget.SingleSelection)
        self.work_area.setGridSize(QSize(160, 160))
        self.work_area.setSpacing(20)
        self.work_area.setFlow(QListWidget.TopToBottom)
        self.work_area.setMinimumSize(400, 400)
        self.work_area.dragEnterEvent = self.work_area_drag_enter_event
        self.work_area.dragMoveEvent = self.work_area_drag_move_event
        self.work_area.dropEvent = self.work_area_drop_event
        self.work_area.setContextMenuPolicy(Qt.CustomContextMenu)
        self.work_area.customContextMenuRequested.connect(self.show_work_area_context_menu)
        self.work_area.itemClicked.connect(self.on_item_clicked)
        self.work_area_layout.addWidget(self.label_work_area)
        self.work_area_layout.addWidget(self.work_area)
        self.splitter.addWidget(self.work_area_container)

        self.preview_log_container = QWidget()
        self.preview_log_layout = QVBoxLayout(self.preview_log_container)
        self.preview_log_splitter = QSplitter(Qt.Vertical)
        self.preview_container = QWidget()
        self.preview_layout = QVBoxLayout(self.preview_container)
        self.label_preview = QLabel("Vista Previa")
        self.label_preview.setFixedHeight(20)
        self.preview_scroll = QScrollArea()
        self.preview_scroll.setWidgetResizable(True)
        self.preview_content = QWidget()
        self.preview_content_layout = QVBoxLayout(self.preview_content)
        self.preview_content_layout.addWidget(self.preview_label)
        self.preview_scroll.setWidget(self.preview_content)
        self.preview_layout.addWidget(self.label_preview)
        self.preview_layout.addWidget(self.preview_scroll)
        self.preview_log_splitter.addWidget(self.preview_container)

        self.log_container = QWidget()
        self.log_layout = QVBoxLayout(self.log_container)
        self.label_log = QLabel("Log")
        self.label_log.setFixedHeight(20)
        self.log_text.setMaximumHeight(100)
        self.log_layout.addWidget(self.label_log)
        self.log_layout.addWidget(self.log_text)
        self.preview_log_splitter.addWidget(self.log_container)

        self.preview_log_splitter.setSizes([400, 100])
        self.preview_log_layout.addWidget(self.preview_log_splitter)
        self.splitter.addWidget(self.preview_log_container)

        self.splitter.setSizes([400, 300, 500])
        self.main_layout.addWidget(self.splitter)

        self.tools_layout = QHBoxLayout()
        self.btn_unir = QPushButton("Unir PDFs")
        self.btn_dividir = QPushButton("Dividir PDF")
        self.btn_comprimir = QPushButton("Comprimir PDF")
        self.btn_rotar = QPushButton("Rotar y Ordenar")
        self.btn_unir_masivo = QPushButton("Unir Masivo")

        self.btn_unir.clicked.connect(self.unir_pdfs)
        self.btn_dividir.clicked.connect(self.dividir_pdf)
        self.btn_comprimir.clicked.connect(self.comprimir_pdf)
        self.btn_rotar.clicked.connect(self.rotar_pdf)
        self.btn_unir_masivo.clicked.connect(self.mostrar_menu_unir_masivo)

        self.tools_layout.addWidget(self.btn_unir)
        self.tools_layout.addWidget(self.btn_dividir)
        self.tools_layout.addWidget(self.btn_comprimir)
        self.tools_layout.addWidget(self.btn_rotar)
        self.tools_layout.addWidget(self.btn_unir_masivo)
        self.main_layout.addLayout(self.tools_layout)

        self.setLayout(self.main_layout)
        self.installEventFilter(self)
        self.log_text.append("Código actualizado ejecutado (versión con drag/drop corregido v6)")

        if self.parent and hasattr(self.parent, 'tabs'):
            self.parent.tabs.currentChanged.connect(self.update_tab_combo)
            self.update_tab_combo()
            self.log_text.append("Conectada señal de cambio de pestaña para refrescar validaciones y combo")

    def eventFilter(self, obj, event):
        if event.type() == QEvent.MouseButtonPress:
            global_pos = event.globalPos()
            local_pos = self.work_area.mapFromGlobal(global_pos)
            self.log_text.append(f"Clic detectado en posición global: {global_pos}, local en work_area: {local_pos}")
            if obj == self and not self.work_area.rect().contains(local_pos):
                self.work_area.clearSelection()
                self.log_text.append("Selección despejada por clic fuera del área de trabajo")
                self.mostrar_vista_previa_seleccionados(None)  # Llamada corregida
        return super().eventFilter(obj, event)

    def work_area_drag_enter_event(self, event):
        self.log_text.append("Drag enter detectado en área de trabajo")
        if event.source() == self.work_area or event.mimeData().hasUrls() or self.tree_widget.selectedItems():
            event.acceptProposedAction()
            self.log_text.append("Evento de drag enter aceptado")
        else:
            event.ignore()
            self.log_text.append("Evento de drag enter ignorado")

    def work_area_drag_move_event(self, event):
        self.log_text.append("Drag move detectado en área de trabajo")
        if event.source() == self.work_area or event.mimeData().hasUrls() or self.tree_widget.selectedItems():
            event.acceptProposedAction()
            self.log_text.append("Evento de drag move aceptado")
        else:
            event.ignore()
            self.log_text.append("Evento de drag move ignorado")

    def work_area_drop_event(self, event):
        mime_data = event.mimeData()
        self.log_text.append("Drop detectado en área de trabajo")
        
        # Log del estado inicial del área de trabajo
        self.log_text.append(f"Estado inicial: {self.work_area.count()} ítems")

        # Si el arrastre viene del propio work_area (movimiento interno)
        if event.source() == self.work_area:
            selected_items = self.work_area.selectedItems()
            if not selected_items:
                event.ignore()
                self.log_text.append("No hay ítems seleccionados para mover")
                return
            item_to_move = selected_items[0]  # Tomamos el primer ítem seleccionado
            
            # Guardar datos del ítem que se mueve
            ruta_move = item_to_move.data(Qt.UserRole)
            icono_move = item_to_move.icon()
            texto_base_move = item_to_move.text().split(' [')[0]  # Extraer texto sin posición
            
            # Determinar la posición actual y donde se soltó
            current_row = self.work_area.row(item_to_move)
            drop_pos = self.work_area.indexAt(event.pos())
            if not drop_pos.isValid():
                drop_row = self.work_area.count() - 1  # Mover al final si se suelta fuera
            else:
                drop_row = drop_pos.row()
            
            # Asegurar que drop_row esté dentro del rango válido
            drop_row = max(0, min(drop_row, self.work_area.count() - 1))
            
            self.log_text.append(f"Intentando mover ítem de {current_row} a {drop_row}")
            
            if drop_row != current_row:
                # Crear una lista de ítems actuales
                items = []
                for i in range(self.work_area.count()):
                    item = self.work_area.item(i)
                    items.append({
                        'ruta': item.data(Qt.UserRole),
                        'icono': item.icon(),
                        'texto_base': item.text().split(' [')[0]
                    })
                
                # Eliminar el ítem de la posición actual
                items.pop(current_row)
                
                # Insertar el ítem en la nueva posición
                items.insert(drop_row, {
                    'ruta': ruta_move,
                    'icono': icono_move,
                    'texto_base': texto_base_move
                })
                
                # Reconstruir el área de trabajo con el nuevo orden
                self.work_area.clear()
                for i, item_data in enumerate(items):
                    new_item = QListWidgetItem()
                    new_item.setIcon(item_data['icono'])
                    new_item.setText(f"{item_data['texto_base']} [{i}]")
                    new_item.setTextAlignment(Qt.AlignCenter)
                    new_item.setData(Qt.UserRole, item_data['ruta'])
                    self.work_area.addItem(new_item)
                    self.log_text.append(f"Ítem insertado en posición {i}: {item_data['texto_base']}")
            
            event.acceptProposedAction()
            self.work_area.update()
            self.log_text.append("Movimiento interno en área de trabajo completado")
            return
        
        # Manejar arrastrar desde QTreeWidget
        items = self.tree_widget.selectedItems()
        if items:
            self.log_text.append(f"Ítems seleccionados en árbol: {len(items)}")
            for item in items:
                ruta = item.data(0, Qt.UserRole)
                self.log_text.append(f"Arrastrado desde árbol: {ruta}")
                if os.path.isfile(ruta):
                    extension = os.path.splitext(ruta)[1].lower()
                    drop_item = QListWidgetItem()
                    
                    if extension == '.pdf':
                        try:
                            pdf = fitz.open(ruta)
                            pix = pdf[0].get_pixmap(matrix=fitz.Matrix(1, 1))
                            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                            if img.isNull():
                                self.log_text.append(f"Error: Imagen nula para {ruta}")
                                drop_item = QListWidgetItem(os.path.basename(ruta))
                            else:
                                pixmap = QPixmap.fromImage(img).scaled(100, 100, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                                drop_item.setIcon(QIcon(pixmap))
                                drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                                drop_item.setTextAlignment(Qt.AlignCenter)
                                self.log_text.append(f"Añadido con miniatura: {ruta}")
                            pdf.close()
                        except Exception as e:
                            self.log_text.append(f"Error al procesar {ruta}: {str(e)}")
                            drop_item = QListWidgetItem(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                    
                    elif extension == '.docx':
                        drop_item.setIcon(QIcon.fromTheme("x-office-document", QIcon(":/icons/word_icon.png")))
                        drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                        drop_item.setTextAlignment(Qt.AlignCenter)
                        self.log_text.append(f"Añadido Word sin miniatura: {ruta}")
                    
                    elif extension == '.xlsx':
                        drop_item.setIcon(QIcon.fromTheme("x-office-spreadsheet", QIcon(":/icons/excel_icon.png")))
                        drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                        drop_item.setTextAlignment(Qt.AlignCenter)
                        self.log_text.append(f"Añadido Excel sin miniatura: {ruta}")
                    
                    else:
                        self.log_text.append(f"Formato no soportado: {ruta}")
                        continue
                    
                    drop_item.setData(Qt.UserRole, ruta)
                    self.work_area.addItem(drop_item)
                    self.work_area.update()
        
        elif mime_data.hasUrls():
            self.log_text.append("Arrastrado desde fuera detectado")
            for url in mime_data.urls():
                ruta = url.toLocalFile()
                self.log_text.append(f"Arrastrado desde fuera: {ruta}")
                if os.path.isfile(ruta):
                    extension = os.path.splitext(ruta)[1].lower()
                    drop_item = QListWidgetItem()
                    
                    if extension == '.pdf':
                        try:
                            pdf = fitz.open(ruta)
                            pix = pdf[0].get_pixmap(matrix=fitz.Matrix(1, 1))
                            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                            if img.isNull():
                                self.log_text.append(f"Error: Imagen nula para {ruta}")
                                drop_item = QListWidgetItem(os.path.basename(ruta))
                            else:
                                pixmap = QPixmap.fromImage(img).scaled(100, 100, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                                drop_item.setIcon(QIcon(pixmap))
                                drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                                drop_item.setTextAlignment(Qt.AlignCenter)
                                self.log_text.append(f"Añadido con miniatura: {ruta}")
                            pdf.close()
                        except Exception as e:
                            self.log_text.append(f"Error al procesar {ruta}: {str(e)}")
                            drop_item = QListWidgetItem(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                    
                    elif extension == '.docx':
                        drop_item.setIcon(QIcon.fromTheme("x-office-document", QIcon(":/icons/word_icon.png")))
                        drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                        drop_item.setTextAlignment(Qt.AlignCenter)
                        self.log_text.append(f"Añadido Word sin miniatura: {ruta}")
                    
                    elif extension == '.xlsx':
                        drop_item.setIcon(QIcon.fromTheme("x-office-spreadsheet", QIcon(":/icons/excel_icon.png")))
                        drop_item.setText(f"{os.path.basename(ruta)} [{self.work_area.count()}]")
                        drop_item.setTextAlignment(Qt.AlignCenter)
                        self.log_text.append(f"Añadido Excel sin miniatura: {ruta}")
                    
                    else:
                        self.log_text.append(f"Formato no soportado: {ruta}")
                        continue
                    
                    drop_item.setData(Qt.UserRole, ruta)
                    self.work_area.addItem(drop_item)
                    self.work_area.update()
        
        event.acceptProposedAction()
        self.log_text.append("Evento de drop aceptado")

    def cargar_directorio_manualmente(self):
        directorio = QFileDialog.getExistingDirectory(self, "Seleccionar Directorio")
        if directorio:
            self.current_directory = directorio
            self.lineEdit_directorio.setText(directorio)
            self.cargar_directorio(directorio)
            self.log_text.append(f"Directorio seleccionado manualmente: {directorio}")

    def cargar_directorio(self, directorio):
        expanded_dirs = self.get_expanded_directories()
        self.tree_widget.clear()
        self.work_area.clear()
        self.log_text.append(f"Cargando directorio: {directorio}")
        self.poblar_arbol(directorio)
        self.restore_expanded_directories(expanded_dirs)
        self.current_directory = directorio

    def get_expanded_directories(self):
        """Obtener las rutas de los directorios expandidos en el árbol."""
        expanded_dirs = []

        def collect_expanded(item):
            if item.isExpanded() and os.path.isdir(item.data(0, Qt.UserRole)):
                expanded_dirs.append(item.data(0, Qt.UserRole))
            for i in range(item.childCount()):
                collect_expanded(item.child(i))

        for i in range(self.tree_widget.topLevelItemCount()):
            collect_expanded(self.tree_widget.topLevelItem(i))
        self.log_text.append(f"Directorios expandidos guardados: {expanded_dirs}")
        return expanded_dirs

    def restore_expanded_directories(self, expanded_dirs):
        """Restaurar los directorios expandidos en el árbol."""
        def expand_item(item):
            ruta = item.data(0, Qt.UserRole)
            if ruta in expanded_dirs:
                item.setExpanded(True)
                self.log_text.append(f"Restaurando expansión: {ruta}")
            for i in range(item.childCount()):
                expand_item(item.child(i))

        for i in range(self.tree_widget.topLevelItemCount()):
            expand_item(self.tree_widget.topLevelItem(i))

    def update_tab_combo(self):
        """Actualiza el QComboBox con las pestañas disponibles y selecciona la activa."""
        if not (self.parent and hasattr(self.parent, 'tabs')):
            self.log_text.append("No se pudo actualizar combo de pestañas: tabs no disponible")
            return
        self.tab_combo.blockSignals(True)
        self.tab_combo.clear()
        for i in range(self.parent.tabs.count()):
            self.tab_combo.addItem(self.parent.tabs.tabText(i))
        current_index = self.parent.tabs.currentIndex()
        if current_index >= 0:
            self.tab_combo.setCurrentIndex(current_index)
        self.tab_combo.blockSignals(False)
        self.refresh_tree_with_validations()
        self.log_text.append(f"Combo de pestañas actualizado, pestaña activa: {self.tab_combo.currentText()}")

    def on_tab_combo_changed(self, index):
        """Maneja el cambio de pestaña desde el QComboBox."""
        if self.parent and hasattr(self.parent, 'tabs') and index >= 0:
            self.parent.tabs.setCurrentIndex(index)
            self.log_text.append(f"Pestaña cambiada desde combo a: {self.tab_combo.currentText()}")
            self.refresh_tree_with_validations()

    def on_item_clicked(self, item):
        """Almacena el último ítem clicado, deselecciona ítems en el widget opuesto y muestra la vista previa."""
        self.ultimo_item_clicado = item
        ruta = item.data(0, Qt.UserRole) if isinstance(item, QTreeWidgetItem) else item.data(Qt.UserRole)

        # Deseleccionar ítems en el widget opuesto solo si hay ítems seleccionados
        if isinstance(item, QTreeWidgetItem) and self.work_area.selectedItems():
            self.work_area.blockSignals(True)
            self.work_area.clearSelection()
            self.work_area.blockSignals(False)
            self.log_text.append("Deseleccionados ítems del área de trabajo")
        elif isinstance(item, QListWidgetItem) and self.tree_widget.selectedItems():
            self.tree_widget.blockSignals(True)
            self.tree_widget.clearSelection()
            self.tree_widget.blockSignals(False)
            self.log_text.append("Deseleccionados ítems del árbol")

        # Mostrar la vista previa inmediatamente
        self.mostrar_vista_previa_seleccionados(ruta)

    def poblar_arbol(self, directorio, parent=None):
        if parent is None:
            parent = self.tree_widget.invisibleRootItem()
        items = []
        validaciones = []
        pestaña_activa = ""
        nit = "900959048"  # Valor por defecto si Nit no está definido
        if self.parent and hasattr(self.parent, 'validaciones_por_pestana') and hasattr(self.parent, 'tabs'):
            pestaña_activa = self.parent.tabs.tabText(self.parent.tabs.currentIndex())
            validaciones = self.parent.validaciones_por_pestana.get(pestaña_activa, [])
            nit = getattr(self.parent, 'Nit', '900959048_').rstrip('_')
            codigos = [val['codigo'] for val in validaciones if 'codigo' in val]
            self.log_text.append(f"Códigos de validación para pestaña {pestaña_activa}: {codigos}")
        else:
            self.log_text.append("No se pudo acceder a las validaciones del padre")

        for nombre in sorted(os.listdir(directorio)):
            ruta = os.path.join(directorio, nombre)
            item = QTreeWidgetItem([nombre])
            item.setData(0, Qt.UserRole, ruta)
            if os.path.isdir(ruta):
                item.setChildIndicatorPolicy(QTreeWidgetItem.ShowIndicator)
                self.poblar_arbol(ruta, item)
            elif nombre.lower().endswith('.pdf'):
                item.setIcon(0, QIcon(":/icons/pdf.png"))
                subdirectorio = os.path.basename(os.path.dirname(ruta))
                nombre_base = os.path.splitext(nombre)[0]
                nombre_archivo_valido = False

                if pestaña_activa.upper() == "ASMED SALUD":
                    # Caso especial para ASMED SALUD
                    if nombre_base == subdirectorio:
                        nombre_archivo_valido = True
                        self.log_text.append(f"Archivo {nombre} validado correctamente para ASMED SALUD (NUMERO DE FACTURA, verde)")
                    else:
                        # Validación estándar para ASMED SALUD
                        for marcacion in validaciones:
                            if 'codigo' in marcacion and nombre_base.startswith(marcacion['codigo']):
                                resto_del_nombre = nombre_base[len(marcacion['codigo']):]
                                if resto_del_nombre.startswith(nit):
                                    nombre_archivo_valido = True
                                    self.log_text.append(f"Archivo {nombre} validado correctamente para ASMED SALUD (código {marcacion['codigo']}, verde)")
                                    break
                else:
                    # Validación estándar para otras pestañas
                    for marcacion in validaciones:
                        if 'codigo' in marcacion and nombre_base.startswith(marcacion['codigo']):
                            resto_del_nombre = nombre_base[len(marcacion['codigo']):]
                            if resto_del_nombre.startswith(nit) and subdirectorio in nombre_base:
                                nombre_archivo_valido = True
                                self.log_text.append(f"Archivo {nombre} validado correctamente para {pestaña_activa} (código {marcacion['codigo']}, verde)")
                                break

                if nombre_archivo_valido:
                    item.setForeground(0, QBrush(QColor('green')))
                else:
                    item.setForeground(0, QBrush(QColor('red')))
                    self.log_text.append(f"Archivo {nombre} con validación incorrecta para {pestaña_activa} (rojo)")
            items.append(item)
        for item in items:
            parent.addChild(item)

    def refresh_tree_with_validations(self):
        """Refrescar el árbol manteniendo nodos expandidos al cambiar de pestaña."""
        if hasattr(self, 'current_directory') and self.current_directory:
            self.log_text.append(f"Refrescando árbol por cambio de pestaña: {self.current_directory}")
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)
        else:
            self.log_text.append("No se pudo refrescar árbol: current_directory no definido")

    def mostrar_vista_previa_seleccionados(self, ruta):
        """Muestra la vista previa de todas las páginas de un archivo PDF dado su ruta."""
        # Limpiar el contenido previo
        for i in reversed(range(self.preview_content_layout.count())):
            widget = self.preview_content_layout.itemAt(i).widget()
            if widget:
                widget.deleteLater()
        
        if not ruta or not ruta.lower().endswith('.pdf'):
            self.preview_label = QLabel("Selecciona un archivo PDF para ver su vista previa")
            self.preview_label.setAlignment(Qt.AlignCenter)
            self.preview_content_layout.addWidget(self.preview_label)
            self.log_text.append(f"No se puede generar vista previa: {ruta or 'sin ruta'} no es un PDF")
            return

        try:
            pdf = fitz.open(ruta)
            total_paginas = pdf.page_count
            max_width = 500  # Ancho máximo para las miniaturas

            for pagina in range(total_paginas):
                # Crear un QLabel para el número de página
                label_numero = QLabel(f"Página {pagina + 1}")
                label_numero.setAlignment(Qt.AlignCenter)
                self.preview_content_layout.addWidget(label_numero)

                # Generar miniatura de la página
                pix = pdf.load_page(pagina).get_pixmap(matrix=fitz.Matrix(1, 1))  # Resolución baja para rendimiento
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                pixmap = QPixmap.fromImage(img).scaled(max_width, max_width, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                label = QLabel()
                label.setPixmap(pixmap)
                label.setAlignment(Qt.AlignCenter)
                self.preview_content_layout.addWidget(label)
                self.log_text.append(f"Vista previa generada para página {pagina + 1} de {ruta}")

            pdf.close()
            self.log_text.append(f"Vista previa completa generada para {ruta} ({total_paginas} páginas)")
        except Exception as e:
            self.preview_label = QLabel("Error al generar vista previa")
            self.preview_label.setAlignment(Qt.AlignCenter)
            self.preview_content_layout.addWidget(self.preview_label)
            self.log_text.append(f"Error al generar vista previa para {ruta}: {str(e)}")

    def show_work_area_context_menu(self, position):
        self.log_text.append("Solicitud de menú contextual en área de trabajo")
        items = self.work_area.selectedItems()
        num_seleccionados = len(items)
        self.log_text.append(f"Ítems seleccionados: {num_seleccionados}")
        menu = QMenu(self)
        remove_action = menu.addAction("Quitar del área de trabajo")
        select_all_action = menu.addAction("Seleccionar Todos")
        deselect_all_action = menu.addAction("Desseleccionar Todos")
        move_up_action = menu.addAction("Subir")
        move_down_action = menu.addAction("Bajar")
        unir_action = menu.addAction("Unir PDFs")
        unir_action.setEnabled(num_seleccionados > 1)
        dividir_menu = menu.addMenu("Dividir PDF")
        comprimir_action = menu.addAction("Comprimir PDF")
        rotar_action = menu.addAction("Rotar y Ordenar")
        dividir_menu.setEnabled(num_seleccionados == 1)
        comprimir_action.setEnabled(num_seleccionados == 1)
        rotar_action.setEnabled(num_seleccionados == 1)
        move_up_action.setEnabled(num_seleccionados == 1 and self.work_area.row(items[0]) > 0 if items else False)
        move_down_action.setEnabled(num_seleccionados == 1 and self.work_area.row(items[0]) < self.work_area.count() - 1 if items else False)
        if num_seleccionados == 1:
            self.log_text.append("Un ítem seleccionado, añadiendo opciones de división")
            rangos_personalizados_action = dividir_menu.addAction("Rangos Personalizados")
            rangos_fijos_action = dividir_menu.addAction("Rangos Fijos")
            rangos_personalizados_action.triggered.connect(self.dividir_rangos_personalizados)
            rangos_fijos_action.triggered.connect(self.dividir_rangos_fijos)
        else:
            self.log_text.append("Más de un ítem seleccionado o ninguno, submenú 'Dividir PDF' deshabilitado")
        unir_action.triggered.connect(self.unir_pdfs)
        comprimir_action.triggered.connect(self.comprimir_pdf)
        rotar_action.triggered.connect(self.rotar_pdf)
        move_up_action.triggered.connect(self.move_item_up)
        move_down_action.triggered.connect(self.move_item_down)
        action = menu.exec_(self.work_area.viewport().mapToGlobal(position))
        if action == remove_action:
            for item in items:
                self.work_area.takeItem(self.work_area.row(item))
            self.log_text.append(f"Quitados {len(items)} ítems del área de trabajo")
        elif action == select_all_action:
            self.work_area.selectAll()
            self.log_text.append(f"Seleccionados todos los ítems: {self.work_area.count()}")
            self.mostrar_vista_previa_seleccionados(None)
        elif action == deselect_all_action:
            self.work_area.clearSelection()
            self.log_text.append("Desseleccionados todos los ítems")
            self.mostrar_vista_previa_seleccionados(None)

    def dividir_rangos_personalizados(self):
        seleccionados = self.work_area.selectedItems()
        if len(seleccionados) != 1:
            QMessageBox.warning(self, "Error", "Selecciona exactamente un PDF en el área de trabajo")
            return
        ruta = seleccionados[0].data(Qt.UserRole)
        dialog = SplitPDFDialog(self, ruta, modo="personalizado")
        if dialog.exec_() != QDialog.Accepted:
            return
        rangos = dialog.get_rangos()
        if not rangos:
            QMessageBox.warning(self, "Error", "No se definieron rangos para la división")
            return
        self.dividir_pdf_con_rangos(ruta, rangos)

    def dividir_rangos_fijos(self):
        seleccionados = self.work_area.selectedItems()
        if len(seleccionados) != 1:
            QMessageBox.warning(self, "Error", "Selecciona exactamente un PDF en el área de trabajo")
            return
        ruta = seleccionados[0].data(Qt.UserRole)
        dialog = SplitPDFDialog(self, ruta, modo="fijo")
        if dialog.exec_() != QDialog.Accepted:
            return
        rangos = dialog.get_rangos()
        if not rangos:
            QMessageBox.warning(self, "Error", "No se definieron rangos para la división")
            return
        self.dividir_pdf_con_rangos(ruta, rangos)

    def mostrar_vista_previa_division(self, ruta, rangos):
        pdf = fitz.open(ruta)
        dialog = QDialog(self)
        dialog.setWindowTitle("Vista Previa de División")
        layout = QVBoxLayout()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        content = QWidget()
        content_layout = QVBoxLayout(content)
        max_width = 200
        for inicio, fin in rangos:
            label_rango = QLabel(f"Rango {inicio+1}-{fin+1} (Páginas {inicio+1} a {fin+1})")
            content_layout.addWidget(label_rango)
            pix = pdf.load_page(inicio).get_pixmap(matrix=fitz.Matrix(1, 1))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            pixmap = QPixmap.fromImage(img).scaled(max_width, max_width, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            label = QLabel()
            label.setPixmap(pixmap)
            label.setAlignment(Qt.AlignCenter)
            content_layout.addWidget(label)
            self.log_text.append(f"Vista previa generada para rango {inicio+1}-{fin+1}")
        scroll.setWidget(content)
        layout.addWidget(scroll)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel | QDialogButtonBox.Reset)
        buttons.button(QDialogButtonBox.Reset).setText("Atrás")
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        buttons.button(QDialogButtonBox.Reset).clicked.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.setLayout(layout)
        dialog.resize(300, 400)
        result = dialog.exec_() == QDialog.Accepted
        pdf.close()
        return result

    def mostrar_vista_previa_compresion(self, ruta_comprimida, nivel):
        pdf = fitz.open(ruta_comprimida)
        dialog = QDialog(self)
        dialog.setWindowTitle(f"Vista Previa de PDF Comprimido - {nivel}")
        layout = QVBoxLayout()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        content = QWidget()
        content_layout = QVBoxLayout(content)
        max_width = 200
        for pagina in range(pdf.page_count):
            label_numero = QLabel(f"Página {pagina + 1}")
            label_numero.setAlignment(Qt.AlignCenter)
            content_layout.addWidget(label_numero)
            pix = pdf.load_page(pagina).get_pixmap(matrix=fitz.Matrix(1, 1))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            pixmap = QPixmap.fromImage(img).scaled(max_width, max_width, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            label = QLabel()
            label.setPixmap(pixmap)
            label.setAlignment(Qt.AlignCenter)
            content_layout.addWidget(label)
            self.log_text.append(f"Vista previa generada para página {pagina + 1} del PDF comprimido ({nivel})")
        scroll.setWidget(content)
        layout.addWidget(scroll)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.setLayout(layout)
        dialog.resize(300, 400)
        result = dialog.exec_() == QDialog.Accepted
        pdf.close()
        return result

    def move_item_up(self):
        selected_items = self.work_area.selectedItems()
        if len(selected_items) != 1:
            return
        item = selected_items[0]
        current_row = self.work_area.row(item)
        if current_row > 0:
            ruta = item.data(Qt.UserRole)
            icono = item.icon()
            texto_base = item.text().split(' [')[0]
            self.work_area.takeItem(current_row)
            new_item = QListWidgetItem()
            new_item.setIcon(icono)
            new_item.setText(f"{texto_base} [{current_row - 1}]")
            new_item.setTextAlignment(Qt.AlignCenter)
            new_item.setData(Qt.UserRole, ruta)
            self.work_area.insertItem(current_row - 1, new_item)
            self.work_area.setCurrentItem(new_item)
            # Actualizar los índices de los ítems afectados
            for i in range(self.work_area.count()):
                it = self.work_area.item(i)
                texto_base_it = it.text().split(' [')[0]
                it.setText(f"{texto_base_it} [{i}]")
            self.log_text.append(f"Ítem movido de posición {current_row} a {current_row - 1}")

    def move_item_down(self):
        selected_items = self.work_area.selectedItems()
        if len(selected_items) != 1:
            return
        item = selected_items[0]
        current_row = self.work_area.row(item)
        if current_row < self.work_area.count() - 1:
            ruta = item.data(Qt.UserRole)
            icono = item.icon()
            texto_base = item.text().split(' [')[0]
            self.work_area.takeItem(current_row)
            new_item = QListWidgetItem()
            new_item.setIcon(icono)
            new_item.setText(f"{texto_base} [{current_row + 1}]")
            new_item.setTextAlignment(Qt.AlignCenter)
            new_item.setData(Qt.UserRole, ruta)
            self.work_area.insertItem(current_row + 1, new_item)
            self.work_area.setCurrentItem(new_item)
            # Actualizar los índices de los ítems afectados
            for i in range(self.work_area.count()):
                it = self.work_area.item(i)
                texto_base_it = it.text().split(' [')[0]
                it.setText(f"{texto_base_it} [{i}]")
            self.log_text.append(f"Ítem movido de posición {current_row} a {current_row + 1}")

    def mostrar_menu_unir_masivo(self):
        self.log_text.append("Botón 'Unir Masivo' presionado, mostrando menú")
        menu = QMenu(self)
        masivo_action = menu.addAction("Renombrar Masivo")
        personalizado_action = menu.addAction("Renombrar Personalizado")
        masivo_action.triggered.connect(lambda: self.unir_masivo("masivo"))
        personalizado_action.triggered.connect(lambda: self.unir_masivo("personalizado"))
        menu.exec_(self.btn_unir_masivo.mapToGlobal(self.btn_unir_masivo.rect().bottomLeft()))

    def dividir_pdf_con_rangos(self, ruta, rangos):
        try:
            pdf = fitz.open(ruta)
            subdirectorio = os.path.dirname(ruta)
            nombre_base = os.path.splitext(os.path.basename(ruta))[0]
            for inicio, fin in rangos:
                nuevo_pdf = fitz.open()
                nuevo_pdf.insert_pdf(pdf, from_page=inicio, to_page=fin)
                nombre_salida = f"{nombre_base}_{inicio+1}-{fin+1}.pdf"
                salida = os.path.join(subdirectorio, nombre_salida)
                nuevo_pdf.save(salida)
                nuevo_pdf.close()
                self.log_text.append(f"División guardada: {salida} (páginas {inicio+1} a {fin+1})")
            pdf.close()  # Cerrar el archivo original
            self.log_text.append(f"Archivo original cerrado: {ruta}")

            QMessageBox.information(self, "Éxito", f"PDF dividido en {len(rangos)} archivos en {subdirectorio}")

            if hasattr(self, 'current_directory'):
                expanded_dirs = self.get_expanded_directories()
                self.tree_widget.clear()
                self.poblar_arbol(self.current_directory)
                self.restore_expanded_directories(expanded_dirs)
        except Exception as e:
            QMessageBox.warning(self, "Error", f"Error al dividir el PDF: {str(e)}")
            self.log_text.append(f"Error al dividir {ruta}: {str(e)}")

    def unir_pdfs(self):
        seleccionados = [self.work_area.item(i).data(Qt.UserRole) for i in range(self.work_area.count())]
        if len(seleccionados) < 2:
            QMessageBox.warning(self, "Error", "Debes tener al menos 2 PDFs en el área de trabajo para unir")
            return
        self.log_text.append(f"Total de ítems a unir: {len(seleccionados)}")
        for i, ruta in enumerate(seleccionados):
            self.log_text.append(f"Ítem {i}: {ruta}")
        reply = QMessageBox.question(self, "Confirmar Unión", 
                                    f"¿Quieres unir {len(seleccionados)} PDFs?", 
                                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.No:
            return
        self.log_text.append(f"Uniendo {len(seleccionados)} PDFs")
        subdirectorio = os.path.dirname(seleccionados[0])
        nombre_directorio = os.path.basename(subdirectorio)
        validaciones = []
        if self.parent and hasattr(self.parent, 'validaciones_por_pestana') and hasattr(self.parent, 'tabs'):
            pestaña_activa = self.parent.tabs.tabText(self.parent.tabs.currentIndex())
            vals = self.parent.validaciones_por_pestana.get(pestaña_activa, [])
            for val in vals:
                if "codigo" in val:
                    nit = self.parent.Nit if hasattr(self.parent, 'Nit') else ''
                    nit = nit.rstrip('_')
                    validacion_base = f"{val['codigo']}{nit}"
                    validaciones.append(f"{validacion_base}_{nombre_directorio}")
        dialog = QDialog(self)
        dialog.setWindowTitle("Nombrar PDF Unido")
        layout = QVBoxLayout()
        label = QLabel("Selecciona una validación o escribe un nombre (directorio al final):")
        combo = QComboBox()
        combo.setEditable(True)
        validaciones_con_directorio = validaciones
        combo.addItems(validaciones_con_directorio)
        combo.addItem(f"unido_{nombre_directorio}")
        combo.setCurrentText(f"unido_{nombre_directorio}")
        layout.addWidget(label)
        layout.addWidget(combo)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.setLayout(layout)
        if dialog.exec_() != QDialog.Accepted:
            return
        nombre_base = combo.currentText()
        if not nombre_base.endswith('.pdf'):
            nombre_base += '.pdf'
        nombre = nombre_base
        contador = 1
        salida = os.path.join(subdirectorio, nombre)
        while os.path.exists(salida):
            nombre = f"{nombre_base.rsplit('.pdf', 1)[0]}_unido{'' if contador == 1 else contador}.pdf"
            salida = os.path.join(subdirectorio, nombre)
            contador += 1
        doc = fitz.open()
        for i, archivo in enumerate(seleccionados):
            try:
                self.log_text.append(f"Intentando añadir PDF {i}: {archivo}")
                pdf = fitz.open(archivo)
                page_count = pdf.page_count
                self.log_text.append(f"PDF {i} tiene {page_count} páginas")
                if page_count > 0:
                    doc.insert_pdf(pdf, from_page=0, to_page=page_count-1)
                    self.log_text.append(f"PDF {i} añadido con {page_count} páginas: {archivo}")
                else:
                    self.log_text.append(f"PDF {i} no tiene páginas válidas: {archivo}")
                pdf.close()
            except Exception as e:
                self.log_text.append(f"Error al añadir PDF {i} ({archivo}): {str(e)}")
        self.log_text.append(f"Total de páginas en el documento final: {doc.page_count}")
        doc.save(salida)
        doc.close()
        self.log_text.append(f"PDFs unidos en: {salida}")
        QMessageBox.information(self, "Éxito", f"PDFs unidos en {salida}")
        # Cambiado: QMessageBox personalizado con botones "Conservar" y "Eliminar"
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle("Eliminar Originales")
        msg_box.setText("¿Desea conservar los PDFs originales o eliminarlos?")
        conservar_button = msg_box.addButton("Conservar", QMessageBox.AcceptRole)
        eliminar_button = msg_box.addButton("Eliminar", QMessageBox.RejectRole)
        msg_box.exec_()
        if msg_box.clickedButton() == eliminar_button:
            for archivo in seleccionados:
                try:
                    os.remove(archivo)
                    self.log_text.append(f"Eliminado original: {archivo}")
                except Exception as e:
                    self.log_text.append(f"Error al eliminar {archivo}: {str(e)}")
        reply = QMessageBox.question(self, "Limpiar Área", 
                                    "¿Quieres limpiar el área de trabajo tras la unión?", 
                                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.Yes:
            self.work_area.clear()
            self.log_text.append("Área de trabajo limpiada")
        if hasattr(self, 'current_directory'):
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)

    def unir_masivo(self, modo):
        self.log_text.append(f"Iniciando unión masiva en modo: {modo}")
        seleccionados = self.tree_widget.selectedItems()
        self.log_text.append(f"Ítems seleccionados en el árbol: {len(seleccionados)}")
        if len(seleccionados) < 1:
            self.log_text.append("No hay ítems seleccionados, mostrando advertencia")
            QMessageBox.warning(self, "Error", "Selecciona al menos un archivo en el árbol para unir masivamente")
            return
        archivos_por_directorio = {}
        for item in seleccionados:
            ruta = item.data(0, Qt.UserRole)
            self.log_text.append(f"Procesando ítem: {ruta}")
            if os.path.isfile(ruta) and ruta.lower().endswith('.pdf'):
                directorio = os.path.dirname(ruta)
                if directorio not in archivos_por_directorio:
                    archivos_por_directorio[directorio] = []
                archivos_por_directorio[directorio].append(ruta)
                self.log_text.append(f"Añadido {ruta} al directorio {directorio}")
            else:
                self.log_text.append(f"Ignorando {ruta}: no es un PDF válido")
        if not archivos_por_directorio:
            self.log_text.append("No se encontraron PDFs válidos entre los ítems seleccionados")
            QMessageBox.warning(self, "Error", "No se encontraron PDFs válidos entre los ítems seleccionados")
            return
        self.log_text.append(f"Directorios encontrados: {len(archivos_por_directorio)}")
        validaciones = []
        if self.parent and hasattr(self.parent, 'validaciones_por_pestana') and hasattr(self.parent, 'tabs'):
            pestaña_activa = self.parent.tabs.tabText(self.parent.tabs.currentIndex())
            self.log_text.append(f"Pestaña activa: {pestaña_activa}")
            vals = self.parent.validaciones_por_pestana.get(pestaña_activa, [])
            nit = getattr(self.parent, 'Nit', '900959048_').rstrip('_')
            self.log_text.append(f"NIT usado: {nit}")
            for val in vals:
                if "codigo" in val:
                    validaciones.append(f"{val['codigo']}{nit}")
                    self.log_text.append(f"Validación añadida: {val['codigo']}{nit}")
        else:
            self.log_text.append("No se pudo acceder a las validaciones del padre")
        if not validaciones:
            validaciones.append("unido")
            self.log_text.append("No hay validaciones disponibles, usando 'unido' por defecto")
        if modo == "masivo":
            dialog = QDialog(self)
            dialog.setWindowTitle("Unir Masivo - Renombrar Masivo")
            layout = QVBoxLayout()
            label = QLabel("Selecciona una validación para todos los directorios:")
            combo = QComboBox()
            combo.setEditable(True)
            combo.addItems(validaciones)
            combo.setCurrentText(validaciones[0])
            layout.addWidget(label)
            layout.addWidget(combo)
            buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            buttons.accepted.connect(dialog.accept)
            buttons.rejected.connect(dialog.reject)
            layout.addWidget(buttons)
            dialog.setLayout(layout)
            self.log_text.append("Mostrando diálogo de renombrado masivo")
            if dialog.exec_() != QDialog.Accepted:
                self.log_text.append("Diálogo cancelado por el usuario")
                return
            prefijo_base = combo.currentText()
            if not prefijo_base:
                prefijo_base = "unido"
            self.log_text.append(f"Prefijo masivo seleccionado: {prefijo_base}")
            nombres_por_directorio = {directorio: prefijo_base for directorio in archivos_por_directorio.keys()}
        elif modo == "personalizado":
            dialog = UnirMasivoDialog(self, list(archivos_por_directorio.keys()), validaciones)
            self.log_text.append("Mostrando diálogo de renombrado personalizado")
            if dialog.exec_() != QDialog.Accepted:
                self.log_text.append("Diálogo cancelado por el usuario")
                return
            nombres_por_directorio = dialog.get_nombres()
            self.log_text.append("Nombres personalizados obtenidos del diálogo")
        total_unidos = 0
        archivos_a_eliminar = []
        for directorio, archivos in archivos_por_directorio.items():
            self.log_text.append(f"Procesando directorio: {directorio}")
            if len(archivos) < 1:
                self.log_text.append(f"Directorio {directorio} no tiene PDFs válidos para unir")
                continue
            nombre_directorio = os.path.basename(directorio)
            prefijo_base = nombres_por_directorio[directorio]
            if not prefijo_base:
                prefijo_base = "unido"
            nombre_base = f"{prefijo_base}_{nombre_directorio}"
            salida = os.path.join(directorio, f"{nombre_base}.pdf")
            contador = 1
            while os.path.exists(salida):
                salida = os.path.join(directorio, f"{nombre_base}_{contador}.pdf")
                contador += 1
            self.log_text.append(f"Nombre de salida: {salida}")
            doc = fitz.open()
            try:
                for archivo in archivos:
                    try:
                        pdf = fitz.open(archivo)
                        if pdf.page_count > 0:
                            doc.insert_pdf(pdf)
                            self.log_text.append(f"Añadido {archivo} con {pdf.page_count} páginas")
                        else:
                            self.log_text.append(f"Ignorado {archivo}: sin páginas válidas")
                        pdf.close()
                    except Exception as e:
                        self.log_text.append(f"Error al procesar {archivo}: {str(e)}")
                        continue
                if doc.page_count > 0:
                    page_count = doc.page_count
                    doc.save(salida)
                    doc.close()
                    total_unidos += 1
                    self.log_text.append(f"PDF unido guardado en {salida} con {page_count} páginas")
                    archivos_a_eliminar.extend(archivos)
                else:
                    doc.close()
                    self.log_text.append(f"No se guardó {salida}: sin páginas válidas")
            except Exception as e:
                self.log_text.append(f"Error al guardar PDF en {salida}: {str(e)}")
                doc.close()
        if total_unidos > 0 and archivos_a_eliminar:
            # Cambiado: QMessageBox personalizado con botones "Conservar" y "Eliminar"
            msg_box = QMessageBox(self)
            msg_box.setWindowTitle("Eliminar Originales")
            msg_box.setText(f"Se crearon {total_unidos} PDFs unidos. ¿Desea conservar los PDFs originales o eliminarlos?")
            conservar_button = msg_box.addButton("Conservar", QMessageBox.AcceptRole)
            eliminar_button = msg_box.addButton("Eliminar", QMessageBox.RejectRole)
            msg_box.exec_()
            if msg_box.clickedButton() == eliminar_button:
                for archivo in archivos_a_eliminar:
                    try:
                        os.remove(archivo)
                        self.log_text.append(f"Eliminado original: {archivo}")
                    except Exception as e:
                        self.log_text.append(f"Error al eliminar {archivo}: {str(e)}")
        if hasattr(self, 'current_directory'):
            self.log_text.append(f"Refrescando árbol desde {self.current_directory}")
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)
        else:
            self.log_text.append("No se pudo refrescar el árbol: current_directory no definido")
        self.log_text.append(f"Unión masiva completada: {total_unidos} PDFs creados")
        QMessageBox.information(self, "Éxito", f"Se crearon {total_unidos} PDFs unidos en sus respectivos directorios")

    def show_tree_context_menu(self, position):
        items = self.tree_widget.selectedItems()
        if not items:
            self.log_text.append("No hay ítems seleccionados para mostrar menú contextual del árbol")
            return
        menu = QMenu(self)
        copy_action = menu.addAction("Copiar")
        cut_action = menu.addAction("Cortar")
        paste_action = menu.addAction("Pegar")
        rename_action = menu.addAction("Renombrar")
        delete_action = menu.addAction("Eliminar")
        open_location_action = menu.addAction("Abrir Ubicación del Archivo")
        refresh_action = menu.addAction("Refrescar")
        
        rotar_ordenar_action = None
        if len(items) == 1:
            ruta = items[0].data(0, Qt.UserRole)
            print(f"[DEBUG] Ruta en menú contextual: {ruta}")
            self.log_text.append(f"Ruta en menú contextual: {ruta}")
            if os.path.isfile(ruta) and os.path.splitext(ruta)[1].lower() == '.pdf':
                rotar_ordenar_action = menu.addAction("Rotar y Ordenar")
        
        paste_action.setEnabled(self.clipboard is not None)
        rename_action.setEnabled(len(items) == 1)
        cut_action.setEnabled(len(items) == 1)
        open_location_action.setEnabled(len(items) == 1)
        
        action = menu.exec_(self.tree_widget.viewport().mapToGlobal(position))
        self.log_text.append(f"Menú contextual del árbol mostrado en posición {position}")
        
        if action == copy_action:
            if len(items) == 1 and os.path.exists(items[0].data(0, Qt.UserRole)):
                self.clipboard = {
                    'path': items[0].data(0, Qt.UserRole),
                    'operation': 'copy'
                }
                self.log_text.append(f"Copiado: {self.clipboard['path']}")
            else:
                self.log_text.append("No se puede copiar: selección inválida o múltiple")
        
        elif action == cut_action:
            if len(items) == 1 and os.path.exists(items[0].data(0, Qt.UserRole)):
                self.clipboard = {
                    'path': items[0].data(0, Qt.UserRole),
                    'operation': 'cut'
                }
                self.log_text.append(f"Cortado: {self.clipboard['path']}")
            else:
                self.log_text.append("No se puede cortar: selección inválida o múltiple")
        
        elif action == paste_action and self.clipboard:
            destino_dir = self.current_directory
            if len(items) == 1:
                item_ruta = items[0].data(0, Qt.UserRole)
                if os.path.isdir(item_ruta):
                    destino_dir = item_ruta
                elif os.path.isfile(item_ruta):
                    destino_dir = os.path.dirname(item_ruta)
            if not os.path.isdir(destino_dir):
                self.log_text.append(f"Directorio destino inválido: {destino_dir}")
                return
            nombre_archivo = os.path.basename(self.clipboard['path'])
            destino = os.path.join(destino_dir, nombre_archivo)
            contador = 1
            nombre_base, extension = os.path.splitext(nombre_archivo)
            while os.path.exists(destino):
                nuevo_nombre = f"{nombre_base}_{contador}{extension}"
                destino = os.path.join(destino_dir, nuevo_nombre)
                contador += 1
            try:
                if self.clipboard['operation'] == 'copy':
                    if os.path.isfile(self.clipboard['path']):
                        shutil.copy(self.clipboard['path'], destino)
                        self.log_text.append(f"Copiado de {self.clipboard['path']} a {destino}")
                    elif os.path.isdir(self.clipboard['path']):
                        shutil.copytree(self.clipboard['path'], destino)
                        self.log_text.append(f"Directorio copiado de {self.clipboard['path']} a {destino}")
                elif self.clipboard['operation'] == 'cut':
                    shutil.move(self.clipboard['path'], destino)
                    self.log_text.append(f"Movido de {self.clipboard['path']} a {destino}")
                    self.clipboard = None
                if hasattr(self, 'current_directory'):
                    expanded_dirs = self.get_expanded_directories()
                    self.tree_widget.clear()
                    self.poblar_arbol(self.current_directory)
                    self.restore_expanded_directories(expanded_dirs)
            except Exception as e:
                self.log_text.append(f"Error al pegar {self.clipboard['path']} a {destino}: {str(e)}")
                QMessageBox.warning(self, "Error", f"Error al pegar: {str(e)}")
        
        elif action == rename_action:
            if len(items) == 1:
                ruta = items[0].data(0, Qt.UserRole)
                nombre_actual = os.path.basename(ruta)
                nombre_base, extension = os.path.splitext(nombre_actual)
                nuevo_nombre, ok = QInputDialog.getText(
                    self, "Renombrar", "Nuevo nombre (sin extensión):", text=nombre_base
                )
                if ok and nuevo_nombre:
                    try:
                        caracteres_invalidos = '<>:"/\\|?*'
                        if any(char in nuevo_nombre for char in caracteres_invalidos):
                            self.log_text.append(f"Renombrado fallido: {nuevo_nombre} contiene caracteres inválidos")
                            QMessageBox.warning(self, "Error", "El nombre contiene caracteres inválidos")
                            return
                        directorio = os.path.dirname(ruta)
                        nueva_ruta = os.path.join(directorio, f"{nuevo_nombre}{extension}")
                        if os.path.exists(nueva_ruta):
                            self.log_text.append(f"No se puede renombrar: {nueva_ruta} ya existe")
                            QMessageBox.warning(self, "Error", f"El nombre {nuevo_nombre}{extension} ya existe")
                            return
                        os.rename(ruta, nueva_ruta)
                        self.log_text.append(f"Renombrado: {ruta} a {nueva_ruta}")
                        if hasattr(self, 'current_directory'):
                            expanded_dirs = self.get_expanded_directories()
                            self.tree_widget.clear()
                            self.poblar_arbol(self.current_directory)
                            self.restore_expanded_directories(expanded_dirs)
                    except Exception as e:
                        self.log_text.append(f"Error al renombrar {ruta}: {str(e)}")
                        QMessageBox.warning(self, "Error", f"Error al renombrar: {str(e)}")
                elif ok and not nuevo_nombre:
                    self.log_text.append("Renombrado cancelado: nombre vacío")
                    QMessageBox.warning(self, "Error", "El nombre no puede estar vacío")
        
        elif action == delete_action:
            for item in items:
                ruta = item.data(0, Qt.UserRole)
                if os.path.exists(ruta):
                    try:
                        if os.path.isfile(ruta):
                            os.remove(ruta)
                            self.log_text.append(f"Eliminado: {ruta}")
                        elif os.path.isdir(ruta):
                            shutil.rmtree(ruta)
                            self.log_text.append(f"Directorio eliminado: {ruta}")
                    except Exception as e:
                        self.log_text.append(f"Error al eliminar {ruta}: {str(e)}")
                        QMessageBox.warning(self, "Error", f"Error al eliminar: {str(e)}")
            if hasattr(self, 'current_directory'):
                expanded_dirs = self.get_expanded_directories()
                self.tree_widget.clear()
                self.poblar_arbol(self.current_directory)
                self.restore_expanded_directories(expanded_dirs)
        
        elif action == open_location_action:
            if len(items) == 1:
                ruta = items[0].data(0, Qt.UserRole)
                try:
                    if os.path.isfile(ruta):
                        directorio = os.path.dirname(ruta)
                    else:
                        directorio = ruta
                    sistema = platform.system()
                    if sistema == "Windows":
                        os.startfile(directorio)
                    elif sistema == "Linux":
                        subprocess.run(["xdg-open", directorio])
                    elif sistema == "Darwin":
                        subprocess.run(["open", directorio])
                    else:
                        self.log_text.append(f"Sistema no soportado para abrir ubicación: {sistema}")
                        QMessageBox.warning(self, "Error", f"Sistema no soportado: {sistema}")
                        return
                    self.log_text.append(f"Ubicación abierta: {directorio}")
                except Exception as e:
                    self.log_text.append(f"Error al abrir ubicación {directorio}: {str(e)}")
                    QMessageBox.warning(self, "Error", f"Error al abrir ubicación: {str(e)}")
        
        elif action == refresh_action:
            self.refresh_tree_with_validations()
            self.log_text.append("Árbol refrescado manualmente desde menú contextual")
        
        elif action == rotar_ordenar_action:
            print(f"[DEBUG] Ejecutando Rotar y Ordenar para: {ruta}")
            self.log_text.append(f"Ejecutando Rotar y Ordenar para: {ruta}")
            self.ordenar_y_rotar_paginas(ruta=ruta)

    def dividir_pdf(self):
        # Verificar selecciones en el área de trabajo
        seleccionados = self.work_area.selectedItems()
        if len(seleccionados) == 1:
            ruta = seleccionados[0].data(Qt.UserRole)
        else:
            # Verificar selecciones en el árbol
            seleccionados_arbol = self.tree_widget.selectedItems()
            if len(seleccionados_arbol) == 1:
                ruta = seleccionados_arbol[0].data(0, Qt.UserRole)
            else:
                QMessageBox.warning(self, "Error", "Selecciona exactamente un PDF en el área de trabajo o en el árbol")
                return

        # Validar que el archivo es un PDF
        if not os.path.isfile(ruta) or os.path.splitext(ruta)[1].lower() != '.pdf':
            QMessageBox.warning(self, "Error", "Selecciona un archivo PDF válido")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Opciones de División")
        layout = QVBoxLayout()
        label = QLabel("Selecciona el método de división:")
        metodo_combo = QComboBox()
        metodo_combo.addItem("Rangos Personalizados")
        metodo_combo.addItem("Rangos Fijos")
        layout.addWidget(label)
        layout.addWidget(metodo_combo)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.setLayout(layout)
        if dialog.exec_() != QDialog.Accepted:
            return

        metodo = metodo_combo.currentText()
        if metodo == "Rangos Personalizados":
            dialog_split = SplitPDFDialog(self, ruta, modo="personalizado")
            if dialog_split.exec_() != QDialog.Accepted:
                return
            rangos = dialog_split.get_rangos()
            if not rangos:
                QMessageBox.warning(self, "Error", "No se definieron rangos para la división")
                return
            self.dividir_pdf_con_rangos(ruta, rangos)
        elif metodo == "Rangos Fijos":
            dialog_split = SplitPDFDialog(self, ruta, modo="fijo")
            if dialog_split.exec_() != QDialog.Accepted:
                return
            rangos = dialog_split.get_rangos()
            if not rangos:
                QMessageBox.warning(self, "Error", "No se definieron rangos para la división")
                return
            self.dividir_pdf_con_rangos(ruta, rangos)

    def comprimir_pdf(self):
        seleccionados = self.work_area.selectedItems()
        if len(seleccionados) != 1:
            QMessageBox.warning(self, "Error", "Selecciona exactamente un PDF en el área de trabajo")
            return
        ruta = seleccionados[0].data(Qt.UserRole)
        pdf = fitz.open(ruta)
        total_paginas = pdf.page_count
        tamano_original = os.path.getsize(ruta)
        self.log_text.append(f"Tamaño original: {tamano_original / 1024:.2f} KB")
        pdf.close()
        subdirectorio = os.path.dirname(ruta)
        nombre_base = os.path.splitext(os.path.basename(ruta))[0]
        nivel_dialog = QDialog(self)
        nivel_dialog.setWindowTitle("Nivel de Compresión")
        layout = QVBoxLayout()
        label = QLabel("Selecciona el nivel de compresión:")
        nivel_combo = QComboBox()
        nivel_combo.addItem("Compresión Extrema (Menor Calidad, Máxima Compresión)")
        nivel_combo.addItem("Compresión Recomendada (Buena Calidad, Buena Compresión)")
        nivel_combo.addItem("Compresión Baja (Alta Calidad, Mínima Compresión)")
        layout.addWidget(label)
        layout.addWidget(nivel_combo)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(nivel_dialog.accept)
        buttons.rejected.connect(nivel_dialog.reject)
        layout.addWidget(buttons)
        nivel_dialog.setLayout(layout)
        if nivel_dialog.exec_() != QDialog.Accepted:
            return
        nivel = nivel_combo.currentText()
        if "Extrema" in nivel:
            nivel_key = "extrema"
            garbage = 4
            linear = True
        elif "Recomendada" in nivel:
            nivel_key = "recomendada"
            garbage = 2
            linear = False
        else:
            nivel_key = "baja"
            garbage = 0
            linear = False
        temp_file = os.path.join(subdirectorio, "temp_comprimido.pdf")
        doc_temp = fitz.open(ruta)
        doc_temp.save(temp_file, deflate=True, garbage=garbage, linear=linear)
        doc_temp.close()
        tamano_temp = os.path.getsize(temp_file)
        self.log_text.append(f"Tamaño comprimido temporal ({nivel_key}): {tamano_temp / 1024:.2f} KB")
        if not self.mostrar_vista_previa_compresion(temp_file, f"Como Documento - {nivel}"):
            os.remove(temp_file)
            return
        nombre_comprimido = f"{nombre_base}_comprimido_{nivel_key}.pdf"
        salida = os.path.join(subdirectorio, nombre_comprimido)
        contador = 1
        while os.path.exists(salida):
            nombre_comprimido = f"{nombre_base}_comprimido_{nivel_key}_{contador}.pdf"
            salida = os.path.join(subdirectorio, nombre_comprimido)
            contador += 1
        doc_final = fitz.open(ruta)
        doc_final.save(salida, deflate=True, garbage=garbage, linear=linear)
        doc_final.close()
        tamano_final = os.path.getsize(salida)
        self.log_text.append(f"Tamaño final comprimido: {tamano_final / 1024:.2f} KB")
        os.remove(temp_file)
        self.log_text.append(f"PDF comprimido guardado en: {salida}")
        QMessageBox.information(self, "Éxito", f"PDF comprimido en {salida}")
        if hasattr(self, 'current_directory'):
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)

    def rotar_pdf(self):
        # Verificar selecciones en el área de trabajo
        seleccionados = self.work_area.selectedItems()
        if len(seleccionados) == 1:
            ruta = seleccionados[0].data(Qt.UserRole)
        else:
            # Verificar selecciones en el árbol
            seleccionados_arbol = self.tree_widget.selectedItems()
            if len(seleccionados_arbol) == 1:
                ruta = seleccionados_arbol[0].data(0, Qt.UserRole)
            else:
                QMessageBox.warning(self, "Error", "Selecciona exactamente un PDF en el área de trabajo o en el árbol")
                return

        # Validar que el archivo es un PDF
        if not os.path.isfile(ruta) or os.path.splitext(ruta)[1].lower() != '.pdf':
            QMessageBox.warning(self, "Error", "Selecciona un archivo PDF válido")
            return

        pdf = fitz.open(ruta)
        total_paginas = pdf.page_count
        pdf.close()

        dialog = QDialog(self)
        dialog.setWindowTitle("Rotar y Ordenar PDF")
        layout = QVBoxLayout()
        label = QLabel("Selecciona la operación:")
        operacion_combo = QComboBox()
        operacion_combo.addItem("Ordenar y Rotar Páginas")
        operacion_combo.addItem("Rotar Todo el PDF")
        layout.addWidget(label)
        layout.addWidget(operacion_combo)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.setLayout(layout)

        if dialog.exec_() != QDialog.Accepted:
            return

        operacion = operacion_combo.currentText()
        if operacion == "Rotar Todo el PDF":
            angulo_dialog = QDialog(self)
            angulo_dialog.setWindowTitle("Rotar Todo el PDF")
            angulo_layout = QVBoxLayout()
            angulo_label = QLabel("Selecciona el ángulo de rotación:")
            angulo_combo = QComboBox()
            angulo_combo.addItems(["90°", "180°", "270°"])
            angulo_layout.addWidget(angulo_label)
            angulo_layout.addWidget(angulo_combo)
            angulo_buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            angulo_buttons.accepted.connect(angulo_dialog.accept)
            angulo_buttons.rejected.connect(angulo_dialog.reject)
            angulo_layout.addWidget(angulo_buttons)
            angulo_dialog.setLayout(angulo_layout)

            if angulo_dialog.exec_() != QDialog.Accepted:
                return

            angulo = int(angulo_combo.currentText().replace("°", ""))
            doc = fitz.open(ruta)
            for page in doc:
                page.set_rotation(angulo)
            subdirectorio = os.path.dirname(ruta)
            nombre_base = os.path.splitext(os.path.basename(ruta))[0]
            nombre_ordenado = f"{nombre_base}_ordenado.pdf"
            salida = os.path.join(subdirectorio, nombre_ordenado)
            contador = 1
            while os.path.exists(salida):
                nombre_ordenado = f"{nombre_base}_ordenado_{contador}.pdf"
                salida = os.path.join(subdirectorio, nombre_ordenado)
                contador += 1
            doc.save(salida)
            doc.close()
            self.log_text.append(f"PDF rotado ({angulo}°) guardado en: {salida}")
        elif operacion == "Ordenar y Rotar Páginas":
            self.ordenar_y_rotar_paginas(ruta=ruta)

        if hasattr(self, 'current_directory'):
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)

    def log_item_state(self, pages_list, source="Unknown"):
        state = []
        for i in range(pages_list.count()):
            item = pages_list.item(i)
            if item is None:
                state.append(f"Espacio {i}: [Ítem eliminado o inválido]")
            else:
                page_id = item.data(Qt.UserRole)
                widget = pages_list.itemWidget(item)
                label = widget.layout().itemAt(0).widget().text() if widget else "Sin etiqueta"
                state.append(f"Espacio {i}: Página ID {page_id} ({label})")
        print(f"[DEBUG] Estado de ítems tras {source}:\n" + "\n".join(state))
        self.log_text.append(f"Estado de ítems tras {source}:\n" + "\n".join(state))

    def mover_pagina_arriba(self, pages_list, index, paginas, items_data, current_page):
        """Mueve la página seleccionada hacia arriba y actualiza paginas e items_data."""
        print(f"[DEBUG] Intentando mover página en posición {index} hacia arriba")
        self.log_text.append(f"Intentando mover página en posición {index} hacia arriba")
        if index > 0:
            # Intercambiar en paginas
            paginas[index], paginas[index - 1] = paginas[index - 1], paginas[index]
            # Intercambiar en items_data
            items_data[index], items_data[index - 1] = items_data[index - 1], items_data[index]
            # Actualizar page_id en items_data
            items_data[index]['page_id'] = index
            items_data[index - 1]['page_id'] = index - 1
            # Actualizar current_page
            if current_page == index + 1:
                current_page = index
            elif current_page <= index:
                current_page += 1
            # Reconstruir pages_list con nuevos widgets
            pages_list.clear()
            for i, data in enumerate(items_data):
                item = QListWidgetItem()
                pixmap = data['pixmap']
                item.setSizeHint(QSize(400, pixmap.height() + 100))
                item.setData(Qt.UserRole, data['page_id'])
                # Crear nuevo widget
                widget = QWidget()
                page_layout = QHBoxLayout(widget)
                page_layout.setContentsMargins(5, 5, 5, 5)
                label_numero = QLabel(f"Página {i + 1}")
                label = QLabel()
                label.setPixmap(pixmap)
                label.setAlignment(Qt.AlignCenter)
                btn_up = QPushButton("↑")
                btn_down = QPushButton("↓")
                btn_rotate = QComboBox()
                btn_rotate.addItems(["0°", "90°", "180°", "270°"])
                btn_rotate.setCurrentText(f"{data['rotacion']}°")
                btn_delete = QPushButton("Eliminar")
                # Conectar señales
                btn_up.clicked.connect(lambda _, idx=i: self.mover_pagina_arriba(pages_list, idx, paginas, items_data, current_page))
                btn_down.clicked.connect(lambda _, idx=i: self.mover_pagina_abajo(pages_list, idx, paginas, items_data, current_page))
                btn_rotate.currentIndexChanged.connect(
                    lambda _, idx=i, b=btn_rotate: self.rotar_pagina(pages_list, idx, paginas, b, items_data)
                )
                btn_delete.clicked.connect(lambda _, idx=i: self.eliminar_pagina(pages_list, idx, paginas, items_data))
                page_layout.addWidget(label_numero)
                page_layout.addWidget(label)
                page_layout.addWidget(btn_up)
                page_layout.addWidget(btn_down)
                page_layout.addWidget(btn_rotate)
                page_layout.addWidget(btn_delete)
                pages_list.addItem(item)
                pages_list.setItemWidget(item, widget)
                # Actualizar items_data con el nuevo widget
                data['widget'] = widget
                print(f"[DEBUG] Reconstruido ítem en posición {i}: Página ID {data['page_id']} (etiqueta: Página {i + 1})")
                self.log_text.append(f"Reconstruido ítem en posición {i}: Página ID {data['page_id']} (etiqueta: Página {i + 1})")
                # Verificar asignación del widget
                if not pages_list.itemWidget(item):
                    print(f"[ERROR] Widget no asignado para posición {i}")
                    self.log_text.append(f"Error: Widget no asignado para posición {i}")
            # Seleccionar la página movida
            pages_list.setCurrentRow(index - 1)
            # Forzar actualización de la UI
            pages_list.update()
            pages_list.viewport().update()
            QApplication.processEvents()
            print(f"[DEBUG] Página movida de posición {index} a {index - 1}, current_page={current_page}")
            self.log_text.append(f"Página movida de posición {index} a {index - 1}, current_page={current_page}")
        else:
            print(f"[DEBUG] No se puede mover página en posición {index} hacia arriba (ya está en la cima)")
            self.log_text.append(f"No se puede mover página en posición {index} hacia arriba (ya está en la cima)")
        return current_page

    def mover_pagina_abajo(self, pages_list, index, paginas, items_data, current_page):
        """Mueve la página seleccionada hacia abajo y actualiza paginas e items_data."""
        print(f"[DEBUG] Intentando mover página en posición {index} hacia abajo")
        self.log_text.append(f"Intentando mover página en posición {index} hacia abajo")
        if index < len(paginas) - 1:
            # Intercambiar en paginas
            paginas[index], paginas[index + 1] = paginas[index + 1], paginas[index]
            # Intercambiar en items_data
            items_data[index], items_data[index + 1] = items_data[index + 1], items_data[index]
            # Actualizar page_id en items_data
            items_data[index]['page_id'] = index
            items_data[index + 1]['page_id'] = index + 1
            # Actualizar current_page
            if current_page == index + 1:
                current_page = index + 2
            elif current_page > index:
                current_page -= 1
            # Reconstruir pages_list con nuevos widgets
            pages_list.clear()
            for i, data in enumerate(items_data):
                item = QListWidgetItem()
                pixmap = data['pixmap']
                item.setSizeHint(QSize(400, pixmap.height() + 100))
                item.setData(Qt.UserRole, data['page_id'])
                # Crear nuevo widget
                widget = QWidget()
                page_layout = QHBoxLayout(widget)
                page_layout.setContentsMargins(5, 5, 5, 5)
                label_numero = QLabel(f"Página {i + 1}")
                label = QLabel()
                label.setPixmap(pixmap)
                label.setAlignment(Qt.AlignCenter)
                btn_up = QPushButton("↑")
                btn_down = QPushButton("↓")
                btn_rotate = QComboBox()
                btn_rotate.addItems(["0°", "90°", "180°", "270°"])
                btn_rotate.setCurrentText(f"{data['rotacion']}°")
                btn_delete = QPushButton("Eliminar")
                # Conectar señales
                btn_up.clicked.connect(lambda _, idx=i: self.mover_pagina_arriba(pages_list, idx, paginas, items_data, current_page))
                btn_down.clicked.connect(lambda _, idx=i: self.mover_pagina_abajo(pages_list, idx, paginas, items_data, current_page))
                btn_rotate.currentIndexChanged.connect(
                    lambda _, idx=i, b=btn_rotate: self.rotar_pagina(pages_list, idx, paginas, b, items_data)
                )
                btn_delete.clicked.connect(lambda _, idx=i: self.eliminar_pagina(pages_list, idx, paginas, items_data))
                page_layout.addWidget(label_numero)
                page_layout.addWidget(label)
                page_layout.addWidget(btn_up)
                page_layout.addWidget(btn_down)
                page_layout.addWidget(btn_rotate)
                page_layout.addWidget(btn_delete)
                pages_list.addItem(item)
                pages_list.setItemWidget(item, widget)
                # Actualizar items_data con el nuevo widget
                data['widget'] = widget
                print(f"[DEBUG] Reconstruido ítem en posición {i}: Página ID {data['page_id']} (etiqueta: Página {i + 1})")
                self.log_text.append(f"Reconstruido ítem en posición {i}: Página ID {data['page_id']} (etiqueta: Página {i + 1})")
                # Verificar asignación del widget
                if not pages_list.itemWidget(item):
                    print(f"[ERROR] Widget no asignado para posición {i}")
                    self.log_text.append(f"Error: Widget no asignado para posición {i}")
            # Seleccionar la página movida
            pages_list.setCurrentRow(index + 1)
            # Forzar actualización de la UI
            pages_list.update()
            pages_list.viewport().update()
            QApplication.processEvents()
            print(f"[DEBUG] Página movida de posición {index} a {index + 1}, current_page={current_page}")
            self.log_text.append(f"Página movida de posición {index} a {index + 1}, current_page={current_page}")
        else:
            print(f"[DEBUG] No se puede mover página en posición {index} hacia abajo (ya está en el fondo)")
            self.log_text.append(f"No se puede mover página en posición {index} hacia abajo (ya está en el fondo)")
        return current_page

    def rotar_pagina(self, pages_list, index, paginas, combo, items_data):
        """Rota la página en la posición dada y actualiza la vista previa."""
        print(f"[DEBUG] Rotando página en posición {index}")
        self.log_text.append(f"Rotando página en posición {index}")
        try:
            rotacion = int(combo.currentText().replace("°", ""))
            paginas[index]["rotacion"] = rotacion
            items_data[index]["rotacion"] = rotacion
            # Actualizar vista previa
            page = self.pdf_document[paginas[index]["index"]]
            pix = page.get_pixmap(matrix=fitz.Matrix(300/72, 300/72))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            pixmap = QPixmap.fromImage(img)
            if rotacion != 0:
                pixmap = pixmap.transformed(QTransform().rotate(rotacion))
            pixmap = pixmap.scaled(200, 200, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            item = pages_list.item(index)
            widget = pages_list.itemWidget(item)
            if widget:
                label = widget.layout().itemAt(1).widget()  # Segundo elemento es el QLabel con el pixmap
                label.setPixmap(pixmap)
                items_data[index]['pixmap'] = pixmap
                items_data[index]['widget'] = widget
                pages_list.update()
                pages_list.viewport().update()
                QApplication.processEvents()
                print(f"[DEBUG] Página en posición {index} (ID {paginas[index]['index']}) rotada a {rotacion}°")
                self.log_text.append(f"Página en posición {index} (ID {paginas[index]['index']}) rotada a {rotacion}°")
            else:
                print(f"[ERROR] Widget no encontrado para página en posición {index}")
                self.log_text.append(f"Error: Widget no encontrado para página en posición {index}")
        except Exception as e:
            print(f"[ERROR] Error al rotar página en posición {index}: {str(e)}")
            self.log_text.append(f"Error al rotar página en posición {index}: {str(e)}")

    def eliminar_pagina(self, pages_list, index, paginas, items_data):
        """Elimina la página en la posición dada y actualiza las listas."""
        print(f"[DEBUG] Eliminando página en posición {index}")
        self.log_text.append(f"Eliminando página en posición {index}")
        if 0 <= index < pages_list.count():
            # Remover de pages_list
            pages_list.takeItem(index)
            # Remover de paginas
            paginas.pop(index)
            # Remover de items_data
            items_data.pop(index)
            # Actualizar page_id y etiquetas en items_data y pages_list
            for i in range(pages_list.count()):
                items_data[i]['page_id'] = i
                widget = items_data[i]['widget']
                if widget:
                    label_numero = widget.layout().itemAt(0).widget()
                    label_numero.setText(f"Página {i + 1}")
                    print(f"[DEBUG] Actualizada etiqueta de posición {i} a 'Página {i + 1}'")
                    self.log_text.append(f"Actualizada etiqueta de posición {i} a 'Página {i + 1}'")
                else:
                    print(f"[ERROR] Widget no encontrado para posición {i}")
                    self.log_text.append(f"Error: Widget no encontrado para posición {i}")
            # Forzar actualización de la UI
            pages_list.update()
            pages_list.viewport().update()
            QApplication.processEvents()
            print(f"[DEBUG] Página en posición {index} eliminada")
            self.log_text.append(f"Página en posición {index} eliminada")
        else:
            print(f"[DEBUG] No se puede eliminar página en posición {index} (índice inválido)")
            self.log_text.append(f"No se puede eliminar página en posición {index} (índice inválido)")

    def ordenar_y_rotar_paginas(self, ruta=None):
        """Ordena, rota y elimina páginas de un PDF seleccionado, con opción de renombrar según validaciones."""
        items_data = []
        current_page = 1  # Página actual (1-based para la UI)

        if ruta is None:
            selected_items = self.tree_widget.selectedItems()
            if not selected_items:
                print("[DEBUG] No hay ítems seleccionados en el árbol")
                self.log_text.append("No hay ítems seleccionados en el árbol")
                QMessageBox.warning(self, "Advertencia", "Seleccione un archivo PDF en el árbol")
                return
            item = selected_items[0]
            ruta = item.data(0, Qt.UserRole)
            print(f"[DEBUG] Ruta obtenida desde el árbol: {ruta}")
            self.log_text.append(f"Ruta obtenida desde el árbol: {ruta}")
            if not ruta or not os.path.isfile(ruta) or os.path.splitext(ruta)[1].lower() != '.pdf':
                print(f"[DEBUG] Ítem seleccionado no es un PDF válido: {ruta}")
                self.log_text.append(f"Ítem seleccionado no es un PDF válido: {ruta}")
                QMessageBox.warning(self, "Advertencia", f"Seleccione un archivo PDF válido: {ruta}")
                return
        
        print(f"[DEBUG] Iniciando ordenar_y_rotar_paginas para: {ruta}")
        self.log_text.append(f"Iniciando ordenar y rotar para: {ruta}")
        try:
            self.pdf_document = fitz.open(ruta)
        except Exception as e:
            print(f"[ERROR] No se pudo abrir el PDF: {str(e)}")
            self.log_text.append(f"Error al abrir PDF: {str(e)}")
            QMessageBox.critical(self, "Error", f"No se pudo abrir el PDF: {str(e)}")
            return
        
        total_paginas = self.pdf_document.page_count
        print(f"[DEBUG] Total de páginas: {total_paginas}")
        self.log_text.append(f"Total de páginas: {total_paginas}")
        
        dialog = QDialog(self, Qt.Window | Qt.WindowMinMaxButtonsHint)
        dialog.setWindowTitle("Ordenar, Rotar y Eliminar Páginas")
        layout = QVBoxLayout()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        
        pages_list = QListWidget()
        pages_list.setSelectionMode(QListWidget.SingleSelection)
        pages_list.setMinimumWidth(600)
        pages_list.setSpacing(5)
        pages_list.setDragEnabled(False)  # Deshabilitar arrastrar
        pages_list.setAcceptDrops(False)  # Deshabilitar soltar
        
        # Conectar itemClicked para actualizar current_page
        def on_item_clicked(item):
            nonlocal current_page
            current_page = pages_list.row(item) + 1
            print(f"[DEBUG] Página seleccionada: {current_page}")
            self.log_text.append(f"Página seleccionada: {current_page}")
        
        pages_list.itemClicked.connect(on_item_clicked)
        
        paginas = [{"index": i, "rotacion": self.pdf_document[i].rotation} for i in range(total_paginas)]
        max_width = 200
        
        for i in range(total_paginas):
            try:
                pix = self.pdf_document.load_page(i).get_pixmap(matrix=fitz.Matrix(300/72, 300/72))
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
                pixmap = QPixmap.fromImage(img)
                initial_rotation = paginas[i]["rotacion"]
                if initial_rotation != 0:
                    pixmap = pixmap.transformed(QTransform().rotate(initial_rotation))
                pixmap = pixmap.scaled(max_width, max_width, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                
                item = QListWidgetItem()
                item.setSizeHint(QSize(max_width + 200, pixmap.height() + 100))
                item.setData(Qt.UserRole, i)
                
                widget = QWidget()
                page_layout = QHBoxLayout(widget)
                page_layout.setContentsMargins(5, 5, 5, 5)
                
                label_numero = QLabel(f"Página {i + 1}")
                label = QLabel()
                label.setPixmap(pixmap)
                label.setAlignment(Qt.AlignCenter)
                
                btn_up = QPushButton("↑")
                btn_down = QPushButton("↓")
                btn_up.clicked.connect(lambda _, idx=i: self.mover_pagina_arriba(pages_list, idx, paginas, items_data, current_page))
                btn_down.clicked.connect(lambda _, idx=i: self.mover_pagina_abajo(pages_list, idx, paginas, items_data, current_page))
                
                btn_rotate = QComboBox()
                btn_rotate.addItems(["0°", "90°", "180°", "270°"])
                btn_rotate.setCurrentText(f"{initial_rotation}°")
                btn_rotate.currentIndexChanged.connect(
                    lambda _, idx=i, b=btn_rotate: self.rotar_pagina(pages_list, idx, paginas, b, items_data)
                )
                
                btn_delete = QPushButton("Eliminar")
                btn_delete.clicked.connect(lambda _, idx=i: self.eliminar_pagina(pages_list, idx, paginas, items_data))
                
                page_layout.addWidget(label_numero)
                page_layout.addWidget(label)
                page_layout.addWidget(btn_up)
                page_layout.addWidget(btn_down)
                page_layout.addWidget(btn_rotate)
                page_layout.addWidget(btn_delete)
                
                pages_list.addItem(item)
                pages_list.setItemWidget(item, widget)
                # Verificar que el widget se asignó correctamente
                if not pages_list.itemWidget(item):
                    print(f"[ERROR] Widget no asignado para página {i}")
                    self.log_text.append(f"Error: Widget no asignado para página {i}")
                
                items_data.append({
                    'page_id': i,
                    'pixmap': pixmap,
                    'rotacion': initial_rotation,
                    'widget': widget
                })
                print(f"[DEBUG] Añadido Espacio {i}: Página ID {i} (etiqueta: Página {i + 1})")
                self.log_text.append(f"Añadido Espacio {i}: Página ID {i} (etiqueta: Página {i + 1})")
            except Exception as e:
                print(f"[ERROR] Error al procesar página {i + 1}: {str(e)}")
                self.log_text.append(f"Error al procesar página {i + 1}: {str(e)}")
                continue
        
        scroll.setWidget(pages_list)
        layout.addWidget(scroll)
        
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        
        dialog.setLayout(layout)
        dialog.resize(700, 600)
        
        print(f"[DEBUG] Mostrando diálogo de ordenar y rotar")
        self.log_text.append("Mostrando diálogo de ordenar y rotar")
        if dialog.exec_() != QDialog.Accepted:
            self.pdf_document.close()
            print(f"[DEBUG] Diálogo cancelado")
            self.log_text.append("Diálogo cancelado")
            return
        
        final_paginas = []
        for i in range(pages_list.count()):
            final_paginas.append(paginas[i])
            print(f"[DEBUG] Espacio {i} en orden final: Página ID {paginas[i]['index']} (etiqueta: Página {i + 1})")
            self.log_text.append(f"Espacio {i} en orden final: Página ID {paginas[i]['index']} (etiqueta: Página {i + 1})")
        
        try:
            doc_final = fitz.open()
            for i, pagina in enumerate(final_paginas):
                src_page = self.pdf_document[pagina["index"]]
                if pagina["rotacion"] in [90, 270]:
                    width = src_page.rect.height
                    height = src_page.rect.width
                else:
                    width = src_page.rect.width
                    height = src_page.rect.height
                new_page = doc_final.new_page(width=width, height=height)
                new_page.show_pdf_page(new_page.rect, self.pdf_document, pagina["index"])
                final_rotation = pagina["rotacion"]
                new_page.set_rotation(final_rotation)
                print(f"[DEBUG] Página ID {pagina['index']} guardada en Espacio {i} con rotación final {final_rotation}°")
                self.log_text.append(f"Página ID {pagina['index']} guardada en Espacio {i} con rotación final {final_rotation}°")
            
            subdirectorio = os.path.dirname(ruta)
            nombre_base = os.path.splitext(os.path.basename(ruta))[0]
            nombre_ordenado = f"{nombre_base}_ordenado.pdf"
            salida = os.path.join(subdirectorio, nombre_ordenado)
            contador = 1
            while os.path.exists(salida):
                nombre_ordenado = f"{nombre_base}_ordenado_{contador}.pdf"
                salida = os.path.join(subdirectorio, nombre_ordenado)
                contador += 1
            
            doc_final.save(salida, deflate=True)
            doc_final.close()
            self.pdf_document.close()
            print(f"[DEBUG] PDF guardado en: {salida}")
            self.log_text.append(f"PDF guardado en: {salida}")
        except Exception as e:
            print(f"[ERROR] Error al guardar el PDF: {str(e)}")
            self.log_text.append(f"Error al guardar el PDF: {str(e)}")
            QMessageBox.critical(self, "Error", f"Error al guardar el PDF: {str(e)}")
            return
        
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle("Eliminar Original")
        msg_box.setText("¿Desea conservar el PDF original o eliminarlo?")
        conservar_button = msg_box.addButton("Conservar", QMessageBox.AcceptRole)
        eliminar_button = msg_box.addButton("Eliminar", QMessageBox.RejectRole)
        msg_box.exec_()
        
        if msg_box.clickedButton() == eliminar_button:
            try:
                os.remove(ruta)
                print(f"[DEBUG] Eliminado original: {ruta}")
                self.log_text.append(f"Eliminado original: {ruta}")
            except Exception as e:
                print(f"[ERROR] Error al eliminar {ruta}: {str(e)}")
                self.log_text.append(f"Error al eliminar {ruta}: {str(e)}")
                QMessageBox.warning(self, "Error", f"Error al eliminar el original: {str(e)}")
        
        rename_box = QMessageBox(self)
        rename_box.setWindowTitle("Renombrar Archivo")
        rename_box.setText("¿Desea renombrar el archivo ordenado?")
        yes_button = rename_box.addButton("Sí", QMessageBox.AcceptRole)
        no_button = rename_box.addButton("No", QMessageBox.RejectRole)
        rename_box.exec_()
        
        if rename_box.clickedButton() == yes_button:
            try:
                pestana_nombre = self.parent.tabs.tabText(self.parent.tabs.currentIndex())
                validaciones = self.parent.validaciones_por_pestana.get(pestana_nombre, self.parent.validaciones_base)
                nombre_directorio = os.path.basename(subdirectorio)
                
                renombrar_dialog = QDialog(self)
                renombrar_dialog.setWindowTitle("Seleccionar Validación para Renombrar")
                layout_dialog = QVBoxLayout(renombrar_dialog)
                label = QLabel("Seleccione una validación para renombrar el archivo:")
                layout_dialog.addWidget(label)
                combo = QComboBox()
                codigos_validaciones = [v["codigo"] for v in validaciones]
                combo.addItems(codigos_validaciones)
                layout_dialog.addWidget(combo)
                buttons_dialog = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
                buttons_dialog.accepted.connect(renombrar_dialog.accept)
                buttons_dialog.rejected.connect(renombrar_dialog.reject)
                layout_dialog.addWidget(buttons_dialog)
                
                if renombrar_dialog.exec_() == QDialog.Accepted:
                    validacion_seleccionada = combo.currentText()
                    extension = '.pdf'
                    caracteres_invalidos = '<>:"/\\|?*'
                    
                    if pestana_nombre == "ASMED SALUD" and validacion_seleccionada == "NUMERO DE FACTURA":
                        nuevo_nombre = nombre_directorio
                    else:
                        nuevo_nombre = f"{validacion_seleccionada}{self.parent.Nit}{nombre_directorio}"
                    
                    if any(char in nuevo_nombre for char in caracteres_invalidos):
                        print(f"[ERROR] Renombrado fallido: {nuevo_nombre} contiene caracteres inválidos")
                        self.log_text.append(f"Renombrado fallido: {nuevo_nombre} contiene caracteres inválidos")
                        QMessageBox.warning(self, "Error", "El nombre contiene caracteres inválidos")
                        return
                    
                    nueva_salida = os.path.join(subdirectorio, f"{nuevo_nombre}{extension}")
                    contador = 1
                    nombre_base_nuevo = nuevo_nombre
                    while os.path.exists(nueva_salida):
                        nuevo_nombre = f"{nombre_base_nuevo}_{contador}"
                        nueva_salida = os.path.join(subdirectorio, f"{nuevo_nombre}{extension}")
                        contador += 1
                    
                    try:
                        os.rename(salida, nueva_salida)
                        print(f"[DEBUG] Archivo renombrado de {salida} a {nueva_salida}")
                        self.log_text.append(f"Archivo renombrado de {salida} a {nueva_salida}")
                        salida = nueva_salida
                    except Exception as e:
                        print(f"[ERROR] Error al renombrar {salida} a {nueva_salida}: {str(e)}")
                        self.log_text.append(f"Error al renombrar {salida} a {nueva_salida}: {str(e)}")
                        QMessageBox.warning(self, "Error", f"Error al renombrar: {str(e)}")
                else:
                    print("[DEBUG] Renombrado cancelado por el usuario")
                    self.log_text.append("Renombrado cancelado por el usuario")
            except Exception as e:
                print(f"[ERROR] Error al procesar renombramiento: {str(e)}")
                self.log_text.append(f"Error al procesar renombramiento: {str(e)}")
                QMessageBox.warning(self, "Error", f"Error al procesar renombramiento: {str(e)}")
        
        QMessageBox.information(self, "Éxito", f"PDF ordenado y rotado en {salida}")
        self.log_text.append(f"Éxito: PDF ordenado y rotado en {salida}")
        
        if hasattr(self, 'current_directory'):
            expanded_dirs = self.get_expanded_directories()
            self.tree_widget.clear()
            self.poblar_arbol(self.current_directory)
            self.restore_expanded_directories(expanded_dirs)
            print(f"[DEBUG] Árbol refrescado")
            self.log_text.append("Árbol refrescado")


class UnirMasivoDialog(QDialog):

    def __init__(self, parent, directorios, validaciones):
        super().__init__(parent)
        self.setWindowTitle("Unir Masivo - Nombrar por Directorio")
        self.setModal(True)
        self.directorios = directorios  # Lista de directorios
        self.validaciones = validaciones  # Lista de prefijos de validación con NIT

        layout = QVBoxLayout()
        
        self.selecciones = {}
        for directorio in directorios:
            nombre_directorio = os.path.basename(directorio)
            sublayout = QHBoxLayout()
            label = QLabel(f"Directorio: {nombre_directorio}")
            combo = QComboBox()
            combo.setEditable(True)
            combo.addItems(validaciones)
            combo.setCurrentText(validaciones[0])  # Prefijo por defecto
            sublayout.addWidget(label)
            sublayout.addWidget(combo)
            layout.addLayout(sublayout)
            self.selecciones[directorio] = combo

        botones_layout = QHBoxLayout()
        self.boton_aceptar = QPushButton("Unir")
        self.boton_aceptar.clicked.connect(self.accept)
        self.boton_cancelar = QPushButton("Cancelar")
        self.boton_cancelar.clicked.connect(self.reject)
        botones_layout.addWidget(self.boton_aceptar)
        botones_layout.addWidget(self.boton_cancelar)

        layout.addLayout(botones_layout)
        self.setLayout(layout)

    def get_nombres(self):
        return {directorio: combo.currentText() for directorio, combo in self.selecciones.items()}
   

class RenombrarDirectoriosDialog(QDialog):
    def __init__(self, parent, directorio_origen):
        super().__init__(parent)
        self.setWindowTitle("Renombrar Directorios")
        self.setGeometry(200, 200, 800, 500)  # Aumenté el ancho para las dos partes
        self.directorio_origen = directorio_origen
        self.parent = parent

        # Habilitar minimizar, maximizar y cerrar
        self.setWindowFlags(Qt.Window | Qt.WindowMinimizeButtonHint | Qt.WindowMaximizeButtonHint | Qt.WindowCloseButtonHint)

        # Layout principal con splitter
        self.layout = QVBoxLayout(self)
        self.splitter = QSplitter(Qt.Horizontal)

        # --- Lado izquierdo: Funcionalidad de renombrado ---
        self.izquierda_widget = QVBoxLayout()

        # Encabezados para la lista de directorios
        self.header_layout = QHBoxLayout()
        self.label_original = QLabel("Nombre Original")
        self.label_nuevo = QLabel("Nombre Nuevo")
        self.header_layout.addWidget(self.label_original)
        self.header_layout.addWidget(self.label_nuevo)
        self.izquierda_widget.addLayout(self.header_layout)

        # Área de desplazamiento para la lista de directorios
        self.scroll_area = QScrollArea()
        self.scroll_widget = QWidget()
        self.renombrar_layout = QVBoxLayout(self.scroll_widget)
        self.renombrar_widgets = {}  # Diccionario para almacenar los campos de texto por directorio
        self.directorio_paths = []  # Lista de rutas completas de directorios
        self.scroll_area.setWidget(self.scroll_widget)
        self.scroll_area.setWidgetResizable(True)  # Permitir que el widget se ajuste al área de desplazamiento
        self.scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)  # Mostrar barra de desplazamiento cuando sea necesario
        self.izquierda_widget.addWidget(self.scroll_area)

        # Área para agregar la lista de nuevos nombres
        self.lista_layout = QHBoxLayout()
        self.label_lista = QLabel("Lista de Nuevos Nombres (uno por línea):")
        self.text_edit_lista = QTextEdit()
        self.text_edit_lista.setFixedHeight(100)
        self.boton_aplicar_lista = QPushButton("Aplicar Lista")
        self.boton_aplicar_lista.clicked.connect(self.aplicar_lista)
        self.lista_layout.addWidget(self.label_lista)
        self.lista_layout.addWidget(self.text_edit_lista)
        self.lista_layout.addWidget(self.boton_aplicar_lista)
        self.izquierda_widget.addLayout(self.lista_layout)

        # Agregar el layout izquierdo al splitter
        self.izquierda_container = QLabel()
        self.izquierda_container.setLayout(self.izquierda_widget)
        self.splitter.addWidget(self.izquierda_container)

        # --- Lado derecho: Lista de archivos ---
        self.derecha_widget = QVBoxLayout()

        # Tabla para listar archivos
        self.label_archivos = QLabel("Archivos en Directorios:")
        self.derecha_widget.addWidget(self.label_archivos)

        self.tabla_archivos = QTableWidget()
        self.tabla_archivos.setColumnCount(2)  # Dos columnas: Nombre y Directorio
        self.tabla_archivos.setHorizontalHeaderLabels(["Nombre", "Directorio"])
        self.tabla_archivos.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tabla_archivos.setSelectionMode(QTableWidget.ExtendedSelection)  # Permitir selección múltiple con teclado
        self.tabla_archivos.setSelectionBehavior(QTableWidget.SelectRows)  # Seleccionar filas completas
        self.tabla_archivos.setEditTriggers(QTableWidget.NoEditTriggers)  # Deshabilitar edición
        self.tabla_archivos.setSortingEnabled(True)  # Permitir ordenamiento por nombre
        self.tabla_archivos.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tabla_archivos.customContextMenuRequested.connect(self.mostrar_menu_contextual)
        self.derecha_widget.addWidget(self.tabla_archivos)

        # Botón de refrescar
        self.boton_refrescar = QPushButton("↻ Refrescar")
        self.boton_refrescar.clicked.connect(self.refrescar_directorios)
        self.derecha_widget.addWidget(self.boton_refrescar)

        # Agregar el layout derecho al splitter
        self.derecha_container = QLabel()
        self.derecha_container.setLayout(self.derecha_widget)
        self.splitter.addWidget(self.derecha_container)

        # Configurar el splitter
        self.splitter.setSizes([400, 400])  # Tamaño inicial de cada lado
        self.layout.addWidget(self.splitter)

        # Botón para iniciar el proceso de renombrado
        self.boton_iniciar = QPushButton("Iniciar Proceso")
        self.boton_iniciar.clicked.connect(self.iniciar_renombrado)
        self.layout.addWidget(self.boton_iniciar)

        self.setLayout(self.layout)

        # Cargar directorios después de inicializar todos los widgets
        self.cargar_directorios_con_campos()

    def cargar_directorios_con_campos(self):
        # Limpiar campos existentes
        for i in reversed(range(self.renombrar_layout.count())):
            item = self.renombrar_layout.itemAt(i)
            if item and item.layout():
                # Si es un layout (como QHBoxLayout), eliminar sus widgets
                for j in reversed(range(item.layout().count())):
                    widget = item.layout().itemAt(j).widget()
                    if widget:
                        widget.setParent(None)
            elif item and item.widget():
                # Si es un widget directo, eliminarlo
                item.widget().setParent(None)

        # Recorrer directorios y agregar filas
        self.directorio_paths.clear()
        for root, dirs, files in os.walk(self.directorio_origen):
            for dir_name in dirs:
                full_path = os.path.join(root, dir_name)
                self.directorio_paths.append(full_path)

                layout_fila = QHBoxLayout()
                # Ajustar espaciado para alinear con las líneas azules
                layout_fila.setContentsMargins(0, 0, 0, 0)
                layout_fila.setSpacing(10)

                label_original = QLabel(dir_name)  # Nombre original del directorio
                line_edit_nuevo = QLineEdit()
                line_edit_nuevo.setFixedWidth(100)  # Tamaño fijo para el campo de texto
                line_edit_nuevo.setAlignment(Qt.AlignCenter)  # Centrar el texto

                # Ajustar tamaño y posición para alinear con las líneas azules
                label_original.setAlignment(Qt.AlignRight)
                layout_fila.addWidget(label_original, alignment=Qt.AlignRight)
                layout_fila.addWidget(line_edit_nuevo, alignment=Qt.AlignLeft)

                self.renombrar_layout.addLayout(layout_fila)
                self.renombrar_widgets[full_path] = line_edit_nuevo

        # Asegurar que el widget se ajuste al contenido
        self.scroll_widget.setLayout(self.renombrar_layout)

        # Actualizar la lista de archivos al cargar los directorios
        self.actualizar_lista_archivos()

    def aplicar_lista(self):
        # Obtener el texto de la lista
        texto_lista = self.text_edit_lista.toPlainText().strip()
        if not texto_lista:
            QMessageBox.warning(self, "Error", "Por favor, ingresa la lista de nuevos nombres.")
            return

        # Procesar cada línea
        nuevos_nombres = [line.strip() for line in texto_lista.split('\n') if line.strip()]
        if len(nuevos_nombres) != len(self.directorio_paths):
            QMessageBox.warning(self, "Error", f"La lista debe contener exactamente {len(self.directorio_paths)} nombres (uno por directorio).")
            return

        # Aplicar los nuevos nombres a los campos correspondientes
        for idx, (directorio, line_edit) in enumerate(self.renombrar_widgets.items()):
            line_edit.setText(nuevos_nombres[idx])

    def actualizar_lista_archivos(self):
        # Limpiar la tabla
        self.tabla_archivos.setRowCount(0)

        # Listar archivos de todos los directorios
        for directorio in self.directorio_paths:
            try:
                for archivo in os.listdir(directorio):
                    if os.path.isfile(os.path.join(directorio, archivo)):
                        row_position = self.tabla_archivos.rowCount()
                        self.tabla_archivos.insertRow(row_position)
                        self.tabla_archivos.setItem(row_position, 0, QTableWidgetItem(archivo))
                        self.tabla_archivos.setItem(row_position, 1, QTableWidgetItem(os.path.basename(directorio)))
                        self.tabla_archivos.item(row_position, 0).setData(Qt.UserRole, os.path.join(directorio, archivo))
            except FileNotFoundError:
                # Ignorar directorios que ya no existen
                continue

    def mostrar_menu_contextual(self, position):
        items = self.tabla_archivos.selectedItems()
        if not items:
            return

        menu = QMenu()
        eliminar_action = QAction("Eliminar", self)
        eliminar_action.triggered.connect(self.eliminar_archivos)

        menu.addAction(eliminar_action)
        menu.exec_(self.tabla_archivos.viewport().mapToGlobal(position))

    def eliminar_archivos(self):
        items = self.tabla_archivos.selectedItems()
        if not items:
            return

        rutas = set()
        for item in items:
            if item.column() == 0:
                ruta = item.data(Qt.UserRole)
                rutas.add(ruta)

        for ruta in rutas:
            try:
                os.remove(ruta)
                self.parent.log_signal.emit(f"Archivo eliminado: '{ruta}'")
            except Exception as e:
                QMessageBox.warning(self, "Error", f"Error al eliminar '{ruta}': {str(e)}")
                self.parent.log_signal.emit(f"Error al eliminar archivo: {str(e)}")

        self.actualizar_lista_archivos()

    def iniciar_renombrado(self):
        directorios_a_renombrar = {}
        for idx, (directorio, line_edit) in enumerate(self.renombrar_widgets.items()):
            nuevo_nombre = line_edit.text().strip()
            if nuevo_nombre and nuevo_nombre != os.path.basename(directorio):
                directorios_a_renombrar[directorio] = nuevo_nombre

        if not directorios_a_renombrar:
            QMessageBox.warning(self, "Error", "No se especificaron nuevos nombres para renombrar.")
            return

        exito_total = True
        for directorio_original, nuevo_nombre in directorios_a_renombrar.items():
            directorio_padre = os.path.dirname(directorio_original)
            nuevo_directorio = os.path.join(directorio_padre, nuevo_nombre)

            # Verificar si el nuevo nombre ya existe
            if os.path.exists(nuevo_directorio):
                QMessageBox.warning(self, "Error", f"El directorio '{nuevo_nombre}' ya existe en '{directorio_padre}'. Elige otro nombre.")
                exito_total = False
                continue

            try:
                # Renombrar el directorio
                os.rename(directorio_original, nuevo_directorio)
                self.parent.log_signal.emit(f"Directorio renombrado: '{os.path.basename(directorio_original)}' -> '{nuevo_nombre}'")

                # Actualizar la lista de directorio_paths para reflejar el nuevo nombre
                idx = self.directorio_paths.index(directorio_original)
                self.directorio_paths[idx] = nuevo_directorio

                # Renombrar archivos dentro del directorio
                for archivo in os.listdir(nuevo_directorio):
                    nombre_base, extension = os.path.splitext(archivo)
                    if self.parent.Nit in nombre_base:
                        partes = nombre_base.split(self.parent.Nit)
                        if len(partes) == 2 and partes[1].isdigit():
                            nuevo_nombre_archivo = f"{partes[0]}{self.parent.Nit}{nuevo_nombre}{extension}"
                            ruta_antigua = os.path.join(nuevo_directorio, archivo)
                            ruta_nueva = os.path.join(nuevo_directorio, nuevo_nombre_archivo)
                            os.rename(ruta_antigua, ruta_nueva)
                            self.parent.log_signal.emit(f"Archivo renombrado: '{archivo}' -> '{nuevo_nombre_archivo}'")
            except Exception as e:
                QMessageBox.warning(self, "Error", f"Error al renombrar '{os.path.basename(directorio_original)}': {str(e)}")
                exito_total = False
                self.parent.log_signal.emit(f"Error al renombrar directorio: {str(e)}")

        # Actualizar las listas y mostrar mensaje
        self.cargar_directorios_con_campos()  # Recargar la lista de directorios
        self.actualizar_lista_archivos()  # Recargar la lista de archivos

        if exito_total:
            QMessageBox.information(self, "Éxito", "Renombrado realizado con éxito.")
        else:
            QMessageBox.warning(self, "Advertencia", "El renombrado se completó con algunos errores. Revisa los logs.")

    def refrescar_directorios(self):
        # Recargar completamente los directorios desde el directorio_origen
        self.directorio_paths.clear()
        self.renombrar_widgets.clear()
        for root, dirs, files in os.walk(self.directorio_origen):
            for dir_name in dirs:
                full_path = os.path.join(root, dir_name)
                self.directorio_paths.append(full_path)

                layout_fila = QHBoxLayout()
                # Ajustar espaciado para alinear con las líneas azules
                layout_fila.setContentsMargins(0, 0, 0, 0)
                layout_fila.setSpacing(10)

                label_original = QLabel(dir_name)
                line_edit_nuevo = QLineEdit()
                line_edit_nuevo.setFixedWidth(100)
                line_edit_nuevo.setAlignment(Qt.AlignCenter)

                # Ajustar tamaño y posición para alinear con las líneas azules
                label_original.setAlignment(Qt.AlignRight)
                layout_fila.addWidget(label_original, alignment=Qt.AlignRight)
                layout_fila.addWidget(line_edit_nuevo, alignment=Qt.AlignLeft)

                self.renombrar_layout.addLayout(layout_fila)
                self.renombrar_widgets[full_path] = line_edit_nuevo

        # Asegurar que el widget se ajuste al contenido
        self.scroll_widget.setLayout(self.renombrar_layout)

        # Actualizar la lista de archivos
        self.actualizar_lista_archivos()
        QMessageBox.information(self, "Éxito", "Lista de directorios y archivos actualizada.")


def main():
    app = QApplication(sys.argv)
    ventana = ValidadorMarcacionVentana()
    ventana.show()
    sys.exit(app.exec_())

if __name__ == '__main__':
    main()

