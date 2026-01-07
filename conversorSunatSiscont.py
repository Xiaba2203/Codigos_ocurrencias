from openpyxl import Workbook
import glob
import os
import zipfile
from collections import Counter, defaultdict
from datetime import datetime


class ConvertidorSISCONT:
    """Clase base para convertir TXT de SUNAT a Excel SISCONT"""
    
    MESES = {
        "01": "enero", "02": "febrero", "03": "marzo", "04": "abril",
        "05": "mayo", "06": "junio", "07": "julio", "08": "agosto",
        "09": "septiembre", "10": "octubre", "11": "noviembre", "12": "diciembre"
    }
    
    def __init__(self):
        # Memoria global para paquetes RUC-RazonSocial
        self.paquetes_ruc = {}
    
    def a_float(self, v):
        """Convierte texto a número decimal"""
        try:
            return float(v)
        except:
            return 0.0
    
    def a_int(self, v):
        """Convierte texto a número entero"""
        try:
            return int(v)
        except:
            return 0
    
    def normalizar_nombre_empresa(self, razon_social):
        """Normaliza razón social para usarla como nombre de carpeta"""
        # Convierte a minúsculas
        nombre = razon_social.lower()
        # Reemplaza espacios por guiones bajos
        nombre = nombre.replace(" ", "_")
        # Elimina caracteres especiales
        caracteres_permitidos = "abcdefghijklmnopqrstuvwxyz0123456789_-"
        nombre = "".join(c for c in nombre if c in caracteres_permitidos)
        # Elimina guiones bajos múltiples
        while "__" in nombre:
            nombre = nombre.replace("__", "_")
        # Elimina guiones al inicio/final
        nombre = nombre.strip("_-")
        return nombre
    
    def crear_estructura_carpetas(self):
        """Ya no se usa - las carpetas se crean dinámicamente por empresa"""
        pass
    
    def detectar_tipo_archivo(self, primera_linea):
        """Detecta si es compras o ventas por la primera fila"""
        # Compras tiene "Apellidos y Nombres o Razón social"
        # Ventas tiene "Razon Social" (sin "o")
        if "Apellidos y Nombres o" in primera_linea or "RazÃ³n social" in primera_linea:
            return "compras"
        elif "Razon Social|" in primera_linea:
            return "ventas"
        return None
    
    def extraer_razon_social(self, lineas):
        """Extrae la razón social de la segunda columna (columna 1)"""
        for linea in lineas:
            if linea.startswith("Ruc|") or linea.startswith("RUC|"):
                continue
            
            columnas = linea.split("|")
            if len(columnas) > 1:
                razon_social = columnas[1].strip()
                if razon_social:
                    return razon_social
        return "empresa_desconocida"
    
    def extraer_mes_de_fechas(self, lineas):
        """Extrae el mes más frecuente de las fechas en el archivo"""
        meses_contador = Counter()
        
        for linea in lineas:
            columnas = linea.split("|")
            if len(columnas) > 4:
                fecha = columnas[4].strip()  # Columna de fecha de emisión
                if "/" in fecha:
                    partes = fecha.split("/")
                    if len(partes) == 3:
                        mes = partes[1]  # MM de DD/MM/YYYY
                        meses_contador[mes] += 1
        
        # Retorna el mes más frecuente
        if meses_contador:
            mes_numero = meses_contador.most_common(1)[0][0]
            return self.MESES.get(mes_numero, "desconocido"), mes_numero
        return "desconocido", None
    
    def validar_mes_fila(self, fecha, mes_esperado):
        """Valida si la fecha corresponde al mes esperado"""
        if not mes_esperado or not fecha or "/" not in fecha:
            return True
        
        partes = fecha.split("/")
        if len(partes) == 3:
            mes_fila = partes[1]  # MM de DD/MM/YYYY
            return mes_fila == mes_esperado
        return True
    
    def contar_filas_validas(self, lineas, mes_numero):
        """Cuenta cuántas filas válidas tiene el archivo"""
        contador = 0
        for linea in lineas:
            linea = linea.strip()
            if not linea:
                continue
            
            if (linea.startswith("Ruc|") or linea.startswith("RUC|") or
                "Razon Social|" in linea or "Apellidos y Nombres" in linea):
                continue
            
            columnas = linea.split("|")
            if len(columnas) < 26:
                continue
            
            # Valida que la fecha corresponda al mes esperado
            fecha_emision = columnas[4].strip()
            if self.validar_mes_fila(fecha_emision, mes_numero):
                contador += 1
        
        return contador
    
    def extraer_fechas_ordenadas(self, lineas, mes_numero):
        """Extrae todas las fechas válidas en formato YYYYMMDD ordenadas descendentemente"""
        fechas = []
        for linea in lineas:
            linea = linea.strip()
            if not linea:
                continue
            
            if (linea.startswith("Ruc|") or linea.startswith("RUC|") or
                "Razon Social|" in linea or "Apellidos y Nombres" in linea):
                continue
            
            columnas = linea.split("|")
            if len(columnas) < 26:
                continue
            
            fecha_emision = columnas[4].strip()
            if self.validar_mes_fila(fecha_emision, mes_numero) and "/" in fecha_emision:
                partes = fecha_emision.split("/")
                if len(partes) == 3:
                    # Convierte DD/MM/YYYY a YYYYMMDD
                    fecha_comparable = f"{partes[2]}{partes[1]}{partes[0]}"
                    fechas.append(fecha_comparable)
        
        # Ordena descendentemente y retorna
        return sorted(fechas, reverse=True)
    
    def seleccionar_mejor_archivo(self, archivos_duplicados):
        """
        Selecciona el mejor archivo entre duplicados
        Criterio 1: Mayor cantidad de filas válidas
        Criterio 2: Fechas más recientes (comparación en cascada)
        """
        if len(archivos_duplicados) == 1:
            return archivos_duplicados[0], None
        
        # Ordena por cantidad de filas (descendente)
        archivos_duplicados.sort(key=lambda x: x['cantidad_filas_validas'], reverse=True)
        
        # Verifica si el primero tiene más filas que el segundo
        if archivos_duplicados[0]['cantidad_filas_validas'] > archivos_duplicados[1]['cantidad_filas_validas']:
            return archivos_duplicados[0], "mayor cantidad de datos"
        
        # Si tienen la misma cantidad, comparar fechas
        mejor = archivos_duplicados[0]
        razon = None
        
        for i in range(1, len(archivos_duplicados)):
            candidato = archivos_duplicados[i]
            
            # Si tienen distinta cantidad, ya está decidido
            if mejor['cantidad_filas_validas'] != candidato['cantidad_filas_validas']:
                break
            
            # Comparar fechas en cascada
            fechas_mejor = mejor['fechas_ordenadas']
            fechas_candidato = candidato['fechas_ordenadas']
            
            # Compara fecha por fecha
            for j in range(min(len(fechas_mejor), len(fechas_candidato))):
                if fechas_candidato[j] > fechas_mejor[j]:
                    mejor = candidato
                    razon = "fechas más recientes"
                    break
                elif fechas_candidato[j] < fechas_mejor[j]:
                    razon = "fechas más recientes"
                    break
        
        return mejor, razon if razon else "primer archivo (empate total)"
    
    def buscar_archivos_zip(self):
        """Busca archivos .zip y los prepara para procesamiento"""
        archivos_zip = glob.glob("*.zip")
        archivos_procesados = []
        
        if not archivos_zip:
            print("⚠ No se encontraron archivos .zip")
            return archivos_procesados
        
        print(f"📦 Se encontraron {len(archivos_zip)} archivo(s) .zip\n")
        
        for archivo_zip in archivos_zip:
            try:
                with zipfile.ZipFile(archivo_zip, 'r') as zip_ref:
                    # Busca archivos .txt dentro del zip
                    txt_files = [f for f in zip_ref.namelist() if f.endswith('.txt')]
                    
                    if not txt_files:
                        print(f"⚠ No se encontró .txt en {archivo_zip}")
                        continue
                    
                    txt_interno = txt_files[0]
                    
                    # Lee el contenido
                    with zip_ref.open(txt_interno) as txt_file:
                        contenido = txt_file.read().decode('latin-1')
                        lineas = contenido.strip().split('\n')
                    
                    if len(lineas) < 2:
                        print(f"⚠ Archivo vacío: {archivo_zip}")
                        continue
                    
                    # Detecta tipo (compras/ventas)
                    tipo = self.detectar_tipo_archivo(lineas[0])
                    if not tipo:
                        print(f"⚠ No se pudo detectar tipo: {archivo_zip}")
                        continue
                    
                    # Extrae razón social
                    razon_social = self.extraer_razon_social(lineas[1:])
                    empresa = self.normalizar_nombre_empresa(razon_social)
                    
                    # Detecta mes (retorna nombre y número)
                    mes, mes_numero = self.extraer_mes_de_fechas(lineas[1:])
                    
                    # Crea identificador único
                    identificador = f"{empresa}-{mes}-{tipo}"
                    
                    # NUEVO: Calcula cantidad de filas válidas y fechas ordenadas
                    cantidad_filas = self.contar_filas_validas(lineas[1:], mes_numero)
                    fechas_ordenadas = self.extraer_fechas_ordenadas(lineas[1:], mes_numero)
                    
                    archivos_procesados.append({
                        'zip': archivo_zip,
                        'tipo': tipo,
                        'mes': mes,
                        'mes_numero': mes_numero,
                        'empresa': empresa,
                        'identificador': identificador,
                        'lineas': lineas,
                        'cantidad_filas_validas': cantidad_filas,
                        'fechas_ordenadas': fechas_ordenadas
                    })
                    
                    print(f"📄 {archivo_zip} → {identificador} ({cantidad_filas} registros)")
                    
            except Exception as e:
                print(f"❌ Error procesando {archivo_zip}: {str(e)}")
        
        return archivos_procesados
    
    def extraer_dia(self, fecha):
        """Extrae el día de una fecha DD/MM/YYYY"""
        return fecha.split("/")[0] if "/" in fecha else ""
    
    def fecha_a_ordenar(self, fila, col_fecha):
        """Convierte fecha para ordenar (YYYYMMDD)"""
        fecha_str = fila[col_fecha]
        if "/" in fecha_str:
            partes = fecha_str.split("/")
            return f"{partes[2]}{partes[1]}{partes[0]}"
        return fecha_str
    
    def validar_tipo_doc(self, tipo_doc, es_ventas=False):
        """Anti-bug: valida tipo de documento"""
        tipo_doc = tipo_doc.strip()
        if es_ventas:
            return tipo_doc if tipo_doc in ["01", "03", "07"] else "00"
        else:
            return tipo_doc if tipo_doc in ["01", "07"] else "00"
    
    def procesar_ruc_razon(self, ruc, razon):
        """Anti-bug: guarda y recupera paquetes RUC-Razón"""
        if ruc and razon:
            self.paquetes_ruc[ruc] = razon
        elif ruc and not razon:
            if ruc in self.paquetes_ruc:
                razon = self.paquetes_ruc[ruc]
        elif razon and not ruc:
            for ruc_guardado, razon_guardada in self.paquetes_ruc.items():
                if razon_guardada == razon:
                    ruc = ruc_guardado
                    break
        return ruc, razon
    
    def procesar_moneda_tc(self, moneda_txt, tc_txt):
        """Procesa moneda y tipo de cambio"""
        if moneda_txt == "USD":
            moneda_excel = "D"
            tc_valor = tc_txt if tc_txt > 0 else 1.0
        elif moneda_txt == "PEN":
            moneda_excel = "S"
            tc_valor = 1
        else:
            moneda_excel = moneda_txt
            tc_valor = tc_txt if tc_txt > 0 else ""
        return moneda_excel, tc_valor
    
    def calcular_tip_doc_iden(self, nro_doc, es_ventas=False):
        """Calcula Tip.Doc.Iden según cantidad de dígitos"""
        if es_ventas:
            longitud = len(nro_doc)
            if longitud == 11:
                return "6"  # RUC
            elif longitud == 8:
                return "1"  # DNI
            elif longitud == 12:
                return "4"  # Carnet de extranjería
            elif longitud == 15:
                return "7"  # Pasaporte
            else:
                return "0"
        else:
            return "6" if len(nro_doc) == 11 else "0"
    
    def convertir_todo(self):
        """Proceso principal automático"""
        print("=" * 60)
        print("  CONVERTIDOR AUTOMÁTICO SUNAT → SISCONT")
        print("=" * 60)
        print()
        
        self.crear_estructura_carpetas()
        archivos = self.buscar_archivos_zip()
        
        if not archivos:
            print("\n⚠ No hay archivos para procesar")
            return
        
        print(f"\n🔄 Procesando {len(archivos)} archivo(s)...\n")
        
        # NUEVO: Agrupar por identificador
        grupos = defaultdict(list)
        for info in archivos:
            grupos[info['identificador']].append(info)
        
        # Procesar cada grupo
        archivos_a_procesar = []
        
        for identificador, lista_archivos in grupos.items():
            if len(lista_archivos) == 1:
                # Solo un archivo, procesar directo
                archivos_a_procesar.append(lista_archivos[0])
            else:
                # Múltiples archivos duplicados
                print(f"⚠ Duplicados detectados para: {identificador}")
                
                for archivo in lista_archivos:
                    fecha_mas_reciente = archivo['fechas_ordenadas'][0] if archivo['fechas_ordenadas'] else "sin fechas"
                    # Convierte YYYYMMDD a DD/MM/YYYY para mostrar
                    if fecha_mas_reciente != "sin fechas":
                        fecha_mostrar = f"{fecha_mas_reciente[6:8]}/{fecha_mas_reciente[4:6]}/{fecha_mas_reciente[0:4]}"
                    else:
                        fecha_mostrar = fecha_mas_reciente
                    
                    print(f"  - {archivo['zip']}: {archivo['cantidad_filas_validas']} registros, fecha más reciente: {fecha_mostrar}")
                
                # Seleccionar el mejor
                mejor, razon = self.seleccionar_mejor_archivo(lista_archivos)
                print(f"  ✔ Seleccionado: {mejor['zip']} ({razon})\n")
                
                archivos_a_procesar.append(mejor)
        
        # Procesar archivos seleccionados
        for info in archivos_a_procesar:
            if info['tipo'] == 'compras':
                convertidor = ConvertidorCompras()
            else:
                convertidor = ConvertidorVentas()
            
            # Comparte la memoria de RUC entre conversores
            convertidor.paquetes_ruc = self.paquetes_ruc
            
            convertidor.procesar_lineas(
                lineas=info['lineas'],
                mes=info['mes'],
                mes_numero=info['mes_numero'],
                tipo=info['tipo'],
                empresa=info['empresa']
            )
        
        print("\n" + "=" * 60)
        print("🎉 CONVERSIÓN COMPLETADA")
        print("=" * 60)
        print(f"📂 Archivos organizados por empresa en carpetas individuales")


class ConvertidorCompras(ConvertidorSISCONT):
    """Convertidor para registro de compras"""
    
    def get_encabezados(self):
        """Encabezados para formato de compras"""
        return [
            "Vou.Origen", "Vou.Numero", "Vou.Fecha", "Doc", "Numero",
            "Fec.Doc", "Fec.Venc.", "Codigo", "B.I.O.G y E. (A)",
            "B.I.O.G.y E. y NO GRA. (B)", "B.I.O.G.sin D.C.FIS(C)",
            "AD. NO GRAV.", "I.S.C.", "IGV (A)", "IGV (B)", "IGV (C)",
            "OTROS TRIB.", "IMP. BOLSA", "Moneda", "TC", "Glosa",
            "Cta Gastos", "Cta IGV", "Cta O. Trib.", "Cta x Pagar",
            "C.Costo", "Presupuesto", "R.Doc", "R.numero", "R.Fecha",
            "D.Numero", "D.Fecha", "RUC", "R.Social", "Tipo",
            "Tip.Doc.Iden", "Medio de Pago", "Apellido 1", "Apellido 2",
            "Nombre", "T.Bien", "P.origen", "P.vou", "P.fecha",
            "P.fecha D.", "P.fecha V.", "P.cta cob", "P.m.pago",
            "P.doc", "P.num doc", "P.moneda", "P.tc", "P.monto",
            "P.glosa", "P.fe", "Retencion 0/1", "PDB ndes", "CodTasa",
            "Ind.Ret", "B.Imp", "IGV"
        ]
    
    def procesar_fila(self, c):
        """Procesa fila de compras"""
        serie = c[7].strip()
        numero = c[9].strip()
        serie_numero = f"{serie}-{numero}" if serie and numero else ""
        
        fecha_emision = c[4].strip()
        dia = self.extraer_dia(fecha_emision)
        
        tc_txt = self.a_float(c[26]) if len(c) > 26 else 1.0
        moneda_txt = c[25].strip()
        moneda_excel, tc_valor = self.procesar_moneda_tc(moneda_txt, tc_txt)
        
        nro_doc_id = c[12].strip()
        ruc_actual = nro_doc_id
        razon_actual = c[13].strip()
        ruc_actual, razon_actual = self.procesar_ruc_razon(ruc_actual, razon_actual)
        
        # Limpia RUC de caracteres inválidos
        ruc_actual = ruc_actual.replace("-", "").strip()
        if not ruc_actual or not ruc_actual.isdigit():
            ruc_actual = "0"
        
        tip_doc_iden = self.calcular_tip_doc_iden(ruc_actual, es_ventas=False)
        tipo_doc = self.validar_tipo_doc(c[6], es_ventas=False)
        
        fila = [""] * 60
        fila[0] = 1
        fila[1] = int(dia)
        fila[2] = fecha_emision
        fila[3] = int(tipo_doc)
        fila[4] = serie_numero
        fila[5] = fecha_emision
        fila[7] = int(ruc_actual)
        fila[8] = self.a_float(c[14])
        fila[9] = self.a_float(c[20])
        fila[13] = self.a_float(c[15])
        fila[18] = moneda_excel
        fila[19] = tc_valor
        fila[21] = 6011
        fila[22] = 40111
        fila[24] = 42121
        fila[32] = int(ruc_actual)
        fila[33] = razon_actual
        fila[34] = 1
        fila[35] = int(tip_doc_iden)
        
        return fila
    
    def procesar_lineas(self, lineas, mes, mes_numero, tipo, empresa):
        """Procesa las líneas y genera el Excel"""
        wb = Workbook()
        ws = wb.active
        ws.title = "SISCONT"
        ws.append(self.get_encabezados())
        
        filas_datos = []
        filas_descartadas = 0
        
        for linea in lineas:
            linea = linea.strip()
            if not linea:
                continue
            
            if (linea.startswith("Ruc|") or linea.startswith("RUC|") or
                "Razon Social|" in linea or "Apellidos y Nombres" in linea):
                continue
            
            columnas = linea.split("|")
            if len(columnas) < 26:
                continue
            
            # Valida que la fecha corresponda al mes esperado
            fecha_emision = columnas[4].strip()
            if not self.validar_mes_fila(fecha_emision, mes_numero):
                filas_descartadas += 1
                continue
            
            fila = self.procesar_fila(columnas)
            if fila:
                filas_datos.append(fila)
                
                # SOLO PARA COMPRAS: Crea fila clonada para el pago
                fila_pago = self.crear_fila_pago(fila)
                filas_datos.append(fila_pago)
        
        filas_datos.sort(key=lambda f: self.fecha_a_ordenar(f, 2))
        
        for fila in filas_datos:
            ws.append(fila)
        
        # Crea estructura de carpetas por empresa
        ruta_empresa = os.path.join("Empresas", empresa.upper(), tipo)
        os.makedirs(ruta_empresa, exist_ok=True)
        
        nombre_archivo = f"{empresa}-{mes}-{tipo}.xlsx"
        ruta_salida = os.path.join(ruta_empresa, nombre_archivo)
        wb.save(ruta_salida)
        
        mensaje = f"✔ Generado: {ruta_empresa}/{nombre_archivo}"
        if filas_descartadas > 0:
            mensaje += f" (🗑️ {filas_descartadas} fila(s) de otro mes descartadas)"
        print(mensaje)
    
    def crear_fila_pago(self, fila_original):
        """Crea fila clonada para el pago (42121 → 1011)"""
        # Clona toda la fila
        fila_pago = fila_original.copy()
        
        # Calcula el monto total (B.I.O.G (A) + IGV (A))
        monto_base = fila_original[8] if fila_original[8] else 0  # B.I.O.G y E. (A)
        monto_igv = fila_original[13] if fila_original[13] else 0  # IGV (A)
        monto_no_grav = fila_original[9] if fila_original[9] else 0  # B.I.O.G.y E. y NO GRA. (B)
        
        # Determina el monto según si tiene IGV o no
        if monto_base != 0 or monto_igv != 0:
            # Tiene IGV: suma base + IGV
            monto_total = self.a_float(str(monto_base)) + self.a_float(str(monto_igv))
        else:
            # No tiene IGV: usa el monto de NO GRA
            monto_total = self.a_float(str(monto_no_grav))
        
        # Limpia columnas monetarias
        fila_pago[8] = ""   # B.I.O.G y E. (A) = vacío
        fila_pago[9] = monto_total  # B.I.O.G.y E. y NO GRA. (B) = monto total (número)
        fila_pago[13] = ""  # IGV (A) = vacío
        
        # Cambia las cuentas contables (números)
        fila_pago[21] = 42121  # Cta Gastos = 42121 (cancelar deuda)
        fila_pago[22] = ""     # Cta IGV = vacío
        fila_pago[24] = 1011   # Cta x Pagar = 1011 (pago)
        
        return fila_pago


class ConvertidorVentas(ConvertidorSISCONT):
    """Convertidor para registro de ventas"""
    
    def get_encabezados(self):
        """Encabezados para formato de ventas"""
        return [
            "Vou.Origen", "Vou.Numero", "Vou.Fecha", "Doc", "Numero",
            "Fec.Doc", "Fec.Venc.", "Codigo", "Valor Exp.", "B.Imponible",
            "Inafecto", "Exonerado", "I.S.C.", "IGV", "OTROS TRIB.",
            "IMPUESTO A LAS BOLSAS", "Moneda", "TC", "Glosa",
            "Cta Ingreso", "Cta IGV", "Cta O. Trib.", "Cta x Cobrar",
            "C.Costo", "Presupuesto", "R.Doc", "R.numero", "R.Fecha",
            "RUC", "R.Social", "Tipo. 1/…/9", "Tip.Doc.Iden",
            "Medio de Pago", "Apellido 1", "Apellido 2", "Nombre",
            "P.origen", "P.vou", "P.fecha", "P.fecha D.", "P.fecha V.",
            "P.cta cob", "P.m.pago", "P.doc", "P.num doc", "P.moneda",
            "P.tc", "P.monto", "P.glosa", "P.fe"
        ]
    
    def procesar_fila(self, c):
        """Procesa fila de ventas"""
        serie = c[7].strip()
        numero = c[8].strip()
        serie_numero = f"{serie}-{numero}" if serie and numero else ""
        
        fecha_emision = c[4].strip()
        dia = self.extraer_dia(fecha_emision)
        
        tc_txt = self.a_float(c[27]) if len(c) > 27 else 1.0
        moneda_txt = c[26].strip()
        moneda_excel, tc_valor = self.procesar_moneda_tc(moneda_txt, tc_txt)
        
        nro_doc_id = c[11].strip()
        ruc_actual = nro_doc_id
        razon_actual = c[12].strip()
        ruc_actual, razon_actual = self.procesar_ruc_razon(ruc_actual, razon_actual)
        
        # Limpia RUC de caracteres inválidos (AÑADIR ESTO)
        ruc_actual = ruc_actual.replace("-", "").strip()
        if not ruc_actual or not ruc_actual.isdigit():
            ruc_actual = "0"
        
        tip_doc_iden = self.calcular_tip_doc_iden(ruc_actual, es_ventas=True)
        tipo_doc = self.validar_tipo_doc(c[6], es_ventas=True)
        
        fila = [""] * 50
        fila[0] = 2
        fila[1] = int(dia)
        fila[2] = fecha_emision
        fila[3] = int(tipo_doc)
        fila[4] = serie_numero
        fila[5] = fecha_emision
        fila[7] = int(ruc_actual)
        fila[8] = self.a_float(c[13])
        fila[9] = self.a_float(c[14])
        fila[10] = self.a_float(c[19])
        fila[11] = self.a_float(c[18])
        fila[12] = self.a_float(c[20])
        fila[13] = self.a_float(c[16])
        fila[16] = moneda_excel
        fila[17] = tc_valor
        fila[19] = 70111
        fila[20] = 40111
        fila[22] = 12121
        fila[28] = int(ruc_actual)
        fila[29] = razon_actual
        fila[30] = 2
        fila[31] = int(tip_doc_iden)
        
        return fila
    
    def procesar_lineas(self, lineas, mes, mes_numero, tipo, empresa):
        """Procesa las líneas y genera el Excel"""
        wb = Workbook()
        ws = wb.active
        ws.title = "SISCONT"
        ws.append(self.get_encabezados())
        
        filas_datos = []
        filas_descartadas = 0
        
        for linea in lineas:
            linea = linea.strip()
            if not linea:
                continue
            
            if (linea.startswith("Ruc|") or linea.startswith("RUC|") or
                "Razon Social|" in linea or "Apellidos y Nombres" in linea):
                continue
            
            columnas = linea.split("|")
            if len(columnas) < 26:
                continue
            
            # Valida que la fecha corresponda al mes esperado
            fecha_emision = columnas[4].strip()
            if not self.validar_mes_fila(fecha_emision, mes_numero):
                filas_descartadas += 1
                continue
            
            fila = self.procesar_fila(columnas)
            if fila:
                filas_datos.append(fila)
        
        filas_datos.sort(key=lambda f: self.fecha_a_ordenar(f, 2))
        
        for fila in filas_datos:
            ws.append(fila)
        
        # Crea estructura de carpetas por empresa
        ruta_empresa = os.path.join("Empresas", empresa.upper(), tipo)
        os.makedirs(ruta_empresa, exist_ok=True)
        
        nombre_archivo = f"{empresa}-{mes}-{tipo}.xlsx"
        ruta_salida = os.path.join(ruta_empresa, nombre_archivo)
        wb.save(ruta_salida)
        
        mensaje = f"✔ Generado: {ruta_empresa}/{nombre_archivo}"
        if filas_descartadas > 0:
            mensaje += f" (🗑️ {filas_descartadas} fila(s) de otro mes descartadas)"
        print(mensaje)


        
        

if __name__ == "__main__":
    convertidor = ConvertidorSISCONT()
    convertidor.convertir_todo()
