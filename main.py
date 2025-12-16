import os
import xml.etree.ElementTree as ET
import pandas as pd
import html
import datetime

# CONFIGURACIÓN
timestamp = datetime.datetime.now().strftime("%d%m%Y_%H%M%S")
carpeta_xml = 'c:/miscreaciones/xmlfac/mis_facturas'
archivo_salida = f'c:/miscreaciones/xmlfac/reporte_facturas_{timestamp}.xlsx'
print (archivo_salida)

def limpiar_tag(tag):
    """Elimina namespaces: {http://...}etiqueta -> etiqueta"""
    if '}' in tag:
        return tag.split('}', 1)[1]
    return tag

def convertir_valor(clave, valor):
    """
    Intenta convertir valores a números (float) SOLO si el nombre del campo
    sugiere que es dinero o cantidad. Evita romper RUCs, códigos o teléfonos.
    """
    # Palabras clave que indican que el campo es numérico/dinero
    palabras_dinero = [
        'total', 'precio', 'importe', 'valor', 'baseimponible', 
        'cantidad', 'descuento', 'propina', 'tarifa', 'impuesto'
    ]
    
    clave_lower = clave.lower()
    
    # Solo convertimos si el nombre del campo parece dinero
    if any(palabra in clave_lower for palabra in palabras_dinero):
        try:
            return float(valor)
        except ValueError:
            return valor # Si falla, devuelve el original
            
    # Si no es dinero (ej: RUC, teléfono, código, fecha), se queda como texto
    return valor

def aplanar_nodo(elemento, padre_key='', sep='_', excluir_tags=None):
    if excluir_tags is None:
        excluir_tags = []
        
    items = {}
    tag_limpio = limpiar_tag(elemento.tag)
    
    if tag_limpio in excluir_tags:
        return {}

    clave_actual = f"{padre_key}{sep}{tag_limpio}" if padre_key else tag_limpio

    # 1. Extraer y convertir texto
    if elemento.text and elemento.text.strip():
        texto_raw = elemento.text.strip()
        # AQUI aplicamos la conversión inteligente
        items[clave_actual] = convertir_valor(clave_actual, texto_raw)

    # 2. Extraer atributos
    for k, v in elemento.attrib.items():
        if k == 'nombre': 
             clave_actual = f"{clave_actual}_{v}"
        else:
             # También intentamos convertir atributos si parecen números
             nombre_atrib = f"{clave_actual}_{k}"
             items[nombre_atrib] = convertir_valor(nombre_atrib, v)

    # 3. Recorrer hijos
    conteo_tags = {}
    for hijo in elemento:
        tag_hijo = limpiar_tag(hijo.tag)
        
        if tag_hijo in excluir_tags:
            continue
            
        conteo_tags[tag_hijo] = conteo_tags.get(tag_hijo, 0) + 1
        
        suffix = ""
        if conteo_tags[tag_hijo] > 1:
            suffix = f"_{conteo_tags[tag_hijo]}"
            
        items.update(aplanar_nodo(hijo, clave_actual + suffix, sep=sep, excluir_tags=excluir_tags))
        
    return items

def extraer_xml_factura(root_externo):
    """Busca y decodifica el XML interno si es necesario"""
    for elem in root_externo.iter():
        if limpiar_tag(elem.tag) == 'comprobante':
            if elem.text:
                xml_texto = html.unescape(elem.text) 
                try:
                    return ET.fromstring(xml_texto)
                except ET.ParseError:
                    return None
    return None

def procesar_carpeta():
    lista_cabeceras = []
    lista_detalles = []
    contador_id = 1 
    
    if not os.path.exists(carpeta_xml):
        print(f"Creando carpeta '{carpeta_xml}'.")
        os.makedirs(carpeta_xml)
        return

    archivos = [f for f in os.listdir(carpeta_xml) if f.lower().endswith('.xml')]
    print(f"Procesando {len(archivos)} archivos...")

    for nombre_archivo in archivos:
        ruta_completa = os.path.join(carpeta_xml, nombre_archivo)
        
        try:
            tree_externo = ET.parse(ruta_completa)
            root_externo = tree_externo.getroot()
            
            tag_raiz = limpiar_tag(root_externo.tag)
            root_factura = None

            if tag_raiz == 'factura':
                root_factura = root_externo
            else:
                root_factura = extraer_xml_factura(root_externo)
            
            if root_factura is None:
                continue

            # --- CABECERA ---
            datos_cabecera = aplanar_nodo(root_factura, excluir_tags=['detalles', 'Signature'])
            datos_cabecera['ID_FACTURA'] = contador_id
            datos_cabecera['NOMBRE_ARCHIVO'] = nombre_archivo
            
            if tag_raiz != 'factura':
                for elem in root_externo.iter():
                    tag = limpiar_tag(elem.tag)
                    if tag in ['fechaAutorizacion', 'numeroAutorizacion']:
                        datos_cabecera[f"AUTORIZACION_{tag}"] = elem.text
            
            lista_cabeceras.append(datos_cabecera)
            
            # --- DETALLES ---
            nodo_detalles = None
            for elem in root_factura.iter():
                if limpiar_tag(elem.tag) == 'detalles':
                    nodo_detalles = elem
                    break
            
            if nodo_detalles is not None:
                for detalle in nodo_detalles:
                    datos_producto = aplanar_nodo(detalle)
                    datos_producto['ID_FACTURA'] = contador_id
                    datos_producto['NOMBRE_ARCHIVO'] = nombre_archivo 
                    lista_detalles.append(datos_producto)
            
            contador_id += 1
            
        except Exception as e:
            print(f"Error en {nombre_archivo}: {e}")

    # --- GUARDAR EXCEL ---
    if lista_cabeceras:
        df_cabecera = pd.DataFrame(lista_cabeceras)
        df_detalles = pd.DataFrame(lista_detalles)
        
        # Ordenar columnas
        cols_base = ['ID_FACTURA', 'NOMBRE_ARCHIVO']
        
        cols_restantes_cab = sorted([c for c in df_cabecera.columns if c not in cols_base])
        df_cabecera = df_cabecera[cols_base + cols_restantes_cab]
        
        if not df_detalles.empty:
            cols_restantes_det = sorted([c for c in df_detalles.columns if c not in cols_base])
            df_detalles = df_detalles[cols_base + cols_restantes_det]

        with pd.ExcelWriter(archivo_salida, engine='openpyxl') as writer:
            df_cabecera.to_excel(writer, sheet_name='Facturas_Resumen', index=False)
            if not df_detalles.empty:
                df_detalles.to_excel(writer, sheet_name='Productos_Detalle', index=False)
                
        print(f"\n¡Listo! Generado: {archivo_salida}")
    else:
        print("\nNo se encontraron datos.")

if __name__ == "__main__":
    procesar_carpeta()