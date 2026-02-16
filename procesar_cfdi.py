"""
Script para procesar archivos XML CFDI de México
Extrae los datos a JSON y genera un archivo Excel con 2 pestañas
"""

import os
import json
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# Namespaces del CFDI
CFDI_NAMESPACES = {
    'cfdi': 'http://www.sat.gob.mx/cfd/4',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital'
}


def parsear_cfdi(xml_path):
    """
    Parsea un archivo XML CFDI y extrae todos los datos relevantes
    """
    try:
        tree = ET.parse(xml_path)
        root = tree.getroot()
        
        # Datos del comprobante principal
        comprobante = root
        
        # Extraer atributos del comprobante
        datos_comprobante = {
            'Version': comprobante.get('Version', ''),
            'Serie': comprobante.get('Serie', ''),
            'Folio': comprobante.get('Folio', ''),
            'Fecha': comprobante.get('Fecha', ''),
            'FormaPago': comprobante.get('FormaPago', ''),
            'MetodoPago': comprobante.get('MetodoPago', ''),
            'Moneda': comprobante.get('Moneda', ''),
            'TipoDeComprobante': comprobante.get('TipoDeComprobante', ''),
            'LugarExpedicion': comprobante.get('LugarExpedicion', ''),
            'Exportacion': comprobante.get('Exportacion', ''),
            'SubTotal': comprobante.get('SubTotal', '0'),
            'Descuento': comprobante.get('Descuento', '0'),
            'Total': comprobante.get('Total', '0'),
            'NoCertificado': comprobante.get('NoCertificado', ''),
            'Sello': comprobante.get('Sello', ''),
            'Certificado': comprobante.get('Certificado', ''),
        }
        
        # Datos del emisor
        emisor_elem = root.find('.//cfdi:Emisor', CFDI_NAMESPACES)
        datos_emisor = {}
        if emisor_elem is not None:
            datos_emisor = {
                'Rfc': emisor_elem.get('Rfc', ''),
                'Nombre': emisor_elem.get('Nombre', ''),
                'RegimenFiscal': emisor_elem.get('RegimenFiscal', '')
            }
        
        # Datos del receptor
        receptor_elem = root.find('.//cfdi:Receptor', CFDI_NAMESPACES)
        datos_receptor = {}
        if receptor_elem is not None:
            datos_receptor = {
                'Rfc': receptor_elem.get('Rfc', ''),
                'Nombre': receptor_elem.get('Nombre', ''),
                'DomicilioFiscalReceptor': receptor_elem.get('DomicilioFiscalReceptor', ''),
                'RegimenFiscalReceptor': receptor_elem.get('RegimenFiscalReceptor', ''),
                'UsoCFDI': receptor_elem.get('UsoCFDI', '')
            }
        
        # Datos del timbre fiscal digital (UUID)
        tfd_elem = root.find('.//tfd:TimbreFiscalDigital', CFDI_NAMESPACES)
        datos_tfd = {}
        uuid = ''
        if tfd_elem is not None:
            uuid = tfd_elem.get('UUID', '')
            datos_tfd = {
                'UUID': uuid,
                'FechaTimbrado': tfd_elem.get('FechaTimbrado', ''),
                'RfcProvCertif': tfd_elem.get('RfcProvCertif', ''),
                'SelloCFD': tfd_elem.get('SelloCFD', ''),
                'SelloSAT': tfd_elem.get('SelloSAT', ''),
                'NoCertificadoSAT': tfd_elem.get('NoCertificadoSAT', '')
            }
        
        # Impuestos a nivel de comprobante (buscar solo los que son hijos directos del comprobante, no los de los conceptos)
        impuestos_comprobante = {}
        # Buscar directamente el elemento Impuestos como hijo directo del comprobante (root)
        # Usar find() en lugar de .// para buscar solo hijos directos
        impuestos_elem = root.find('cfdi:Impuestos', CFDI_NAMESPACES)
        
        if impuestos_elem is not None:
            total_impuestos_trasladados = impuestos_elem.get('TotalImpuestosTrasladados', '0')
            total_impuestos_retenidos = impuestos_elem.get('TotalImpuestosRetenidos', '0')
            
            impuestos_comprobante = {
                'TotalImpuestosTrasladados': total_impuestos_trasladados,
                'TotalImpuestosRetenidos': total_impuestos_retenidos,
                'Traslados': [],
                'Retenciones': []
            }
            
            # Traslados (IVA)
            traslados_elem = impuestos_elem.find('.//cfdi:Traslados', CFDI_NAMESPACES)
            if traslados_elem is not None:
                for traslado in traslados_elem.findall('.//cfdi:Traslado', CFDI_NAMESPACES):
                    traslado_data = {
                        'Base': traslado.get('Base', '0'),
                        'Impuesto': traslado.get('Impuesto', ''),
                        'TipoFactor': traslado.get('TipoFactor', ''),
                        'TasaOCuota': traslado.get('TasaOCuota', '0'),
                        'Importe': traslado.get('Importe', '0')
                    }
                    impuestos_comprobante['Traslados'].append(traslado_data)
            
            # Retenciones
            retenciones_elem = impuestos_elem.find('.//cfdi:Retenciones', CFDI_NAMESPACES)
            if retenciones_elem is not None:
                for retencion in retenciones_elem.findall('.//cfdi:Retencion', CFDI_NAMESPACES):
                    retencion_data = {
                        'Base': retencion.get('Base', '0'),
                        'Impuesto': retencion.get('Impuesto', ''),
                        'TipoFactor': retencion.get('TipoFactor', ''),
                        'TasaOCuota': retencion.get('TasaOCuota', '0'),
                        'Importe': retencion.get('Importe', '0')
                    }
                    impuestos_comprobante['Retenciones'].append(retencion_data)
        
        # Conceptos (productos/servicios)
        conceptos = []
        conceptos_elem = root.find('.//cfdi:Conceptos', CFDI_NAMESPACES)
        if conceptos_elem is not None:
            for concepto in conceptos_elem.findall('.//cfdi:Concepto', CFDI_NAMESPACES):
                concepto_data = {
                    'ClaveProdServ': concepto.get('ClaveProdServ', ''),
                    'NoIdentificacion': concepto.get('NoIdentificacion', ''),
                    'Cantidad': concepto.get('Cantidad', '0'),
                    'ClaveUnidad': concepto.get('ClaveUnidad', ''),
                    'Unidad': concepto.get('Unidad', ''),
                    'Descripcion': concepto.get('Descripcion', ''),
                    'ValorUnitario': concepto.get('ValorUnitario', '0'),
                    'Descuento': concepto.get('Descuento', '0'),
                    'Importe': concepto.get('Importe', '0'),
                    'ObjetoImp': concepto.get('ObjetoImp', ''),
                    'Impuestos': {
                        'Traslados': [],
                        'Retenciones': []
                    }
                }
                
                # Impuestos del concepto
                impuestos_concepto = concepto.find('.//cfdi:Impuestos', CFDI_NAMESPACES)
                if impuestos_concepto is not None:
                    # Traslados del concepto
                    traslados_concepto = impuestos_concepto.find('.//cfdi:Traslados', CFDI_NAMESPACES)
                    if traslados_concepto is not None:
                        for traslado in traslados_concepto.findall('.//cfdi:Traslado', CFDI_NAMESPACES):
                            traslado_data = {
                                'Base': traslado.get('Base', '0'),
                                'Impuesto': traslado.get('Impuesto', ''),
                                'TipoFactor': traslado.get('TipoFactor', ''),
                                'TasaOCuota': traslado.get('TasaOCuota', '0'),
                                'Importe': traslado.get('Importe', '0')
                            }
                            concepto_data['Impuestos']['Traslados'].append(traslado_data)
                    
                    # Retenciones del concepto
                    retenciones_concepto = impuestos_concepto.find('.//cfdi:Retenciones', CFDI_NAMESPACES)
                    if retenciones_concepto is not None:
                        for retencion in retenciones_concepto.findall('.//cfdi:Retencion', CFDI_NAMESPACES):
                            retencion_data = {
                                'Base': retencion.get('Base', '0'),
                                'Impuesto': retencion.get('Impuesto', ''),
                                'TipoFactor': retencion.get('TipoFactor', ''),
                                'TasaOCuota': retencion.get('TasaOCuota', '0'),
                                'Importe': retencion.get('Importe', '0')
                            }
                            concepto_data['Impuestos']['Retenciones'].append(retencion_data)
                
                conceptos.append(concepto_data)
        
        # Calcular información adicional de productos
        cantidad_productos = len(conceptos)
        descripcion_producto_principal = ''
        
        if conceptos:
            # Buscar el producto con mayor importe
            producto_principal = max(conceptos, key=lambda x: float(x.get('Importe', '0') or '0'))
            descripcion_producto_principal = producto_principal.get('Descripcion', '')
        
        # Compilar todos los datos
        datos_completos = {
            'ArchivoXML': os.path.basename(xml_path),
            'UUID': uuid,
            'Comprobante': datos_comprobante,
            'Emisor': datos_emisor,
            'Receptor': datos_receptor,
            'Impuestos': impuestos_comprobante,
            'TimbreFiscalDigital': datos_tfd,
            'Conceptos': conceptos,
            'CantidadProductos': cantidad_productos,
            'DescripcionProductoPrincipal': descripcion_producto_principal
        }
        
        return datos_completos
    
    except Exception as e:
        print(f"Error al procesar {xml_path}: {str(e)}")
        return None


def procesar_xmls(carpeta_source='Dic_2025'):
    """
    Procesa todos los archivos XML de la carpeta especificada
    """
    carpeta = Path(carpeta_source)
    if not carpeta.exists():
        print(f"La carpeta {carpeta_source} no existe")
        return []
    
    # Buscar todos los archivos XML
    archivos_xml = list(carpeta.glob('*.xml'))
    
    if not archivos_xml:
        print(f"No se encontraron archivos XML en {carpeta_source}")
        return []
    
    print(f"Se encontraron {len(archivos_xml)} archivo(s) XML")
    
    datos_todos = []
    for xml_file in archivos_xml:
        print(f"Procesando: {xml_file.name}")
        datos = parsear_cfdi(xml_file)
        if datos:
            datos_todos.append(datos)
    
    return datos_todos


def generar_json(datos, archivo_salida='output.json'):
    """
    Genera un archivo JSON con todos los datos extraídos
    """
    with open(archivo_salida, 'w', encoding='utf-8') as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)
    
    print(f"JSON generado: {archivo_salida}")


def generar_excel(datos, archivo_salida='output.xlsx'):
    """
    Genera un archivo Excel con 2 pestañas:
    1. Detalle de Factura
    2. Productos
    """
    wb = Workbook()
    
    # Eliminar hoja por defecto
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # ===== PESTAÑA 1: DETALLE DE FACTURA =====
    ws_detalle = wb.create_sheet("Detalle de Factura")
    
    # Encabezados de la pestaña de detalle
    encabezados_detalle = [
        'UUID',
        'Serie',
        'Folio',
        'Fecha',
        'Tipo de Comprobante',
        'Forma de Pago',
        'Método de Pago',
        'Moneda',
        'SubTotal',
        'Descuento',
        'Total IVA',
        'Total',
        'Cantidad Productos',
        'Descripción Producto Principal',
        'Lugar de Expedición',
        'RFC Emisor',
        'Nombre Emisor',
        'Régimen Fiscal Emisor',
        'RFC Receptor',
        'Nombre Receptor',
        'Uso CFDI',
        'Domicilio Fiscal Receptor',
        'Régimen Fiscal Receptor',
        'Fecha Timbrado',
        'Archivo XML'
    ]
    
    # Escribir encabezados con formato
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    for col, encabezado in enumerate(encabezados_detalle, 1):
        cell = ws_detalle.cell(row=1, column=col, value=encabezado)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
    
    # Escribir datos
    for row_idx, factura in enumerate(datos, 2):
        ws_detalle.cell(row=row_idx, column=1, value=factura.get('UUID', ''))
        ws_detalle.cell(row=row_idx, column=2, value=factura.get('Comprobante', {}).get('Serie', ''))
        ws_detalle.cell(row=row_idx, column=3, value=factura.get('Comprobante', {}).get('Folio', ''))
        ws_detalle.cell(row=row_idx, column=4, value=factura.get('Comprobante', {}).get('Fecha', ''))
        ws_detalle.cell(row=row_idx, column=5, value=factura.get('Comprobante', {}).get('TipoDeComprobante', ''))
        ws_detalle.cell(row=row_idx, column=6, value=factura.get('Comprobante', {}).get('FormaPago', ''))
        ws_detalle.cell(row=row_idx, column=7, value=factura.get('Comprobante', {}).get('MetodoPago', ''))
        ws_detalle.cell(row=row_idx, column=8, value=factura.get('Comprobante', {}).get('Moneda', ''))
        
        # Convertir a número si es posible
        subtotal = factura.get('Comprobante', {}).get('SubTotal', '0')
        descuento = factura.get('Comprobante', {}).get('Descuento', '0')
        total_iva = factura.get('Impuestos', {}).get('TotalImpuestosTrasladados', '0')
        total = factura.get('Comprobante', {}).get('Total', '0')
        ws_detalle.cell(row=row_idx, column=9, value=float(subtotal) if subtotal else 0)
        ws_detalle.cell(row=row_idx, column=10, value=float(descuento) if descuento else 0)
        ws_detalle.cell(row=row_idx, column=11, value=float(total_iva) if total_iva else 0)
        ws_detalle.cell(row=row_idx, column=12, value=float(total) if total else 0)
        
        # Agregar cantidad de productos y descripción del producto principal
        cantidad_productos = factura.get('CantidadProductos', 0)
        descripcion_producto_principal = factura.get('DescripcionProductoPrincipal', '')
        ws_detalle.cell(row=row_idx, column=13, value=cantidad_productos)
        ws_detalle.cell(row=row_idx, column=14, value=descripcion_producto_principal)
        
        ws_detalle.cell(row=row_idx, column=15, value=factura.get('Comprobante', {}).get('LugarExpedicion', ''))
        ws_detalle.cell(row=row_idx, column=16, value=factura.get('Emisor', {}).get('Rfc', ''))
        ws_detalle.cell(row=row_idx, column=17, value=factura.get('Emisor', {}).get('Nombre', ''))
        ws_detalle.cell(row=row_idx, column=18, value=factura.get('Emisor', {}).get('RegimenFiscal', ''))
        ws_detalle.cell(row=row_idx, column=19, value=factura.get('Receptor', {}).get('Rfc', ''))
        ws_detalle.cell(row=row_idx, column=20, value=factura.get('Receptor', {}).get('Nombre', ''))
        ws_detalle.cell(row=row_idx, column=21, value=factura.get('Receptor', {}).get('UsoCFDI', ''))
        ws_detalle.cell(row=row_idx, column=22, value=factura.get('Receptor', {}).get('DomicilioFiscalReceptor', ''))
        ws_detalle.cell(row=row_idx, column=23, value=factura.get('Receptor', {}).get('RegimenFiscalReceptor', ''))
        ws_detalle.cell(row=row_idx, column=24, value=factura.get('TimbreFiscalDigital', {}).get('FechaTimbrado', ''))
        ws_detalle.cell(row=row_idx, column=25, value=factura.get('ArchivoXML', ''))
    
    # Ajustar ancho de columnas
    for col in range(1, len(encabezados_detalle) + 1):
        ws_detalle.column_dimensions[ws_detalle.cell(row=1, column=col).column_letter].width = 20
    
    # ===== PESTAÑA 2: PRODUCTOS =====
    ws_productos = wb.create_sheet("Productos")
    
    # Encabezados de la pestaña de productos
    encabezados_productos = [
        'UUID Factura',
        'Folio',
        'Fecha Factura',
        'RFC Emisor',
        'Nombre Emisor',
        'Clave Prod/Serv',
        'No. Identificación',
        'Cantidad',
        'Clave Unidad',
        'Unidad',
        'Descripción',
        'Valor Unitario',
        'Descuento',
        'Importe',
        'Objeto Impuesto',
        'IVA Base',
        'IVA Tasa',
        'IVA Importe'
    ]
    
    # Escribir encabezados con formato
    for col, encabezado in enumerate(encabezados_productos, 1):
        cell = ws_productos.cell(row=1, column=col, value=encabezado)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
    
    # Escribir datos de productos
    row_idx = 2
    for factura in datos:
        uuid = factura.get('UUID', '')
        folio = factura.get('Comprobante', {}).get('Folio', '')
        fecha = factura.get('Comprobante', {}).get('Fecha', '')
        rfc_emisor = factura.get('Emisor', {}).get('Rfc', '')
        nombre_emisor = factura.get('Emisor', {}).get('Nombre', '')
        
        conceptos = factura.get('Conceptos', [])
        for concepto in conceptos:
            ws_productos.cell(row=row_idx, column=1, value=uuid)
            ws_productos.cell(row=row_idx, column=2, value=folio)
            ws_productos.cell(row=row_idx, column=3, value=fecha)
            ws_productos.cell(row=row_idx, column=4, value=rfc_emisor)
            ws_productos.cell(row=row_idx, column=5, value=nombre_emisor)
            ws_productos.cell(row=row_idx, column=6, value=concepto.get('ClaveProdServ', ''))
            ws_productos.cell(row=row_idx, column=7, value=concepto.get('NoIdentificacion', ''))
            
            # Convertir a número si es posible
            cantidad = concepto.get('Cantidad', '0')
            valor_unitario = concepto.get('ValorUnitario', '0')
            descuento = concepto.get('Descuento', '0')
            importe = concepto.get('Importe', '0')
            ws_productos.cell(row=row_idx, column=8, value=float(cantidad) if cantidad else 0)
            ws_productos.cell(row=row_idx, column=9, value=concepto.get('ClaveUnidad', ''))
            ws_productos.cell(row=row_idx, column=10, value=concepto.get('Unidad', ''))
            ws_productos.cell(row=row_idx, column=11, value=concepto.get('Descripcion', ''))
            ws_productos.cell(row=row_idx, column=12, value=float(valor_unitario) if valor_unitario else 0)
            ws_productos.cell(row=row_idx, column=13, value=float(descuento) if descuento else 0)
            ws_productos.cell(row=row_idx, column=14, value=float(importe) if importe else 0)
            ws_productos.cell(row=row_idx, column=15, value=concepto.get('ObjetoImp', ''))
            
            # Extraer IVA del concepto (traslados con Impuesto="002")
            iva_base = '0'
            iva_tasa = '0'
            iva_importe = '0'
            traslados = concepto.get('Impuestos', {}).get('Traslados', [])
            for traslado in traslados:
                if traslado.get('Impuesto', '') == '002':  # IVA
                    iva_base = traslado.get('Base', '0')
                    iva_tasa = traslado.get('TasaOCuota', '0')
                    iva_importe = traslado.get('Importe', '0')
                    break
            
            ws_productos.cell(row=row_idx, column=16, value=float(iva_base) if iva_base else 0)
            ws_productos.cell(row=row_idx, column=17, value=float(iva_tasa) if iva_tasa else 0)
            ws_productos.cell(row=row_idx, column=18, value=float(iva_importe) if iva_importe else 0)
            
            row_idx += 1
    
    # Ajustar ancho de columnas
    for col in range(1, len(encabezados_productos) + 1):
        ws_productos.column_dimensions[ws_productos.cell(row=1, column=col).column_letter].width = 20
    
    # Congelar primera fila en ambas hojas
    ws_detalle.freeze_panes = 'A2'
    ws_productos.freeze_panes = 'A2'
    
    # Guardar archivo
    wb.save(archivo_salida)
    print(f"Excel generado: {archivo_salida}")


def main():
    """
    Función principal
    """
    print("=" * 60)
    print("PROCESADOR DE CFDI - MÉXICO")
    print("=" * 60)
    print()
    
    # Procesar archivos XML
    datos = procesar_xmls('Dic_2025')
    
    if not datos:
        print("No se encontraron datos para procesar")
        return
    
    print(f"\nTotal de facturas procesadas: {len(datos)}")
    print()
    
    # Generar JSON
    print("Generando archivo JSON...")
    generar_json(datos, 'output.json')
    
    # Generar Excel
    print("Generando archivo Excel...")
    generar_excel(datos, 'output.xlsx')
    
    print()
    print("=" * 60)
    print("PROCESO COMPLETADO")
    print("=" * 60)


if __name__ == '__main__':
    main()
