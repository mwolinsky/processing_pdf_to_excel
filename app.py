import os
import re
from flask import Flask, request, render_template, send_file
import pdfplumber
import pandas as pd
from werkzeug.utils import secure_filename
import shutil
import zipfile
import matplotlib
matplotlib.use('Agg')  # Use non-interactive backend
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.backends.backend_pdf import PdfPages
import numpy as np

app = Flask(__name__)

# Crear directorios para archivos temporales
# En producción, usar directorio temporal del sistema si es necesario
UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp')
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    # Asegurar permisos de escritura
    os.chmod(UPLOAD_FOLDER, 0o777)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

def cleanup_old_files():
    """Limpia archivos temporales antiguos"""
    for filename in os.listdir(UPLOAD_FOLDER):
        filepath = os.path.join(UPLOAD_FOLDER, filename)
        try:
            if os.path.isfile(filepath):
                os.unlink(filepath)
            elif os.path.isdir(filepath):
                shutil.rmtree(filepath)
        except Exception as e:
            print(f"Error limpiando archivo {filepath}: {e}")

def process_pdf(pdf_path):
    import re
    import pdfplumber
    import pandas as pd

    with pdfplumber.open(pdf_path) as pdf:
        # Extract all tables from all pages
        all_tables = []
        for page in pdf.pages:
            tables = page.extract_tables()
            if tables:
                all_tables.extend(tables)
        
        if not all_tables:
            raise ValueError("No se encontraron tablas en el PDF")
            
        # Combine all tables
        raw_table = []
        headers = all_tables[0][0]  # Get headers from first table
        raw_table.append(headers)
        
        # Add data rows from all tables
        for table in all_tables:
            # Skip header row if it's not the first table
            start_idx = 1 if table[0] == headers else 0
            raw_table.extend(table[start_idx:])

        # Convert to DataFrame
        df_raw = pd.DataFrame(raw_table)

        # Process headers
        header = df_raw.iloc[0].tolist()
        df_data = df_raw.iloc[1:].reset_index(drop=True)

        # Process data into lists
        lists = []
        for col in range(df_data.shape[1]):
            values = '\n'.join(df_data.iloc[:, col].values)
            values_list = [x.strip() for x in values.strip().split('\n') if x.strip() != '']
            lists.append(values_list)

        # Get maximum rows
        n_rows = max(len(l) for l in lists)

        # Fill shorter lists
        lists = [l + ['']*(n_rows-len(l)) for l in lists]

        # Create final DataFrame
        df_final = pd.DataFrame({header[i]: lists[i] for i in range(len(header))})

        # Extract totals using regex
        text = ""
        for page in pdf.pages:
            text += page.extract_text() + "\n"

        # Patrón regex para encontrar los totales
        pattern = r'(Subtotal Cotización|Bonificación|Subtotal Neto|IVA|Total Cotización)\s*:\s*([\d.,]+)'
        matches = re.findall(pattern, text)

        # Convertimos los resultados en diccionario
        resultados = {label: float(valor.replace(',', '').replace('.', '', valor.count('.')-1)) for label, valor in matches}

        # Calcular porcentaje de bonificación correctamente
        if "Bonificación" in resultados and "Subtotal Cotización" in resultados:
            try:
                pct_bonificacion = resultados["Bonificación"] / resultados["Subtotal Cotización"]
            except ZeroDivisionError:
                pct_bonificacion = 0
        else:
            pct_bonificacion = 0

        # Convert numeric columns
        df_final["Cantidad"] = pd.to_numeric(df_final["Cantidad"], errors="coerce")
        df_final["Precio_Unit"] = pd.to_numeric(df_final["Precio Unit"], errors="coerce")
        df_final["% Desc."] = pd.to_numeric(df_final["% Desc."], errors="coerce").fillna(0)
        df_final["% IVA"] = pd.to_numeric(df_final["% IVA"], errors="coerce").fillna(0)
        df_final["Importe"] = pd.to_numeric(df_final["Importe"], errors="coerce").fillna(0)

        # Calcular Precio Lista (sin bonificación ni descuento)
        df_final["Precio_Lista"] = df_final["Cantidad"] * df_final["Precio_Unit"]

        # Calcular Precio Neto (aplicando bonificación sobre el precio con descuento)
        df_final["Precio Neto"] = df_final["Importe"] * (1 - pct_bonificacion)

        # Calcular Precio Neto Unitario
        df_final["Precio Neto Unitario"] = df_final["Precio Neto"] / df_final["Cantidad"]

        # Calcular IVA: Precio Neto * (%IVA/100)
        df_final["IVA Calculado"] = df_final["Precio Neto"] * (df_final["% IVA"] / 100)

        # Calcular Precio con Impuestos
        df_final["Precio con Impuestos"] = df_final["Precio Neto"] + df_final["IVA Calculado"]

        # Para mostrar en la tabla, el precio unitario neto
        df_final["Precio"] = df_final["Precio Neto Unitario"]

        # Calcular Subtotal: suma de Precio Neto
        subtotal = round(pd.to_numeric(df_final["Precio Neto"], errors="coerce").sum(), 4)

        # Calcular IVA por tipo
        precio_neto_21 = pd.to_numeric(df_final.loc[df_final["% IVA"] == 21, "Precio Neto"].replace("", 0), errors="coerce").fillna(0)
        iva_21 = round((precio_neto_21 * 0.21).sum(), 4)
        precio_neto_105 = pd.to_numeric(df_final.loc[df_final["% IVA"] == 10.5, "Precio Neto"].replace("", 0), errors="coerce").fillna(0)
        iva_105 = round((precio_neto_105 * 0.105).sum(), 4)

        # Calcular Total: suma de Precio con Impuestos
        total = round(pd.to_numeric(df_final["Precio con Impuestos"], errors="coerce").sum(), 4)

        # Crear DataFrame resumen
        resumen_df = pd.DataFrame({
            "Concepto": ["Subtotal", "IVA 21%", "IVA 10.5%", "Total"],
            "Importe": [subtotal, iva_21, iva_105, total]
        })

        print(pct_bonificacion)
        # Crear DataFrame de resultado final
        df_result = df_final[["Descripción Artículo", "Desc. Adicional", "Cantidad", "Precio", "% IVA", "Precio Neto"]].copy()
        df_result["Cantidad"] = df_result["Cantidad"].round(4)
        df_result["Precio"] = df_result["Precio"].round(4)
        df_result["% IVA"] = df_result["% IVA"].round(4)
        df_result["Precio Neto"] = df_result["Precio Neto"].round(4)

        return df_result, resumen_df

def generate_excel(df_result, resumen_df, razon_social, nro_cotizacion, fecha):
    # Create Excel file in our tmp directory
    excel_filename = f"temp_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    excel_path = os.path.join(app.config['UPLOAD_FOLDER'], excel_filename)
    
    # Write to Excel with formatting
    with pd.ExcelWriter(excel_path, engine="xlsxwriter") as writer:
        workbook = writer.book
        worksheet = workbook.add_worksheet('Hoja1')
        
        # Ocultar líneas de grilla
        worksheet.hide_gridlines(2)  # Ocultar líneas de grilla en pantalla e impresión
        
        # Configurar altura de filas para el header
        worksheet.set_row(0, 35)  # Altura aumentada para el texto más grande
        worksheet.set_row(1, 45)  # Altura aumentada para el logo más grande
        
        # Crear franja azul para el header
        header_bg_format = workbook.add_format({
            'bg_color': '#14324B'
        })
        
        # Aplicar fondo azul a las primeras dos filas
        for col in range(12):  # A hasta L
            worksheet.write(0, col, '', header_bg_format)
            worksheet.write(1, col, '', header_bg_format)
        
        # Crear header con el nombre de la empresa y cotización
        # Formato para el nombre de la empresa
        company_name_format = workbook.add_format({
            'bold': True,
            'font_size': 28,  # Tamaño más grande para el nombre
            'font_name': 'Montserrat',  # Tipografía más moderna
            'align': 'center',
            'valign': 'vcenter',
            'font_color': 'white',
            'bg_color': '#14324B'
        })
        
        # Formato para "Cotización"
        subtitle_format = workbook.add_format({
            'font_size': 16,  # Tamaño más pequeño para el subtítulo
            'font_name': 'Montserrat',
            'align': 'center',
            'valign': 'vcenter',
            'font_color': 'white',
            'bg_color': '#14324B'
        })
        
        # Insertar textos
        worksheet.merge_range('A1:L1', 'Acquatrade Sudamericana S.A', company_name_format)
        worksheet.merge_range('A2:L2', 'Cotización', subtitle_format)
        
        # Configurar anchos de columna uniformes después del logo
        worksheet.set_column('A:L', 15)    # Todas las columnas con el mismo ancho
        
        # Formats para la tabla (con bordes)
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': '#14324B',
            'font_color': 'white',
            'border': 1,
            'align': 'center',
            'valign': 'vcenter',
            'text_wrap': True
        })
        
        cell_format = workbook.add_format({
            'border': 1,
            'align': 'left',
            'valign': 'vcenter',
            'text_wrap': True
        })
        
        alt_row_format = workbook.add_format({
            'border': 1,
            'bg_color': '#F0F0F0',
            'align': 'left',
            'valign': 'vcenter',
            'text_wrap': True
        })
        
        # Formatos SIN bordes para información general
        label_format = workbook.add_format({
            'bold': True,
            'align': 'left',
            'valign': 'vcenter'
        })
        
        value_format = workbook.add_format({
            'align': 'left',
            'valign': 'vcenter'
        })
        
        total_label_format = workbook.add_format({
            'bold': True,
            'align': 'left',
            'valign': 'vcenter'
        })
        
        total_value_format = workbook.add_format({
            'bold': True,
            'align': 'right',
            'valign': 'vcenter',
            'num_format': '"$"#,##0.00" USD"'
        })
        
        # Agregar espacio después del header
        worksheet.set_row(2, 5)  # Fila vacía pequeña (después de las 2 filas del header)
        worksheet.set_row(3, 5)  # Fila vacía pequeña
        
        # Client information (sin bordes, con mejor espaciado)
        info_row = 4
        worksheet.write(info_row, 0, 'Razón social:', label_format)
        worksheet.write(info_row, 1, razon_social, value_format)
        worksheet.write(info_row, 4, 'N° de cotiz:', label_format)
        worksheet.write(info_row, 5, nro_cotizacion, value_format)
        
        worksheet.write(info_row + 1, 0, 'CUIT:', label_format)
        worksheet.write(info_row + 1, 1, cuit, value_format)
        worksheet.write(info_row + 1, 4, 'Fecha:', label_format)
        worksheet.write(info_row + 1, 5, fecha, value_format)
        
        # Agregar más espacio antes de la tabla
        worksheet.set_row(6, 10)  # Fila vacía antes de la tabla
        
        # Start table at row 8 (ajustado por el nuevo header)
        start_row = 8
        
        # Write column headers
        for col, value in enumerate(df_result.columns):
            worksheet.write(start_row - 1, col, value, header_format)
        
        # Write data with alternating row colors (solo la tabla tiene bordes)
        for row_idx, row in enumerate(df_result.values):
            row_format = alt_row_format if row_idx % 2 else cell_format
            for col_idx, value in enumerate(row):
                worksheet.write(row_idx + start_row, col_idx, value, row_format)
        
        # Agregar espacio después de la tabla
        worksheet.set_row(start_row + len(df_result), 10)
        
        # Calcular posición para totales (lado derecho)
        total_start_col = len(df_result.columns) - 2  # Dos columnas desde la derecha
        total_row = start_row + len(df_result) + 2
        
        # Write totals en el lado derecho (sin bordes)
        for idx, (concepto, importe) in enumerate(resumen_df.values):
            worksheet.write(total_row + idx, total_start_col, concepto, total_label_format)
            worksheet.write(total_row + idx, total_start_col + 1, importe, total_value_format)
        
        # Agregar espacio antes de las condiciones
        conditions_row = total_row + len(resumen_df) + 2
        conditions = [
            "Condiciones comerciales:",
            "• Validez de la presente cotización: 3 días corridos.",
            "• Precios expresados en dólares.",
            "• Forma de pago: a convenir.",
            "• Entrega: sujeta a disponibilidad de stock."
        ]
        
        condition_format = workbook.add_format({
            'align': 'left',
            'valign': 'vcenter'
        })
        
        condition_title_format = workbook.add_format({
            'bold': True,
            'align': 'left',
            'valign': 'vcenter'
        })
        
        for idx, condition in enumerate(conditions):
            format_to_use = condition_title_format if idx == 0 else condition_format
            worksheet.write(conditions_row + idx, 0, condition, format_to_use)
        
        # Footer (centrado arriba de las condiciones)
        # El footer debe ir ARRIBA de las condiciones, ocupando todas las columnas de la tabla
        # Para asegurarnos de que está arriba de todo, lo ponemos antes del bloque de condiciones, con 2 filas de espacio antes
        for idx, col in enumerate(df_result.columns):
            # Calcular el ancho máximo necesario
            header_width = len(str(col))
            max_content_width = 0
            
            # Revisar el contenido de cada celda en la columna
            for value in df_result[col]:
                content_width = len(str(value))
                if content_width > max_content_width:
                    max_content_width = content_width
            
            # Usar el mayor entre header y contenido, con un mínimo de 10 y máximo de 50
            optimal_width = max(header_width, max_content_width) + 3
            final_width = min(max(optimal_width, 10), 50)
            
            worksheet.set_column(idx, idx, final_width)
        
        # Ajustar altura de filas de la tabla para texto largo
        for row_idx in range(len(df_result)):
            worksheet.set_row(start_row + row_idx, 20)  # Altura mínima para texto
    
    return excel_path, excel_filename

def agregar_flete(resumen_df, flete):
    """Suma el flete (USD, sin IVA) debajo del total de la cotización de Tango."""
    iva_flete = round(flete * 0.21, 4)
    total = resumen_df.loc[resumen_df["Concepto"] == "Total", "Importe"].iloc[0]
    extra = pd.DataFrame({
        "Concepto": ["Flete", "IVA flete 21%", "Total"],
        "Importe": [flete, iva_flete, round(total + flete + iva_flete, 4)]
    })
    # Con flete, el total de Tango pasa a ser un subtotal y el total final incluye el flete
    base = resumen_df.replace({"Concepto": {"Subtotal": "Neto", "Total": "Subtotal"}})
    return pd.concat([base, extra], ignore_index=True)

def generate_pdf(df_result, resumen_df, razon_social, nro_cotizacion, fecha):
    # Create PDF file in our tmp directory
    pdf_filename = f"temp_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], pdf_filename)
    
    # Set up matplotlib to not display plots
    plt.ioff()
    
    # Calculate how many rows we can fit per page
    rows_per_page = 30  # Aumentado para más items por página0
    total_rows = len(df_result)
    total_pages = -(-total_rows // rows_per_page)  # Ceiling division
    # Si la última hoja tiene demasiados renglones, los totales van en una hoja aparte
    if total_rows - (total_pages - 1) * rows_per_page > 22:
        total_pages += 1
    
    # Create PDF with matplotlib - multiple pages approach
    with PdfPages(pdf_path) as pdf:
        # Headers and column setup (constants)
        headers = ['Descripción Artículo', 'Desc. Adicional', 'Cantidad', 'Precio', '% IVA', 'Precio Neto']
        col_widths = [3.0, 2.0, 1.0, 1.0, 0.8, 1.2]
        col_starts = [0.5, 3.5, 5.5, 6.5, 7.5, 8.3]
        header_height = 0.3
        row_height = 0.25  # Reduced for more compact rows
        
        for page in range(total_pages):
            fig = plt.figure(figsize=(8.3, 11.7))  # A4 portrait
            ax = fig.add_subplot(111)
            ax.set_xlim(0, 10)
            ax.set_ylim(0, 12)
            ax.axis('off')
            
            # Header background
            header_rect = patches.Rectangle((0, 11.2), 10, 0.8, linewidth=0, 
                                          facecolor='#14324B', alpha=1)
            ax.add_patch(header_rect)
            
            # Company name and subtitle
            ax.text(5, 11.75, 'Acquatrade Sudamericana S.A', 
                    horizontalalignment='center', verticalalignment='center',
                    fontsize=18, color='white', weight='bold')
            ax.text(5, 11.4, 'Cotización', 
                   horizontalalignment='center', verticalalignment='center',
                   fontsize=14, color='white', weight='normal')
            
            # Client information
            ax.text(0.5, 10.8, f'Razón social: {razon_social}', fontsize=10)
            ax.text(0.5, 10.6, f'N° de cotiz: {nro_cotizacion}', fontsize=10)
            ax.text(7.5, 10.8, f'Fecha: {fecha}', fontsize=10)
            
            # Page number
            if total_pages > 1:
                ax.text(6.5, 10.75, f'Página {page + 1}/{total_pages}', 
                       horizontalalignment='right', fontsize=10, color='white')
            
            # Table setup
            table_y = 9.9
            
            # Draw table headers
            for i, (header, start, width) in enumerate(zip(headers, col_starts, col_widths)):
                if page * rows_per_page >= total_rows:
                    break
                rect = patches.Rectangle((start, table_y), width, header_height, 
                                       facecolor='#14324B', edgecolor='black', linewidth=1)
                ax.add_patch(rect)
                ax.text(start + width/2, table_y + header_height/2, header, 
                       ha='center', va='center', fontsize=8, color='white', weight='bold')
            
            # Calculate row range for this page
            start_row = page * rows_per_page
            end_row = min((page + 1) * rows_per_page, total_rows)
            start_row = min(start_row, end_row)
            
            # Draw table data
            for idx, row_data in enumerate(df_result.values[start_row:end_row]):
                y_pos = table_y - header_height - (idx * row_height)
                
                for col_idx, (value, start, width) in enumerate(zip(row_data, col_starts, col_widths)):
                    # Cell border
                    border = patches.Rectangle((start, y_pos), width, row_height, 
                                             facecolor='white', edgecolor='lightgray', linewidth=0.3)
                    ax.add_patch(border)
                    
                    # Cell text
                    text_value = str(value) if pd.notna(value) else ""
                    if len(text_value) > int(width * 12):  # Aumentado para más caracteres
                        text_value = text_value[:int(width * 12)-3] + "..."
                    
                    # Align numbers right, text left for descriptions
                    if col_idx >= 2:  # Numeric columns
                        ax.text(start + width - 0.05, y_pos + row_height/2, text_value, 
                               ha='right', va='center', fontsize=6.5)
                    else:  # Description columns
                        ax.text(start + 0.1, y_pos + row_height/2, text_value, 
                               ha='left', va='center', fontsize=6.5)
            
            # Only show totals and conditions on the last page
            if page == total_pages - 1:
                # Totals section
                totals_y = table_y - header_height - (end_row - start_row) * row_height - 0.8
                
                ax.text(7.0, totals_y + 0.5, 'TOTALES', fontsize=12, weight='bold')
                
                # Los totales van resaltados: el final en banda oscura, el intermedio en celeste suave
                y = totals_y
                for i, (concepto, importe) in enumerate(resumen_df.values):
                    es_final = i == len(resumen_df) - 1
                    es_total = concepto == "Subtotal" and i > 0
                    color, tamano = 'black', 9
                    if es_final or es_total:
                        alto = 0.42 if es_final else 0.32
                        y -= (alto - 0.25) / 2
                        ax.add_patch(patches.Rectangle(
                            (3.4, y - alto / 2), 6.3, alto, linewidth=0,
                            facecolor='#14324B' if es_final else '#DCEAF7'))
                        color, tamano = ('white', 12) if es_final else ('#14324B', 10.5)
                    etiqueta = concepto.upper() if es_final else concepto
                    ax.text(3.6, y, f'{etiqueta}:', fontsize=tamano, weight='bold', color=color, va='center')
                    ax.text(9.5, y, f'${importe:,.2f} USD', fontsize=tamano, weight='bold', color=color, ha='right', va='center')
                    y -= 0.25 if not es_total else 0.3
                
                # Conditions
                cond_y = y - 0.5
                conditions = [
                    "Condiciones comerciales:",
                    "• Validez de la presente cotización: 3 días corridos.",
                    "• Precios expresados en dólares.",
                    "• Forma de pago: a convenir.",
                    "• Entrega: sujeta a disponibilidad de stock."
                ]
                
                for i, condition in enumerate(conditions):
                    weight = 'bold' if i == 0 else 'normal'
                    ax.text(0.5, cond_y - (i * 0.18), condition, fontsize=9, weight=weight)
            
            # Save page
            pdf.savefig(fig, bbox_inches='tight', dpi=300, facecolor='white', edgecolor='none')
            plt.close(fig)
    
    return pdf_path, pdf_filename

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    try:
        # Limpiar archivos temporales antiguos
        cleanup_old_files()
        
        if 'file' not in request.files:
            return 'No file uploaded', 400
        
        file = request.files['file']
        if file.filename == '':
            return 'No file selected', 400
        
        if not file.filename.lower().endswith('.pdf'):
            return 'Only PDF files are allowed', 400
        
        # Get form data
        razon_social = request.form.get('razon_social', '')
        cuit = request.form.get('cuit', '')
        nro_cotizacion = request.form.get('nro_cotizacion', '')
        fecha = request.form.get('fecha', '')
        
        try:
            flete = float(request.form.get('flete') or 0)
        except ValueError:
            return 'El flete tiene que ser un número en USD', 400
        if not 0 <= flete < float('inf'):
            return 'El flete no puede ser negativo', 400
        
        # Create a unique filename
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # Process PDF
        df_result, resumen_df = process_pdf(filepath)
        
        if flete > 0:
            resumen_df = agregar_flete(resumen_df, flete)
        
        # Generate PDF only
        pdf_path, pdf_filename = generate_pdf(df_result, resumen_df, razon_social, nro_cotizacion, fecha)
        
        # Clean up original PDF file
        os.unlink(filepath)
        
        # Rename file to match original PDF name
        base_filename = os.path.splitext(filename)[0]
        final_pdf_filename = base_filename + '.pdf'
        final_pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], final_pdf_filename)
        
        # Move the generated file to final name
        shutil.move(pdf_path, final_pdf_path)
        
        # Send PDF file
        return send_file(
            final_pdf_path,
            as_attachment=True,
            download_name=final_pdf_filename,
            mimetype='application/pdf'
        )
    
    except Exception as e:
        # Clean up files in case of error
        if 'filepath' in locals() and os.path.exists(filepath):
            os.unlink(filepath)
        if 'final_excel_path' in locals() and os.path.exists(final_excel_path):
            os.unlink(final_excel_path)
        if 'final_pdf_path' in locals() and os.path.exists(final_pdf_path):
            os.unlink(final_pdf_path)
        if 'zip_path' in locals() and os.path.exists(zip_path):
            os.unlink(zip_path)
        return str(e), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
