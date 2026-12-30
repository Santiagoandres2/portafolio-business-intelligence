from pathlib import Path
import pymysql
import pandas as pd
import win32com.client as win32


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


def rgb_to_bgr(r: int, g: int, b: int) -> int:
    return r + (g << 8) + (b << 16)


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_salida = proyecto / "reportes" / "Dashboard_Estudiantes_Dinamico.xlsx"

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
    )
    try:
        df = pd.read_sql("SELECT * FROM vw_estudiantes_bi;", conn)
    finally:
        conn.close()

    df["fecha_matricula"] = pd.to_datetime(df["fecha_matricula"])
    df["mes_num"] = df["fecha_matricula"].dt.month
    meses_es = {
        1: "01-Ene", 2: "02-Feb", 3: "03-Mar", 4: "04-Abr",
        5: "05-May", 6: "06-Jun", 7: "07-Jul", 8: "08-Ago",
        9: "09-Sep", 10: "10-Oct", 11: "11-Nov", 12: "12-Dic",
    }
    df["mes_matricula"] = df["mes_num"].map(meses_es)
    df["riesgo_critico"] = (
        (df["porcentaje_asistencia"] < 80) & (df["promedio_notas"] < 3.0)
    ).map({True: "Si", False: "No"})
    df["puntaje_icfes_2026"] = df["puntaje_icfes_2026"].astype("object").where(df["puntaje_icfes_2026"].notna(), None)
    df["fecha_matricula"] = df["fecha_matricula"].dt.strftime("%Y-%m-%d")

    cols = list(df.columns)
    data_rows = [
        [None if pd.isna(v) else v for v in row]
        for row in df.itertuples(index=False, name=None)
    ]

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False

    try:
        wb = xl.Workbooks.Add()
        # Asegurar 3 hojas: Dashboard, Tablas_Dinamicas, Base_Datos
        ws_dash = wb.Worksheets(1)
        ws_dash.Name = "Dashboard"
        ws_pt = wb.Worksheets.Add(After=ws_dash)
        ws_pt.Name = "Tablas_Dinamicas"
        ws_data = wb.Worksheets.Add(After=ws_pt)
        ws_data.Name = "Base_Datos"

        # Eliminar hojas sobrantes si existieran
        while wb.Worksheets.Count > 3:
            wb.Worksheets(wb.Worksheets.Count).Delete()

        # --- 1. Cargar Base_Datos ---
        n_rows = len(data_rows)
        n_cols = len(cols)
        ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(1, n_cols)).Value = [cols]
        ws_data.Range(ws_data.Cells(2, 1), ws_data.Cells(n_rows + 1, n_cols)).Value = data_rows

        rango_tabla = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(n_rows + 1, n_cols))
        list_obj = ws_data.ListObjects.Add(1, rango_tabla, None, 1)  # xlSrcRange=1, xlYes=1
        list_obj.Name = "TablaEstudiantes"
        ws_data.Columns.AutoFit()

        # --- 2. PivotCache único compartido ---
        pc = wb.PivotCaches().Create(SourceType=1, SourceData="TablaEstudiantes")

        # PT1: KPIs Globales (para vincular tarjetas dinámicas)
        pt_kpi = pc.CreatePivotTable(TableDestination=ws_pt.Range("A3"), TableName="PT_KPIs")
        f1 = pt_kpi.AddDataField(pt_kpi.PivotFields("id_estudiante"), "Total Estudiantes", -4112)  # xlCount
        f2 = pt_kpi.AddDataField(pt_kpi.PivotFields("es_retirado"), "Tasa Desercion", -4106)     # xlAverage
        f2.NumberFormat = "0.0%"
        f3 = pt_kpi.AddDataField(pt_kpi.PivotFields("promedio_notas"), "Promedio Notas", -4106)
        f3.NumberFormat = "0.00"
        f4 = pt_kpi.AddDataField(pt_kpi.PivotFields("porcentaje_asistencia"), "Asistencia Prom", -4106)
        f4.NumberFormat = "0.0"
        pt_kpi.DataPivotField.Orientation = 1  # xlRowField

        # PT2: Matrículas por Mes (Línea)
        pt_mes = pc.CreatePivotTable(TableDestination=ws_pt.Range("E3"), TableName="PT_Mes")
        pt_mes.PivotFields("mes_matricula").Orientation = 1
        pt_mes.AddDataField(pt_mes.PivotFields("id_estudiante"), "Matriculas", -4112)

        # PT3: Tasa de Deserción por Grado (Barras)
        pt_grado = pc.CreatePivotTable(TableDestination=ws_pt.Range("I3"), TableName="PT_Grado")
        pt_grado.PivotFields("grado").Orientation = 1
        fg = pt_grado.AddDataField(pt_grado.PivotFields("es_retirado"), "Desercion %", -4106)
        fg.NumberFormat = "0.0%"

        # PT4: Distribución por Estado (Dona)
        pt_estado = pc.CreatePivotTable(TableDestination=ws_pt.Range("M3"), TableName="PT_Estado")
        pt_estado.PivotFields("estado").Orientation = 1
        pt_estado.AddDataField(pt_estado.PivotFields("id_estudiante"), "Estudiantes", -4112)

        # PT5: Deserción por Medio de Transporte (Barras horizontales)
        pt_transp = pc.CreatePivotTable(TableDestination=ws_pt.Range("Q3"), TableName="PT_Transporte")
        pt_transp.PivotFields("medio_transporte").Orientation = 1
        ft = pt_transp.AddDataField(pt_transp.PivotFields("es_retirado"), "Desercion %", -4106)
        ft.NumberFormat = "0.0%"

        # --- 3. Estilizar hoja Dashboard ---
        ws_dash.Activate()
        xl.ActiveWindow.DisplayGridlines = False
        ws_dash.Range("A1:Z45").Interior.Color = rgb_to_bgr(240, 242, 247)

        # Título principal (estilo tarjeta morada/azul)
        titulo_shape = ws_dash.Shapes.AddShape(5, 16, 12, 310, 62)  # msoShapeRoundedRectangle=5
        titulo_shape.Fill.ForeColor.RGB = rgb_to_bgr(79, 55, 178)
        titulo_shape.Line.Visible = 0
        tf = titulo_shape.TextFrame2
        tf.TextRange.Text = "Dashboard - Análisis Estudiantes\nIndicadores BI en tiempo real"
        tf.TextRange.Font.Size = 13
        tf.TextRange.Font.Bold = -1
        tf.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(255, 255, 255)

        # Celdas ocultas/auxiliares en fila 2 para vincular tarjetas KPI a PT_KPIs
        ws_dash.Range("AA1").Value = "=Tablas_Dinamicas!B4"
        ws_dash.Range("AB1").Value = "=Tablas_Dinamicas!B5"
        ws_dash.Range("AC1").Value = "=Tablas_Dinamicas!B6"
        ws_dash.Range("AD1").Value = "=Tablas_Dinamicas!B7"
        ws_dash.Range("AA1").NumberFormat = "#,##0"
        ws_dash.Range("AB1").NumberFormat = "0.0%"
        ws_dash.Range("AC1").NumberFormat = "0.00"
        ws_dash.Range("AD1").NumberFormat = "0.0\"%\""

        kpis_info = [
            ("Total Estudiantes", "Dashboard!$AA$1", 340, rgb_to_bgr(67, 56, 202)),
            ("Tasa de Deserción", "Dashboard!$AB$1", 525, rgb_to_bgr(109, 40, 217)),
            ("Promedio Notas", "Dashboard!$AC$1", 710, rgb_to_bgr(79, 70, 229)),
            ("Asistencia Promedio", "Dashboard!$AD$1", 895, rgb_to_bgr(55, 48, 163)),
        ]
        for label, formula_ref, left_pos, color_rgb in kpis_info:
            card = ws_dash.Shapes.AddShape(5, left_pos, 12, 172, 62)
            card.Fill.ForeColor.RGB = color_rgb
            card.Line.Visible = 0

            val_box = ws_dash.Shapes.AddTextbox(1, left_pos + 10, 16, 152, 32)
            val_box.Fill.Visible = 0
            val_box.Line.Visible = 0
            val_box.DrawingObject.Formula = f"={formula_ref}"
            val_box.TextFrame2.TextRange.Font.Size = 18
            val_box.TextFrame2.TextRange.Font.Bold = -1
            val_box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(255, 255, 255)

            lbl_box = ws_dash.Shapes.AddTextbox(1, left_pos + 10, 48, 152, 22)
            lbl_box.Fill.Visible = 0
            lbl_box.Line.Visible = 0
            lbl_box.TextFrame2.TextRange.Text = label
            lbl_box.TextFrame2.TextRange.Font.Size = 10
            lbl_box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(225, 230, 255)

        # --- 4. Gráficos Dinámicos (PivotCharts) ---
        def crear_grafico(pt, left, top, width, height, chart_type, titulo, color_serie):
            ch_obj = ws_dash.ChartObjects().Add(left, top, width, height)
            ch = ch_obj.Chart
            ch.SetSourceData(pt.TableRange1)
            ch.ChartType = chart_type
            ch.HasTitle = True
            ch.ChartTitle.Text = titulo
            ch.ChartTitle.Font.Size = 11.5
            ch.ChartTitle.Font.Bold = True
            ch.ChartTitle.Font.Color = rgb_to_bgr(55, 48, 163)
            ch.ShowAllFieldButtons = False
            if chart_type != -4120:  # No dona
                ch.HasLegend = False
                if ch.SeriesCollection().Count >= 1:
                    s = ch.SeriesCollection(1)
                    s.Format.Fill.ForeColor.RGB = color_serie
                    s.Format.Line.ForeColor.RGB = color_serie
                    s.HasDataLabels = True
            else:
                ch.HasLegend = True
                ch.Legend.Position = -4107  # xlBottom
                if ch.SeriesCollection().Count >= 1:
                    ch.SeriesCollection(1).HasDataLabels = True
                    ch.SeriesCollection(1).DataLabels().ShowPercentage = True
                    ch.SeriesCollection(1).DataLabels().ShowValue = False
            return ch_obj

        # Fila media: Línea mensual + Barras por grado
        crear_grafico(pt_mes, 200, 92, 430, 215, 65, "Matrículas por Mes (2026)", rgb_to_bgr(79, 70, 229))       # xlLineMarkers=65
        crear_grafico(pt_grado, 645, 92, 422, 215, 51, "Tasa de Deserción (%) por Grado", rgb_to_bgr(91, 33, 182))  # xlColumnClustered=51

        # Fila inferior: Dona Estado + Barras Transporte
        crear_grafico(pt_estado, 200, 320, 320, 215, -4120, "Activos vs Retirados", rgb_to_bgr(79, 70, 229))  # xlDoughnut=-4120
        crear_grafico(pt_transp, 535, 320, 532, 215, 57, "Tasa de Deserción (%) por Medio de Transporte", rgb_to_bgr(67, 56, 202))  # xlBarClustered=57

        # --- 5. Segmentadores de Datos (Slicers) conectados a TODAS las Tablas Dinámicas ---
        todas_pts = [pt_kpi, pt_mes, pt_grado, pt_estado, pt_transp]
        slicers_config = [
            ("jornada", "Jornada", 16, 92, 170, 95, 2),
            ("nivel_educativo", "Nivel Educativo", 16, 198, 170, 110, 1),
            ("tiene_beca", "¿Tiene Beca?", 16, 319, 170, 90, 2),
            ("estrato", "Estrato", 16, 420, 170, 115, 3),
        ]

        for campo, caption, left, top, width, height, ncols in slicers_config:
            sc = wb.SlicerCaches.Add2(pt_kpi, campo)
            for pt in todas_pts[1:]:
                sc.PivotTables.AddPivotTable(pt)
            sl = sc.Slicers.Add(ws_dash, Name=f"Slicer_{campo}", Caption=caption, Top=top, Left=left, Width=width, Height=height)
            sl.NumberOfColumns = ncols

        # Ocultar columnas auxiliares AA:AD
        ws_dash.Columns("AA:AD").Hidden = True

        if ruta_salida.exists():
            ruta_salida.unlink()
        wb.SaveAs(str(ruta_salida))
        wb.Close(SaveChanges=False)
        print(f"Dashboard dinámico creado en: {ruta_salida}")
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()
