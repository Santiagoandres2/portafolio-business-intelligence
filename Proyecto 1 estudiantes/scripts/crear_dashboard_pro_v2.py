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


def rgb(r: int, g: int, b: int) -> int:
    return r + (g << 8) + (b << 16)


def aplicar_sombra(shape, blur=10, offset_y=3, transp=0.84):
    try:
        sh = shape.Shadow
        sh.Visible = -1
        sh.Blur = blur
        sh.OffsetX = 0
        sh.OffsetY = offset_y
        sh.Transparency = transp
        sh.ForeColor.RGB = rgb(15, 23, 42)
    except Exception:
        pass


def crear_tarjeta_degradada(ws, left, top, width, height, c1, c2, radio=0.18):
    sh = ws.Shapes.AddShape(5, left, top, width, height)  # msoShapeRoundedRectangle
    try:
        sh.Adjustments.Item(1)
        sh.Adjustments.SetItem(1, radio)
    except Exception:
        pass
    sh.Fill.TwoColorGradient(3, 1)  # DiagonalUp
    sh.Fill.ForeColor.RGB = c1
    sh.Fill.BackColor.RGB = c2
    sh.Line.Visible = 0
    aplicar_sombra(sh, blur=10, offset_y=3, transp=0.80)
    return sh


def crear_contenedor_grafico(ws, left, top, width, height, titulo):
    # Tarjeta blanca redondeada con sombra suave
    card = ws.Shapes.AddShape(5, left, top + 12, width, height - 12)
    try:
        card.Adjustments.SetItem(1, 0.06)
    except Exception:
        pass
    card.Fill.ForeColor.RGB = rgb(255, 255, 255)
    card.Line.ForeColor.RGB = rgb(226, 232, 240)
    card.Line.Weight = 0.75
    aplicar_sombra(card, blur=12, offset_y=4, transp=0.86)

    # Píldora de título morado-índigo arriba a la izquierda (estilo dashboard ejecutivo)
    pill_w = min(width - 28, max(195, len(titulo) * 7.2 + 28))
    pill = crear_tarjeta_degradada(
        ws, left + 12, top, pill_w, 27,
        rgb(55, 48, 163), rgb(124, 58, 237), radio=0.30
    )
    tf = pill.TextFrame2
    tf.TextRange.Text = titulo
    tf.TextRange.Font.Name = "Segoe UI"
    tf.TextRange.Font.Size = 10.5
    tf.TextRange.Font.Bold = -1
    tf.TextRange.Font.Fill.ForeColor.RGB = rgb(255, 255, 255)
    tf.MarginLeft = 10
    tf.VerticalAnchor = 3  # msoAnchorMiddle
    return card


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_salida = proyecto / "reportes" / "Dashboard_Estudiantes_Pro_v2.xlsx"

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
    meses_es = {
        1: "01-Ene", 2: "02-Feb", 3: "03-Mar", 4: "04-Abr",
        5: "05-May", 6: "06-Jun", 7: "07-Jul", 8: "08-Ago",
        9: "09-Sep", 10: "10-Oct", 11: "11-Nov", 12: "12-Dic",
    }
    df["mes_matricula"] = df["fecha_matricula"].dt.month.map(meses_es)
    df["estrato_lbl"] = "Estrato " + df["estrato"].astype(str)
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
        ws_dash = wb.Worksheets(1)
        ws_dash.Name = "Dashboard"
        ws_pt = wb.Worksheets.Add(After=ws_dash)
        ws_pt.Name = "Tablas_Dinamicas"
        ws_data = wb.Worksheets.Add(After=ws_pt)
        ws_data.Name = "Base_Datos"

        while wb.Worksheets.Count > 3:
            wb.Worksheets(wb.Worksheets.Count).Delete()

        # --- 1. Base de datos oficial ---
        n_rows = len(data_rows)
        n_cols = len(cols)
        ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(1, n_cols)).Value = [cols]
        ws_data.Range(ws_data.Cells(2, 1), ws_data.Cells(n_rows + 1, n_cols)).Value = data_rows
        rango_tabla = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(n_rows + 1, n_cols))
        list_obj = ws_data.ListObjects.Add(1, rango_tabla, None, 1)
        list_obj.Name = "TablaEstudiantes"
        ws_data.Columns.AutoFit()

        # --- 2. PivotCache y 6 Tablas Dinámicas ---
        pc = wb.PivotCaches().Create(SourceType=1, SourceData="TablaEstudiantes")

        # PT1: KPIs Globales
        pt_kpi = pc.CreatePivotTable(TableDestination=ws_pt.Range("A3"), TableName="PT_KPIs")
        pt_kpi.AddDataField(pt_kpi.PivotFields("id_estudiante"), "Total Estudiantes", -4112)
        f_des = pt_kpi.AddDataField(pt_kpi.PivotFields("es_retirado"), "Tasa Desercion", -4106)
        f_des.NumberFormat = "0.0%"
        f_not = pt_kpi.AddDataField(pt_kpi.PivotFields("promedio_notas"), "Promedio Notas", -4106)
        f_not.NumberFormat = "0.00"
        f_asi = pt_kpi.AddDataField(pt_kpi.PivotFields("porcentaje_asistencia"), "Asistencia Prom", -4106)
        f_asi.NumberFormat = "0.0"
        f_icf = pt_kpi.AddDataField(pt_kpi.PivotFields("puntaje_icfes_2026"), "ICFES 2026", -4106)
        f_icf.NumberFormat = "0.0"
        pt_kpi.DataPivotField.Orientation = 1

        # PT2: Matrículas por Mes
        pt_mes = pc.CreatePivotTable(TableDestination=ws_pt.Range("E3"), TableName="PT_Mes")
        pt_mes.PivotFields("mes_matricula").Orientation = 1
        pt_mes.AddDataField(pt_mes.PivotFields("id_estudiante"), "Matriculas", -4112)

        # PT3: Deserción por Grado
        pt_grado = pc.CreatePivotTable(TableDestination=ws_pt.Range("I3"), TableName="PT_Grado")
        pt_grado.PivotFields("grado").Orientation = 1
        fg = pt_grado.AddDataField(pt_grado.PivotFields("es_retirado"), "Desercion %", -4106)
        fg.NumberFormat = "0.0%"

        # PT4: Activos vs Retirados (Dona)
        pt_estado = pc.CreatePivotTable(TableDestination=ws_pt.Range("M3"), TableName="PT_Estado")
        pt_estado.PivotFields("estado").Orientation = 1
        pt_estado.AddDataField(pt_estado.PivotFields("id_estudiante"), "Estudiantes", -4112)

        # PT5: Estudiantes por Estrato (Barras horizontales)
        pt_estrato = pc.CreatePivotTable(TableDestination=ws_pt.Range("Q3"), TableName="PT_Estrato")
        pt_estrato.PivotFields("estrato_lbl").Orientation = 1
        pt_estrato.AddDataField(pt_estrato.PivotFields("id_estudiante"), "Estudiantes", -4112)

        # PT6: Deserción por Medio de Transporte
        pt_transp = pc.CreatePivotTable(TableDestination=ws_pt.Range("U3"), TableName="PT_Transporte")
        pt_transp.PivotFields("medio_transporte").Orientation = 1
        ft = pt_transp.AddDataField(pt_transp.PivotFields("es_retirado"), "Desercion %", -4106)
        ft.NumberFormat = "0.0%"

        # --- 3. Lienzo Dashboard ---
        ws_dash.Activate()
        xl.ActiveWindow.DisplayGridlines = False
        xl.ActiveWindow.Zoom = 85
        ws_dash.Range("A1:AD45").Interior.Color = rgb(235, 238, 245)

        # Panel lateral izquierdo para Filtros
        sidebar = ws_dash.Shapes.AddShape(5, 14, 14, 186, 566)
        try:
            sidebar.Adjustments.SetItem(1, 0.04)
        except Exception:
            pass
        sidebar.Fill.ForeColor.RGB = rgb(255, 255, 255)
        sidebar.Line.ForeColor.RGB = rgb(226, 232, 240)
        aplicar_sombra(sidebar, blur=12, offset_y=4, transp=0.86)

        side_hdr = crear_tarjeta_degradada(
            ws_dash, 24, 24, 166, 36,
            rgb(30, 27, 75), rgb(79, 70, 229), radio=0.25
        )
        side_hdr.TextFrame2.TextRange.Text = "FILTROS BI"
        side_hdr.TextFrame2.TextRange.Font.Name = "Segoe UI"
        side_hdr.TextFrame2.TextRange.Font.Size = 11.5
        side_hdr.TextFrame2.TextRange.Font.Bold = -1
        side_hdr.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(255, 255, 255)
        side_hdr.TextFrame2.VerticalAnchor = 3
        side_hdr.TextFrame2.TextRange.ParagraphFormat.Alignment = 2  # Center

        # --- 4. Banner Superior + 5 Tarjetas KPI Dinámicas ---
        banner = crear_tarjeta_degradada(
            ws_dash, 214, 14, 260, 74,
            rgb(49, 46, 129), rgb(124, 58, 237), radio=0.18
        )
        b_title = ws_dash.Shapes.AddTextbox(1, 226, 22, 238, 30)
        b_title.Fill.Visible = 0
        b_title.Line.Visible = 0
        b_title.TextFrame2.TextRange.Text = "Dashboard Estudiantes"
        b_title.TextFrame2.TextRange.Font.Name = "Segoe UI"
        b_title.TextFrame2.TextRange.Font.Size = 15.5
        b_title.TextFrame2.TextRange.Font.Bold = -1
        b_title.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(255, 255, 255)

        b_sub = ws_dash.Shapes.AddTextbox(1, 226, 52, 238, 24)
        b_sub.Fill.Visible = 0
        b_sub.Line.Visible = 0
        b_sub.TextFrame2.TextRange.Text = "San Mateo Apóstol • Seguimiento BI 2026"
        b_sub.TextFrame2.TextRange.Font.Name = "Segoe UI"
        b_sub.TextFrame2.TextRange.Font.Size = 9
        b_sub.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(224, 231, 255)

        # Celdas auxiliares ocultas en AF1:AJ1 para las tarjetas KPI
        ws_dash.Range("AF1").Value = "=Tablas_Dinamicas!B4"
        ws_dash.Range("AG1").Value = "=Tablas_Dinamicas!B5"
        ws_dash.Range("AH1").Value = "=Tablas_Dinamicas!B6"
        ws_dash.Range("AI1").Value = "=Tablas_Dinamicas!B7"
        ws_dash.Range("AJ1").Value = "=IFERROR(Tablas_Dinamicas!B8, 0)"

        ws_dash.Range("AF1").NumberFormat = "#,##0"
        ws_dash.Range("AG1").NumberFormat = "0.0%"
        ws_dash.Range("AH1").NumberFormat = "0.00"
        ws_dash.Range("AI1").NumberFormat = "0.0\"%\""
        ws_dash.Range("AJ1").NumberFormat = "0.0"

        kpis = [
            ("Total Estudiantes", "Dashboard!$AF$1", rgb(55, 48, 163), rgb(99, 102, 241)),
            ("Tasa Deserción", "Dashboard!$AG$1", rgb(153, 27, 27), rgb(220, 38, 38)),
            ("Promedio Notas", "Dashboard!$AH$1", rgb(76, 29, 149), rgb(139, 92, 246)),
            ("Asistencia Prom.", "Dashboard!$AI$1", rgb(30, 64, 175), rgb(59, 130, 246)),
            ("ICFES 2026 (G11)", "Dashboard!$AJ$1", rgb(15, 118, 110), rgb(20, 184, 166)),
        ]

        kpi_x = 486
        kpi_w = 148
        kpi_gap = 12
        for idx, (label, ref, c1, c2) in enumerate(kpis):
            x = kpi_x + idx * (kpi_w + kpi_gap)
            crear_tarjeta_degradada(ws_dash, x, 14, kpi_w, 74, c1, c2, radio=0.18)

            v_box = ws_dash.Shapes.AddTextbox(1, x + 8, 21, kpi_w - 16, 36)
            v_box.Fill.Visible = 0
            v_box.Line.Visible = 0
            v_box.DrawingObject.Formula = f"={ref}"
            v_box.TextFrame2.TextRange.Font.Name = "Segoe UI"
            v_box.TextFrame2.TextRange.Font.Size = 20
            v_box.TextFrame2.TextRange.Font.Bold = -1
            v_box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(255, 255, 255)
            v_box.TextFrame2.TextRange.ParagraphFormat.Alignment = 2

            l_box = ws_dash.Shapes.AddTextbox(1, x + 8, 58, kpi_w - 16, 22)
            l_box.Fill.Visible = 0
            l_box.Line.Visible = 0
            l_box.TextFrame2.TextRange.Text = label
            l_box.TextFrame2.TextRange.Font.Name = "Segoe UI"
            l_box.TextFrame2.TextRange.Font.Size = 9.5
            l_box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(238, 242, 255)
            l_box.TextFrame2.TextRange.ParagraphFormat.Alignment = 2

        # --- 5. Función auxiliar para montar gráficos transparentes sobre tarjetas blancas ---
        def montar_grafico(pt, left, top, width, height, chart_type, titulo, color_primario, es_linea=False, es_dona=False):
            crear_contenedor_grafico(ws_dash, left, top, width, height, titulo)

            ch_obj = ws_dash.ChartObjects().Add(left + 10, top + 34, width - 20, height - 42)
            ch = ch_obj.Chart
            ch.SetSourceData(pt.TableRange1)
            ch.ChartType = chart_type
            ch.HasTitle = False
            ch.ShowAllFieldButtons = False

            # Transparente para fundirse con la tarjeta blanca
            ch.ChartArea.Format.Fill.Visible = 0
            ch.ChartArea.Format.Line.Visible = 0
            ch.PlotArea.Format.Fill.Visible = 0
            ch.PlotArea.Format.Line.Visible = 0

            if es_dona:
                ch.HasLegend = True
                ch.Legend.Position = -4107  # Bottom
                ch.Legend.Font.Name = "Segoe UI"
                ch.Legend.Font.Size = 9.5
                try:
                    ch.ChartGroups(1).DoughnutHoleSize = 62
                except Exception:
                    pass
                if ch.SeriesCollection().Count >= 1:
                    s = ch.SeriesCollection(1)
                    s.HasDataLabels = True
                    dl = s.DataLabels()
                    dl.ShowPercentage = True
                    dl.ShowValue = False
                    dl.Font.Name = "Segoe UI"
                    dl.Font.Size = 10
                    dl.Font.Bold = True
                    dl.Font.Color = rgb(255, 255, 255)
                    try:
                        # Activo (Índigo) vs Retirado (Coral)
                        s.Points(1).Format.Fill.ForeColor.RGB = rgb(79, 70, 229)
                        s.Points(2).Format.Fill.ForeColor.RGB = rgb(225, 29, 72)
                    except Exception:
                        pass
            else:
                ch.HasLegend = False
                # Limpiar ejes
                try:
                    ax_val = ch.Axes(2)  # xlValue
                    ax_val.HasMajorGridlines = False
                    ax_val.TickLabels.Font.Name = "Segoe UI"
                    ax_val.TickLabels.Font.Size = 8.5
                    ax_val.TickLabels.Font.Color = rgb(100, 116, 139)
                    ax_val.Format.Line.Visible = 0
                except Exception:
                    pass
                try:
                    ax_cat = ch.Axes(1)  # xlCategory
                    ax_cat.TickLabels.Font.Name = "Segoe UI"
                    ax_cat.TickLabels.Font.Size = 8.5
                    ax_cat.TickLabels.Font.Color = rgb(51, 65, 85)
                    ax_cat.Format.Line.ForeColor.RGB = rgb(203, 213, 225)
                except Exception:
                    pass

                if ch.SeriesCollection().Count >= 1:
                    s = ch.SeriesCollection(1)
                    s.HasDataLabels = True
                    dl = s.DataLabels()
                    dl.Font.Name = "Segoe UI"
                    dl.Font.Size = 8.5
                    dl.Font.Bold = True
                    dl.Font.Color = rgb(30, 41, 59)

                    if es_linea:
                        s.Format.Line.ForeColor.RGB = color_primario
                        s.Format.Line.Weight = 2.5
                        s.Smooth = True
                        s.MarkerStyle = 8  # xlMarkerStyleCircle
                        s.MarkerSize = 6
                        s.MarkerForegroundColor = color_primario
                        s.MarkerBackgroundColor = rgb(255, 255, 255)
                    else:
                        s.Format.Fill.ForeColor.RGB = color_primario
                        s.Format.Line.Visible = 0
                        try:
                            ch.ChartGroups(1).GapWidth = 45
                        except Exception:
                            pass

        # --- Fila 1 de Gráficos (2 tarjetas anchas) ---
        montar_grafico(
            pt_mes, 214, 102, 515, 232, 65,
            "Evolución Mensual de Matrículas (2026)",
            rgb(79, 70, 229), es_linea=True
        )
        montar_grafico(
            pt_grado, 742, 102, 532, 232, 51,
            "Tasa de Deserción (%) por Grado",
            rgb(109, 40, 217)
        )

        # --- Fila 2 de Gráficos (3 tarjetas balanceadas) ---
        montar_grafico(
            pt_estado, 214, 348, 300, 232, -4120,
            "Estado: Activos vs Retirados",
            rgb(79, 70, 229), es_dona=True
        )
        montar_grafico(
            pt_estrato, 527, 348, 365, 232, 57,
            "Estudiantes por Estrato",
            rgb(55, 48, 163)
        )
        montar_grafico(
            pt_transp, 905, 348, 369, 232, 57,
            "Deserción (%) por Medio de Transporte",
            rgb(124, 58, 237)
        )

        # --- 6. Segmentadores de Datos (Slicers) conectados a las 6 Tablas Dinámicas ---
        todas_pts = [pt_kpi, pt_mes, pt_grado, pt_estado, pt_estrato, pt_transp]
        slicers_cfg = [
            ("jornada", "Jornada", 24, 70, 166, 92, 2),
            ("nivel_educativo", "Nivel Educativo", 24, 172, 166, 118, 1),
            ("tiene_beca", "¿Tiene Beca?", 24, 300, 166, 90, 2),
            ("estrato", "Estrato", 24, 400, 166, 168, 2),
        ]

        for campo, caption, left, top, width, height, ncols in slicers_cfg:
            sc = wb.SlicerCaches.Add2(pt_kpi, campo)
            for pt in todas_pts[1:]:
                sc.PivotTables.AddPivotTable(pt)
            sl = sc.Slicers.Add(ws_dash, Name=f"Slicer_{campo}", Caption=caption, Top=top, Left=left, Width=width, Height=height)
            sl.NumberOfColumns = ncols
            try:
                sl.Style = "SlicerStyleDark5"
            except Exception:
                pass

        ws_dash.Columns("AF:AJ").Hidden = True
        ws_dash.Range("A1").Select()

        if ruta_salida.exists():
            ruta_salida.unlink()
        wb.SaveAs(str(ruta_salida))
        wb.Close(SaveChanges=False)
        print(f"Dashboard Pro v2 generado exitosamente en: {ruta_salida}")
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()
