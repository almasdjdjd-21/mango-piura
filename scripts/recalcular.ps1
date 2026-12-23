# Abre el Excel con Excel, calcula todas las fórmulas, cuenta errores y guarda los valores.
$ruta = Join-Path (Split-Path $PSScriptRoot -Parent) "excel\Mango_Piura_Produccion_Cosecha.xlsx"
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$wb = $x.Workbooks.Open($ruta); $x.CalculateFull()
foreach ($ws in $wb.Worksheets) {
  $err = 0; foreach ($c in $ws.UsedRange.Cells) { if ($c.Text -like "#*") { $err++ } }
  "{0}: errores={1}" -f $ws.Name, $err
}
$r = $wb.Worksheets.Item("Resumen"); 7..14 | ForEach-Object { "{0} = {1}" -f $r.Cells.Item($_,1).Text, $r.Cells.Item($_,2).Text }
$c = $wb.Worksheets.Item("Controles"); $u = $c.UsedRange.Rows.Count; "Controles: " + $c.Cells.Item($u,2).Text
$n = $wb.Worksheets | Where-Object { $_.Name -like "El Ni*" } | Select-Object -First 1; 5..9 | ForEach-Object { "{0} | oct-dic {1} | var {2} | precio {3}" -f $n.Cells.Item($_,1).Text,$n.Cells.Item($_,2).Text,$n.Cells.Item($_,3).Text,$n.Cells.Item($_,4).Text }
$wb.Worksheets.Item(1).Activate(); $wb.Save(); $wb.Close(); $x.Quit()
