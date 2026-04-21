# Mapa de migración VB6 -> C# WinForms

## Punto de entrada actual

- VB6: `FacturasALD.vbp` -> `frmLogin.frm` / `Form1.frm`.
- C# (nuevo): `FacturasALD.WinForms/Program.cs` -> `LoginForm.cs`.

## Equivalencias iniciales

| VB6 | C# WinForms | Estado |
|---|---|---|
| `frmLogin.frm` | `LoginForm.cs` | Migrado base |
| `ModGlobal.EncryptString` | `Services/LegacyCipher.cs` | Migrado literal |
| `SaveSetting/GetSetting` | `Services/LocalPreferences.cs` | Reemplazado por JSON local |
| SQL con `ADODB.Recordset` | `Services/AuthService.cs` | Migrado a `SqlClient` parametrizado |

## Próximos formularios recomendados

1. `Form1.frm` (núcleo de carga de facturas).
2. `FrmEmpresas.frm`.
3. `FrmExportacion.frm`.
4. `FrmApartarFactura.frm`.

## Estrategia para controles OCX

- `MSCOMCTL.OCX` -> `ListView`, `TreeView`, `ImageList` nativos.
- `TABCTL32.OCX` -> `TabControl` de WinForms.
- `MSADODC.OCX` -> repositorios/servicios con `SqlClient`.
- OCX específicos de terceros (`todg8`, `axview`, etc.) -> evaluar reemplazo comercial o encapsulado en módulo aislado.
