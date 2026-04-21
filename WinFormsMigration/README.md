# Migración inicial de VB6 a C# WinForms

Este directorio contiene un **arranque de migración** para llevar `FacturasALD` desde VB6 a WinForms en C#.

## Qué incluye

- Proyecto WinForms (`FacturasALD.WinForms.csproj`) en .NET 8 para Windows.
- `LoginForm` migrado desde `frmLogin.frm` con los flujos principales:
  - Validación de usuario/clave.
  - Conteo de intentos.
  - Cambio de contraseña.
  - Persistencia del último usuario (equivalente a `GetSetting/SaveSetting`).
- `LegacyCipher` con implementación C# de `EncryptString("scn1004", ..., 1)` de VB6.
- `AuthService` para encapsular acceso a datos de autenticación.

## Importante

Esta migración es incremental. Faltan piezas del sistema VB6 original:

- Formularios adicionales (`Form1.frm`, `FrmEmpresas.frm`, etc.).
- Módulos globales y estado compartido de VB6.
- Dependencias COM/OCX externas y equivalentes .NET.
- Endurecimiento de seguridad SQL (actualmente se preserva lógica heredada).

## Plan sugerido

1. Extraer reglas de negocio de cada formulario a servicios C#.
2. Migrar primero flujo: login -> menú principal -> carga de facturas.
3. Reemplazar SQL concatenado por comandos parametrizados.
4. Sustituir controles OCX por controles WinForms o componentes de terceros modernos.
5. Crear pruebas de regresión por caso funcional.
