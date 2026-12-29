# Setup

1. **Composio**: conexión Excel + OneDrive activa (cuenta natalieaguirre@inelinc.com). Alcanza el drive de TI (consolidados AMG) pasando `drive_id` explícito.
2. **Meta ADS**: conector de claude.ai, solo lectura. Cuenta `2954534534816734`.
3. **Google Drive**: conector de claude.ai con acceso a las carpetas de Sheets de leads (dueño inel@inelinc.org): `1eNKQ0NQwQpLltPsNnda9_IiPhUd5YvPf` (Intake 3 2026) y `1NDs6fAJTyag47mazTBf6KPK924ZFrYOf` (Intake 1 2027). Un Google Sheet por código, con título que empieza con el código. **Al abrir un intake nuevo:** agregar su carpeta de Sheets aquí, en `.env.example` y en el PASO 3 de CLAUDE.md.
4. **Excel**: la hoja `ANUNCIOS` ya existe (columnas en CLAUDE.md). La nomenclatura de anuncios y sus códigos están en `CONFIG!AC3:AF11`; los parámetros del veredicto en `CONFIG!B30:B32`.
