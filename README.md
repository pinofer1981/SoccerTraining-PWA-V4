# ⚽ SoccerTraining PWA — Capa Visual Base (Línea Gráfica SPORTACADEMY V4.1)

Estructura visual base (**Fase 0 — Skeleton / Shell + Sistema de Diseño**) de la aplicación web progresiva **SoccerTraining**, diseñada bajo un estándar moderno, minimalista, interactivo, gamificado, ultrarrápido y **100% configurable por el propietario** (colores, datos institucionales del club y carpeta de almacenamiento en Google Drive).

---

## 📦 Archivos Incluidos en esta Base

| Archivo | Propósito |
|---|---|
| `Styles.html` | Sistema de diseño completo en CSS3 moderno: 100% variables CSS dinámicas (`--sa-primary`, `--sa-secondary`, `--sa-accent`), Modo Claro/Oscuro, Sidebar colapsable (`258px`/`70px`), Bottom App Bar móvil plana y simétrica (**sin FAB**), tarjetas KPI con acento lateral, barras de progreso, anillos de cumplimiento, badges gamificados, skeleton loaders shimmer, modales nativos `<dialog>` y toasts. |
| `Index.html` | Shell PWA principal con meta tags completos, motor **Anti-FOUC** inline en `<head>`, Topbar fija (saludo dinámico, botón de privacidad "Ojo" para datos de menores, alternador Claro/Oscuro e indicador `.net-badge`), contenedores `view-pane` limpios para cada fase y vista de **Configuración del Propietario**. |
| `Login.html` | Pantalla de autenticación compatible con **SPORTACADEMY V4.1**, gradiente diagonal con variables dinámicas, tarjeta centrada de `410px`, logo redondeado dinámico del club, inputs con foco `--sa-accent` y modal nativo centrado con spinner. |
| `manifest.json` | Configuración PWA de **SoccerTraining** (`display: standalone`, color `#0B2249`, atajos rápidos). |
| `PdfTemplate.html` | Plantilla base PDF formato Carta (`8.5in × 11in`), tipografía Roboto `9pt`, colores dinámicos (`--sa-primary`, `--sa-accent`, `--sa-secondary`) y campos listos para inyectar identidad y contacto del club. |
| `CentroDescarga.html` | **Centro de Descarga Interactivo**: abre este archivo en cualquier navegador para copiar o descargar cada archivo con 1 clic y seguir el checklist de implementación paso a paso. |

---

## 🛡️ Regla Crítica de Integridad de Datos

Esta capa visual **NO modifica, renombra ni elimina** archivos `.gs`, funciones del servidor, nombres de hojas ni llamadas a `google.script.run`. Está preparada para conectarse fase por fase a los dos libros reales de Google Sheets:

1. **`🟢SoccerTraining`**: `Deportistas`, `Antropometria`, `ResAntropometria`, `Control Peso`, `Entrenamientos`, `RPEAC`, `Vel 30M`, `ResVelocidad`, `Agilidad`, `Saltos`, `Yoyo TestR1`, `Flexibilidad`, `FX_RM_Est`, `Coeficientes`, `F Programacion`, `FX individual`, `Tests`, `Configuracion`, `Auditoria_GS`.
2. **`🟢SOMATOCARTAS`**: `Somatocarta`, `Datos`, `Resultados`, `Datos_Somatocarta`, `Dashboard TMB`, `Configuración`.

---

## 🚀 Guía de Implementación Paso a Paso (Google Apps Script)

### Paso 1: Crear los archivos HTML en el editor de Google Apps Script
1. Abre el libro **`🟢SoccerTraining`** en Google Sheets.
2. Ve al menú **Extensiones → Apps Script**.
3. Conserva intactos todos tus archivos `.gs` existentes.
4. En el panel izquierdo (**Archivos → + → HTML**), crea los siguientes archivos respetando exactamente las mayúsculas:
   - `Styles` (pega el contenido completo de `Styles.html`)
   - `Index` (pega el contenido completo de `Index.html`)
   - `Login` (pega el contenido completo de `Login.html`)
   - `PdfTemplate` (pega el contenido completo de `PdfTemplate.html`)

### Paso 2: Verificar el helper `include(filename)` en tu `.gs`
Asegúrate de contar con una función `include(filename)` en tu proyecto de Apps Script para renderizar `<?!= include('Styles'); ?>` dentro de `Index.html` y `Login.html`:

```javascript
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
```

Y en tu `doGet(e)` (respetando tu flujo actual de sesión):
```javascript
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SoccerTraining — PWA')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
```

### Paso 3: Publicar como Aplicación Web
1. Haz clic en **Implementar → Nueva implementación → Aplicación web**.
2. Configura la ejecución y acceso según las políticas de tu club.
3. Abre la URL generada y verifica:
   - Cambio entre **Modo Claro / Modo Oscuro**.
   - Botón **Ojo (Privacidad)** en la barra superior.
   - Vista **Configuración**: prueba cambiar los colores en tiempo real, restaurar los colores por defecto (**SPORTACADEMY V4.1**), actualizar nombre/logo del club y revisar el campo de carpeta de Google Drive.

---

## 🔥 Mejora Opcional con Firebase Hosting (PWA Instalable Ultrarrápida)

Google Apps Script no sirve archivos `.json` de manifiesto ni Service Workers en la raíz de dominio debido a su sandbox `script.googleusercontent.com`. Si deseas llevar la experiencia PWA al 100% (ícono instalable nativo en pantalla de inicio de Android/iOS, `manifest.json` en raíz y caché ultrarrápida):

1. Aloja `manifest.json`, los íconos (`icons/icon-192.png`, `icons/icon-512.png`) y un contenedor ligero (o las vistas estáticas) en **Firebase Hosting** (`firebase deploy --only hosting`).
2. Mantén toda la base de datos en **Google Sheets** y la lógica en **Google Apps Script** intactas.
3. Cuando lleguemos a la fase de despliegue avanzado, podemos conectar Firebase Hosting sin alterar una sola hoja de cálculo.

---

## 🆕 Fase 1 — Módulo Gestión Deportistas (Implementado)

### Archivos nuevos / actualizados
| Archivo | Descripción |
|---|---|
| `Codigo.gs` | Punto de entrada `doGet(e)` y helper `include(filename)` para Apps Script. |
| `DeportistasService.gs` | Backend conectado 1:1 a las **38 columnas exactas** de `🟢SoccerTraining → Deportistas` y catálogos reales de `Configuracion` (`Categorias`, `Perfil`, `Posición`, `Estado`, `Grado`). Gestiona NUIP único (10 dígitos con ceros a la izquierda), fórmula nativa `Edad Decimal`, subida de fotos a Drive (`Fotos`) y subcarpetas PDF en `Documentos Evolución`. |
| `DeportistasScript.html` | Lógica cliente del módulo: filtros dependientes (`Equipo → Deportistas`), tabla de **Jugadores Activos** vacía sin filtros, sliders `1–10` + **Gráfico Radial (Chart.js)** en vivo, compresión de foto circular (cámara/archivo) y optimización PDF (`pdf-lib`). |
| `Styles.html` & `Index.html` | Retícula responsiva exacta (**12 cols PC / 8 cols Laptop y Tablet / 2 cols Celular**), protección predeterminada de datos sensibles de menores (solo desactivable por el Propietario) y modal dinámico centrado (`Procesando Datos`, `Guardado Exitosamente`, `Editado y guardado Exitosamente`, `Jugador ya ha sido Registrado`). |
| `index.html` | Vista previa estática lista para **GitHub Pages** (`https://pinofer1981.github.io/SoccerTraining-PWA-V4/`). |

### Implementación rápida en Google Apps Script (Fase 1)
1. Abre **`🟢SoccerTraining`** → **Extensiones → Apps Script**.
2. Crea/actualiza los archivos `.gs`:
   - `Codigo.gs` (solo si aún no tienes `doGet` e `include`)
   - `DeportistasService.gs`
3. Crea/actualiza los archivos `.html` (respetando mayúsculas):
   - `Styles` (`Styles.html`)
   - `Index` (`Index.html`)
   - `DeportistasScript` (`DeportistasScript.html`)
   - `Login` (`Login.html`)
   - `PdfTemplate` (`PdfTemplate.html`)
4. **Implementar → Administrar implementaciones → Nueva versión** (autoriza permisos de Google Sheets y Google Drive la primera vez para las carpetas `Fotos` y `Documentos Evolución`).

---

## 📋 Próximo Paso
Fase 0 (Base Visual) y Fase 1 (Gestión Deportistas) completadas y verificadas. Esperando tus instrucciones para iniciar la **Fase 2**.
