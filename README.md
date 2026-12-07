# Servidor de Pedidos + App Vendedor

Un solo repositorio compila dos cosas en GitHub, sin PC y sin Android Studio:

- **Vendedor.apk**: la app de los vendedores (Android).
- **Instalador-Servidor-de-Pedidos.exe**: el servidor para la PC de la administradora (Windows).

## Pasos (se pueden hacer desde el teléfono)

1. En GitHub crea un repositorio nuevo (mejor privado).
2. Sube `Proyecto-Completo.zip` a la raíz del repositorio (Add file → Upload files). No lo descomprimas.
3. Crea el archivo `.github/workflows/compilar.yml` (Add file → Create new file; escribe esa ruta con las barras)
   y pega el contenido de `compilar.yml`.
4. Al guardar, en **Actions** empieza solo "Compilar APK Vendedor e Instalador de Windows" (unos 10 minutos).
5. Cuando termine, baja los dos archivos desde **Releases → "Ultima version"**,
   o desde la corrida en Actions → Artifacts (`Vendedor-APK` e `Instalador-Windows`).

Para una versión nueva: sube otro `Proyecto-Completo.zip` con el mismo nombre (reemplaza el anterior).
Si hay más de un .zip en el repositorio, se usa `Proyecto-Completo.zip`.

## En la PC de la administradora

1. Ejecuta `Instalador-Servidor-de-Pedidos.exe` (pide permisos de administrador una sola vez: abre el puerto
   8080 y el Firewall). Windows puede avisar "editor desconocido" porque el instalador no está firmado:
   pulsa *Más información → Ejecutar de todos modos*.
2. Abre **Servidor de Pedidos** desde el icono del escritorio. Después ya no pide administrador.
3. Se abre el panel en el navegador. Crea tu usuario, elige el Excel en Ajustes y crea los vendedores.
4. Los datos (pedidos, stock, fotos, licencia) se guardan en `C:\ProgramData\ServidorPedidos\datos`.
   Se conservan al actualizar o desinstalar. Para respaldar, copia esa carpeta.

## En el teléfono del vendedor

Instala `Vendedor.apk`. La primera vez pide la IP de la PC (la que muestra la ventana negra del servidor,
ej. `192.168.1.10:8080`). El teléfono debe estar en el mismo WiFi. Después se entra con usuario y PIN.
El APK se firma siempre con la misma llave (`signing/debug.keystore`): cada versión se instala encima de la anterior.

## Licencia

El servidor funciona 7 días de prueba desde la primera vez que se abre. Después pide una licencia.
La licencia se genera con `generador_licencias.html` (archivo privado, NO va en este repositorio) usando el
código que muestra el programa en Ajustes → Licencia.

## Estructura

```
package.json, capacitor.config.json   app Vendedor (Capacitor 6)
www/index.html                        pantalla del vendedor (misma que sirve el servidor en /vendedor)
scripts/preparar-android.js           nombre, permisos, HTTP e ícono sobre el proyecto Android
assets/res/, signing/                 ícono y llave de firma fija
servidor/                             servidor_pedidos.ps1 e iniciar.bat
instalador/                           servidor.iss (Inno Setup), ícono y marca de modo instalado
.github/workflows/compilar.yml        compila APK + instalador y publica en Releases
```
