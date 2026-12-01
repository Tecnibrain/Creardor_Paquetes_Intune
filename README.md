# Fábrica de Paquetes PSADT para Intune

Crea paquetes de **PSAppDeployToolkit 4.x** listos para **Microsoft Intune** a partir de un instalador **MSI**, **EXE** o un script **PS1**, sin escribir código. Tiene versión de escritorio y versión web, y se ejecuta en tu equipo con Windows.

- **Sitio, descarga y demostración:** https://tecnibrain.github.io/Creardor_Paquetes_Intune/
- **Guía de uso:** [LEEME.md](LEEME.md) · **Manual:** [docs/manual.html](docs/manual.html)

## Inicio rápido

1. Descarga el ZIP desde el sitio y descomprímelo en una ruta corta, por ejemplo `C:\FabricaPaquetes`.
2. Doble clic en `Crear-Paquete-Web.cmd` (en el navegador) o `Crear-Paquete.cmd` (escritorio).
3. La primera vez configura tu empresa en **Plantilla corporativa**. Luego arrastra un instalador y pulsa **Crear paquete**.

## Requisitos

- Windows 10 u 11 con Windows PowerShell 5.1.
- PSAppDeployToolkit 4.x e `IntuneWinAppUtil.exe`: la Fábrica los descarga de sus fuentes oficiales la primera vez (o puedes copiarlos en `Herramientas`).

PSAppDeployToolkit e `IntuneWinAppUtil.exe` pertenecen a sus autores; este proyecto no está afiliado a ellos.
