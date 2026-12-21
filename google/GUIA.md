# Cómo activar la web de reservas (10 minutos)

Hazlo con la cuenta de Google del peluquero (o con la tuya para probar primero).
Las citas irán al Google Calendar de la cuenta con la que lo hagas.

1. Abre **sheets.new** para crear una hoja de cálculo nueva. Llámala "Reservas peluquería".
2. Menú **Extensiones > Apps Script**.
3. Borra lo que hay en `Código.gs` y pega todo el contenido de **Codigo.gs**.
4. Pulsa **+** (junto a "Archivos") > **HTML**, llámalo `Index` (sin .html) y pega todo **Index.html**.
5. Pulsa el engranaje (**Configuración del proyecto**) y pon la zona horaria **(GMT+01:00) Madrid**.
6. Vuelve al editor, elige la función **autorizar** arriba y pulsa **Ejecutar**. Acepta los permisos.
   Si sale "Google no ha verificado esta aplicación": **Configuración avanzada > Ir a ... (no seguro) > Permitir**. Es normal: es su propio script.
7. **Implementar > Nueva implementación** > tipo **Aplicación web**.
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
   Pulsa **Implementar** y copia la **URL** que termina en `/exec`. Ese es el enlace para pasar por WhatsApp.
8. Abre la URL, pulsa **Peluquero**, entra con el PIN **1234**, cámbialo en "Personalizar" y abre los días que quieras.

## Dónde queda todo
- Citas: en la hoja "Citas" de la hoja de cálculo y en su Google Calendar.
- Si cancela una cita desde el panel, se borra también del calendario.
- Si tiene algo en su calendario (un médico, un día entero de vacaciones), esas horas no se ofrecen. Se puede desactivar en "Personalizar".

## Si se cambia el código más adelante
**Implementar > Gestionar implementaciones > lápiz > Versión: Nueva versión > Implementar.** La URL sigue siendo la misma.

## Avisos al peluquero
En el panel > **Personalizar** > "Correo del peluquero", pon su correo y guarda.
Cada cita nueva le llega por correo y como invitación a su Google Calendar (aparece sola en su calendario).
Las citas se guardan en un calendario aparte, "Citas peluquería", en la cuenta que implementa el script; puedes ocultarlo en tu Google Calendar.
