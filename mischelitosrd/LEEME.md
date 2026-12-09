# Mis Chelitos RD

App web de gastos, instalable en el teléfono. Se publica en `https://csantiagomedina.github.io/mischelitosrd/`.

## 1. ID de Google (para "Continúa con Google" y leer Gmail)

1. Entra a https://console.cloud.google.com y crea un proyecto: **Mis Chelitos RD**.
2. **APIs y servicios › Biblioteca**: busca **Gmail API** y actívala.
3. **APIs y servicios › Pantalla de consentimiento de OAuth** (Google Auth Platform):
   - Tipo de usuario: **Externo**.
   - Nombre: Mis Chelitos RD. Correo de asistencia: tecnologycasm@gmail.com.
   - Página principal: `https://csantiagomedina.github.io/mischelitosrd/`
   - Política de privacidad: `https://csantiagomedina.github.io/mischelitosrd/privacidad.html`
   - Permisos (scopes): `openid`, `email`, `profile` y `https://www.googleapis.com/auth/gmail.readonly`.
   - **Usuarios de prueba**: agrega tecnologycasm@gmail.com y csantiagocardnet@gmail.com (hasta 100).
   - Deja la app en estado **Prueba**. Así funciona sin la verificación de Google.
4. **Credenciales › Crear credenciales › ID de cliente de OAuth**:
   - Tipo: **Aplicación web**.
   - Orígenes autorizados de JavaScript: `https://csantiagomedina.github.io`
   - Copia el ID (termina en `.apps.googleusercontent.com`).

## 2. ID de Microsoft (para "Continúa con Outlook" y leer Hotmail/Outlook)

1. Entra a https://entra.microsoft.com con tu cuenta Microsoft (o https://portal.azure.com).
2. **Registros de aplicaciones › Nuevo registro**:
   - Nombre: Mis Chelitos RD.
   - Cuentas: **Cuentas de cualquier directorio y cuentas personales de Microsoft**.
   - URI de redirección: plataforma **Aplicación de página única (SPA)**, `https://csantiagomedina.github.io/mischelitosrd/`
3. **Permisos de API › Agregar › Microsoft Graph › Delegados**: `User.Read` y `Mail.Read`.
4. Copia el **Id. de aplicación (cliente)**.

## 3. Pega los dos ID

Abre `config.js` y pégalos:

```js
window.GASTACASM_CONFIG = {
  googleClientId: "TU-ID.apps.googleusercontent.com",
  microsoftClientId: "00000000-0000-0000-0000-000000000000"
};
```

## 4. Instalar en el teléfono

Abre `https://csantiagomedina.github.io/mischelitosrd/` en Chrome › menú ⋮ › **Agregar a la pantalla principal**.

## Qué hace y qué no

- Lee solo las alertas del banco que elijas, en modo solo lectura, y te las muestra antes de agregarlas.
- Trae alertas nuevas al abrir la app (Gmail, si la sesión sigue activa) o al tocar **Actualizar**.
- Las notificaciones salen cuando abres o actualizas la app. Avisos con la app cerrada necesitan un servidor; no está incluido.
- Los datos viven en el navegador del teléfono. Para pasarlos a otro equipo, restaura la copia `.mmbak`.
