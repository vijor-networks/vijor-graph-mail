# vijor-graph-mail

Envía correo desde un buzón de **Microsoft 365** con **Microsoft Graph** (`sendMail`), usando credenciales de aplicación OAuth 2.0. Sirve cuando el tenant tiene bloqueado SMTP AUTH (error `535 5.7.139`), que es lo normal hoy en Microsoft 365.

- Pide el token y lo guarda en memoria hasta ~60 s antes de que venza. Si recibe un 401, lo descarta.
- Manda texto o HTML a varios destinatarios, con CC, `replyTo` y adjuntos de hasta 3 MB por mensaje (más grandes necesitan otra API de Graph).
- Hace **un solo reintento** ante 429 o 503 cuando `Retry-After` es corto (5 s o menos). Si es largo, decide el llamador.
- Los errores (`GraphMailError`) llevan el código HTTP y el código corto de Graph. **Nunca** llevan el cuerpo de la respuesta ni el secreto.
- Sin dependencias (usa `fetch`).

## Instalación

Copia `src/index.ts` a tu proyecto: es un solo archivo, sin dependencias. Sirve tal cual con Node 22.18 o posterior (que ejecuta TypeScript directamente), con `tsx`, Bun, Deno o cualquier bundler (Next.js, Vite, esbuild).

También se puede instalar desde GitHub, pero **Node no ejecuta TypeScript dentro de `node_modules`**. Así instalado, solo funciona a través de un bundler, `tsx` o Bun:

```bash
npm install github:vijor-networks/vijor-graph-mail
```

## Configuración en Microsoft Entra (una vez)

1. **Entra ID → Registros de aplicaciones → Nuevo registro**, de un solo tenant.
2. **Permisos de API → Microsoft Graph → Permisos de aplicación → `Mail.Send`**, y luego **Conceder consentimiento de administrador**.
3. **Certificados y secretos →** crea un secreto de cliente y anota su fecha de vencimiento.
4. **Muy recomendado:** limita la app al buzón que envía con una Application Access Policy de Exchange Online. Sin ella, la app puede enviar como cualquier usuario del tenant.

   ```powershell
   New-ApplicationAccessPolicy -AppId <client-id> -PolicyScopeGroupId no-reply@tu-dominio.com -AccessRight RestrictAccess
   ```

## Uso

```ts
import { GraphMailer, GraphMailError } from "@vijor-networks/graph-mail";

const mailer = new GraphMailer({
  tenantId: process.env.M365_TENANT_ID!,
  clientId: process.env.M365_CLIENT_ID!,
  clientSecret: process.env.M365_CLIENT_SECRET!,
  fromAddress: process.env.MAIL_FROM!,            // p. ej. no-reply@tu-dominio.com
});

try {
  await mailer.send({ to: "cliente@example.com", subject: "Tu factura", text: "Adjuntamos tu factura.", html: "<p>Adjuntamos tu factura.</p>" });
} catch (e) {
  if (e instanceof GraphMailError) console.error(e.status, e.code); // nunca contiene el secreto
}
```

Crea **una sola instancia** por proceso, así el token se reutiliza.

## Variables y secretos

| Variable | Qué es |
|---|---|
| `M365_TENANT_ID` | Id. del directorio (tenant) |
| `M365_CLIENT_ID` | Id. de la aplicación |
| `M365_CLIENT_SECRET` | Secreto de cliente. **Vence:** anota la fecha y renuévalo antes |
| `MAIL_FROM` | Buzón que envía |

Los nombres de las variables los eliges tú: la clase recibe los valores, no lee el entorno.

## Pruebas

```bash
npm test
```

Usan un `fetch` falso y no hacen ninguna llamada de red.

## Licencia

MIT © 2026 Vijor Networks
