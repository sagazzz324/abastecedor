# 🥩 Sistema de gestión — Instrucciones de deploy

## Lo que necesitás antes de empezar

- Cuenta en **Twilio** → twilio.com (trial gratis)
- Cuenta en **Railway** → railway.app (plan gratis)
- Cuenta en **Anthropic** → console.anthropic.com

---

## Paso 1 — Twilio: activar WhatsApp Sandbox

1. Entrá a twilio.com → registrate
2. Andá a **Messaging → Try it out → Send a WhatsApp message**
3. Seguí las instrucciones para activar el sandbox
4. Anotá el número que te dan (ej: +1 415 523 8886)
5. Anotá tu **Account SID** y **Auth Token** del dashboard

---

## Paso 2 — Anthropic: obtener API Key

1. Entrá a console.anthropic.com → registrate
2. Andá a **API Keys → Create Key**
3. Copiá la clave (empieza con `sk-ant-`)

---

## Paso 3 — Railway: subir el servidor

1. Entrá a railway.app → registrate con GitHub
2. **New Project → Deploy from GitHub repo**
   - (O usá "Deploy from local" y subí la carpeta)
3. Una vez deployado, Railway te da una URL pública (ej: `tuapp.railway.app`)
4. Anotá esa URL

---

## Paso 4 — Configurar variables de entorno en Railway

En Railway → tu proyecto → **Variables**, agregá estas:

| Variable | Valor |
|---|---|
| `TWILIO_ACCOUNT_SID` | El de tu dashboard Twilio |
| `TWILIO_AUTH_TOKEN` | El de tu dashboard Twilio |
| `TWILIO_WHATSAPP_NUMBER` | `whatsapp:+14155238886` |
| `PAPA_WHATSAPP_NUMBER` | `whatsapp:+549351XXXXXXX` |
| `ANTHROPIC_API_KEY` | Tu clave de Anthropic |
| `CARNICEROS` | `{"La Porteña":"whatsapp:+549351XXXXXX","Dante":"whatsapp:+549351XXXXXX"}` |

> Para CARNICEROS: reemplazá los nombres y números con los reales. El nombre tiene que ser exactamente como tu papá lo va a escribir en WhatsApp.

---

## Paso 5 — Conectar Twilio con el servidor

1. En Twilio → **Messaging → Sandbox Settings**
2. En el campo **"When a message comes in"** pegá:
   ```
   https://tuapp.railway.app/webhook
   ```
3. Método: **HTTP POST**
4. Guardá

---

## ¡Listo! Cómo usar

Tu papá escribe al número de Twilio por WhatsApp:

**Registrar entrega:**
> "La Porteña 2 medias cerdo 100kg a 10600"

**Registrar pago:**
> "Dante pagó 50000 por transferencia"
> "La Porteña pagó con cheque 200000 falta de fondos"

**Consultar saldo:**
> "Cuánto debe Dante"

**Pedir el Excel:**
> "mandame el excel"

**Los lunes a las 12 del mediodía** el sistema manda automáticamente a cada carnicero su resumen semanal.

---

## Descargar el Excel manualmente

Entrá desde el navegador a:
```
https://tuapp.railway.app/excel
```
Se descarga directo.
