# 🚀 Cómo publicar el CRM TRONEX en internet

Objetivo: que tu equipo use el CRM entrando a una **URL** (link), sin instalar nada ni ver el código.

Vamos a usar **Render.com** (sencillo y con plan económico que guarda los datos).

---

## Paso 1 — Crear cuenta en Render
1. Entra a **https://render.com** y crea una cuenta (puedes usar tu correo o GitHub).

## Paso 2 — Subir el proyecto a GitHub
Render necesita leer el código desde un repositorio. (Esto NO lo ven tus usuarios finales, solo Render.)
1. Crea una cuenta en **https://github.com** si no tienes.
2. Crea un repositorio nuevo (privado), por ejemplo `tronex-crm`.
3. Sube **solo la carpeta `pipeline_app`** (el `.gitignore` ya evita subir datos y node_modules).

> Si no manejas Git, avísame y te doy los comandos exactos, o lo hacemos juntos.

## Paso 3 — Crear el servicio en Render
1. En Render: **New +** → **Web Service**.
2. Conecta tu repositorio de GitHub.
3. Render detecta el archivo `render.yaml` y configura casi todo solo:
   - **Build Command:** `npm install`
   - **Start Command:** `node server.js`
4. Elige el plan **Starter** (recomendado, ~US$7/mes) para que los datos **no se borren**.
   - El plan **Free** funciona para probar, pero borra los datos al reiniciar y se "duerme".

## Paso 4 — Configurar los usuarios (login)
En Render, sección **Environment**, agrega la variable:

| Variable | Valor (ejemplo) |
|----------|-----------------|
| `CRM_USERS` | `federico:MiClave123,natalia:OtraClave456` |

Formato: `usuario:contraseña` separados por coma. Pon las que quieras.

> Si no defines `CRM_USERS`, el usuario por defecto es **admin** / **Tronex2026** (cámbialo).

## Paso 5 — ¡Listo!
Render te dará una URL como **https://tronex-crm.onrender.com**.
- Comparte ese link con tu equipo.
- Cada quien entra con su usuario y contraseña.
- Todos ven y editan el mismo pipeline (datos compartidos).

---

## Preguntas frecuentes

**¿Los usuarios ven el código?**
No. Solo usan la página web. El código vive en Render.

**¿Los datos se comparten entre todos?**
Sí. Es un CRM de equipo: todos trabajan sobre el mismo pipeline.

**¿Cómo agrego o quito usuarios?**
Editas la variable `CRM_USERS` en Render y guardas. Se reinicia solo.

**¿Los archivos adjuntos (propuestas) se guardan?**
Sí, en el disco persistente (plan Starter). En plan Free no se conservan.

**¿Puedo cambiar de Render a otro servicio?**
Sí. También sirve Railway.app o un servidor propio. La app usa la variable
`DATA_DIR` para saber dónde guardar los datos, y `PORT` para el puerto.

---

## Alternativa rápida (solo para mostrar): túnel temporal
Si solo quieres enseñarlo un momento sin publicarlo:
1. Deja el CRM corriendo en tu PC (`npm start`).
2. Instala **ngrok** (https://ngrok.com) y ejecuta: `ngrok http 7000`.
3. Te da una URL pública temporal. Al cerrar ngrok, se acaba el acceso.
