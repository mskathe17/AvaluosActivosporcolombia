# Cuadro de Control - Gestión de Avalúos
## Activos por Colombia S.A.S.

### Paso a paso para publicar en Streamlit Cloud (gratis)

#### 1. Crear cuenta en GitHub (si no tienes)
- Ve a https://github.com y regístrate

#### 2. Crear repositorio
- Clic en "+" → "New repository"
- Nombre: `avaluos-apc`
- Marca "Public"
- Clic en "Create repository"

#### 3. Subir los archivos
Sube estos archivos al repositorio (arrastra o usa "Add file → Upload files"):
```
avaluos-apc/
├── app.py
├── requirements.txt
└── .streamlit/
    └── config.toml
```
**⚠️ NO subas secrets.toml a GitHub** (la contraseña se configura aparte)

#### 4. Crear cuenta en Streamlit Cloud
- Ve a https://share.streamlit.io
- Inicia sesión con tu cuenta de GitHub

#### 5. Desplegar la app
- Clic en "New app"
- Selecciona tu repositorio `avaluos-apc`
- Branch: `main`
- Main file path: `app.py`
- En "Advanced settings" → "Secrets", pega:
  ```
  ADMIN_PASS = "tu_contraseña_segura"
  ```
- Clic en "Deploy"

#### 6. ¡Listo!
En 2-3 minutos tendrás tu link tipo:
`https://avaluos-apc.streamlit.app`

### Uso diario
1. Abre el link
2. En la barra lateral, despliega "🔐 Actualizar datos (admin)"
3. Ingresa la contraseña
4. Carga el Excel descargado de OneDrive
5. Los datos quedan guardados — cualquiera que abra el link los ve actualizados

### Cambiar contraseña
En Streamlit Cloud: Settings → Secrets → cambia el valor de ADMIN_PASS
