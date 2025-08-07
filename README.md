# 💎 Control de Consumo Minero - Brillo Plata

Este es un sistema web interactivo para registrar y controlar el consumo de explosivos y recursos en operaciones mineras. Está desarrollado con **Streamlit** y presenta una estética profesional tipo "Plata Pulida".

## 🚀 Funciones principales

- Registro de consumo por mina y lugar.
- Registro de entregas y stock inicial.
- Panel de administración para:
  - Registrar y eliminar usuarios.
  - Cambiar contraseñas.
  - Visualizar y eliminar datos.
  - Descargar Excel filtrado.
- Cálculo automático de stock.
- Control de acceso con roles (`admin` y `usuario`).
- Estilo visual moderno y personalizado.

## 📦 Requisitos

- Python 3.8 o superior
- Las siguientes bibliotecas de Python (ver `requirements.txt`)

## 🔧 Instalación

1. Clona este repositorio o descarga los archivos.
2. Instala los requisitos con pip:

```bash
pip install -r requirements.txt
```

3. Ejecuta la app:

```bash
streamlit run ai_studio_brillo.py
```

## 📁 Archivos importantes

- `ai_studio_brillo.py`: archivo principal de la app.
- `usuarios.json`: base de datos de usuarios (se genera automáticamente si no existe).
- `registro_consumo.xlsx`: archivo Excel donde se guardan todos los registros.

## 🔐 Acceso inicial

- Usuario: `admin`
- Contraseña: `1234`

> Se recomienda cambiar esta contraseña al iniciar el sistema por primera vez.

## ⚠️ Notas

- Las contraseñas actualmente **no están cifradas**. Para entornos reales, se recomienda implementar cifrado con `bcrypt`.
- El sistema guarda los datos en el archivo `registro_consumo.xlsx` en el mismo directorio.