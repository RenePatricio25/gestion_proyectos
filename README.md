# Centro de Requerimientos Logisticos

Aplicacion en Streamlit para controlar requerimientos logisticos por proyecto, prioridad, estado, fechas de compromiso y progreso de cierre.

## Funciones principales

- Registro de requerimientos logisticos.
- Filtros por proyecto, estado y prioridad.
- Tabla de requerimientos con encabezados azules y prioridad destacada por color.
- Dashboard con indicadores y graficos.
- Exportacion de reportes a Excel.

## Ejecutar localmente

Instala dependencias:

```bash
pip install -r requirements.txt
```

Ejecuta la app:

```bash
python -m streamlit run app.py --server.address 0.0.0.0 --server.port 8502
```

Tambien puedes usar doble clic en:

```text
Ejecutar_App_Localhost.bat
```

## Datos locales

La aplicacion crea una base SQLite local en:

```text
data/requerimientos_logisticos.db
```

Ese archivo no se sube a GitHub porque contiene datos de trabajo. Al ejecutar la app en otro equipo o servidor, la base se crea automaticamente.

## Despliegue recomendado

Esta app es de Streamlit, por lo que GitHub Pages no la ejecuta directamente. La forma recomendada es:

1. Subir este proyecto a un repositorio de GitHub.
2. Entrar a Streamlit Community Cloud.
3. Crear una nueva app seleccionando el repositorio.
4. Usar `app.py` como archivo principal.
