
Listas Empaque CMP - Streamlit App (v3)
=================================

Nombre de la app deseada: listas-empaque-cmp.streamlit.app

Contenido:
- app.py  -> Aplicación Streamlit (interfaz y lógica)
- requirements.txt -> Dependencias Python
- README.txt -> Esta guía

Instrucciones rápidas para desplegar en Streamlit Cloud:
1) Crear un nuevo repositorio en GitHub (ej: listas-empaque-cmp).
2) Subir los archivos del paquete (app.py, requirements.txt, README.txt).
3) Ir a https://streamlit.io/cloud y conectar tu cuenta de GitHub.
4) Click "New app" -> seleccionar el repositorio y la rama (main) -> Deploy.
5) La app estará disponible en un subdominio streamlit.app (puedes pedir cambio de nombre a Streamlit Cloud según disponibilidad).

Uso:
- Abre la app en el navegador.
- Sube primero el archivo CONSOLIDADO.xlsx (debe contener columnas COD. y DESCRIPCION).
- Sube una o varias Listas de Empaque (.xlsx) que contengan las columnas No. de Caja, Número de Parte, Cantidad Empacada (los encabezados pueden estar en cualquier fila; la app los detecta).
- Descarga el Excel consolidado (cada lista en su propia hoja).

Notas:
- El nombre del archivo final utiliza la fecha actual: Listas_Empaque_CMP_YYYY-MM-DD.xlsx
- Los nombres de hoja se truncan a 31 caracteres para compatibilidad con Excel.
