📦 Auditoría Expresito · Ecarga vs QuickBooks
Reconciliación automática de guías, montos y diferencias
Esta aplicación permite ejecutar una auditoría completa entre los datos de Ecarga y QuickBooks, identificando:
- Guías presentes en Ecarga pero ausentes en QuickBooks
- Guías presentes en QuickBooks pero ausentes en Ecarga
- Diferencias de valores superiores a ±$0.01
- Distribución por tipo (Propia, Agencia, Error)
- Resumen ejecutivo y exportación a Excel
La herramienta está construida en Python + Streamlit, con un diseño moderno y un flujo de auditoría totalmente automatizado.

🚀 Acceso a la aplicación
Una vez desplegada en Streamlit Cloud, podrás acceder mediante un enlace similar a:
https://<tu-usuario>.streamlit.app



📂 Archivos requeridos
Para ejecutar la auditoría se deben cargar tres archivos Excel:
- Audit_datos_ecarga.xlsx
- Audit_datos_qbooks.xlsx
- Audit_join.xlsx
La aplicación valida automáticamente la estructura y procesa los datos sin necesidad de ajustes manuales.

🧠 Funcionalidades principales
- Limpieza y normalización de datos
- Identificación de guías faltantes en ambos sistemas
- Detección de diferencias de valores
- Dashboard interactivo con métricas clave
- Exportación a Excel con 4 hojas:
- Resumen
- Auditoría 1
- Auditoría 2
- Auditoría 3

🛠️ Instalación local (opcional)
pip install -r requirements.txt
streamlit run app.py



📄 Tecnologías utilizadas
- Python
- Streamlit
- Pandas
- Openpyxl

👨‍💼 Autor
Aplicación desarrollada para auditorías internas de Expresito Carga.

🎯 5. ¿Qué sigue?
Si quieres, puedo ayudarte a:
✔ Crear el repositorio en GitHub
✔ Subir los archivos
✔ Configurar Streamlit Cloud paso a paso
✔ Generar un logo o portada para el README
✔ Preparar una versión “corporativa” del README para clientes
Solo dime si quieres que preparemos el repositorio ahora mismo y avanzamos.
