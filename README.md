# Family Expense Split Pipeline

## Descripción del Proyecto
Este proyecto resuelve una problemática común en la gestión de finanzas familiares: la centralización de resúmenes de tarjetas de crédito con extensiones adicionales y gastos cruzados. El objetivo principal es automatizar la ingesta de resúmenes bancarios mensuales, realizar el cálculo preciso de los saldos correspondientes a cada miembro de la familia (adicionales y consumos especiales) y optimizar el proceso de notificación final.

El sistema procesa los extractos financieros crudos, extrae los consolidados netos de manera segura y genera reportes individuales listos para ser despados a cada destinatario, asegurando transparencia, orden y velocidad en la rendición de cuentas del mes.

## Características Principales
* **Ingesta Inteligente de Datos:** Lectura automática de resúmenes bancarios mensuales en formatos estándar desestructurados.
* **Procesamiento y Limpieza de Saldos:** Normalización de fechas, limpieza de monedas (pesos y dólares) y división dinámica de gastos individuales o compartidos mediante etiquetas de asignación.
* **Almacenamiento Histórico e Idempotencia:** Registro estructurado de resúmenes y consumos con validación de fechas de cierre para evitar cargas duplicadas.
* **Módulo de Notificación:** Generación de reportes detallados por persona y apertura directa en WhatsApp Desktop listos para enviar.

## Estructura del Repositorio
* `pipeline.py`: Script principal encargado de la extracción, transformación, carga y generación de reportes.
* `schema.sql`: Definición de la estructura relacional para almacenar el historial de resúmenes y asignaciones.
* `template_resumen.xlsx`: Archivo de muestra con datos ficticios para probar el funcionamiento del flujo sin exponer información privada.
* `requirements.txt`: Lista de dependencias necesarias para ejecutar el entorno.
* `.gitignore`: Configuración de seguridad para garantizar el aislamiento absoluto de los datos reales y credenciales locales.

## Configuración y Ejecución
1. Instalar las dependencias del proyecto:
   ```bash
   pip install -r requirements.txt
   ```
2. Ejecutar el archivo `schema.sql` en tu entorno local y cargar los datos maestros de participantes y tarjetas.
3. Crear un archivo `.env` en la raíz del proyecto con las credenciales de conexión locales (`DB_HOST`, `DB_USER`, `DB_PASSWORD`, `DB_NAME`).
4. Ejecutar el pipeline:
   ```bash
   python pipeline.py
   ```
