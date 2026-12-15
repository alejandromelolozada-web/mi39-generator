MI39 GENERATOR ONLINE — MULTI EXCEL
====================================

Qué incluye
-----------
- Aplicación web Streamlit.
- Carga simultánea de varios .xlsx y .xlsm.
- Lee las hojas UPLOAD y DATA MASTER.
- Consolida usando la misma clave de agrupación de MI39 Generator v2.1:
  material + centro + almacén + tipo de stock + indicador especial +
  proveedor + fecha último recuento + fecha documento.
- Suma cantidades de los registros coincidentes.
- Zero Count = X solo si existe al menos una fila real de UPLOAD y el total
  consolidado del grupo es exactamente cero.
- Stock especial O: requiere proveedor y material de hasta 18 caracteres.
- Stock normal: material de hasta 40 caracteres.
- Descarga del TXT y vista previa del resultado.
- No escribe los Excel/TXT en almacenamiento permanente de la aplicación.

SEGURIDAD Y PRIVACIDAD
----------------------
Esta versión está pensada para desplegarse como aplicación PRIVADA en
Streamlit Community Cloud. La restricción de acceso debe activarse en los
ajustes de la app y se debe invitar individualmente a cada usuario por correo.

IMPORTANTE: al utilizar un alojamiento cloud, los archivos Excel se envían
al servidor cloud para procesarlos. No cargues información real de inventario,
proveedores o datos corporativos hasta que la empresa haya aprobado
expresamente el uso de ese proveedor cloud y su tratamiento de datos.
El procesamiento se realiza en memoria de la sesión y el código no guarda
copias permanentes de los archivos, pero esto no equivale a que el archivo
nunca salga del ordenador.

DESPLIEGUE RECOMENDADO: STREAMLIT COMMUNITY CLOUD
-------------------------------------------------
1. Crea/inicia sesión en GitHub: https://github.com
2. Crea un repositorio NUEVO y configúralo como PRIVATE.
3. Sube el contenido de esta carpeta al repositorio:
      app.py
      requirements.txt
      .streamlit/config.toml
      .gitignore
      README.md
4. Entra en https://share.streamlit.io y accede con GitHub.
5. Pulsa "Create app" > "Yup, I have an app".
6. Selecciona tu repositorio privado, rama main y archivo app.py.
7. Si aparece "Advanced settings", deja Python 3.12 (o la versión estable
   predeterminada) y pulsa Deploy.
8. Cuando la app esté desplegada, abre App settings > Sharing.
9. Selecciona "Only specific people can view this app".
10. Desde Share / Sharing, invita por correo a cada usuario autorizado.
11. Comparte la URL generada únicamente con esos usuarios invitados.

Los usuarios invitados deberán autenticarse con Streamlit (Google o enlace
de un solo uso por correo, según su cuenta). No se comparte una contraseña
común dentro de la aplicación.

NOTAS
-----
- El propietario del despliegue necesita permisos de administrador sobre
  el repositorio GitHub.
- La URL solo se genera después de completar el despliegue.
- Streamlit Community Cloud permite compartir apps privadas con viewers
  invitados por email; comprueba las condiciones actuales del servicio.
- Para uso corporativo con datos sensibles, es preferible un entorno cloud
  aprobado por IT/Seguridad de la empresa o un servicio gestionado por ella.
- No subas secretos, contraseñas ni datos reales a GitHub.
