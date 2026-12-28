# Responder por dominio: instalación

## 1. GitHub Pages
1. Crea un repositorio **público** llamado `responder-por-dominio`.
2. En `manifest.xml`, reemplaza todas las apariciones de `TU-USUARIO` por el usuario u organización de GitHub.
3. Sube todos los archivos a la raíz del repositorio.
4. Settings > Pages > Deploy from a branch > `main` / `(root)`.
5. Comprueba que abra `https://TU-USUARIO.github.io/responder-por-dominio/taskpane.html`.

## 2. Prueba solo con tu usuario
Abre https://aka.ms/olksideload > Mis complementos > Complementos personalizados > Agregar desde archivo > `manifest.xml`.

## 3. Instalación para la empresa
Centro de administración de Microsoft 365 > Configuración > Aplicaciones integradas > Cargar aplicaciones personalizadas > Complemento de Office > subir `manifest.xml` y elegir usuarios.
La publicación puede tardar varias horas.

## 4. Uso
Responder a todos > botón Aplicaciones (o la cinta) > Por dominio > marcar dominios > Quitar los demás > revisar > enviar.

## Límites
- Solo filtra lo que está en el borrador. No recupera los CCO del correo original; agrégalos antes desde Elementos enviados y pulsa "Volver a leer".
- Las listas de distribución se filtran por la dirección de la lista, no por sus miembros.
- Máximo 100 direcciones por campo al modificar.
- El historial citado y los adjuntos no se filtran.
