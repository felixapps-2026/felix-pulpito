# Felix Púlpito 1.0 — Felix Apps

Aplicación web progresiva (PWA) para preparar, organizar y leer prédicas. No requiere Firebase ni cuenta.

## Publicar en GitHub Pages
1. Descomprime el ZIP.
2. En GitHub, crea un repositorio nuevo llamado `felix-pulpito` (público para GitHub Pages gratuito).
3. Sube todos los archivos y carpetas extraídos, conservando los nombres y rutas. `index.html` debe quedar directamente en la raíz del repositorio, no dentro de otra carpeta. Para carpetas grandes, se recomienda GitHub Desktop o Git desde una computadora. No omitas `vendor`, `icons`, `sw.js` ni `manifest.json`.
4. En Settings > Pages, selecciona Deploy from a branch, rama main y carpeta / (root). Guarda y espera a que GitHub indique el enlace publicado.
5. Abre el enlace en Chrome o Edge. Usa el menú del navegador para instalar la aplicación o añadirla a la pantalla de inicio. En iOS, abre Safari y usa Compartir > Añadir a pantalla de inicio.
6. La primera vez abre la app con internet y espera a que en Configuración aparezca “Aplicación lista para usar sin conexión”. Después puedes leer archivos importados sin internet.

**No subas tus prédicas a GitHub:** impórtalas desde la aplicación; quedan almacenadas localmente en el dispositivo.

## Uso
- Importa uno o varios PDF o documentos Word DOCX. Para DOC antiguos, conviértelos primero a DOCX.
- Edita título, texto bíblico, tema y fecha mediante el lápiz de cada tarjeta. Busca por estos campos y guarda favoritas.
- Abre una prédica. En Word, utiliza Bosquejo para navegar a títulos detectados. En PDF, el panel permite ir a una página.
- PDF original conserva la apariencia de las páginas; A− y A+ ajustan el zoom. Texto extrae texto existente y permite cambiar tamaño e interlineado. Los PDF escaneados deben leerse en modo original (no incluye OCR).
- Word muestra texto adaptable, títulos, tablas, negritas, cursivas, subrayado y algunas imágenes. No es una reproducción exacta de la maquetación de Microsoft Word, ni un editor de archivos.
- Modo Púlpito oculta controles secundarios y solicita mantener la pantalla encendida si el dispositivo lo permite. Los botones Anterior/Siguiente y las flechas del teclado desplazan el contenido. Esc sale del modo Púlpito o cierra la lectura.
- Usa el cronómetro para medir la duración de la prédica; toca para iniciar/pausar. Las notas se guardan junto a la prédica, sin modificar el original.
- Configura tema, tamaño e interlineado. La app recuerda tus preferencias y la posición aproximada de lectura.
- Exporta un respaldo JSON desde Configuración y guárdalo en un lugar seguro. Restaurar añade copias de las prédicas respaldadas (no reemplaza las existentes). Los PDF y Word originales están incluidos en el respaldo.
- Los datos no se sincronizan entre dispositivos. El navegador puede limpiar su almacenamiento; conserva respaldos. No se incluyen servicios de terceros ni analítica. La disponibilidad de almacenamiento y de pantalla activa depende del navegador.

## Prueba local
Sirve la carpeta mediante un servidor HTTP local, por ejemplo `python -m http.server 8000`, y abre `http://localhost:8000`. No abras index.html directamente desde el explorador de archivos: los módulos y el service worker necesitan un contexto web.

## Licencias
El lector PDF usa PDF.js, con licencia Apache 2.0, incluida en vendor/pdf/LICENSE. El código de la aplicación y el icono son originales.
