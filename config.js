// GenderLens · Configuración. Edítalo con cualquier editor de texto y vuelve a subir la carpeta.
window.GL_CONFIG = {
  // 1) URL de tu Apps Script (termina en /exec). Si la dejas vacía,
  //    la app funciona igual pero no envía métricas, encuestas ni sugerencias.
  endpoint: 'https://script.google.com/macros/s/AKfycbze86FM1FvcCsCsC7KKD6sY8L8D4EEwiGhZTbbpUdssMtAcZi3HPlcTk5FObjAK8mHiQQ/exec',

  // 2) Dirección pública de la app, para el código QR (por ejemplo 'https://genderlens.netlify.app').
  //    Si la dejas vacía, el QR usa la dirección desde la que se abre la app.
  url: 'https://carlaficach-glitch.github.io/genderlens/',

  // 3) Datos para el aviso de permiso y la política de privacidad.
  responsable: 'el equipo de GenderLens',
  contacto: '',            // correo para dudas sobre los datos, por ejemplo 'genderlens@tu-universidad.cl'
  proposito: 'mejorar la app y conocer cómo aprende el estudiantado a detectar sesgos de género',
  conservacion: 'hasta el final del curso académico, y como máximo 2 años',

  // 4) Opciones del perfil (opcional) de la encuesta. Adáptalas a tu universidad.
  areas: ['Artes y Humanidades', 'Ciencias', 'Ciencias de la Salud', 'Ciencias Sociales y Jurídicas',
          'Educación', 'Ingeniería y Arquitectura', 'Otra'],
  cursos: ['1.º', '2.º', '3.º', '4.º', '5.º o más', 'Máster', 'Doctorado', 'Otro']
};
