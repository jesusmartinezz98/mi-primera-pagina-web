// =========================================================
// MENÚ PARA MÓVILES
// Al pulsar el botón "hamburguesa" se abre o cierra el menú.
// =========================================================

// 1. Buscamos en la página el botón y el menú
const boton = document.querySelector('.menu-boton');
const menu = document.querySelector('.menu');

// 2. Cuando se pulsa el botón...
boton.addEventListener('click', function () {
  // ...añadimos o quitamos la clase "abierto" (el CSS hace el resto)
  const estaAbierto = menu.classList.toggle('abierto');
  boton.classList.toggle('abierto', estaAbierto);

  // Información para lectores de pantalla (accesibilidad)
  boton.setAttribute('aria-expanded', estaAbierto);
  boton.setAttribute('aria-label', estaAbierto ? 'Cerrar menú' : 'Abrir menú');
});
