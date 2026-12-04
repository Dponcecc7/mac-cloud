// Proyecto MAC -- comportamiento compartido (Davor, 2026-08-29): toggle de
// tema, barra de carga en navegaciones/submits, boton "guardando..." y
// auto-cierre de los mensajes flash. Un solo archivo referenciado desde
// las 19 paginas -- ver static/css/theme.css para los estilos.
(function () {
  "use strict";
  var CLAVE_TEMA = "mac_theme";

  function temaActual() {
    return document.documentElement.getAttribute("data-theme") || "auto";
  }

  function aplicarTema(valor) {
    if (valor === "auto") {
      document.documentElement.removeAttribute("data-theme");
    } else {
      document.documentElement.setAttribute("data-theme", valor);
    }
    try { localStorage.setItem(CLAVE_TEMA, valor); } catch (e) { /* localStorage bloqueado -- ignorar */ }
    actualizarBotones();
  }

  function prefiereOscuroDelSistema() {
    return window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
  }

  function esOscuroEfectivo() {
    var t = temaActual();
    if (t === "dark") return true;
    if (t === "light") return false;
    return prefiereOscuroDelSistema();
  }

  var ICONO_SOL = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" width="14" height="14" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41"/></svg>';
  var ICONO_LUNA = '<svg viewBox="0 0 24 24" fill="currentColor" width="14" height="14" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>';

  function actualizarBotones() {
    var oscuro = esOscuroEfectivo();
    document.querySelectorAll(".theme-toggle").forEach(function (btn) {
      btn.innerHTML = oscuro ? ICONO_SOL : ICONO_LUNA;
      btn.title = oscuro ? "Cambiar a modo claro" : "Cambiar a modo oscuro";
      btn.setAttribute("aria-label", btn.title);
    });
  }

  function alternarTema() {
    aplicarTema(esOscuroEfectivo() ? "light" : "dark");
  }

  document.addEventListener("DOMContentLoaded", function () {
    actualizarBotones();
    document.querySelectorAll(".theme-toggle").forEach(function (btn) {
      btn.addEventListener("click", alternarTema);
    });
  });

  // ---- Barra de carga arriba de la pagina --------------------------------
  var barra = document.createElement("div");
  barra.id = "mac-progress";
  document.addEventListener("DOMContentLoaded", function () {
    document.body.appendChild(barra);
  });

  function mostrarBarra() {
    requestAnimationFrame(function () { barra.classList.add("activa"); });
  }

  // Red de seguridad: si en `ms` no hubo una navegacion real (ej. un
  // <a>/<form> que dispara una DESCARGA de archivo -- Content-Disposition:
  // attachment, sin atributo download en el HTML, asi que no se puede
  // detectar antes de hacer clic -- o un submit que fallo su validacion),
  // la pagina sigue viva y hay que destrabar la barra/spinner a mano; si SI
  // hubo navegacion, el documento ya se descarto y este timeout nunca corre.
  function resetearLuegoDe(ms, elementos) {
    setTimeout(function () {
      barra.classList.remove("activa");
      elementos.forEach(function (el) {
        el.classList.remove("is-guardando");
        el.disabled = false;
      });
    }, ms);
  }

  document.addEventListener("click", function (ev) {
    var a = ev.target.closest("a[href]");
    if (!a) return;
    var href = a.getAttribute("href");
    if (!href || href.startsWith("#") || href.startsWith("mailto:") || href.startsWith("javascript:")) return;
    if (a.target === "_blank" || a.hasAttribute("download") || a.dataset.noLoading !== undefined) return;
    if (ev.metaKey || ev.ctrlKey || ev.shiftKey) return; // abrir en pestaña nueva -- no es una navegacion de esta pestaña
    mostrarBarra();
    // Los <a> con pinta de boton (ej. "Descargar Excel") tambien muestran el
    // spinner -- el resto de los <a> son texto de nav, no necesitan esto.
    if (a.classList.contains("btn-descargar")) {
      a.classList.add("is-guardando");
      resetearLuegoDe(4000, [a]);
    }
  });

  // ---- Feedback en submits: boton deshabilitado + spinner + barra -------
  document.addEventListener("submit", function (ev) {
    // ev.defaultPrevented ya en true acá significa que un onsubmit="return
    // confirm(...)" (ej. el "Borrar" de historial.html) devolvió false --
    // sin este chequeo el boton quedaba con el spinner pegado aunque el
    // usuario cancelara el dialogo, porque preventDefault() no corta la
    // propagacion del evento hacia este listener delegado en document.
    if (ev.defaultPrevented) return;
    var form = ev.target;
    if (form.dataset.noLoading !== undefined) return;
    mostrarBarra();
    var botones = Array.prototype.slice.call(
      form.querySelectorAll('button[type="submit"], input[type="submit"]')
    );
    // setTimeout(0), NO deshabilitar sincronico aca -- un formulario con
    // VARIOS botones submit del mismo name (ej. accion=Asistio/Vacante/
    // Falta en Marcar asistencia) manda el valor del boton que se clickeo
    // como parte del mismo evento submit; si se lo deshabilita ANTES de que
    // el navegador termine de armar esos datos, un control disabled queda
    // afuera del envio y el campo llega vacio al servidor (bug real,
    // Davor 2026-08-31: "Vacante" llegaba con accion='' y nunca guardaba).
    // Con el timeout, el navegador ya capturo el envio antes de bloquear.
    setTimeout(function () {
      botones.forEach(function (btn) {
        btn.disabled = true;
        btn.classList.add("is-guardando");
      });
    }, 0);
    resetearLuegoDe(8000, botones);
  });

  // ---- Menu de subpestañas en celular (drawer) (Davor, 2026-12-04: "mejor
  // asi como el video, dale click a las 3 rallitas, se abre las subpestañas
  // y selecciono la que quiero" -- reemplaza el primer intento, una fila
  // deslizable, que tampoco convenció) -- el botón ☰ abre nav.tabs como un
  // panel lateral (ver CSS .btn-menu-movil/nav.tabs.abierto en cada
  // plantilla); el overlay de fondo se crea acá mismo, una sola vez, para
  // no tener que agregar ese <div> a mano en cada una de las 19 páginas
  // que usan este botón.
  document.addEventListener("DOMContentLoaded", function () {
    var boton = document.querySelector(".btn-menu-movil");
    var nav = document.querySelector("nav.tabs");
    if (!boton || !nav) return;
    var overlay = document.createElement("div");
    overlay.className = "overlay-menu-movil";
    document.body.appendChild(overlay);
    // El padding-top del panel (CSS) era un numero fijo adivinado para
    // que el titulo/primera pestaña no quedaran tapados detras del header
    // real -- Davor, 2026-12-04: "el panel aun no se ve bien" (el header
    // real media mas que ese numero, así que "Reportes" quedaba oculto
    // detras). Se mide el alto REAL del header acá, en vez de adivinar un
    // valor fijo que nunca iba a servir igual en todas las paginas/
    // dispositivos.
    var header = document.querySelector("header.top");
    var titulo = nav.querySelector(".drawer-titulo");
    function ajustarEspacioHeader() {
      if (header && titulo) titulo.style.height = header.offsetHeight + "px";
    }
    function cerrar() {
      nav.classList.remove("abierto");
      overlay.classList.remove("abierto");
    }
    function alternar() {
      ajustarEspacioHeader();
      nav.classList.toggle("abierto");
      overlay.classList.toggle("abierto");
    }
    boton.addEventListener("click", alternar);
    overlay.addEventListener("click", cerrar);
    window.addEventListener("resize", ajustarEspacioHeader);
    // Al elegir una pestaña el navegador ya se va a ir a otra página -- esto
    // es solo para que no quede "abierto" un instante antes de navegar.
    nav.querySelectorAll("a").forEach(function (a) { a.addEventListener("click", cerrar); });
  });

  // ---- Auto-cierre de mensajes flash de exito (los de error quedan) -----
  document.addEventListener("DOMContentLoaded", function () {
    document.querySelectorAll(".flash.ok").forEach(function (el) {
      setTimeout(function () {
        el.classList.add("flash-saliendo");
        setTimeout(function () { el.remove(); }, 320);
      }, 4000);
    });
  });
})();
