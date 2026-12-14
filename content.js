(() => {
  "use strict";

  const BRIDGE_ORDEN_URL = "http://127.0.0.1:8765/orden";
  const BASCULA_URL = "http://127.0.0.1:8766";
  const ESPERA_RAFAGA_MS = 150;
  const ORDER_EXTRACT_REGEX = /ORVJCOL[A-Z0-9-]+/;

  const TECLAS_TARA = {
    F1: 18,
    F2: 17,
    F3: 20,
    F4: 27,
    F5: 29,
  };

  const ATALAJOS_ALT_TARA = {
    "1": "F1",
    "2": "F2",
    "3": "F3",
    "4": "F4",
    "5": "F5",
  };

  let consultando = false;
  let aplicandoPeso = false;
  let ordenBloqueada = "";
  let temporizadorRafaga = null;
  let temporizadorReinicio = null;
  let ultimaConfirmacionVista = null;

  function limpiar(txt) {
    return (txt || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function extraerOrden(valor) {
    const texto = (valor || "").trim().toUpperCase();
    const match = texto.match(ORDER_EXTRACT_REGEX);
    return match ? match[0] : "";
  }

  function obtenerFechaHoyTexto() {
    const hoy = new Date();
    return `${hoy.getDate()}/${hoy.getMonth() + 1}/${hoy.getFullYear()}`;
  }

  function obtenerFechaHoyISO() {
    const hoy = new Date();
    const dia = String(hoy.getDate()).padStart(2, "0");
    const mes = String(hoy.getMonth() + 1).padStart(2, "0");
    const anio = hoy.getFullYear();
    return `${anio}-${mes}-${dia}`;
  }

  function fijarValor(input, valor) {
    if (!input || valor === undefined || valor === null) return false;

    const valorAEnviar = input.type === "date" ? obtenerFechaHoyISO() : String(valor);
    if (input.value === valorAEnviar) return true;

    const esTextArea = input.tagName === "TEXTAREA";
    const proto = esTextArea
      ? window.HTMLTextAreaElement.prototype
      : window.HTMLInputElement.prototype;

    const nativeSetter = Object.getOwnPropertyDescriptor(proto, "value")?.set;
    if (nativeSetter) {
      nativeSetter.call(input, valorAEnviar);
    } else {
      input.value = valorAEnviar;
    }

    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    input.dispatchEvent(new Event("blur", { bubbles: true }));
    return true;
  }

  function buscarContenedorPregunta(fragmentoTitulo) {
    const objetivo = limpiar(fragmentoTitulo);
    const candidatos = document.querySelectorAll(
      '[data-automation-id="questionItem"], .office-form-question, [role="group"], [role="listitem"]'
    );

    for (const item of candidatos) {
      if (limpiar(item.innerText).includes(objetivo)) {
        return item;
      }
    }
    return null;
  }

  function obtenerInputOrden() {
    const bloque = buscarContenedorPregunta("numero de orden");
    if (!bloque) return null;
    return bloque.querySelector(
      'input[type="text"], textarea, input:not([type="radio"]):not([type="checkbox"]):not([type="hidden"])'
    );
  }

  function bloquearCampoOrden(inputOrden, codigo) {
    if (!inputOrden) return;
    fijarValor(inputOrden, codigo);
    inputOrden.readOnly = true;
    inputOrden.dataset.ordenCargada = codigo;
  }

  function desbloquearCampoOrden() {
    ordenBloqueada = "";
    const inputOrden = obtenerInputOrden();
    if (inputOrden) {
      inputOrden.readOnly = false;
      delete inputOrden.dataset.ordenCargada;
      fijarValor(inputOrden, "");
      inputOrden.focus({ preventScroll: false });
    }
  }

  function enfocarOrdenSiLibre() {
    if (consultando || ordenBloqueada) return;
    const inputOrden = obtenerInputOrden();
    if (!inputOrden || inputOrden.disabled || inputOrden.readOnly) return;
    if ((inputOrden.value || "").trim() !== "") return;
    if (document.activeElement !== inputOrden) {
      inputOrden.focus({ preventScroll: false });
    }
  }

  function programarReenfoqueTrasReinicio() {
    clearTimeout(temporizadorReinicio);
    [200, 500, 1000].forEach((ms) => {
      setTimeout(() => {
        if (!ordenBloqueada) {
          const inputOrden = obtenerInputOrden();
          if (inputOrden) {
            inputOrden.readOnly = false;
            delete inputOrden.dataset.ordenCargada;
          }
          enfocarOrdenSiLibre();
        }
      }, ms);
    });
  }

  function llenarFechaHoy(fechaDesdeApi) {
    const bloque = buscarContenedorPregunta("fecha del pesaje");
    if (!bloque) return false;

    const input = bloque.querySelector(
      '[data-automation-id="datePicker"] input, input[type="date"], input[type="text"], textarea, input:not([type="radio"]):not([type="checkbox"]):not([type="hidden"])'
    );

    if (!input || input.disabled || input.readOnly) return false;
    return fijarValor(input, fechaDesdeApi || obtenerFechaHoyTexto());
  }

  function llenarTexto(fragmentoTitulo, valor) {
    if (valor === undefined || valor === null || valor === "") return false;
    const bloque = buscarContenedorPregunta(fragmentoTitulo);
    if (!bloque) return false;

    const input = bloque.querySelector(
      'input[type="text"], textarea, input:not([type="radio"]):not([type="checkbox"]):not([type="hidden"])'
    );
    if (!input || input.disabled || input.readOnly) return false;
    return fijarValor(input, valor);
  }

  function seleccionarTipoEnvio(opcionDeseada) {
    if (!opcionDeseada) return false;
    const bloque = buscarContenedorPregunta("tipo de envio");
    if (!bloque) return false;

    const objetivo = limpiar(opcionDeseada);
    const opciones = bloque.querySelectorAll(
      '[data-automation-id="choiceItem"], label, [role="radio"], .office-form-question-choice'
    );

    for (const op of opciones) {
      const textoOp = limpiar(op.innerText);
      if (textoOp === objetivo || textoOp.includes(objetivo)) {
        const yaMarcado =
          op.getAttribute("aria-checked") === "true" ||
          Boolean(op.querySelector('input[type="radio"]:checked'));
        if (yaMarcado) return true;

        const radio = op.querySelector('input[type="radio"]');
        if (radio) {
          radio.checked = true;
          radio.dispatchEvent(new Event("change", { bubbles: true }));
        }
        op.click();
        return true;
      }
    }
    return false;
  }

  function mostrarCertificacionResta(tecla, bruto, tara, neto) {
    let aviso = document.getElementById("aviso-resta-bascula");
    if (!aviso) {
      aviso = document.createElement("div");
      aviso.id = "aviso-resta-bascula";
      aviso.style.cssText = [
        "position:fixed",
        "top:16px",
        "right:16px",
        "z-index:2147483647",
        "background:#111827",
        "color:#86efac",
        "border:2px solid #16a34a",
        "border-radius:6px",
        "padding:10px 14px",
        "font-family:monospace,sans-serif",
        "font-size:15px",
        "font-weight:bold",
        "box-shadow:0 6px 18px rgba(0,0,0,0.25)",
      ].join(";");
      document.body.appendChild(aviso);
    }

    const b = Number(bruto).toFixed(0);
    const t = Number(tara).toFixed(0);
    const n = Number(neto).toFixed(0);
    aviso.textContent = `${b} - ${t} = ${n} kg (${tecla})`;
    aviso.style.display = "block";

    clearTimeout(aviso._timer);
    aviso._timer = setTimeout(() => {
      aviso.style.display = "none";
    }, 4000);
  }

  async function consultarYAutocompletar(rawValor, inputOrden) {
    const codigo = extraerOrden(rawValor);
    if (!codigo) return;
    if (consultando) return;
    if (ordenBloqueada && codigo === ordenBloqueada) {
      if (inputOrden) bloquearCampoOrden(inputOrden, ordenBloqueada);
      return;
    }

    consultando = true;
    clearTimeout(temporizadorRafaga);

    try {
      const resp = await fetch(`${BRIDGE_ORDEN_URL}/${encodeURIComponent(codigo)}`, {
        method: "GET",
      });
      if (!resp.ok) return;

      const data = await resp.json();
      if (!data || data.error) return;

      ordenBloqueada = codigo;
      if (inputOrden) {
        bloquearCampoOrden(inputOrden, codigo);
      }

      llenarFechaHoy(data.fecha);
      llenarTexto("numero de factura", data.factura);
      seleccionarTipoEnvio(data.tipoEnvio);
    } catch (_) {
      // Si el puente de órdenes no responde, no bloquea el formulario
    } finally {
      consultando = false;
    }
  }

  async function revisarConfirmacionBascula() {
    if (aplicandoPeso) return;
    aplicandoPeso = true;
    try {
      const resp = await fetch(`${BASCULA_URL}/lectura`, { method: "GET" });
      if (!resp.ok) return;
      const info = await resp.json();
      const confirmacion = info.ultima_confirmacion;
      if (!confirmacion) return;
      if (ultimaConfirmacionVista === null) {
        ultimaConfirmacionVista = Number(confirmacion.id);
        return;
      }
      if (Number(confirmacion.id) <= ultimaConfirmacionVista) return;
      ultimaConfirmacionVista = Number(confirmacion.id);
      llenarTexto("peso estiba", confirmacion.peso_neto);
      const detalle = (confirmacion.taras || []).map(x => `${x.tecla} (${x.tara_kg} kg)`).join(" + ");
      mostrarCertificacionResta(detalle, confirmacion.peso_bruto, confirmacion.tara_total, confirmacion.peso_neto);
    } catch (_) {
      // El tablero puede estar cerrado; se reintentará en el siguiente ciclo.
    } finally {
      aplicandoPeso = false;
    }
  }

  document.addEventListener(
    "click",
    (e) => {
      const objetivo = e.target.closest("button, a, [role='button']");
      if (!objetivo) return;
      const texto = limpiar(objetivo.innerText || objetivo.textContent);
      if (texto.includes("otra respuesta") || texto.includes("another response")) {
        desbloquearCampoOrden();
        programarReenfoqueTrasReinicio();
      }
    },
    true
  );

  document.addEventListener(
    "input",
    (e) => {
      const target = e.target;
      const inputOrden = obtenerInputOrden();
      if (!inputOrden || target !== inputOrden) return;

      if (ordenBloqueada) {
        bloquearCampoOrden(inputOrden, ordenBloqueada);
        return;
      }
      if (consultando) return;

      clearTimeout(temporizadorRafaga);
      temporizadorRafaga = setTimeout(() => {
        consultarYAutocompletar(inputOrden.value, inputOrden);
      }, ESPERA_RAFAGA_MS);
    },
    true
  );

  document.addEventListener(
    "keydown",
    (e) => {
      const activo = document.activeElement;
      const inputOrden = obtenerInputOrden();
      if (!inputOrden || activo !== inputOrden) return;

      if (ordenBloqueada) {
        if (e.key === "Enter" || e.key === "Tab") {
          e.preventDefault();
          e.stopPropagation();
        }
        return;
      }

      if (e.key === "Enter" || e.key === "Tab") {
        const codigo = extraerOrden(activo.value);
        if (codigo || consultando) {
          e.preventDefault();
          e.stopPropagation();
          consultarYAutocompletar(activo.value, inputOrden);
        }
      }
    },
    true
  );

  window.addEventListener("load", () => {
    programarReenfoqueTrasReinicio();
    revisarConfirmacionBascula();
    setInterval(revisarConfirmacionBascula, 900);
  });
})();