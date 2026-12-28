import React from "react";

// Opciones de etiqueta para un <select>. Si la etiqueta actual ya no existe en Outlook se agrega igual:
// si no, el selector mostraría otra (o "sin etiqueta") aunque el valor guardado siga siendo ese.
export default function OpcionesCategoria({ categorias, actual }) {
  return (
    <>
      {actual && !categorias.some((k) => k.nombre === actual) && <option value={actual}>{actual}</option>}
      {categorias.map((k) => <option key={k.nombre} value={k.nombre}>{k.nombre}</option>)}
    </>
  );
}
