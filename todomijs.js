async function cargarExcel() {
  const response = await fetch("canciones.xlsx");
  const data = await response.arrayBuffer();
  const workbook = XLSX.read(data, { type: "array" });
  const hoja = workbook.Sheets[workbook.SheetNames[0]];
  const json = XLSX.utils.sheet_to_json(hoja);
  return json;
}

let canciones = [];
let paginaActual = 1;
const cancionesPorPagina = 20;
const cancionesPorTabla = 5;

function mostrarCanciones() {
  const inicio = (paginaActual - 1) * cancionesPorPagina;
  const fin = inicio + cancionesPorPagina;
  const cancionesPagina = canciones.slice(inicio, fin);

  const contenedor = document.getElementById("contenedor-tablas");
  contenedor.innerHTML = "";

  for (let i = 0; i < cancionesPagina.length; i += cancionesPorTabla) {
    const grupo = cancionesPagina.slice(i, i + cancionesPorTabla);
    const tabla = document.createElement("table");
    tabla.innerHTML = `
      <tr>
        <th>Nombre</th>
        <th>Género</th>
        <th>Artista</th>
        <th>Año</th>
      </tr>
    `;

    grupo.forEach(c => {
      const fila = document.createElement("tr");
      fila.innerHTML = `
        <td>${c.nombre}</td>
        <td>${c.genero}</td>
        <td>${c.artista}</td>
        <td>${c.año}</td>
      `;
      tabla.appendChild(fila);
    });

    contenedor.appendChild(tabla);
  }

  mostrarPaginacion();
}

function mostrarPaginacion() {
  const totalPaginas = Math.ceil(canciones.length / cancionesPorPagina);
  const paginacion = document.getElementById("paginacion");
  paginacion.innerHTML = "";

  const btnAnterior = document.createElement("button");
  btnAnterior.textContent = "Anterior";
  btnAnterior.disabled = paginaActual === 1;
  btnAnterior.onclick = () => {
    paginaActual--;
    mostrarCanciones();
  };
  paginacion.appendChild(btnAnterior);

  for (let i = 1; i <= totalPaginas; i++) {
    const btn = document.createElement("button");
    btn.textContent = i;
    if (i === paginaActual) btn.disabled = true;
    btn.onclick = () => {
      paginaActual = i;
      mostrarCanciones();
    };
    paginacion.appendChild(btn);
  }

  const btnSiguiente = document.createElement("button");
  btnSiguiente.textContent = "Siguiente";
  btnSiguiente.disabled = paginaActual === totalPaginas;
  btnSiguiente.onclick = () => {
    paginaActual++;
    mostrarCanciones();
  };
  paginacion.appendChild(btnSiguiente);
}

cargarExcel().then(data => {
  canciones = data;
  mostrarCanciones();
});
