let globalData = [];

const dropzone = document.getElementById("dropzone");
dropzone.addEventListener("dragover", e => {
  e.preventDefault();
  dropzone.classList.add("dragover");
});
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
dropzone.addEventListener("drop", e => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  const file = e.dataTransfer.files[0];
  readExcel(file);
});

document.getElementById("clearBtn").addEventListener("click", clearDashboard);

function readExcel(file) {
  const reader = new FileReader();
  reader.onload = function(e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    globalData = XLSX.utils.sheet_to_json(sheet);
    generateCharts();
  };
  reader.readAsArrayBuffer(file);
}

function clearDashboard() {
  document.querySelectorAll("canvas").forEach(c => {
    const ctx = c.getContext("2d");
    ctx.clearRect(0, 0, c.width, c.height);
  });
  document.querySelectorAll("section").forEach(s => {
    if (s.id.includes("Section")) s.style.display = "none";
  });
}

function showSection(id) {
  document.getElementById(id).style.display = "block";
}

function generateCharts() {
  // Ventas Mensuales
  const meses = {};
  globalData.forEach(row => {
    const mes = row["Mes"];
    const bruto = row["Total Bruto"];
    meses[mes] = (meses[mes] || 0) + bruto;
  });
  showSection("ventasMensualesSection");
  new Chart(document.getElementById("ventasMensuales"), { type: "bar", data: { labels: Object.keys(meses), datasets: [{ label: "Ventas Mensuales", data: Object.values(meses), backgroundColor: "#00ffff" }] } });

  // Categoría Producto
  const categorias = {};
  globalData.forEach(row => {
    const cat = row["Categoria"];
    categorias[cat] = (categorias[cat] || 0) + row["Total Bruto"];
  });
  showSection("categoriaProductoSection");
  new Chart(document.getElementById("categoriaProducto"), { type: "bar", data: { labels: Object.keys(categorias), datasets: [{ label: "Categoría", data: Object.values(categorias), backgroundColor: "#ff0066" }] } });

  // Género
  const generos = {};
  globalData.forEach(row => {
    const g = row["Genero"];
    generos[g] = (generos[g] || 0) + row["Total Bruto"];
  });
  showSection("ventasGeneroSection");
  new Chart(document.getElementById("ventasGenero"), { type: "polarArea", data: { labels: Object.keys(generos), datasets: [{ data: Object.values(generos), backgroundColor: ["#00ffff","#ff0066","#ffaa00"] }] } });

  // Talla (embudo → orden descendente)
  const tallas = {};
  globalData.forEach(row => {
    const t = row["Talla"];
    tallas[t] = (tallas[t] || 0) + row["Total Bruto"];
  });
  const tallasOrdenadas = Object.entries(tallas).sort((a,b)=>b[1]-a[1]);
  showSection("ventasTallaSection");
  new Chart(document.getElementById("ventasTalla"), { type: "bar", data: { labels: tallasOrdenadas.map(x=>x[0]), datasets: [{ label: "Ventas por Talla", data: tallasOrdenadas.map(x=>x[1]), backgroundColor: "#ffaa00" }] } });

  // Colores
  const colores = {};
  globalData.forEach(row => {
    const c = row["Color"];
    colores[c] = (colores[c] || 0) + row["Total Bruto"];
  });
  showSection("ventasColorSection");
  new Chart(document.getElementById("ventasColor"), { type: "bar", data: { labels: Object.keys(colores), datasets: [{ label: "Colores", data: Object.values(colores), backgroundColor: "#00ffff" }] } });

