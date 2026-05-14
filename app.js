const inventory = [
  {
    artesano: "Hilos de Luna",
    tipo: "Colectivo",
    categoria: "Textiles",
    producto: "Huipil",
    cantidad: 3,
    unidad: "pieza",
    existencia: 3,
    existenciaTexto: "3 piezas",
    precioVenta: 600,
    origen: "Etiqueta visible",
    estado: "Completo"
  },
  {
    artesano: "Hilos de Luna",
    tipo: "Colectivo",
    categoria: "Textiles",
    producto: "Rebozo",
    cantidad: 2,
    unidad: "pieza",
    existencia: 2,
    existenciaTexto: "2 piezas",
    precioVenta: null,
    origen: "Sin etiqueta",
    estado: "Pendiente"
  },
  {
    artesano: "Esencia del Valle",
    tipo: "Productor",
    categoria: "Licores",
    producto: "Licor de hierbas 750ml",
    cantidad: 5,
    unidad: "pieza",
    existencia: 5,
    existenciaTexto: "5 botellas",
    precioVenta: 250,
    origen: "Etiqueta visible",
    estado: "Completo"
  },
  {
    artesano: "Raíces Vivas",
    tipo: "Vivero",
    categoria: "Plantas",
    producto: "Tierra preparada",
    cantidad: 10,
    unidad: "kg",
    existencia: 5,
    existenciaTexto: "5 bolsas / 10 kg",
    precioVenta: 30,
    origen: "Derivado de $300 / 10kg",
    estado: "Completo"
  }
];

const currency = new Intl.NumberFormat("es-MX", {
  style: "currency",
  currency: "MXN",
  maximumFractionDigits: 0
});

const byId = (id) => document.getElementById(id);

function priceFor(item) {
  if (item.producto === "Rebozo") {
    const suggested = Number(byId("rebozoPrice").value || 0);
    return suggested > 0 ? suggested : null;
  }

  return item.precioVenta;
}

function computedItems() {
  return inventory.map((item) => {
    const price = priceFor(item);
    return {
      ...item,
      precioCalculado: price,
      total: price === null ? null : price * item.cantidad,
      estadoCalculado: price === null ? "Pendiente" : "Completo"
    };
  });
}

function renderSummary(items) {
  const confirmed = items.reduce((sum, item) => sum + (item.total || 0), 0);
  const pending = items.filter((item) => item.total === null);
  const units = items.reduce((sum, item) => sum + (item.existencia || item.cantidad), 0);
  const lowStock = items.filter((item) => item.unidad === "pieza" && item.cantidad <= 2).length;

  byId("confirmedValue").textContent = currency.format(confirmed);
  byId("pendingValue").textContent = pending.length ? `${pending.length} producto` : "$0";
  byId("registeredUnits").textContent = units;
  byId("activeAlerts").textContent = pending.length + lowStock;
}

function renderAlerts(items) {
  const alerts = [];

  items.forEach((item) => {
    if (item.total === null) {
      alerts.push({
        type: "danger",
        title: `${item.producto} sin precio`,
        copy: `Validar etiqueta o precio acordado con ${item.artesano}.`
      });
    }

    if (item.unidad === "pieza" && item.cantidad <= 2) {
      alerts.push({
        type: "",
        title: `${item.producto} con pocas piezas`,
        copy: `Quedan ${item.cantidad}; conviene revisar reposición o visibilidad.`
      });
    }
  });

  if (alerts.length === 0) {
    byId("alertsList").innerHTML = `
      <div class="alert">
        <strong>Sin alertas activas</strong>
        <span>Todos los productos visibles tienen precio y existencia suficiente.</span>
      </div>
    `;
    return;
  }

  byId("alertsList").innerHTML = alerts
    .map((alert) => `
      <div class="alert ${alert.type}">
        <strong>${alert.title}</strong>
        <span>${alert.copy}</span>
      </div>
    `)
    .join("");
}

function renderInventory(items) {
  const filter = byId("categoryFilter").value;
  const visible = filter === "Todos" ? items : items.filter((item) => item.categoria === filter);
  const maxQty = Math.max(...inventory.map((item) => item.cantidad));

  if (visible.length === 0) {
    byId("inventoryGrid").innerHTML = `<article class="product-card"><h3 class="product-title">Sin productos</h3><small>No hay registros en esta vista.</small></article>`;
    return;
  }

  byId("inventoryGrid").innerHTML = visible
    .map((item) => {
      const percent = Math.max(10, Math.round((item.cantidad / maxQty) * 100));
      const price = item.precioCalculado === null ? "Pendiente" : currency.format(item.precioCalculado);
      const total = item.total === null ? "Pendiente" : currency.format(item.total);
      const warn = item.estadoCalculado === "Pendiente";
      const priceLabel = item.unidad === "kg" ? "Precio por kg" : "Precio";

      return `
        <article class="product-card">
          <div class="product-top">
            <div>
              <h3 class="product-title">${item.producto}</h3>
              <span>${item.artesano} · ${item.categoria}</span>
            </div>
            <span class="tag ${warn ? "warn" : ""}">${item.estadoCalculado}</span>
          </div>
          <div class="product-meta">
            <div><span>Existencia</span><strong>${item.existenciaTexto || `${item.cantidad} ${item.unidad}`}</strong></div>
            <div><span>${priceLabel}</span><strong>${price}</strong></div>
            <div><span>Total</span><strong>${total}</strong></div>
          </div>
          <div class="bar" aria-label="Nivel de existencia"><i style="width:${percent}%"></i></div>
          <small>${item.origen}</small>
        </article>
      `;
    })
    .join("");
}

function renderPayments(items) {
  const grouped = new Map();

  items.forEach((item) => {
    if (!grouped.has(item.artesano)) {
      grouped.set(item.artesano, { total: 0, pending: 0, rows: 0 });
    }

    const entry = grouped.get(item.artesano);
    entry.rows += 1;
    if (item.total === null) entry.pending += 1;
    else entry.total += item.total;
  });

  byId("paymentsGrid").innerHTML = [...grouped.entries()]
    .map(([name, entry]) => `
      <article class="payment-card">
        <span>${entry.rows} producto${entry.rows === 1 ? "" : "s"}</span>
        <strong>${currency.format(entry.total)}</strong>
        <small>${name}${entry.pending ? ` · ${entry.pending} precio pendiente` : " · listo para cierre"}</small>
      </article>
    `)
    .join("");
}

function render() {
  const items = computedItems();
  renderSummary(items);
  renderAlerts(items);
  renderInventory(items);
  renderPayments(items);
}

byId("rebozoPrice").addEventListener("input", render);
byId("categoryFilter").addEventListener("change", render);
byId("printButton").addEventListener("click", () => window.print());

render();
