const fs = require("fs");
const path = require("path");
const crypto = require("node:crypto");
const readline = require("node:readline");
const XLSX = require("xlsx");
const { chromium } = require("playwright");
require("dotenv").config();

function parseCliArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i += 1) {
    const actual = String(argv[i] || "");
    if (!actual.startsWith("--")) continue;
    const clave = actual.slice(2).trim();
    const siguiente = argv[i + 1];
    if (!clave) continue;
    if (siguiente && !String(siguiente).startsWith("--")) {
      args[clave] = String(siguiente).trim();
      i += 1;
    } else {
      args[clave] = "true";
    }
  }
  return args;
}

const LOGIN_URL = process.env.LOGIN_URL || "https://tuviajecx.com/cemexterceros/login";
const CONSULTA_URL =
  process.env.CONSULTA_URL || new URL("timedriving", LOGIN_URL).toString();
const CLI_ARGS = parseCliArgs(process.argv.slice(2));
const EXCEL_PATH_CLI = CLI_ARGS.excel || "";
const PLACA_OBJETIVO_CLI = CLI_ARGS.placa || "";
const PASSWORD_MODO_100_CLI = CLI_ARGS["password-modo100"] || CLI_ARGS.passwordModo100 || "";
const HEADLESS = (process.env.HEADLESS || "false").toLowerCase() === "true";
const PAUSA_MS = Number(process.env.PAUSA_MS || 250);
const SLOW_MO = Number(process.env.SLOW_MO || 0);
const VENTANAS_PARALELAS = Math.max(1, Number(process.env.VENTANAS_PARALELAS || 15));
const SCREEN_WIDTH = Math.max(1280, Number(process.env.SCREEN_WIDTH || 1920));
const SCREEN_HEIGHT = Math.max(720, Number(process.env.SCREEN_HEIGHT || 1080));
const WINDOW_GRID_COLUMNS = Math.max(
  1,
  Number(process.env.WINDOW_GRID_COLUMNS || Math.ceil(Math.sqrt(VENTANAS_PARALELAS)))
);
const REINTENTOS_POR_CONDUCTOR = Math.max(1, Number(process.env.REINTENTOS_POR_CONDUCTOR || 3));
const REPROCESAR_FALLIDOS_SECUENCIAL =
  (process.env.REPROCESAR_FALLIDOS_SECUENCIAL || "true").toLowerCase() === "true";
const ESPERA_REINTENTO_MS = Math.max(300, Number(process.env.ESPERA_REINTENTO_MS || 1200));
const MAX_CONDUCTORES = Math.max(0, Number(process.env.MAX_CONDUCTORES || 0));
const PASSWORD_FIJA = process.env.PASSWORD_FIJA || "";
const PASSWORD_MODO_100_HASH = normalizarTexto(process.env.PASSWORD_MODO_100_HASH || "");
const CONDUCTORES_PATH = path.resolve(process.cwd(), "conductores.json");
const EVIDENCIAS_DIR = path.resolve(process.cwd(), "evidencias");
const EXCEL_PATH = EXCEL_PATH_CLI
  ? path.resolve(process.cwd(), EXCEL_PATH_CLI)
  : process.env.EXCEL_PATH
    ? path.resolve(process.cwd(), process.env.EXCEL_PATH)
    : "";
const PLACA_OBJETIVO = normalizarPlaca(PLACA_OBJETIVO_CLI || process.env.PLACA_OBJETIVO || "");

function dormir(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function normalizarTexto(valor) {
  return String(valor || "").trim();
}

function sha256(texto) {
  return crypto.createHash("sha256").update(String(texto || ""), "utf8").digest("hex");
}

async function solicitarPasswordModo100() {
  if (!process.stdin.isTTY || !process.stdout.isTTY) {
    return "";
  }

  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });

  try {
    const respuesta = await new Promise((resolve) => {
      rl.question("Modo 100% bloqueado. Ingresa contrasena: ", resolve);
    });
    return normalizarTexto(respuesta);
  } finally {
    rl.close();
  }
}

async function validarAccesoModo100() {
  if (!PASSWORD_MODO_100_HASH) {
    throw new Error(
      "Modo 100% bloqueado: define PASSWORD_MODO_100_HASH en el entorno para habilitar verificacion."
    );
  }

  const passwordIngresada = normalizarTexto(PASSWORD_MODO_100_CLI) || (await solicitarPasswordModo100());
  if (!passwordIngresada || sha256(passwordIngresada) !== PASSWORD_MODO_100_HASH.toLowerCase()) {
    throw new Error(
      "Acceso denegado al modo 100%. Debes ingresar la contrasena correcta para procesar todas las placas de conductores."
    );
  }
}

function normalizarPlaca(valor) {
  return normalizarTexto(valor).toUpperCase().replace(/[^A-Z0-9]/g, "");
}

function normalizarClaveColumna(valor) {
  return normalizarTexto(valor)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function buscarValorPorAlias(fila, aliases) {
  if (!fila || typeof fila !== "object") {
    return "";
  }

  const normalizados = aliases.map((alias) => normalizarClaveColumna(alias));
  const entries = Object.entries(fila);

  for (const [key, value] of entries) {
    const k = normalizarClaveColumna(key);
    if (normalizados.includes(k)) {
      return normalizarTexto(value);
    }
  }

  for (const [key, value] of entries) {
    const k = normalizarClaveColumna(key);
    if (normalizados.some((alias) => k.includes(alias))) {
      return normalizarTexto(value);
    }
  }

  return "";
}

function extraerDocumentoDesdeConductor(valorConductor) {
  const texto = normalizarTexto(valorConductor);
  if (!texto) return "";

  // Ejemplo esperado: "JUAN PEREZ - 12345678"
  const posibles = texto.match(/\d[\d.\-\s]{3,}\d|\d{5,}/g) || [];
  const cedulas = posibles
    .map((item) => item.replace(/\D/g, ""))
    .filter((item) => item.length >= 5);

  if (cedulas.length === 0) {
    const soloDigitos = texto.replace(/\D/g, "");
    return soloDigitos.length >= 5 ? soloDigitos : "";
  }

  return cedulas.sort((a, b) => b.length - a.length)[0];
}

function parseFechaHoraDestara(valor) {
  if (valor instanceof Date && !Number.isNaN(valor.getTime())) {
    return valor.getTime();
  }

  if (typeof valor === "number" && Number.isFinite(valor)) {
    if (valor > 0) {
      const fechaExcel = XLSX.SSF.parse_date_code(valor);
      if (fechaExcel) {
        const fecha = new Date(
          fechaExcel.y,
          Math.max(0, fechaExcel.m - 1),
          Math.max(1, fechaExcel.d || 1),
          fechaExcel.H || 0,
          fechaExcel.M || 0,
          fechaExcel.S || 0
        );
        if (!Number.isNaN(fecha.getTime())) {
          return fecha.getTime();
        }
      }
    }
  }

  const texto = normalizarTexto(valor);
  if (!texto) return null;

  const directo = Date.parse(texto);
  if (!Number.isNaN(directo)) {
    return directo;
  }

  const fechaHora = texto.match(
    /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?$/i
  );
  if (fechaHora) {
    let dia = Number(fechaHora[1]);
    let mes = Number(fechaHora[2]);
    let anio = Number(fechaHora[3]);
    let hora = Number(fechaHora[4] || 0);
    const minuto = Number(fechaHora[5] || 0);
    const segundo = Number(fechaHora[6] || 0);
    const ampm = normalizarTexto(fechaHora[7]).toUpperCase();

    if (anio < 100) anio += 2000;
    if (ampm === "PM" && hora < 12) hora += 12;
    if (ampm === "AM" && hora === 12) hora = 0;

    const fecha = new Date(anio, Math.max(0, mes - 1), Math.max(1, dia), hora, minuto, segundo);
    if (!Number.isNaN(fecha.getTime())) {
      return fecha.getTime();
    }
  }

  const soloHora = texto.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (soloHora) {
    let hora = Number(soloHora[1]);
    const minuto = Number(soloHora[2]);
    const segundo = Number(soloHora[3] || 0);
    const ampm = normalizarTexto(soloHora[4]).toUpperCase();
    if (ampm === "PM" && hora < 12) hora += 12;
    if (ampm === "AM" && hora === 12) hora = 0;
    const base = new Date(1970, 0, 1, hora, minuto, segundo);
    return base.getTime();
  }

  return null;
}

function cargarObjetivosDesdeExcel(excelPath, placaObjetivo = "") {
  if (!excelPath) {
    throw new Error("Debes indicar la ruta del Excel usando --excel o EXCEL_PATH.");
  }
  if (!fs.existsSync(excelPath)) {
    throw new Error(`No existe el archivo Excel: ${excelPath}`);
  }

  const workbook = XLSX.readFile(excelPath, { cellDates: true });
  const primeraHoja = workbook.SheetNames[0];
  if (!primeraHoja) {
    throw new Error("El Excel no contiene hojas disponibles.");
  }
  const sheet = workbook.Sheets[primeraHoja];
  const filas = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: true });
  if (!Array.isArray(filas) || filas.length === 0) {
    throw new Error("El Excel no contiene filas de datos.");
  }

  const porPlaca = new Map();

  for (let i = 0; i < filas.length; i += 1) {
    const fila = filas[i];
    const placaFila = buscarValorPorAlias(fila, [
      "placa vehiculo 1",
      "placa",
      "plate",
      "vehiculo",
      "placa vehiculo",
      "placa_vehiculo",
      "license plate",
    ]);
    const placaNormalizada = normalizarPlaca(placaFila);
    if (!placaNormalizada) continue;
    if (placaObjetivo && placaNormalizada !== placaObjetivo) continue;

    const horaDestara = buscarValorPorAlias(fila, ["hora destara", "hora", "hora viaje"]);
    const timestamp = parseFechaHoraDestara(horaDestara);

    const actual = porPlaca.get(placaNormalizada) || null;
    const debeReemplazar =
      actual === null ||
      (timestamp !== null && (actual.timestamp === null || timestamp > actual.timestamp)) ||
      (timestamp === null && actual.timestamp === null && i + 2 > actual.filaExcel);

    if (debeReemplazar) {
      porPlaca.set(placaNormalizada, {
        fila,
        filaExcel: i + 2, // +2 por encabezado + base 1.
        timestamp,
        horaDestara: horaDestara === undefined ? "" : String(horaDestara),
      });
    }
  }

  if (porPlaca.size === 0) {
    if (placaObjetivo) {
      throw new Error(
        `No se encontro la placa ${placaObjetivo} en el Excel. Verifica la columna "Placa Vehículo 1".`
      );
    }
    throw new Error('No se encontraron placas validas en la columna "Placa Vehículo 1".');
  }

  const objetivos = [];
  for (const [placa, data] of porPlaca.entries()) {
    const textoConductor = buscarValorPorAlias(data.fila, ["conductor", "nombre conductor", "driver"]);
    const documento =
      extraerDocumentoDesdeConductor(textoConductor) ||
      buscarValorPorAlias(data.fila, [
        "documento",
        "cedula",
        "identificacion",
        "identificacion conductor",
        "numero documento",
        "no documento",
        "doc conductor",
        "driver",
      ]);
    const password =
      buscarValorPorAlias(data.fila, ["password", "clave", "contrasena", "contraseña"]) ||
      PASSWORD_FIJA ||
      documento;

    if (!documento) {
      throw new Error(
        `No pude extraer la cedula desde la columna "Conductor" para la placa ${placa} (fila ${data.filaExcel}).`
      );
    }

    objetivos.push({
      documento,
      password,
      placaObjetivo: placa,
      filaExcel: data.filaExcel,
      horaDestara: data.horaDestara,
    });
  }

  return objetivos;
}

function cargarConductores() {
  if (!fs.existsSync(CONDUCTORES_PATH)) {
    throw new Error(`No existe el archivo de conductores: ${CONDUCTORES_PATH}`);
  }

  const contenido = fs.readFileSync(CONDUCTORES_PATH, "utf8");
  const data = JSON.parse(contenido);
  if (!Array.isArray(data) || data.length === 0) {
    throw new Error("conductores.json debe contener un arreglo con al menos 1 conductor.");
  }

  return data.map((item, idx) => {
    const documento = normalizarTexto(item.documento);
    const password = normalizarTexto(item.password) || PASSWORD_FIJA || documento;
    if (!documento) {
      throw new Error(`Conductor en indice ${idx} no tiene documento.`);
    }
    if (!password) {
      throw new Error(
        `Conductor ${documento} sin password. Define "password" en conductores.json o PASSWORD_FIJA en .env`
      );
    }
    return { documento, password };
  });
}

async function primerVisible(candidatos, timeoutMs = 4000) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeoutMs) {
    for (const locator of candidatos) {
      try {
        const cantidad = await locator.count();
        if (cantidad > 0 && (await locator.first().isVisible())) {
          return locator.first();
        }
      } catch (_err) {
        // Ignorar errores temporales de render.
      }
    }
    await dormir(100);
  }
  return null;
}

async function sesionActivaEnPortal(page) {
  const url = page.url().toLowerCase();
  if (url.includes("/home") || url.includes("timedriving")) {
    return true;
  }

  const marcadorSesion = await primerVisible([
    page.getByRole("link", { name: /^inicio$/i }),
    page.getByRole("link", { name: /conductor/i }),
    page.locator("a,button,li").filter({ hasText: /^inicio$/i }),
    page.locator("a,button,li").filter({ hasText: /conductor/i }),
  ], 1500);

  return Boolean(marcadorSesion);
}

async function login(page, conductor) {
  await page.goto(LOGIN_URL, { waitUntil: "domcontentloaded", timeout: 60000 });
  await page.waitForLoadState("networkidle").catch(() => null);
  await asegurarCierreModalInformativo(page);

  // Si ya hay sesion activa (quedo en home), evitar buscar campos de login.
  if (await sesionActivaEnPortal(page)) {
    await page.goto(CONSULTA_URL, { waitUntil: "domcontentloaded", timeout: 60000 }).catch(() => null);
    await page.waitForURL(/timedriving|ciclo|consulta/i, { timeout: 12000 }).catch(() => null);
    await asegurarCierreModalInformativo(page);
    return;
  }

  const usuarioInput = await primerVisible([
    page.getByLabel(/usuario|documento|identidad|cedula/i),
    page.getByPlaceholder(/usuario|documento|identidad|cedula/i),
    page.locator("input[type='text'], input:not([type])"),
  ]);

  const passwordInput = await primerVisible([
    page.getByLabel(/contrase|clave|password/i),
    page.getByPlaceholder(/contrase|clave|password/i),
    page.locator("input[type='password']"),
  ]);

  const botonIngresar = await primerVisible([
    page.getByRole("button", { name: /ingresar|entrar|login/i }),
    page.locator("button, input[type='submit']").filter({ hasText: /ingresar|entrar|login/i }),
    page.locator("button, input[type='submit']"),
  ]);

  if (!usuarioInput || !passwordInput || !botonIngresar) {
    // Fallback: intentar entrar directo a timedriving por si la sesion ya existe.
    await page.goto(CONSULTA_URL, { waitUntil: "domcontentloaded", timeout: 60000 }).catch(() => null);
    await asegurarCierreModalInformativo(page);
    if (await sesionActivaEnPortal(page)) {
      return;
    }
    throw new Error("No se encontraron los campos de login (usuario/password/boton).");
  }

  await usuarioInput.fill(conductor.documento);
  await passwordInput.fill(conductor.password);
  await botonIngresar.click();

  await page.waitForLoadState("domcontentloaded");
  await dormir(Math.min(PAUSA_MS, 150));
  await asegurarCierreModalInformativo(page);

  // Requisito operativo: ir directo a la pagina de busqueda de placas tras login.
  await page.goto(CONSULTA_URL, { waitUntil: "domcontentloaded", timeout: 60000 }).catch(() => null);
  await page.waitForURL(/timedriving|ciclo|consulta/i, { timeout: 12000 }).catch(() => null);
  await asegurarCierreModalInformativo(page);
}

async function cerrarModalInformativo(page) {
  const modalVisible = page.locator("#modalinformativo.show, .modal.show");

  for (let intento = 0; intento < 6; intento += 1) {
    const hayModal = await modalVisible.count();
    if (!hayModal) {
      return;
    }

    const cerrarBtn = await primerVisible([
      page.locator("#modalinformativo .close, #modalinformativo [data-dismiss='modal']"),
      page.locator(".modal.show .close, .modal.show [data-dismiss='modal']"),
      page.getByRole("button", { name: /cerrar|close/i }),
    ], 1200);

    if (cerrarBtn) {
      await cerrarBtn.click({ force: true }).catch(() => null);
    } else {
      await page.keyboard.press("Escape").catch(() => null);
    }

    await dormir(Math.max(100, PAUSA_MS));
  }
}

async function forzarCerrarModalInformativo(page) {
  await page.evaluate(() => {
    const modales = document.querySelectorAll(".modal.show, #modalinformativo");
    modales.forEach((modal) => {
      modal.classList.remove("show");
      modal.setAttribute("style", "display: none !important;");
      modal.setAttribute("aria-hidden", "true");
    });

    const backdrops = document.querySelectorAll(".modal-backdrop");
    backdrops.forEach((b) => b.remove());

    document.body.classList.remove("modal-open");
    document.body.style.removeProperty("padding-right");
    document.body.style.removeProperty("overflow");
  }).catch(() => null);
}

async function asegurarCierreModalInformativo(page) {
  for (let i = 0; i < 3; i += 1) {
    await cerrarModalInformativo(page);
    await forzarCerrarModalInformativo(page);

    const sigueVisible = await page
      .locator("#modalinformativo.show, .modal.show, .modal-backdrop.show")
      .count();
    if (!sigueVisible) {
      return;
    }
    await page.keyboard.press("Escape").catch(() => null);
    await dormir(150);
  }
}

async function abrirConsultaCiclos(page) {
  // Flujo principal: acceso directo a timedriving.
  await page.goto(CONSULTA_URL, { waitUntil: "domcontentloaded" }).catch(() => null);
  await asegurarCierreModalInformativo(page);
  if (page.url().toLowerCase().includes("timedriving")) {
    return;
  }
  throw new Error("No fue posible entrar directo a timedriving despues del login.");
}

async function obtenerOpcionesPlaca(page) {
  const selectPlaca = await primerVisible([
    page.locator("select[name*='placa' i], select[id*='placa' i]"),
    page.getByLabel(/placa/i),
    page.locator("select"),
  ], 8000);

  if (!selectPlaca) {
    throw new Error("No se encontro el selector de placa.");
  }

  const opciones = await selectPlaca.locator("option").evaluateAll((opts) =>
    opts
      .map((o) => ({
        value: (o.value || "").trim(),
        text: (o.textContent || "").trim(),
      }))
      .filter((o) => o.value && !/seleccione|todos|all/i.test(o.text))
  );

  return { selectPlaca, opciones };
}

async function clickBuscar(page) {
  await asegurarCierreModalInformativo(page);

  const botonBuscar = await primerVisible([
    page.getByRole("button", { name: /buscar/i }),
    page.getByText(/^buscar$/i),
    page.locator("button, input[type='submit']").filter({ hasText: /buscar/i }),
    page.locator("button:has(i.fa-search), button:has(i[class*='search'])"),
    page.locator("label:has-text('Placa')").locator("xpath=following::button[1]"),
    page.locator("select[name*='placa' i], select[id*='placa' i]").locator("xpath=following::button[1]"),
  ], 6000);

  if (!botonBuscar) {
    throw new Error("No se encontro el boton 'buscar'.");
  }

  await botonBuscar.click();
  await page.waitForLoadState("domcontentloaded");
  await dormir(Math.min(PAUSA_MS, 120));
}

async function clickVerAutogestion(page) {
  const botonAutogestion = await primerVisible([
    page.getByRole("button", { name: /autogesti[oó]n/i }),
    page.getByRole("link", { name: /autogesti[oó]n/i }),
    page.getByText(/ver\s*autogesti[oó]n|autogesti[oó]n/i),
    page.locator("a, button").filter({ hasText: /ver/i }).filter({ hasText: /autogesti[oó]n/i }),
  ], 7000);

  if (!botonAutogestion) {
    throw new Error("No se encontro el boton/enlace 'ver autogestion'.");
  }

  await botonAutogestion.click();
  await page.waitForLoadState("domcontentloaded");
  await dormir(Math.min(PAUSA_MS, 120));
}

async function cerrarYVolverDesdeAutogestion(page) {
  const candidatosCerrar = [
    page.getByRole("button", { name: /cerrar|close/i }),
    page.getByRole("link", { name: /cerrar|close/i }),
    page.locator("a, button").filter({ hasText: /cerrar/i }),
  ];

  let cierreConfirmado = false;
  for (let intento = 1; intento <= 4; intento += 1) {
    const botonCerrar = await primerVisible(candidatosCerrar, 3000);
    if (!botonCerrar) {
      break;
    }

    await botonCerrar.click({ force: true }).catch(() => null);
    await page.waitForLoadState("domcontentloaded").catch(() => null);
    await dormir(Math.min(PAUSA_MS, 120));

    // Fallback por JS si el click normal no tuvo efecto.
    if (await botonCerrar.isVisible().catch(() => false)) {
      await botonCerrar
        .evaluate((el) => {
          if (el && typeof el.click === "function") el.click();
        })
        .catch(() => null);
      await dormir(Math.min(PAUSA_MS, 120));
    }

    const sigueCierreVisible = await botonCerrar.isVisible().catch(() => false);
    const hayVolver = Boolean(
      await primerVisible(
        [
          page.getByRole("button", { name: /volver|regresar|atr[aá]s/i }),
          page.getByRole("link", { name: /volver|regresar|atr[aá]s/i }),
          page.locator("a, button").filter({ hasText: /volver|regresar|atr[aá]s/i }),
        ],
        1500
      )
    );

    if (!sigueCierreVisible || hayVolver) {
      cierreConfirmado = true;
      break;
    }
  }

  if (!cierreConfirmado) {
    throw new Error("No fue posible confirmar que se oprimio el boton 'Cerrar' en autogestion.");
  }

  const botonVolver = await primerVisible([
    page.getByRole("button", { name: /volver|regresar|atr[aá]s/i }),
    page.getByRole("link", { name: /volver|regresar|atr[aá]s/i }),
    page.locator("a, button").filter({ hasText: /volver|regresar|atr[aá]s/i }),
  ], 5000);

  if (botonVolver) {
    await botonVolver.click({ force: true }).catch(() => null);
    await page.waitForLoadState("domcontentloaded").catch(() => null);
    await dormir(Math.min(PAUSA_MS, 120));
    return;
  }

  const yaEnConsulta = await primerVisible(
    [
      page.locator("select[name*='placa' i], select[id*='placa' i]"),
      page.getByText(/consulta\s*ciclo/i),
    ],
    2500
  );

  if (yaEnConsulta) {
    return;
  }

  throw new Error("No se encontro 'Volver' ni se detecto regreso a Consulta Ciclo tras cerrar autogestion.");
}

async function verificarIndicadorUltimaAutogestion(page) {
  const indicador = await primerVisible(
    [
      page.getByText(/ultima\s+autogesti[oó]n/i),
      page.locator("p,div,span,td").filter({ hasText: /ultima\s+autogesti[oó]n/i }),
    ],
    7000
  );

  if (!indicador) {
    throw new Error(
      "No aparecio el texto de 'Ultima autogestion' tras el segundo ingreso a autogestion."
    );
  }
}

async function procesarConductorEnPagina(page, conductor) {
  let placasProcesadas = 0;
  const placaObjetivoConductor = normalizarPlaca(conductor.placaObjetivo || PLACA_OBJETIVO || "");

  try {
    console.log(
      `\n=== Conductor ${conductor.documento}${placaObjetivoConductor ? ` | placa ${placaObjetivoConductor}` : ""} ===`
    );
    await login(page, conductor);
    await asegurarCierreModalInformativo(page);
    await abrirConsultaCiclos(page);
    const consultaUrl = page.url().toLowerCase().includes("timedriving") ? page.url() : CONSULTA_URL;

    let opcionesData;
    try {
      opcionesData = await obtenerOpcionesPlaca(page);
    } catch (_err) {
      await page.goto(consultaUrl, { waitUntil: "domcontentloaded" });
      await asegurarCierreModalInformativo(page);
      opcionesData = await obtenerOpcionesPlaca(page);
    }
    const { opciones } = opcionesData;
    if (opciones.length === 0) {
      console.log(`[${conductor.documento}] Sin placas disponibles.`);
      return {
        documento: conductor.documento,
        placaObjetivo: placaObjetivoConductor,
        placasProcesadas,
        ok: true,
      };
    }

    let opcionesAProcesar = opciones;
    if (placaObjetivoConductor) {
      const opcionObjetivo = opciones.find(
        (opcion) =>
          normalizarPlaca(opcion.value) === placaObjetivoConductor ||
          normalizarPlaca(opcion.text) === placaObjetivoConductor
      );
      if (!opcionObjetivo) {
        throw new Error(
          `La placa objetivo ${placaObjetivoConductor} no aparece en el selector del conductor ${conductor.documento}.`
        );
      }
      opcionesAProcesar = [opcionObjetivo];
    }

    for (const opcion of opcionesAProcesar) {
      await page.goto(consultaUrl, { waitUntil: "domcontentloaded" });
      await dormir(Math.min(PAUSA_MS, 120));
      await asegurarCierreModalInformativo(page);
      let selectActual;
      try {
        ({ selectPlaca: selectActual } = await obtenerOpcionesPlaca(page));
      } catch (_err) {
        await page.goto(consultaUrl, { waitUntil: "domcontentloaded" });
        await asegurarCierreModalInformativo(page);
        ({ selectPlaca: selectActual } = await obtenerOpcionesPlaca(page));
      }
      console.log(`[${conductor.documento}] Procesando placa: ${opcion.text || opcion.value}`);
      await selectActual.selectOption(opcion.value);
      await dormir(Math.max(50, Math.min(PAUSA_MS, 120)));
      await clickBuscar(page);

      // 1er ingreso: abre autogestion y regresa.
      await clickVerAutogestion(page);
      await cerrarYVolverDesdeAutogestion(page);

      // 2do ingreso: rehace busqueda de la misma placa para validar el indicador.
      await page.goto(consultaUrl, { waitUntil: "domcontentloaded" });
      await asegurarCierreModalInformativo(page);
      let selectVerificacion;
      ({ selectPlaca: selectVerificacion } = await obtenerOpcionesPlaca(page));
      await selectVerificacion.selectOption(opcion.value);
      await dormir(Math.max(50, Math.min(PAUSA_MS, 120)));
      await clickBuscar(page);
      await clickVerAutogestion(page);
      await verificarIndicadorUltimaAutogestion(page);
      await cerrarYVolverDesdeAutogestion(page);

      placasProcesadas += 1;
    }

    return {
      documento: conductor.documento,
      placaObjetivo: placaObjetivoConductor,
      placasProcesadas,
      ok: true,
    };
  } catch (error) {
    const sufijoPlaca = placaObjetivoConductor ? `-${placaObjetivoConductor}` : "";
    const rutaCaptura = path.join(EVIDENCIAS_DIR, `${conductor.documento}${sufijoPlaca}-error.png`);
    fs.mkdirSync(EVIDENCIAS_DIR, { recursive: true });
    await page.screenshot({ path: rutaCaptura, fullPage: true }).catch(() => null);
    console.error(`[${conductor.documento}] Error: ${error.message}`);
    console.error(`[${conductor.documento}] Captura: ${rutaCaptura}`);
    return {
      documento: conductor.documento,
      placaObjetivo: placaObjetivoConductor,
      placasProcesadas,
      ok: false,
      error: error.message,
    };
  }
}

async function procesarConductorConReintentos(page, conductor, maxIntentos = REINTENTOS_POR_CONDUCTOR) {
  let ultimoResultado = null;
  for (let intento = 1; intento <= maxIntentos; intento += 1) {
    if (intento > 1) {
      console.log(`[${conductor.documento}] Reintento ${intento}/${maxIntentos}...`);
      await page.goto("about:blank").catch(() => null);
      await dormir(ESPERA_REINTENTO_MS);
    }

    ultimoResultado = await procesarConductorEnPagina(page, conductor);
    if (ultimoResultado.ok) {
      return ultimoResultado;
    }
  }
  return ultimoResultado;
}

function guardarResultado(resultados, nuevoResultado) {
  const idx = resultados.findIndex(
    (r) =>
      r.documento === nuevoResultado.documento &&
      normalizarPlaca(r.placaObjetivo || "") === normalizarPlaca(nuevoResultado.placaObjetivo || "")
  );
  if (idx >= 0) {
    resultados[idx] = nuevoResultado;
  } else {
    resultados.push(nuevoResultado);
  }
}

function dividirEnLotes(items, tamanoLote) {
  const lotes = [];
  for (let i = 0; i < items.length; i += tamanoLote) {
    lotes.push(items.slice(i, i + tamanoLote));
  }
  return lotes;
}

async function limpiarSesionVentana(context, page) {
  await context.clearCookies().catch(() => null);
  await page.goto("about:blank").catch(() => null);
  await page
    .evaluate(() => {
      localStorage.clear();
      sessionStorage.clear();
    })
    .catch(() => null);
}

function obtenerGeometriaVentana(indiceVentana, totalVentanas) {
  const columnas = Math.min(WINDOW_GRID_COLUMNS, totalVentanas);
  const filas = Math.ceil(totalVentanas / columnas);
  const ancho = Math.max(300, Math.floor(SCREEN_WIDTH / columnas));
  const alto = Math.max(240, Math.floor(SCREEN_HEIGHT / filas));
  const col = indiceVentana % columnas;
  const fila = Math.floor(indiceVentana / columnas);
  const x = col * ancho;
  const y = fila * alto;

  return {
    x,
    y,
    ancho,
    alto,
    viewportWidth: Math.max(280, ancho - 16),
    viewportHeight: Math.max(200, alto - 90),
  };
}

async function procesarConductoresPorLotes(browser, conductores, tamanoLote, pestanasMaximas) {
  const resultados = [];
  const lotes = dividirEnLotes(conductores, tamanoLote);
  const paginasParalelas = Math.max(1, Math.min(pestanasMaximas, tamanoLote));

  for (let indiceLote = 0; indiceLote < lotes.length; indiceLote += 1) {
    const lote = lotes[indiceLote];
    console.log(`\n--- Lote ${indiceLote + 1}/${lotes.length} | conductores: ${lote.length} ---`);
    const context = await browser.newContext();
    try {

      for (let i = 0; i < lote.length; i += paginasParalelas) {
        const grupo = lote.slice(i, i + paginasParalelas);
        const tareas = grupo.map(async (conductor) => {
          const page = await context.newPage();
          try {
            return await procesarConductorConReintentos(page, conductor);
          } finally {
            await page.close().catch(() => null);
          }
        });
        const resultadosGrupo = await Promise.all(tareas);
        for (const resultado of resultadosGrupo) {
          guardarResultado(resultados, resultado);
        }
      }

      if (REPROCESAR_FALLIDOS_SECUENCIAL) {
        const fallidosLote = lote.filter((conductor) => {
          const r = resultados.find((x) => x.documento === conductor.documento);
          return r && !r.ok;
        });

        if (fallidosLote.length > 0) {
          console.log(
            `Lote ${indiceLote + 1}: reprocesando secuencialmente ${fallidosLote.length} fallidos...`
          );
        }

        for (const conductor of fallidosLote) {
          const page = await context.newPage();
          try {
            const resultado = await procesarConductorConReintentos(
              page,
              conductor,
              REINTENTOS_POR_CONDUCTOR
            );
            guardarResultado(resultados, resultado);
          } finally {
            await page.close().catch(() => null);
          }
        }
      }
    } finally {
      await context.close().catch(() => null);
    }
  }
  return resultados;
}

async function procesarConductoresEnVentanasParalelas(conductores, ventanasParalelas) {
  const cola = [...conductores];
  const resultados = [];
  const workersCount = Math.min(ventanasParalelas, cola.length);

  const workers = Array.from({ length: workersCount }, (_, i) =>
    (async () => {
      const numeroVentana = i + 1;
      const geo = obtenerGeometriaVentana(i, workersCount);
      const browser = await chromium.launch({
        headless: HEADLESS,
        slowMo: SLOW_MO,
        args: [`--window-position=${geo.x},${geo.y}`, `--window-size=${geo.ancho},${geo.alto}`],
      });
      const context = await browser.newContext({
        viewport: {
          width: geo.viewportWidth,
          height: geo.viewportHeight,
        },
      });
      const page = await context.newPage();

      try {
        while (cola.length > 0) {
          const conductor = cola.shift();
          if (!conductor) {
            break;
          }

          console.log(
            `\n[Ventana ${numeroVentana}] Conductor ${conductor.documento}${conductor.placaObjetivo ? ` | placa ${conductor.placaObjetivo}` : ""}`
          );
          await limpiarSesionVentana(context, page);
          const resultado = await procesarConductorConReintentos(page, conductor);
          guardarResultado(resultados, resultado);

          // Si falla en paralelo, reintento final aislado en la misma ventana.
          if (REPROCESAR_FALLIDOS_SECUENCIAL && !resultado.ok) {
            console.log(
              `[Ventana ${numeroVentana}] Reproceso final ${conductor.documento}${conductor.placaObjetivo ? ` | placa ${conductor.placaObjetivo}` : ""}...`
            );
            await limpiarSesionVentana(context, page);
            const finalResultado = await procesarConductorConReintentos(
              page,
              conductor,
              REINTENTOS_POR_CONDUCTOR
            );
            guardarResultado(resultados, finalResultado);
          }
        }
      } finally {
        await context.close().catch(() => null);
        await browser.close().catch(() => null);
      }
    })()
  );

  await Promise.all(workers);
  return resultados;
}

async function main() {
  let todosConductores = [];
  if (EXCEL_PATH) {
    todosConductores = cargarObjetivosDesdeExcel(EXCEL_PATH, PLACA_OBJETIVO);
    if (PLACA_OBJETIVO) {
      console.log(
        `Modo Excel por placa: ${PLACA_OBJETIVO} | Objetivos cargados: ${todosConductores.length}`
      );
    } else {
      console.log(`Modo Excel masivo: placas unicas a procesar: ${todosConductores.length}`);
    }
  } else {
    await validarAccesoModo100();
    console.log("Modo 100% habilitado con contrasena.");
    todosConductores = cargarConductores();
  }

  const conductores =
    MAX_CONDUCTORES > 0 ? todosConductores.slice(0, MAX_CONDUCTORES) : todosConductores;
  console.log(
    `Conductores: ${conductores.length} | Ventanas paralelas: ${VENTANAS_PARALELAS} | Reintentos: ${REINTENTOS_POR_CONDUCTOR}`
  );

  let resultados = [];
  resultados = await procesarConductoresEnVentanasParalelas(conductores, VENTANAS_PARALELAS);

  console.log("\n=== Resumen ===");
  for (const r of resultados) {
    const estado = r.ok ? "OK" : "ERROR";
    const etiquetaPlaca = r.placaObjetivo ? ` | placa: ${r.placaObjetivo}` : "";
    console.log(
      `${r.documento}${etiquetaPlaca} -> ${estado} | placas procesadas: ${r.placasProcesadas}${r.error ? ` | ${r.error}` : ""}`
    );
  }
}

main().catch((err) => {
  console.error("Fallo general:", err);
  process.exitCode = 1;
});
