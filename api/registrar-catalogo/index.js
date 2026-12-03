const TENANT_ID = 'a81c5bcd-4124-475d-a58d-0ac4b49bb1bf';
const CLIENT_ID = '8fb2c082-71df-493b-83b6-7bb293f287cc';
const SITE_URL = 'https://armoniabolivia.sharepoint.com/sites/BibliotecaAudiovisualArmonia';
const SITE_ID = 'armoniabolivia.sharepoint.com,43966133-0473-4585-9ae5-92535cc35529,0f6c4c16-f87c-4c5a-855e-1008fabb5c6c';
const LIST_ID = '010ed055-74bb-4337-8874-07323bc06b16';
const DRIVE_ID = 'b!gmRU6h1eHEC6gNvlnvuutmdMnJmQjpxKnPRenqbT-f7Jt9YhBgAUTaZIYdbyDohM';
const DOMINIO_PERMITIDO = '@armonia-bo.org';
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

// Control de fase de ingesta:
// 'bandeja'    -> Fase 1 (prueba): valida que el archivo exista dentro de BANDEJA/{codigo}/Paisaje/Programa/Gestion/Actividad...
// 'produccion' -> Fase 2: valida ubicación definitiva en OneDrive
const FASE_INGESTA = (process.env.PDMA_FASE_INGESTA || 'bandeja').toLowerCase().trim();

const PAISAJES_PERMITIDOS = new Set([
  'I PASTIZALES DEL BENI',
  'II YUNGAS',
  'III ANDES ALTOS',
  'IV BOSQUE SECO INTERANDINO',
  'V AMAZONIA',
  'VI PROGRAMA CLAVE DE CONSERVACIÓN DE LA BIODIVERSIDAD EN BOLIVIA',
  'VII PROGRAMAS ANTERIORES',
  'VIII INSTITUCIONAL'
]);

const LINEAS_PERMITIDAS = new Set([
  'A - Especies',
  'B - Espacios',
  'C - Sociedad'
]);

const FORMATOS_MAP = {
  imagen: 'Foto',
  video: 'Video',
  audio: 'Audio'
};

const RATE_WINDOW_MS = 10 * 60 * 1000;
const RATE_MAX_REQ = 30;
const rateStore = new Map();

function jsonRes(context, status, body, extraHeaders = {}) {
  context.res = {
    status,
    headers: { 'Content-Type': 'application/json', ...extraHeaders },
    body
  };
}

function decodificarClaimsJwt(token) {
  try {
    const partes = String(token).split('.');
    if (partes.length !== 3) return null;
    const b64 = partes[1].replace(/-/g, '+').replace(/_/g, '/');
    const pad = b64.length % 4 ? '='.repeat(4 - (b64.length % 4)) : '';
    return JSON.parse(Buffer.from(b64 + pad, 'base64').toString('utf8'));
  } catch (_) {
    return null;
  }
}

function verificarRateLimit(userId) {
  const ahora = Date.now();
  const prev = rateStore.get(userId) || [];
  const recientes = prev.filter(ts => ahora - ts < RATE_WINDOW_MS);
  if (recientes.length >= RATE_MAX_REQ) {
    const retryAfter = Math.max(1, Math.ceil((RATE_WINDOW_MS - (ahora - recientes[0])) / 1000));
    return { permitido: false, retryAfter };
  }
  recientes.push(ahora);
  rateStore.set(userId, recientes);
  return { permitido: true, retryAfter: 0 };
}

function truncar(valor, maxLen = 255) {
  const s = String(valor ?? '').trim();
  return s.length > maxLen ? s.slice(0, maxLen) : s;
}

function limpiarEspacios(s) {
  return String(s ?? '').trim().replace(/\s+/g, ' ');
}

function normTxt(s) {
  return limpiarEspacios(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

function normalizarFechaSharePoint(fechaStr) {
  if (!fechaStr) return null;
  const s = String(fechaStr).trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})(?:[T\s](\d{2}:\d{2}:\d{2}))?/);
  if (!m) return null;
  const hora = m[2] || '00:00:00';
  const iso = `${m[1]}T${hora}Z`;
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? null : iso;
}

function gestionValida(g) {
  if (g === 'SIN_FECHA_DE_CAPTURA') return true;
  if (/^\d{4}$/.test(String(g))) {
    const yr = Number(g);
    return yr >= 2000 && yr <= 2036;
  }
  return false;
}

async function obtenerTokenApp(clientSecret) {
  const body = new URLSearchParams({
    client_id: CLIENT_ID,
    client_secret: clientSecret,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials'
  });
  const res = await fetch(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: body.toString()
  });
  if (!res.ok) {
    throw new Error(`Error autenticando aplicación en Entra ID (HTTP ${res.status})`);
  }
  const data = await res.json();
  return data.access_token;
}

async function asegurarFotografosExternosEnChoice(appToken, nombresExternos) {
  const candidatos = [...new Set((nombresExternos || []).map(limpiarEspacios).filter(Boolean))];
  if (!candidatos.length) return;
  try {
    const colsRes = await fetch(`${GRAPH_BASE}/sites/${SITE_ID}/lists/${LIST_ID}/columns`, {
      headers: { Authorization: 'Bearer ' + appToken }
    });
    if (!colsRes.ok) return;
    const colsData = await colsRes.json();
    const colExt = (colsData.value || []).find(c => c.name === 'FotografoExterno');
    if (!colExt || !colExt.choice || !Array.isArray(colExt.choice.choices)) return;

    const actuales = colExt.choice.choices.map(limpiarEspacios).filter(Boolean);
    const setNorm = new Set(actuales.map(normTxt));
    const faltantes = candidatos.filter(n => !setNorm.has(normTxt(n)));
    if (!faltantes.length) return;

    const actualizados = [...actuales, ...faltantes].sort((a, b) => a.localeCompare(b, 'es'));
    await fetch(`${GRAPH_BASE}/sites/${SITE_ID}/lists/${LIST_ID}/columns/${colExt.id}`, {
      method: 'PATCH',
      headers: {
        Authorization: 'Bearer ' + appToken,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        choice: {
          allowTextEntry: true,
          choices: actualizados
        }
      })
    });
  } catch (_) {
    // Si la actualización del Choice falla, no bloquea el registro de los ítems
  }
}

async function existeEnCatalogo(appToken, oneDriveId) {
  const safeId = String(oneDriveId).replace(/'/g, "''");
  const url = `${GRAPH_BASE}/sites/${SITE_ID}/lists/${LIST_ID}/items?$expand=fields($select=id,OneDriveID)&$filter=fields/OneDriveID eq '${safeId}'&$top=1`;
  const res = await fetch(url, {
    headers: {
      Authorization: 'Bearer ' + appToken,
      Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'
    }
  });
  if (!res.ok) return null;
  const data = await res.json();
  const hit = Array.isArray(data.value) && data.value[0];
  return hit ? hit.id : null;
}

module.exports = async function (context, req) {
  const clientSecret = process.env.ClientSecret_PDMA;
  if (!clientSecret) {
    return jsonRes(context, 500, { error: 'La credencial de servicio ClientSecret_PDMA no está configurada en Azure.' });
  }

  // 1. Validar presencia y claims del token de sesión del usuario
  const userToken = (req.headers['x-graph-token'] || '').trim();
  if (!userToken) {
    return jsonRes(context, 401, { error: 'Sesión no autorizada.' });
  }

  const claims = decodificarClaimsJwt(userToken);
  const ahoraSeg = Math.floor(Date.now() / 1000);
  if (!claims || (claims.exp && claims.exp <= ahoraSeg)) {
    return jsonRes(context, 401, { error: 'Token de sesión inválido o expirado.' });
  }
  if (claims.tid && claims.tid !== TENANT_ID) {
    return jsonRes(context, 403, { error: 'Inquilino no autorizado.' });
  }

  try {
    // 2. Confirmar identidad activa en Microsoft Graph (/me) — fuente única para SubidoPor
    const meRes = await fetch(`${GRAPH_BASE}/me?$select=id,displayName,userPrincipalName,mail,accountEnabled`, {
      headers: { Authorization: 'Bearer ' + userToken }
    });
    if (!meRes.ok) {
      return jsonRes(context, 401, { error: `No se pudo validar la sesión con Microsoft 365 (HTTP ${meRes.status}).` });
    }
    const perfil = await meRes.json();
    const correoVerificado = String(perfil.mail || perfil.userPrincipalName || '').trim().toLowerCase();
    const upnVerificado = String(perfil.userPrincipalName || correoVerificado).trim().toLowerCase();

    if (perfil.accountEnabled === false || !upnVerificado.endsWith(DOMINIO_PERMITIDO)) {
      return jsonRes(context, 403, { error: 'Cuenta sin autorización institucional para registrar en el catálogo.' });
    }

    // 3. Control de tasa por usuario autenticado
    const rl = verificarRateLimit(perfil.id || upnVerificado);
    if (!rl.permitido) {
      return jsonRes(context, 429, { error: 'Demasiadas solicitudes de registro. Espera unos segundos.' }, { 'Retry-After': String(rl.retryAfter) });
    }

    // 4. Validar estructura del lote recibido
    const { envio, bandeja, grupos, archivos } = req.body || {};
    const codigoEnvio = String(envio || '').trim();
    if (!/^ENV-\d{8}-\d{6}-[A-Z0-9]{4,8}$/.test(codigoEnvio)) {
      return jsonRes(context, 400, { error: 'Código de envío inválido.' });
    }
    if (!Array.isArray(grupos) || !grupos.length || !Array.isArray(archivos) || !archivos.length) {
      return jsonRes(context, 400, { error: 'El envío no contiene grupos o archivos válidos.' });
    }
    if (archivos.length > 50) {
      return jsonRes(context, 400, { error: 'El lote supera el máximo permitido de 50 archivos.' });
    }

    const mapaGrupos = new Map();
    for (const g of grupos) {
      if (g && g.grupo_id && g.destino) {
        mapaGrupos.set(g.grupo_id, g);
      }
    }

    // 5. Obtener token de aplicación (backend) y sincronizar nuevos FotografoExterno en el Choice de SharePoint
    const appToken = await obtenerTokenApp(clientSecret);
    const externosLote = archivos
      .filter(a => a && a.fotografo && a.fotografo.tipo === 'externo' && a.fotografo.nombre)
      .map(a => a.fotografo.nombre);
    await asegurarFotografosExternosEnChoice(appToken, externosLote);

    const resultados = [];
    const bandejaBase = String(bandeja || '').replace(/^\/+/, '');

    for (const arch of archivos) {
      const archId = String(arch.archivo_id || '');
      try {
        if (arch.estado !== 'SUBIDO' || !arch.id_onedrive) {
          resultados.push({ archivo_id: archId, estado: 'OMITIDO', detalle: 'El archivo no figura como SUBIDO.' });
          continue;
        }

        const oneDriveId = String(arch.id_onedrive).trim();
        if (!/^[A-Za-z0-9!_-]{10,120}$/.test(oneDriveId)) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'Identificador OneDriveID con formato inválido.' });
          continue;
        }

        const grp = mapaGrupos.get(arch.grupo_id);
        if (!grp || !grp.destino) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'Grupo de destino no encontrado.' });
          continue;
        }

        const dest = grp.destino;
        if (!PAISAJES_PERMITIDOS.has(dest.paisaje)) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: `Paisaje no autorizado: ${dest.paisaje}` });
          continue;
        }
        if (!dest.programa || !dest.actividad || !gestionValida(dest.gestion)) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'Taxonomía incompleta o gestión fuera de rango.' });
          continue;
        }

        const formatoSp = FORMATOS_MAP[arch.tipo];
        if (!formatoSp) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: `Tipo de formato no soportado: ${arch.tipo}` });
          continue;
        }

        // 6. Verificación física en OneDrive y lectura silenciosa de metadatos técnicos (photo, image, video)
        const odRes = await fetch(
          `${GRAPH_BASE}/drives/${DRIVE_ID}/items/${encodeURIComponent(oneDriveId)}?$select=id,name,size,file,image,video,photo,parentReference`,
          { headers: { Authorization: 'Bearer ' + appToken } }
        );
        if (!odRes.ok) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: `Archivo no verificado en OneDrive (HTTP ${odRes.status}).` });
          continue;
        }
        const odItem = await odRes.json();
        if (!odItem.file) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'El elemento en OneDrive no es un archivo válido.' });
          continue;
        }
        if (typeof arch.bytes === 'number' && odItem.size !== arch.bytes) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'Discrepancia de tamaño entre formulario y OneDrive.' });
          continue;
        }

        const parentPath = decodeURIComponent(String((odItem.parentReference && odItem.parentReference.path) || ''));
        if (FASE_INGESTA === 'bandeja' && !parentPath.includes(`/BANDEJA/${codigoEnvio}`)) {
          resultados.push({ archivo_id: archId, estado: 'ERROR', detalle: 'El archivo no pertenece a la carpeta autorizada de este envío en BANDEJA.' });
          continue;
        }

        // 7. Idempotencia estricta (Append-Only): evitar duplicados por OneDriveID
        const existenteId = await existeEnCatalogo(appToken, oneDriveId);
        if (existenteId) {
          resultados.push({ archivo_id: archId, estado: 'YA_EXISTIA', sp_item_id: existenteId });
          continue;
        }

        // 8. Construcción completa de columnas para CatalogoPDMA
        const subcarpeta = String(arch.subcarpeta_bandeja || '').replace(/^\/+/, '');
        const nombreFinal = odItem.name || arch.nombre_onedrive || arch.nombre;
        const enlaceVisor = truncar(`${bandejaBase}${subcarpeta}${nombreFinal}`, 255);
        // URL v2.0 nativa de SharePoint compatible con PnP Modern Search
        const miniaturaUrl = `${SITE_URL}/_api/v2.0/drives/${DRIVE_ID}/items/${oneDriveId}/thumbnails/0/large/content`;

        const fields = {
          Title: truncar(nombreFinal, 255),
          Paisaje2: dest.paisaje,
          Programa: truncar(dest.programa, 255),
          Gestion: String(dest.gestion),
          Actividad: truncar(dest.actividad, 255),
          Formato: formatoSp,
          OneDriveID: oneDriveId,
          Miniatura: miniaturaUrl,
          EnlaceVisor: enlaceVisor,
          SubidoPor: truncar(correoVerificado, 255)
        };

        if (dest.subactividad && String(dest.subactividad).trim()) {
          fields.RutaEspecifica = truncar(dest.subactividad, 255);
        }
        if (dest.linea_estrategica && LINEAS_PERMITIDAS.has(dest.linea_estrategica)) {
          fields.LineaEstrategica = dest.linea_estrategica;
        }

        const fechaIso = normalizarFechaSharePoint(arch.fecha_captura);
        if (fechaIso) {
          fields.FechaCaptura = fechaIso;
        }

        // Metadatos técnicos silenciosos extraídos por OneDrive Graph (sin guardar Latitud/Longitud)
        const ancho = (odItem.image && odItem.image.width) || (odItem.video && odItem.video.width) || null;
        const alto = (odItem.image && odItem.image.height) || (odItem.video && odItem.video.height) || null;
        if (typeof ancho === 'number' && ancho > 0) fields.Ancho = ancho;
        if (typeof alto === 'number' && alto > 0) fields.Alto = alto;
        if (typeof ancho === 'number' && ancho > 0 && typeof alto === 'number' && alto > 0) {
          fields.Resolucion = `${ancho}x${alto}`;
        }
        if (odItem.video && typeof odItem.video.duration === 'number' && odItem.video.duration > 0) {
          fields.Duracion = Math.round(odItem.video.duration);
        }
        if (odItem.photo && odItem.photo.cameraMake) {
          fields.MarcaCamara = truncar(odItem.photo.cameraMake, 255);
        }
        if (odItem.photo && odItem.photo.cameraModel) {
          fields.ModeloCamara = truncar(odItem.photo.cameraModel, 255);
        }

        // Autoría exclusiva (FotografoInterno vs FotografoExterno)
        if (arch.fotografo && arch.fotografo.tipo === 'interno') {
          const spUserId = Number(arch.fotografo.id_sharepoint);
          if (Number.isInteger(spUserId) && spUserId > 0) {
            fields.FotografoInternoLookupId = spUserId;
          }
        } else if (arch.fotografo && arch.fotografo.tipo === 'externo' && arch.fotografo.nombre) {
          fields.FotografoExterno = truncar(arch.fotografo.nombre, 255);
        }

        // Detalles descriptivos: Lugar, Especie (trilingüe), EspecieID, Descripción y Etiquetas IA
        const det = arch.detalles || {};
        if (det.lugar && String(det.lugar).trim()) {
          fields.Lugar = truncar(det.lugar, 255);
        }
        if (det.especie && det.especie.nombres_busqueda) {
          fields.Especie = truncar(det.especie.nombres_busqueda, 255);
        }
        if (det.especie && det.especie.id) {
          fields.EspecieID = truncar(det.especie.id, 255);
        }

        const iaObj = arch.ia || {};
        const descFinal = (det.descripcion || iaObj.descripcion_ia || '').trim();
        if (descFinal) {
          fields.DescripcionIA = truncar(descFinal, 255);
        }

        if (Array.isArray(iaObj.etiquetas_ia) && iaObj.etiquetas_ia.length) {
          const tagsStr = iaObj.etiquetas_ia.map(t => String(t).trim()).filter(Boolean).join(', ');
          if (tagsStr) {
            fields.EtiquetasIA = truncar(tagsStr, 255);
          }
        }

        // 9. Inserción (POST) estrictamente aditiva en CatalogoPDMA
        const spCreateRes = await fetch(`${GRAPH_BASE}/sites/${SITE_ID}/lists/${LIST_ID}/items`, {
          method: 'POST',
          headers: {
            Authorization: 'Bearer ' + appToken,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ fields })
        });

        if (!spCreateRes.ok) {
          const errTxt = await spCreateRes.text();
          resultados.push({
            archivo_id: archId,
            estado: 'ERROR',
            detalle: `SharePoint rechazó el registro (HTTP ${spCreateRes.status}): ${errTxt.slice(0, 220)}`
          });
          continue;
        }

        const created = await spCreateRes.json();
        resultados.push({
          archivo_id: archId,
          estado: 'REGISTRADO',
          sp_item_id: created.id
        });
      } catch (itemErr) {
        resultados.push({
          archivo_id: archId,
          estado: 'ERROR',
          detalle: String(itemErr.message || itemErr).slice(0, 220)
        });
      }
    }

    return jsonRes(context, 200, {
      envio: codigoEnvio,
      fase: FASE_INGESTA,
      subido_por: correoVerificado,
      resultados
    });
  } catch (err) {
    return jsonRes(context, 500, {
      error: 'Error interno al registrar el envío en SharePoint.',
      detalle: String(err.message || err).slice(0, 220)
    });
  }
};
