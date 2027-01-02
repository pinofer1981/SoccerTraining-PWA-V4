/**
 * ============================================================================
 * SOCCERTRAINING PWA — MÓDULO CRONOGRAMA PREPARACIÓN FÍSICA (GOOGLE CALENDAR)
 * Archivo: CronogramaService.gs
 * API: CalendarApp + PropertiesService (ST_CALENDAR_ID, ST_CALENDAR_ACTIVE)
 * Respuestas normalizadas: { status: 'ok' | 'error', ok: boolean, message: string, data: any }
 * ============================================================================
 */

const CAL_PROP_KEYS = {
  ID: 'ST_CALENDAR_ID',
  ACTIVE: 'ST_CALENDAR_ACTIVE',
  NAME: 'ST_CALENDAR_NAME',
  RAW: 'ST_CALENDAR_RAW_INPUT'
};

/**
 * Mapa oficial de colores de eventos de Google Calendar (IDs 1..11) a hex legibles.
 */
const CAL_EVENT_COLOR_MAP = {
  '1': '#7986CB', // Lavanda
  '2': '#33B679', // Salvia
  '3': '#8E24AA', // Uva
  '4': '#E67C73', // Flamenco
  '5': '#F6BF26', // Plátano
  '6': '#F4511E', // Mandarina
  '7': '#039BE5', // Pavo real
  '8': '#616161', // Grafito
  '9': '#3F51B5', // Arándano
  '10': '#0B8043', // Albahaca
  '11': '#D50000'  // Tomate
};

function calOk_(message, data) {
  return { status: 'ok', ok: true, message: message || 'OK', data: data === undefined ? null : data };
}

function calErr_(message, data) {
  return { status: 'error', ok: false, message: message || 'Error en Google Calendar.', data: data === undefined ? null : data };
}

/**
 * Ejecuta esta función UNA SOLA VEZ desde Google Apps Script (▶ Ejecutar)
 * para otorgar permisos de lectura de Google Calendar (CalendarApp).
 */
function configurarPermisosCalendario() {
  try {
    var defCal = CalendarApp.getDefaultCalendar();
    var tz = defCal ? defCal.getTimeZone() : Session.getScriptTimeZone();
    return calOk_('Permisos de Google Calendar autorizados correctamente.', {
      defaultCalendar: defCal ? defCal.getName() : '',
      defaultCalendarId: defCal ? defCal.getId() : '',
      timeZone: tz
    });
  } catch (err) {
    return calErr_(err.message || String(err));
  }
}

/**
 * Extrae el ID real de Google Calendar a partir de:
 * - Un ID directo (ej. abc123@group.calendar.google.com o correo@gmail.com o "primary")
 * - Un enlace compartido (?cid=...) en texto plano o Base64
 * - Un enlace de inserción (?src=...)
 * - Un enlace iCal (/calendar/ical/<id>/...)
 */
function calExtractCalendarId_(rawInput) {
  var raw = String(rawInput || '').trim();
  if (!raw) return '';
  if (raw.toLowerCase() === 'primary') return 'primary';

  // Si es una URL de Google Calendar
  if (/^https?:\/\//i.test(raw) || raw.indexOf('calendar.google.com') !== -1) {
    // 1. Parámetro cid=
    var mCid = raw.match(/[?&]cid=([^&#]+)/i);
    if (mCid && mCid[1]) {
      var cidVal = decodeURIComponent(mCid[1]).trim();
      if (cidVal.indexOf('@') !== -1) return cidVal;
      // Intentar decodificar Base64 (Google Calendar suele codificar cid en base64)
      try {
        var b64 = cidVal.replace(/-/g, '+').replace(/_/g, '/');
        while (b64.length % 4 !== 0) b64 += '=';
        var decoded = Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString('UTF-8').trim();
        if (decoded && decoded.indexOf('@') !== -1) return decoded;
      } catch (e) {}
      return cidVal;
    }

    // 2. Parámetro src= (enlace embed)
    var mSrc = raw.match(/[?&]src=([^&#]+)/i);
    if (mSrc && mSrc[1]) {
      return decodeURIComponent(mSrc[1]).trim();
    }

    // 3. Ruta iCal (/calendar/ical/<id>/...)
    var mIcal = raw.match(/\/calendar\/ical\/([^/]+)\//i);
    if (mIcal && mIcal[1]) {
      return decodeURIComponent(mIcal[1]).trim();
    }
  }

  return raw;
}

/**
 * Construye el enlace directo htmlLink para abrir/editar un evento específico en Google Calendar.
 */
function calBuildEventHtmlLink_(eventId, calendarId) {
  try {
    var cleanEventId = String(eventId || '').split('@')[0];
    if (!cleanEventId || !calendarId) return 'https://calendar.google.com/calendar/r';
    var eid = Utilities.base64EncodeWebSafe(cleanEventId + ' ' + calendarId).replace(/=+$/, '');
    return 'https://calendar.google.com/calendar/event?eid=' + encodeURIComponent(eid);
  } catch (e) {
    return 'https://calendar.google.com/calendar/r';
  }
}

/**
 * Obtiene el objeto Calendar de CalendarApp a partir del ID guardado.
 */
function calOpenCalendar_(calendarId) {
  var id = String(calendarId || '').trim();
  if (!id) return null;
  if (id.toLowerCase() === 'primary') {
    return CalendarApp.getDefaultCalendar();
  }
  return CalendarApp.getCalendarById(id);
}

/**
 * 1. GET calGetConfig — Devuelve el estado actual de configuración del Cronograma.
 */
function calGetConfig() {
  try {
    var props = PropertiesService.getScriptProperties();
    var calId = String(props.getProperty(CAL_PROP_KEYS.ID) || '').trim();
    var active = String(props.getProperty(CAL_PROP_KEYS.ACTIVE) || 'false') === 'true';
    var calName = String(props.getProperty(CAL_PROP_KEYS.NAME) || '').trim();
    var rawInput = String(props.getProperty(CAL_PROP_KEYS.RAW) || calId).trim();

    return calOk_('Configuración de calendario cargada.', {
      configured: Boolean(calId),
      active: Boolean(calId && active),
      calendarId: calId,
      calendarName: calName,
      rawInput: rawInput
    });
  } catch (err) {
    return calErr_(err.message || String(err));
  }
}

/**
 * 2. POST calGuardarConfig — Extrae y valida ID de Google Calendar, guarda en PropertiesService
 *    y prueba acceso de lectura con CalendarApp.getCalendarById(id).
 */
function calGuardarConfig(payload) {
  try {
    var p = payload || {};
    var rawInput = String(p.calendarInput || p.calendarId || '').trim();
    var active = Boolean(p.active);
    var props = PropertiesService.getScriptProperties();

    if (!rawInput && !active) {
      props.setProperties({
        ST_CALENDAR_ID: '',
        ST_CALENDAR_ACTIVE: 'false',
        ST_CALENDAR_NAME: '',
        ST_CALENDAR_RAW_INPUT: ''
      }, false);
      return calOk_('Cronograma desactivado correctamente.', {
        configured: false,
        active: false,
        calendarId: '',
        calendarName: '',
        rawInput: ''
      });
    }

    var calendarId = calExtractCalendarId_(rawInput);
    if (!calendarId) {
      return calErr_('Ingresa un ID o enlace válido de Google Calendar (ej. abc123@group.calendar.google.com).');
    }

    var cal = calOpenCalendar_(calendarId);
    if (!cal) {
      return calErr_(
        'No se pudo acceder al calendario "' + calendarId + '". Verifica que el ID sea correcto y que el calendario esté compartido (al menos con permiso de lectura) con tu cuenta de Google Apps Script.'
      );
    }

    var calName = cal.getName() || calendarId;
    var tz = cal.getTimeZone() || Session.getScriptTimeZone();

    props.setProperties({
      ST_CALENDAR_ID: cal.getId() || calendarId,
      ST_CALENDAR_ACTIVE: active ? 'true' : 'false',
      ST_CALENDAR_NAME: calName,
      ST_CALENDAR_RAW_INPUT: rawInput
    }, false);

    return calOk_('Conexión exitosa con el calendario "' + calName + '".', {
      configured: true,
      active: active,
      calendarId: cal.getId() || calendarId,
      calendarName: calName,
      rawInput: rawInput,
      timeZone: tz
    });
  } catch (err) {
    return calErr_('Error al validar Google Calendar: ' + (err.message || String(err)));
  }
}

/**
 * 3. GET/POST calGetEventos — Consulta eventos en un rango de fechas [startISO, endISO].
 */
function calGetEventos(params) {
  try {
    var p = params || {};
    var props = PropertiesService.getScriptProperties();
    var calId = String(props.getProperty(CAL_PROP_KEYS.ID) || '').trim();
    var active = String(props.getProperty(CAL_PROP_KEYS.ACTIVE) || 'false') === 'true';

    if (!calId || !active) {
      return calOk_('Cronograma sin configurar o desactivado.', {
        configured: Boolean(calId),
        active: false,
        calendarId: calId,
        calendarName: String(props.getProperty(CAL_PROP_KEYS.NAME) || ''),
        events: []
      });
    }

    var cal = calOpenCalendar_(calId);
    if (!cal) {
      return calErr_('No se pudo abrir el calendario configurado. Revisa los permisos en Configuración.');
    }

    var now = new Date();
    var startDate = p.startISO ? new Date(p.startISO) : new Date(now.getFullYear(), now.getMonth(), 1);
    var endDate = p.endISO ? new Date(p.endISO) : new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
    if (isNaN(startDate.getTime())) startDate = new Date(now.getFullYear(), now.getMonth(), 1);
    if (isNaN(endDate.getTime())) endDate = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);

    var calColor = '';
    try { calColor = cal.getColor() || ''; } catch (eC) {}
    var tz = cal.getTimeZone() || Session.getScriptTimeZone();
    var calName = cal.getName() || String(props.getProperty(CAL_PROP_KEYS.NAME) || 'Cronograma');
    var realCalId = cal.getId() || calId;

    var rawEvents = cal.getEvents(startDate, endDate);
    var events = rawEvents.map(function (ev) {
      var isAllDay = ev.isAllDayEvent();
      var startObj = isAllDay ? ev.getAllDayStartDate() : ev.getStartTime();
      var endObj = isAllDay ? ev.getAllDayEndDate() : ev.getEndTime();
      var evColorId = '';
      try { evColorId = String(ev.getColor() || ''); } catch (eCol) {}
      var resolvedColor = CAL_EVENT_COLOR_MAP[evColorId] || calColor || '';
      var evId = ev.getId() || '';

      return {
        id: evId,
        title: ev.getTitle() || '(Sin título)',
        start: startObj ? startObj.toISOString() : '',
        end: endObj ? endObj.toISOString() : '',
        allDay: isAllDay,
        location: ev.getLocation() || '',
        description: ev.getDescription() || '',
        color: resolvedColor,
        status: 'Confirmado',
        htmlLink: calBuildEventHtmlLink_(evId, realCalId)
      };
    });

    events.sort(function (a, b) {
      return String(a.start || '').localeCompare(String(b.start || ''));
    });

    return calOk_('Cronograma sincronizado (' + events.length + ' eventos).', {
      configured: true,
      active: true,
      calendarId: realCalId,
      calendarName: calName,
      timeZone: tz,
      syncedAt: Utilities.formatDate(new Date(), tz, 'HH:mm'),
      events: events
    });
  } catch (err) {
    return calErr_('Error al consultar eventos: ' + (err.message || String(err)));
  }
}
