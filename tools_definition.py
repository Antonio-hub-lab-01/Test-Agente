"""Tool schemas exposed to Claude for the meeting scheduler agent."""

TOOLS = [
    {
        "name": "get_my_events",
        "description": (
            "Obtiene los eventos del calendario del usuario autenticado en un rango de fechas. "
            "Úsalo para saber qué huecos tiene ocupados el usuario antes de buscar disponibilidad."
        ),
        "input_schema": {
            "type": "object",
            "properties": {
                "start_datetime": {
                    "type": "string",
                    "description": "Inicio del rango en formato ISO 8601 sin offset, p. ej. '2026-05-05T09:00:00'.",
                },
                "end_datetime": {
                    "type": "string",
                    "description": "Fin del rango en formato ISO 8601 sin offset, p. ej. '2026-05-09T18:00:00'.",
                },
                "timezone": {
                    "type": "string",
                    "description": "Zona horaria IANA del usuario, p. ej. 'Europe/Madrid'. Por defecto 'UTC'.",
                },
            },
            "required": ["start_datetime", "end_datetime"],
        },
    },
    {
        "name": "get_freebusy",
        "description": (
            "Consulta la disponibilidad (libre/ocupado) de una lista de personas de M365 "
            "usando Microsoft Graph getSchedule. Úsalo para ver cuándo están libres los invitados."
        ),
        "input_schema": {
            "type": "object",
            "properties": {
                "emails": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Lista de correos electrónicos (UPN) de los invitados.",
                },
                "start_datetime": {
                    "type": "string",
                    "description": "Inicio del rango en formato ISO 8601 sin offset.",
                },
                "end_datetime": {
                    "type": "string",
                    "description": "Fin del rango en formato ISO 8601 sin offset.",
                },
                "timezone": {
                    "type": "string",
                    "description": "Zona horaria IANA, p. ej. 'Europe/Madrid'.",
                },
            },
            "required": ["emails", "start_datetime", "end_datetime"],
        },
    },
    {
        "name": "find_free_slots",
        "description": (
            "Calcula los huecos libres comunes entre el usuario y los invitados. "
            "Llama a esta herramienta DESPUÉS de obtener los eventos del usuario (get_my_events) "
            "y la disponibilidad de los invitados (get_freebusy). "
            "Devuelve hasta 10 huecos ordenados cronológicamente."
        ),
        "input_schema": {
            "type": "object",
            "properties": {
                "freebusy_data": {
                    "type": "object",
                    "description": "Resultado devuelto por get_freebusy.",
                },
                "my_events": {
                    "type": "array",
                    "items": {"type": "object"},
                    "description": "Lista de eventos del usuario devuelta por get_my_events (campo 'events').",
                },
                "duration_minutes": {
                    "type": "integer",
                    "description": "Duración deseada de la reunión en minutos.",
                },
                "search_start": {
                    "type": "string",
                    "description": "Inicio de la ventana de búsqueda en formato ISO 8601.",
                },
                "search_end": {
                    "type": "string",
                    "description": "Fin de la ventana de búsqueda en formato ISO 8601.",
                },
                "timezone": {
                    "type": "string",
                    "description": "Zona horaria IANA.",
                },
                "working_hours_start": {
                    "type": "integer",
                    "description": "Hora de inicio de la jornada laboral (0-23). Por defecto 9.",
                },
                "working_hours_end": {
                    "type": "integer",
                    "description": "Hora de fin de la jornada laboral (0-23). Por defecto 18.",
                },
            },
            "required": [
                "freebusy_data",
                "my_events",
                "duration_minutes",
                "search_start",
                "search_end",
            ],
        },
    },
    {
        "name": "create_meeting",
        "description": (
            "Crea una reunión en el calendario de Outlook del usuario y envía las invitaciones "
            "a los asistentes. Genera un enlace de Teams si se solicita. "
            "Llama a esta herramienta solo cuando el usuario haya confirmado el hueco."
        ),
        "input_schema": {
            "type": "object",
            "properties": {
                "title": {
                    "type": "string",
                    "description": "Asunto/título de la reunión.",
                },
                "start_datetime": {
                    "type": "string",
                    "description": "Inicio en formato ISO 8601 sin offset.",
                },
                "end_datetime": {
                    "type": "string",
                    "description": "Fin en formato ISO 8601 sin offset.",
                },
                "attendee_emails": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Lista de correos de los asistentes.",
                },
                "description": {
                    "type": "string",
                    "description": "Descripción o agenda de la reunión (puede incluir HTML).",
                },
                "timezone": {
                    "type": "string",
                    "description": "Zona horaria IANA.",
                },
                "location": {
                    "type": "string",
                    "description": "Ubicación física o sala (opcional).",
                },
                "online_meeting": {
                    "type": "boolean",
                    "description": "Si se debe crear un enlace de Teams. Por defecto true.",
                },
            },
            "required": ["title", "start_datetime", "end_datetime", "attendee_emails"],
        },
    },
]
