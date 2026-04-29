"""Meeting Scheduler Agent — powered by Claude + Microsoft Graph (M365 / Outlook)."""

import json
import os
from datetime import datetime

import anthropic
from dotenv import load_dotenv

from calendar_tools import (
    create_meeting,
    find_free_slots,
    get_freebusy,
    get_my_events,
)
from tools_definition import TOOLS

load_dotenv()

SYSTEM_PROMPT = """Eres un asistente experto en gestión de agendas y planificación de reuniones.
Tu objetivo es ayudar al usuario a encontrar el mejor hueco para una reunión y crearla en su
calendario de Outlook (M365).

Flujo de trabajo que SIEMPRE debes seguir:
1. Pregunta al usuario qué reunión quiere crear (título, duración, invitados, franja de días).
2. Usa `get_my_events` para obtener los eventos del usuario en ese rango.
3. Usa `get_freebusy` para consultar la disponibilidad de los invitados.
4. Usa `find_free_slots` con los resultados anteriores para calcular huecos libres comunes.
5. Presenta los huecos encontrados al usuario de forma clara (fecha, hora inicio-fin, zona horaria).
6. Espera a que el usuario confirme el hueco que prefiere.
7. Solo entonces usa `create_meeting` para crear la reunión y enviar las invitaciones.

Normas importantes:
- Nunca crees una reunión sin confirmación explícita del usuario.
- Usa siempre la zona horaria que el usuario indique (por defecto Europe/Madrid).
- Si no hay huecos disponibles, amplía el rango de búsqueda o sugiere reducir la duración.
- Habla siempre en español, con un tono profesional y conciso.
- El día y la hora actual es: {now}
"""


def dispatch_tool(tool_name: str, tool_input: dict) -> str:
    """Routes a tool call to the corresponding calendar function."""
    handlers = {
        "get_my_events": get_my_events,
        "get_freebusy": get_freebusy,
        "find_free_slots": find_free_slots,
        "create_meeting": create_meeting,
    }

    handler = handlers.get(tool_name)
    if not handler:
        return json.dumps({"error": f"Herramienta desconocida: {tool_name}"})

    try:
        result = handler(**tool_input)
        return json.dumps(result, ensure_ascii=False, default=str)
    except Exception as exc:
        return json.dumps({"error": str(exc)})


def run_agent():
    """Main agent loop — streams responses and handles tool calls."""
    client = anthropic.Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))
    messages: list[dict] = []

    print("=" * 60)
    print("Agente de planificación de reuniones (M365 / Outlook)")
    print("Escribe 'salir' para terminar.")
    print("=" * 60)

    system = SYSTEM_PROMPT.format(
        now=datetime.now().strftime("%A, %d de %B de %Y a las %H:%M")
    )

    while True:
        user_input = input("\nTú: ").strip()
        if user_input.lower() in ("salir", "exit", "quit"):
            print("¡Hasta luego!")
            break
        if not user_input:
            continue

        messages.append({"role": "user", "content": user_input})

        # Agentic loop — keep going until Claude stops calling tools
        while True:
            print("\nAsistente: ", end="", flush=True)

            with client.messages.stream(
                model="claude-opus-4-7",
                max_tokens=4096,
                system=system,
                tools=TOOLS,
                messages=messages,
            ) as stream:
                for text in stream.text_stream:
                    print(text, end="", flush=True)

                response = stream.get_final_message()

            # Append assistant response preserving all content blocks
            messages.append({"role": "assistant", "content": response.content})

            if response.stop_reason == "end_turn":
                print()  # newline after streamed text
                break

            if response.stop_reason != "tool_use":
                print(f"\n[stop_reason inesperado: {response.stop_reason}]")
                break

            # Execute tool calls
            tool_results = []
            for block in response.content:
                if block.type != "tool_use":
                    continue

                print(f"\n[Ejecutando herramienta: {block.name}]", flush=True)

                result_content = dispatch_tool(block.name, block.input)

                # Pretty-print tool results for transparency
                try:
                    parsed = json.loads(result_content)
                    if "error" in parsed:
                        print(f"  ⚠  Error: {parsed['error']}")
                    elif block.name == "find_free_slots":
                        slots = parsed.get("free_slots", [])
                        print(f"  → {len(slots)} hueco(s) encontrado(s)")
                    elif block.name == "create_meeting":
                        print(f"  → Reunión creada: {parsed.get('web_link', '')}")
                    elif block.name in ("get_my_events", "get_freebusy"):
                        count = len(
                            parsed.get("events", parsed.get("freebusy", {}))
                        )
                        print(f"  → {count} elemento(s) recuperado(s)")
                except json.JSONDecodeError:
                    pass

                tool_results.append(
                    {
                        "type": "tool_result",
                        "tool_use_id": block.id,
                        "content": result_content,
                    }
                )

            messages.append({"role": "user", "content": tool_results})


if __name__ == "__main__":
    run_agent()
