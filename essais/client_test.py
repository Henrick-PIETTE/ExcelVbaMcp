# Petit client MCP de test : lance le serveur en stdio et joue un scénario.
# Usage : python client_test.py scenario.json <commande serveur...>
# scenario.json : liste de [outil, {arguments}] ; ["__py", "code"] exécute du Python côté client
# (pour simuler une action manuelle de l'utilisateur).
import asyncio
import json
import sys

from mcp import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client


async def main():
    with open(sys.argv[1], encoding="utf-8") as f:
        scenario = json.load(f)
    commande = sys.argv[2:]
    params = StdioServerParameters(command=commande[0], args=commande[1:])
    async with stdio_client(params) as (lecture, ecriture):
        async with ClientSession(lecture, ecriture) as session:
            await session.initialize()
            outils = await session.list_tools()
            print("OUTILS:", ", ".join(t.name for t in outils.tools))
            for nom, args in scenario:
                if nom == "__py":
                    exec(args, {})
                    print(f"\n--- __py : {args.splitlines()[-1]}")
                    continue
                res = await session.call_tool(nom, args)
                texte = "\n".join(getattr(c, "text", str(c)) for c in res.content)
                print(f"\n=== {nom} {json.dumps(args, ensure_ascii=False)}{' [ERREUR]' if res.is_error else ''}\n{texte}")


asyncio.run(main())
