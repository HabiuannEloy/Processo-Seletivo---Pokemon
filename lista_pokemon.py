import requests
import os
from openpyxl import Workbook

API_URL = "https://pokeapi.co/api/v2/pokemon"


def pegar_lista_pokemons(qtd=20):
    """Seleciona os 20 primeiros"""
    try:
        resp = requests.get(f"{API_URL}?limit={qtd}")
        resp.raise_for_status()
        resultado = resp.json()
        return [p["url"] for p in resultado["results"]]
    except Exception as erro:
        print("Falha ao obter lista:", erro)
        return []


def pegar_dados_pokemon(url):
    """Dados individuais dos pokémon."""
    try:
        resp = requests.get(url)
        resp.raise_for_status()
        info = resp.json()

        tipos = []
        for t in info["types"]:
            tipos.append(t["type"]["name"])

        return {
            "ID": info["id"],
            "Nome": info["name"].title(),
            "Altura": info["height"],
            "Peso": info["weight"],
            "Tipos": ", ".join(tipos),
            "Base Exp": info["base_experience"],
        }

    except Exception as erro:
        print("Erro ao buscar pokemon:", erro)
        return None


def salvar_planilha(lista, nome_arquivo="pokemon.xlsx"):
    """Gera o arquivo em excel"""

    wb = Workbook()
    aba = wb.active
    aba.title = "Lista"

    colunas = ["ID", "Nome", "Altura", "Peso", "Tipos", "Base Exp"]
    aba.append(colunas)

    for item in lista:
        aba.append(list(item.values()))

    caminho = os.path.join(os.path.expanduser("~"), "Desktop", nome_arquivo)
    wb.save(caminho)

    print("Arquivo criado em:")
    print(caminho)


def main():
    print("Consultando API...")

    urls = pegar_lista_pokemons()

    if not urls:
        print("Nada encontrado.")
        return

    dados = []
    for link in urls:
        poke = pegar_dados_pokemon(link)
        if poke:
            dados.append(poke)

    if dados:
        salvar_planilha(dados)
    else:
        print("Nenhum dado válido coletado.")


if __name__ == "__main__":
    main()