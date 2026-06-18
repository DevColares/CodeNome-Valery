"""Teste de integração do MotorPlanilha."""
import pandas as pd
import os

pasta = os.path.join(os.path.dirname(os.path.abspath(__file__)), "teste")
os.makedirs(pasta, exist_ok=True)

# Planilha A
df_a = pd.DataFrame({
    "CODIGO": ["001", "002", "003", "004", "005"],
    "NOME": ["Maria Silva", "Joao Santos", "Ana Costa", "Pedro Lima", "Carlos Souza"],
    "CIDADE": ["Manaus", "Belem", "Manaus", "Manaus", "Belem"],
})
df_a.to_excel(os.path.join(pasta, "planilha_a.xlsx"), index=False)

# Planilha B — tem 001, 002 (nome diferente), 003, 006
df_b = pd.DataFrame({
    "COD": ["001", "002", "003", "006"],
    "REVENDEDOR": ["Maria Silva", "Joao Santoz", "Ana Costa", "Roberto Alves"],
    "STATUS": ["Ativo", "Ativo", "Inativo", "Ativo"],
})
df_b.to_excel(os.path.join(pasta, "planilha_b.xlsx"), index=False)

print("Planilhas de teste criadas.\n")

# Testar motor
from motor_planilha import MotorPlanilha

motor = MotorPlanilha()

info_a = motor.carregar_planilha(os.path.join(pasta, "planilha_a.xlsx"))
print(f"Planilha A: {info_a['arquivo']} — {info_a['total_linhas']} linhas, colunas: {info_a['colunas']}")

info_b = motor.carregar_planilha(os.path.join(pasta, "planilha_b.xlsx"))
print(f"Planilha B: {info_b['arquivo']} — {info_b['total_linhas']} linhas, colunas: {info_b['colunas']}")

# Cruzar
print("\n--- Cruzamento ---")


def on_log(t, m):
    print(f"  [{t}] {m}")


def on_done(s, m):
    print(f"  DONE: sucesso={s} — {m}")


config = {
    "planilha_a": {"caminho": os.path.join(pasta, "planilha_a.xlsx"), "col_codigo": "CODIGO", "col_nome": "NOME"},
    "planilha_b": {"caminho": os.path.join(pasta, "planilha_b.xlsx"), "col_codigo": "COD", "col_nome": "REVENDEDOR"},
}

motor.cruzar(config, on_log, on_done)

# Ver resultados
pagina = motor.obter_pagina(1)
total = pagina["total"]
print(f"\nResultados: {total} linhas")
for linha in pagina["linhas"]:
    status = "DIVERGENTE" if linha["_divergente"] else "MATCH"
    cols = {k: v for k, v in linha.items() if not k.startswith("_")}
    print(f"  [{status}] {cols}")

# Stats
stats = motor.obter_stats()
print(f"\nStats: {stats}")

# Exportar
caminho_exp = motor.exportar(pasta, ".xlsx", "todos")
print(f"Exportado: {caminho_exp}")

print("\n=== TESTE COMPLETO COM SUCESSO ===")
