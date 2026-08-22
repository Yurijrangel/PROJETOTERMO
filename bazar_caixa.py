import csv
from datetime import datetime
import os

ARQUIVO_PLANILHA = 'vendas_bazar.csv'

def inicializar_planilha():
    """Cria a planilha com os cabeçalhos caso ela ainda não exista."""
    if not os.path.exists(ARQUIVO_PLANILHA):
        with open(ARQUIVO_PLANILHA, mode='w', newline='', encoding='utf-8') as file:
            writer = csv.writer(file, delimiter=';')
            writer.writerow(['Data e Hora', 'Qtd R$1', 'Qtd R$2', 'Qtd R$3', 'Valores Diversos (R$)', 'Total (R$)', 'Forma de Pagamento'])

def ler_inteiro(mensagem):
    """Garante que o usuário digite um número inteiro válido."""
    while True:
        valor = input(mensagem).strip()
        if valor == '':
            return 0
        try:
            return int(valor)
        except ValueError:
            print("❌ Por favor, digite apenas números inteiros.")

def registrar_vendas():
    inicializar_planilha()
    print("="*40)
    print(" 🛍️  SISTEMA DE CAIXA PARA O BAZAR  🛍️")
    print("="*40)

    while True:
        print("\n--- NOVA VENDA ---")
        # Coleta a quantidade de peças de valores fixos
        qtd_1 = ler_inteiro("Quantidade de peças de R$ 1,00 (aperte Enter para 0): ")
        qtd_2 = ler_inteiro("Quantidade de peças de R$ 2,00 (aperte Enter para 0): ")
        qtd_3 = ler_inteiro("Quantidade de peças de R$ 3,00 (aperte Enter para 0): ")

        # Coleta valores diversos
        valores_diversos = []
        entrada_diversos = input("Digite outros valores separados por espaço (ex: 15.50 20 5.25) ou aperte Enter se não houver: ").strip()

        if entrada_diversos:
            # Troca vírgula por ponto para evitar erro de digitação
            entrada_diversos = entrada_diversos.replace(',', '.')
            try:
                valores_diversos = [float(v) for v in entrada_diversos.split()]
            except ValueError:
                print("❌ Erro ao ler valores diversos. Certifique-se de usar números (ex: 10.50). Venda cancelada.")
                continue

        # Cálculo do Total
        total_diversos = sum(valores_diversos)
        total_geral = (qtd_1 * 1) + (qtd_2 * 2) + (qtd_3 * 3) + total_diversos

        if total_geral == 0:
            print("Nenhum valor inserido. Cancelando venda.")
            continue

        print(f"\n💰 TOTAL DA COMPRA: R$ {total_geral:.2f}")

        # Pagamento e Troco
        pagamento = input("Qual a forma de pagamento? (1-Dinheiro / 2-Cartão/PIX): ").strip()
        forma_pagto_texto = "Dinheiro" if pagamento == '1' else "Cartão/PIX"

        if pagamento == '1':
            while True:
                try:
                    valor_recebido = input("Valor recebido em dinheiro (R$): ").replace(',', '.')
                    valor_recebido = float(valor_recebido)
                    if valor_recebido >= total_geral:
                        troco = valor_recebido - total_geral
                        print(f"💵 TROCO: R$ {troco:.2f}")
                        break
                    else:
                        print("❌ Valor insuficiente para pagar a compra.")
                except ValueError:
                    print("❌ Por favor, digite um valor válido.")
        else:
            print("💳 Pagamento via Cartão/PIX confirmado.")

        # Salvar na planilha
        agora = datetime.now().strftime('%d/%m/%Y %H:%M:%S')
        valores_str = ", ".join([f"{v:.2f}" for v in valores_diversos]) if valores_diversos else "Nenhum"

        with open(ARQUIVO_PLANILHA, mode='a', newline='', encoding='utf-8') as file:
            writer = csv.writer(file, delimiter=';')
            writer.writerow([agora, qtd_1, qtd_2, qtd_3, valores_str, f"{total_geral:.2f}", forma_pagto_texto])

        print("\n✅ Venda registrada na planilha com sucesso!")

        # Continuar ou sair
        continuar = input("\nDeseja registrar uma nova venda? (S/N): ").strip().upper()
        if continuar != 'S':
            print("Encerrando o sistema. Boas vendas!")
            break

if __name__ == "__main__":
    registrar_vendas()
