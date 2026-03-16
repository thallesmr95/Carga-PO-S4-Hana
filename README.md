## Carga Automática de Pedidos de Compra - SAP S/4HANA

Este projeto contém um script em Python desenvolvido para realizar a **carga automática de Pedidos de Compra no SAP S/4HANA** utilizando serviços **OData**.

# Objetivo
Automatizar a criação de pedidos de compra no SAP S/4HANA a partir de um **template de dados**, reduzindo atividades manuais e garantindo padronização no processo de integração.

# Funcionamento
O script:

1. Lê os dados de um **template estruturado (Excel/planilha)**.
2. Monta o **payload JSON** conforme o modelo da API OData do SAP.
3. Realiza autenticação no serviço OData do S/4HANA.
4. Obtém o **CSRF Token** necessário para operações de escrita.
5. Envia as requisições **POST** para criação automática dos pedidos de compra.
6. Registra o resultado da execução em arquivo de retorno.

# Tecnologias Utilizadas

- Python
- Requests
- Pandas
- SAP S/4HANA OData API
