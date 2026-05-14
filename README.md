# 🥬 HortiFruti Leads

Prospecção de clientes B2B por bairro — dados reais de OpenStreetMap e Receita Federal.

## Instalação

```bash
# 1. Clone ou extraia o projeto
cd hortifruti_leads

# 2. Crie um ambiente virtual (recomendado)
python -m venv venv
source venv/bin/activate        # Linux / macOS
venv\Scripts\activate           # Windows

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Execute o app
streamlit run app.py
```

O app abrirá automaticamente no navegador em `http://localhost:8501`.

---

## APIs utilizadas — todas gratuitas, sem API key

| API | Função |
|-----|--------|
| **Nominatim (OpenStreetMap)** | Converte bairro + cidade em coordenadas |
| **Overpass API (OSM)** | Busca estabelecimentos reais no raio indicado |
| **BrasilAPI / Receita Federal** | Enriquece CNPJ com dados completos |

---

## Como usar

### 1. Aba Produtos
- Edite a tabela diretamente, ou
- Baixe o **template Excel**, preencha e importe
- Colunas: `Produto`, `Categoria`, `Unidade`, `Preço (R$)`

### 2. Aba Buscar Leads
- Informe **cidade** e **bairro**
- Ajuste o **raio de busca** (0.5 a 15 km)
- Selecione os **tipos de estabelecimento**
- Clique em **Buscar Leads**

### 3. Aba Resultados
- Veja os leads ordenados por distância
- Para cada lead: **cesta de produtos sugerida** por tipo de negócio
- Informe o CNPJ de qualquer lead para buscar dados completos na **Receita Federal**
- **Exporte CSV** com todos os dados para usar no seu CRM

---

## Categorias de produtos

- Frutas
- Verduras
- Legumes
- Grãos e Cereais
- Laticínios
- Orgânicos
- Temperos e Ervas
- Raízes e Tubérculos

## Tipos de estabelecimento suportados

- 🍽️ Restaurante
- ☕ Cafeteria / Lanchonete
- 🏨 Hotel / Pousada
- 🏫 Escola / Faculdade
- 🏥 Hospital / Clínica
- 🛒 Supermercado / Mercearia
- 🥖 Padaria / Confeitaria
- 🍺 Bar / Pub

---

## Observações

- A cobertura do OpenStreetMap é excelente em grandes cidades brasileiras (SP, RJ, BH, Curitiba, etc.)
- Em cidades menores, podem aparecer menos resultados — aumente o raio para compensar
- O CNPJ deve ser preenchido manualmente por lead (a Receita Federal não permite busca por nome/endereço de forma gratuita)
- Todos os dados retornados são públicos e oficiais
