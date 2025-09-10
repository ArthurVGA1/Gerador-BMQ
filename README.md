# 📊 Gerador .BMQ por Planilha

Uma aplicação desktop moderna e intuitiva para conversão de planilhas Excel em arquivos .BMQ para importação em sistemas contábeis. Disponível em dois modos de operação para atender diferentes necessidades.

## ✨ Funcionalidades

### 📄 Modo Individual
- Conversão de uma única planilha por vez
- Interface simplificada e direta
- Campos para código do lote e documento contábil
- Geração rápida de arquivos .BMQ

### 📚 Modo em Massa
- Processamento em lote de múltiplas planilhas
- Tabela interativa para configuração dos parâmetros
- Controle completo sobre cada arquivo processado
- Verificação de duplicatas e conflitos
- Interface arrasta e solta para adicionar arquivos

## 🎨 Interface

- **Design moderno**: Tema escuro com elementos visuais elegantes
- **Sem bordas**: Janela personalizada com controles próprios
- **Responsiva**: Interface adaptável e intuitiva
- **Drag & Drop**: Arraste arquivos diretamente para a aplicação

## 🚀 Como usar

### Instalação
1. Certifique-se de ter Python 3.8+ instalado
2. Instale as dependências: `pip install -r requirements.txt`
3. Execute o aplicativo: `python main_launcher.py`

### Utilização básica
1. Selecione o modo desejado (Individual ou Massa)
2. Escolha os arquivos Excel (arraste ou clique para selecionar)
3. Preencha os parâmetros necessários
4. Clique em "Gerar .BMQ"
5. Acesse os arquivos gerados através do botão "Abrir Pasta"

### Formato da planilha
A planilha Excel deve seguir a estrutura padrão com as colunas:
- Valor
- Natureza  
- Código Reduzido
- Débito
- Crédito
- Código Histórico
- Complemento Histórico
- Data
- Centro de Custo
- Projeto (opcional)

## 📁 Estrutura de arquivos

gerador-bmq/
├── main_launcher.py # Ponto de entrada da aplicação
├── main.py # Modo individual
├── app.py # Modo em massa
├── transformador.py # Motor de conversão
├── icons/ # Ícones da aplicação
└── Importacoes prontas/ # Pasta de saída dos arquivos


## 🛠️ Tecnologias utilizadas

- **Python 3.8+**: Linguagem principal
- **PyQt5**: Framework para interface gráfica
- **Pandas**: Processamento de planilhas Excel
- **Decimal**: Precisão numérica para valores monetários

## 📋 Requisitos do sistema

- Windows 7+ / macOS 10.12+ / Linux com interface gráfica
- Python 3.8 ou superior
- 4GB de RAM recomendado
- Permissões de escrita para criar arquivos

## 🔧 Personalização

A aplicação oferece flexibilidade através de:

- **Pasta de destino personalizável**: Os arquivos são salvos na pasta "Importacoes prontas" dentro de Documentos
- **Parâmetros configuráveis**: Código de lote e documento contábil para cada arquivo
- **Tratamento de erros**: Mensagens claras para problemas comuns

## 🤝 Suporte

Em caso de problemas:

1. Verifique se o formato da planilha está correto
2. Confirme que as permissões de arquivo estão adequadas
3. Certifique-se de que o Excel não está aberto durante o processamento

## 📄 Licença

Este projeto é para uso interno. © 2025 - Todos os direitos reservados.

---

*Desenvolvido para simplificar o processo de importação de dados contábeis* 💼