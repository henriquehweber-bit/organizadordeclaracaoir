# organizadordeclaracaoir
🦁 Organizador de Declaração de Imposto de Renda
Ferramenta interativa desenvolvida em Excel para auxiliar na organização, controle e centralização das informações necessárias para a Declaração de Imposto de Renda.
Este projeto foi criado como entrega do desafio do Bootcamp, com o objetivo de estruturar uma solução simples, eficiente e totalmente navegável que permita ao usuário registrar dados do titular, inserir informes bancários, anexar documentos e organizar notas/extratos de maneira intuitiva.

📌 Visão Geral
O Organizador de IR é um mini‑app criado dentro do Excel, utilizando:

Navegação por botões e ícones
Validações automáticas
Formatação personalizada
VBA para manipulação visual de ícones
Estrutura organizada em telas (planilhas)
Links externos e internos para facilitar a navegação

Ele funciona como um “hub de informações”, permitindo ao usuário registrar e centralizar todos os itens necessários antes de enviar a declaração oficial ao sistema da Receita Federal.

🚀 Funcionalidades Principais
✔️ Cadastro do Titular

Campos de preenchimento para dados pessoais
Formatação automática para CPF, CEP, Telefone e Celular
Interface limpa e guiada


✔️ Gestão de Informes Bancários

Registro do banco e descrição
Campo para anexar ou referenciar o informe bancário
Layout padronizado
Ícones de navegação entre páginas


✔️ Controle de Notas e Extratos

Tabela configurada com validação de dados
Campo para anexos e conferências
Navegação “Próximo” e “Anterior”
Organização cronológica


✔️ Navegação Interativa

Ícones criados manualmente via formas do Excel
Links internos para transitar entre telas
Inserção de links externos (ex.: LinkedIn)
Design inspirado em apps (UX simplificado)


🎨 Design e Identidade Visual

Paleta de cores: Alchemical Reaction
Ícone principal: Lion
Ícones personalizados criados com formas geométricas
Alinhamentos e padrões de cor uniformes
Layout pensado para leitura rápida e usabilidade


🛠️ Tecnologias e Recursos Utilizados

Excel (Microsoft 365)
Validações de dados
Tabelas dinâmicas de preenchimento
Links internos/externos
VBA para manipulação visual de shapes

Trecho do VBA utilizado para reposicionar ícones:
Plain Textvba não tem suporte total. O realce de sintaxe é baseado em Plain Text.Sub MoverIconeParaPosicao()    Dim shp As Shape    Dim ws As Worksheet    Dim nomeIconeProcurado As String    Dim novaPosicaoX As Double    Dim novaPosicaoY As Double        Set ws = ActiveSheet    nomeIconeProcurado = "Ícone 1" ' Altere para o nome do ícone desejado        novaPosicaoX = 100    novaPosicaoY = 50        For Each shp In ws.Shapes        If shp.Name = nomeIconeProcurado Then            shp.Left = novaPosicaoX            shp.Top = novaPosicaoY            MsgBox "Ícone '" & nomeIconeProcurado & "' movido com sucesso!", vbInformation            Exit Sub        End If    Next shp        MsgBox "Ícone '" & nomeIconeProcurado & "' não encontrado.", vbExclamationEnd SubMostrar mais linhas

📂 Estrutura do Projeto
📁 Organizador-IR
 ├── 📄 README.md
 ├── 📊 Organizador_IR.xlsx
 ├── 📁 assets/
 │    ├── icon-lion.png
 │    └── paleta-alchemical.png
 └── 📁 vba/
      └── mover-icone.bas


▶️ Como Usar

Baixe o arquivo Organizador_IR.xlsx
Habilite macros (VBA) ao abrir o Excel
Use os botões de navegação para acessar cada módulo
Preencha os dados guiados conforme solicitado
Anexe os informes e notas quando necessário
Salve e utilize o arquivo como base para sua declaração anual


📌 Status do Projeto
✔️ Concluído — versão funcional entregue dentro do desafio do Bootcamp.
📘 Possíveis evoluções futuras:

Automação de relatórios
Exportação para PDF
Dashboard de conferência
