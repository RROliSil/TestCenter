<div align="center">

<img src="assets/icon.png" width="96" alt="ExIntegrakao Logo" />

# 📊 ExIntegrakao — Central Automatizada de Avaliações de Excel

**Ferramenta desktop em C# (.NET 10 WinForms) criada para facilitar muito o dia a dia das equipes de RH e recrutamento**, automatizando a aplicação de provas práticas de Microsoft Excel com proteção total dos modelos originais, salvamento automático via COM e auditoria em 1 clique.

![C#](https://img.shields.io/badge/C%23-239120?style=flat-square&logo=csharp&logoColor=white)
![.NET 10](https://img.shields.io/badge/.NET_10_WinForms-512BD4?style=flat-square&logo=dotnet&logoColor=white)
![Excel COM](https://img.shields.io/badge/Excel_COM_Automation-107C41?style=flat-square&logo=microsoftexcel&logoColor=white)
![SHA-256](https://img.shields.io/badge/Segurança-SHA--256-0F766E?style=flat-square)
![Windows](https://img.shields.io/badge/Windows_10%2F11%2FIoT-0078D6?style=flat-square&logo=windows&logoColor=white)

</div>

---

## 💡 Por que esta ferramenta facilita tanto o dia a dia?

Aplicar testes práticos de Excel manualmente gera dores recorrentes para recrutadores e candidatos: modelos originais sobrescritos acidentalmente, candidatos fechando a planilha no **"X"** e clicando em *"Não Salvar"*, arquivos perdidos sem identificação e tempo gasto configurando cada máquina de integração.

O **ExIntegrakao** elimina 100% desses problemas: basta o candidato selecionar a avaliação, informar seu nome completo e realizar a prova. O sistema cuida automaticamente da cópia isolada, abertura na primeira aba (`A1`), salvamento invisível a cada troca de aba e ao fechar o Excel, cronômetro e registro de auditoria em **JSON + CSV**.

---

## ✨ Principais Funcionalidades

- **Proteção Total dos Templates (`ReadOnly`):** os modelos em `Templates/` jamais são abertos diretamente; o sistema cria uma cópia higienizada em `Provas Feitas/<Nome Completo>.xlsx` com proteção anti-sobrescrita para homônimos ou múltiplas avaliações.
- **Automação COM Nativa do Microsoft Excel (`IConnectionPoint` / `AppEvents`):**
  - **Auto-Save na Troca de Abas (`WorkbookSheetDeactivate`):** salva silenciosamente a cada mudança de questão.
  - **Auto-Save ao Fechar (`WorkbookBeforeClose`):** força `Workbook.Save()` e `Saved = true` mesmo quando o candidato fecha diretamente no **"X"**, evitando perda de respostas.
  - **Detecção Segura Win32 (`IsWindow`):** nunca interpreta o modo de edição dentro de uma célula como fechamento da planilha.
  - **Abertura Padronizada na 1ª Aba Visível (`A1`):** rola a barra inferior de abas para o início e foca na célula `A1` automaticamente.
- **Painel de Avaliação em Andamento:** cronômetro ao vivo + botão **`✅ Finalizar e Salvar Avaliação Agora`** com tratamento seguro de célula em edição (`WM_CLOSE`).
- **Área Restrita por Senha (`🔒` SHA-256):** acesso às pastas de **Avaliações Feitas** e **Templates** protegido por hash SHA-256 (senha inicial de demonstração: `0000`, alterável e resetável pelo painel).
- **Auditoria Automática (`JSON` + `CSV`):** grava ID, nome, avaliação, arquivo salvo, início, fim e duração em segundos em `banco_provas.json` e `historico_provas.csv`.
- **Modo Claro & Modo Noturno Persistentes:** barra de título própria (`ThemedTitleBar`) e pop-ups temáticos (`ThemedMessageDialog`) compatíveis com **Windows 10 IoT, Windows 10 e Windows 11**.
- **Instalador Único Self-Contained (1 Clique + `--silent-install`):** runtime `.NET`, templates padrão e ícones embutidos no `.exe`, além de modo `--self-test` automatizado ponta a ponta.

---

## 🗂️ Estrutura do Projeto

```text
ExIntegrakao/
├── ExIntegrakao.csproj          # Projeto .NET 10 WinForms (EmbeddedResource + Single-File)
├── Program.cs                   # Roteamento Launcher / Instalador (--install, --silent-install) / --self-test
├── AppConfigAndStorage.cs       # Gestão de pastas, temas, atalho Desktop, hash SHA-256 e histórico JSON/CSV
├── ExcelSessionManager.cs       # Automação COM (AppEvents), Win32 IsWindow e ativação da 1ª aba (A1)
├── MainForm.cs                  # Tela principal, listagem dinâmica de templates e cronômetro ativo
├── CandidateNameDialog.cs       # Modal de identificação e higienização do nome do candidato
├── AdminLockDialog.cs           # Painel administrativo protegido por senha (🔒)
├── InstallerForm.cs             # Interface do Instalador Único de 1 clique
├── ThemedTitleBar.cs            # Barra de título própria responsiva ao tema (Claro/Noturno)
├── ThemedMessageDialog.cs       # Caixa de diálogo temática customizada
├── assets/                      # Logotipo e ícones genéricos embutidos
├── Templates/                   # Modelos .xlsx de exemplo embutidos
├── Obsidian_ExIntegrakao/       # Cofre Obsidian com notas interligadas e fluxogramas Mermaid
└── DOCUMENTACAO_SISTEMA.txt     # Documentação completa de regras de negócio (RN01–RN11) e dados
```

---

## 🚀 Como Compilar e Executar

> **Pré-requisitos:** Windows 10/11 (ou 10 IoT), `.NET 10 SDK` e **Microsoft Excel** instalado.

```powershell
# Compilar em modo Release
dotnet build -c Release

# Executar o Launcher
dotnet run

# Publicar executável único autônomo (Self-Contained Single-File)
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

---

## 📄 Documentação Completa

- [`DOCUMENTACAO_SISTEMA.txt`](DOCUMENTACAO_SISTEMA.txt) — Regras de negócio (`RN01` a `RN11`), arquitetura e modelo de dados.
- [`Obsidian_ExIntegrakao/00 - Dashboard (MOC).md`](Obsidian_ExIntegrakao/00%20-%20Dashboard%20(MOC).md) — Mapa completo em Markdown/Obsidian com diagramas Mermaid.
