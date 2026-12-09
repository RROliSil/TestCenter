---
tags:
  - visao-geral
  - identidade-visual
  - exintegrakao
---

# 🎨 Visão Geral e Identidade Visual

Voltar para: [[00 - Dashboard (MOC)]]

## 🎯 Objetivo
Permitir que candidatos realizem avaliações práticas de **Microsoft Excel** com apenas um duplo clique no atalho **`ExIntegrakao - Avaliações de Excel`**, facilitando o dia a dia do RH sem risco de:
1. Sobrescrever ou danificar os modelos originais em `Templates\`.
2. Perder as respostas ao clicar no **"X"** do Excel sem clicar em Salvar.
3. Acessar avaliações de outros candidatos ou alterar templates sem autorização.

---

## 🎨 Paleta de Cores (ExIntegrakao)

### ☀️ Modo Claro (`ThemePalette.Light`)
| Token | Hex | RGB | Uso |
| :--- | :--- | :--- | :--- |
| `BrandPrimary` | `#107C41` | `16, 124, 65` | Títulos principais, botões de ação e cadeado |
| `BrandSecondary` | `#0F766E` | `15, 118, 110` | Destaques, bordas ativas e faixa institucional |
| `BrandAccent` | `#22C55E` | `34, 197, 94` | Gradiente da barra superior |
| `WindowBg` | `#F5FAF7` | `245, 250, 247` | Fundo claro suave das janelas |
| `HeaderBg` | `#FFFFFF` | `255, 255, 255` | Cabeçalho e barra de título própria |
| `TextPrimary` | `#1E293B` | `30, 41, 59` | Textos principais |

### 🌙 Modo Noturno (`ThemePalette.Dark`)
| Token | Hex | RGB | Uso |
| :--- | :--- | :--- | :--- |
| `BrandPrimary` | `#16A34A` | `22, 163, 74` | Botões de ação e títulos em destaque |
| `BrandSecondary` | `#0D9488` | `13, 148, 136` | Bordas e destaques |
| `WindowBg` | `#0F172A` | `15, 23, 42` | Fundo escuro principal |
| `HeaderBg` | `#1E293B` | `30, 41, 59` | Cabeçalho e barra de título própria |
| `CardBg` | `#1E293B` | `30, 41, 59` | Cartões de avaliação e painel ativo |
| `TextPrimary` | `#F1F5F9` | `241, 245, 249` | Textos principais claros |

> [!tip] Persistência de Tema
> A escolha entre Modo Claro e Modo Noturno é salva em `config_theme.json` e aplicada em toda a interface, incluindo barra de título (`ThemedTitleBar`), cartões e pop-ups (`ThemedMessageDialog`).

---

## 🔗 Notas Relacionadas
- [[02 - Regras de Negócio (RN01-RN11)]]
- [[03 - Arquitetura e Fluxo do Sistema]]
