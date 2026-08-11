# 🗂 Fichário Pokémon TCG

Organizador pessoal de coleção de Pokémon Estampas Ilustradas (era **Megaevolução** + Amigos de Jornada), feito para uso no navegador — celular ou computador — com sincronização automática numa planilha Excel local.

## O que ele faz

- **🃏 Checklist completo das coleções** com as artes oficiais em PT-BR: Caos Ascendente (CRI), Megaevolução (MEG), Fogo Fantasmagórico (PFL), Heróis Excelsos (ASC), Amigos de Jornada (JTG), energias (MEE) e promos (MEP) — 1.221 cartas, incluindo as secretas.
- **Cadastro visual**: toque na carta, ajuste quantas você tem de cada acabamento (Normal / Reverse Foil / Foil) com − e +, confirme — e a planilha Excel é atualizada na hora.
- **📖 Galeria do catálogo**: tudo que você tem, por coleção, com imagens.
- **Fichário físico organizado automaticamente**: o app monta o mapa das 78 páginas do fichário (página do Charmander, iniciais de todas as gerações, lendários, Master Set do Caos Ascendente em ordem numérica) conforme você cadastra.
- **Busca, famílias evolutivas e estatísticas** da coleção.

## Como usar

Requisitos: **Python 3** (macOS já tem) e o pacote `openpyxl`.

```bash
pip3 install openpyxl
python3 fichario_servidor.py
```

Abra **http://localhost:8787** no navegador. No iPhone/Android na mesma rede Wi-Fi: `http://IP-do-computador:8787` (o servidor mostra o endereço ao iniciar).

Vá em **Conferir → 🃏 Coleções**, escolha o set e comece a marcar suas cartas. Cada confirmação é gravada em `Fichario_Catalogacao.xlsx` automaticamente (com backup antes de cada gravação).

### Iniciar junto com o Mac (opcional)

Crie `~/Library/LaunchAgents/com.fichario.servidor.plist` apontando para `fichario_servidor.py` (RunAtLoad + KeepAlive) e rode `launchctl load` nele — o servidor passa a subir sozinho no login.

### Sem o servidor (modo arquivo)

Abrir o `fichario_pokemon.html` direto também funciona: as mudanças ficam numa fila e você aplica depois com `python3 sincronizar.py` (usando o botão "Baixar arquivo de atualização" do app).

## Arquivos

| Arquivo | Papel |
|---|---|
| `fichario_pokemon.html` | O app inteiro (HTML+CSS+JS puro, arquivo único) |
| `Fichario_Catalogacao.xlsx` | Sua base — uma linha por carta, quantidades por acabamento |
| `fichario_servidor.py` | Servidor local: serve o app e grava no Excel em tempo real |
| `sincronizar.py` | Motor de sincronização (também roda avulso, modo manual) |
| `gerar_fichario.py` | Reconstrói o mapa do fichário físico a partir da base |
| `fichario_layout.json` | Molde das páginas (iniciais, lendários, seções) — edite a gosto |

## Fontes de dados

Nomes e artes em PT-BR: [TCGdex](https://tcgdex.dev) e [LimitlessTCG](https://limitlesstcg.com); estrutura das coleções validada contra o [site oficial](https://tcg.pokemon.com/pt-br/). As imagens carregam desses CDNs (precisa de internet pra vê-las).

Projeto de fã, sem fins comerciais. Pokémon e Pokémon TCG são © Nintendo / Creatures Inc. / GAME FREAK inc. / The Pokémon Company.
