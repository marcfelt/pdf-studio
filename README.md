# PDF Studio

Suíte leve em Python/PyQt5 para **organizar, girar, dividir, converter em lote, aplicar OCR, carimbar e proteger PDFs** no Linux — otimizada para máquinas leves (sem necessidade de AVX/AVX2).

> **Desenvolvido por MFeltrin Soluções em TI**

---

## Principais Recursos

* **Adicionar Arquivos unificado (`Ctrl+O`):** importe PDFs, imagens e documentos Office/LibreOffice (`.docx`, `.odt`, `.xlsx`, `.ods`, `.pptx`, `.odp`, `.rtf`, `.txt`, `.csv`) diretamente na grade com Drag & Drop.
* **Conversão em lote em segundo plano:** documentos Office/LibreOffice são convertidos automaticamente via LibreOffice (`--headless`).
* **Salvamento flexível e padronizado:** salve tudo em **um único PDF** ou em **PDFs separados (um por arquivo original)**.
* **Organização completa:** desfazer/refazer (`Ctrl+Z`/`Ctrl+Y`), duplicar (`Ctrl+D`), mover para início/fim, inverter ordem, menu de contexto (botão direito) e pré-visualização por duplo clique.
* **Edição e acabamento:** capa A4, página em branco, carimbos de texto, assinatura PNG salva, tarja preta permanente (redaction), Auto-Crop de margens brancas, numeração, marca d'água diagonal e criptografia **AES-256**.
* **Produtividade:** busca rápida (`Ctrl+F`), comparador de 2 PDFs lado a lado, mesclagem de pasta inteira, etiquetas coloridas com filtro na grade, exportação **N-up (2 ou 4 págs/folha)**, **Word (`.docx`)**, **OCR PT-BR**, **PNG/JPG** e impressão direta via CUPS (`lp`).
* **Visual moderno:** barra de menus tradicional, barra de ferramentas compacta, **Modo Claro/Escuro com ícones adaptáveis**, salvamento automático de preferências (`settings.json`) e de sessão (`session.json`), e atualizador integrado pelo GitHub no menu **Ajuda**.

---

## Instalação

### Opção 1: Pacote `.deb` (Linux Mint, Ubuntu, Debian) — Recomendado

1. Baixe o arquivo **`pdf-studio_1.9.0_all.deb`** na aba **[Releases](https://github.com/marcfelt/pdf-studio/releases)** (ou na pasta `dist/` do repositório).
2. Instale com dois cliques ou pelo terminal:

    sudo apt install ./pdf-studio_1.9.0_all.deb

O pacote já cria o atalho no **Menu de Aplicativos**, o comando `pdf-studio` no terminal e a ação **"Abrir no PDF Studio"** no gerenciador de arquivos **Nemo**.

---

### Opção 2: Pacote `.rpm` (Fedora, openSUSE e derivados)

1. Baixe o arquivo **`.rpm`** na aba **[Releases](https://github.com/marcfelt/pdf-studio/releases)** (ou na pasta `dist/` do repositório).
2. Instale pelo terminal:

    sudo dnf install ./pdf-studio-*.rpm

*(No openSUSE, use `sudo zypper install ./pdf-studio-*.rpm`.)*

---

### Opção 3: Instalação via script (`install.sh`)

Se preferir instalar diretamente do código-fonte:

    git clone [https://github.com/marcfelt/pdf-studio.git](https://github.com/marcfelt/pdf-studio.git)
    cd pdf-studio
    chmod +x install.sh
    ./install.sh

---

## Como Atualizar

* **Pelo próprio app:** abra o PDF Studio e acesse **`Ajuda → Atualizar pelo GitHub…`**.
* **Pelos pacotes:** baixe e instale o `.deb` ou `.rpm` mais recente da aba **Releases**.
