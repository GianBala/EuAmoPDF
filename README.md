<div align="center">

# Eu❤️PDF

**Ferramentas de PDF que rodam no seu computador.**<br>
Juntar, dividir, comprimir, converter, OCR, senha e remover o fundo de imagens, sem enviar nenhum arquivo para a internet.

[![Testes](https://github.com/GianBala/EuAmoPDF/actions/workflows/tests.yml/badge.svg)](https://github.com/GianBala/EuAmoPDF/actions/workflows/tests.yml)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)
![Flask](https://img.shields.io/badge/Flask-3-000000?logo=flask&logoColor=white)
![Windows e Linux](https://img.shields.io/badge/Windows%20%7C%20Linux-2b2f3a)
![Licença AGPL-3.0](https://img.shields.io/badge/licen%C3%A7a-AGPL--3.0-blue)

[O que faz](#o-que-faz) · [Começar](#começar) · [Executável](#executável-appimage-e-exe) · [Programas opcionais](#programas-opcionais) · [Como funciona](#como-funciona) · [Testes](#testes)

</div>

---

Os sites de PDF cobram pelas funções mais úteis e recebem uma cópia de tudo o que você envia: contratos, documentos pessoais, boletos. O EuAmoPDF faz o mesmo trabalho **na sua máquina**. Ele abre no navegador, mas o servidor é local, só aceita conexões do próprio computador, e cada arquivo é apagado assim que a conversão termina.

<p align="center">
  <img src="docs/imagens/tela.png" alt="Página inicial do EuAmoPDF com as ferramentas agrupadas em Organizar, Converter para PDF, Converter de PDF, Otimizar, Imagens, Editar e Segurança" width="80%">
</p>

## O que faz

<table>
<tr>
<td width="50%" valign="top">

### 🗂️ Organizar

- **Juntar** vários PDFs, na ordem que você escolher
- **Dividir** em um PDF por página, ou extrair só algumas (`1-3, 5, 8`)
- **Organizar páginas** vendo as miniaturas: arrastar, girar e excluir
- **Girar** todas as páginas ou só as indicadas

### ⚡ Otimizar

- **Comprimir PDF**, reduzindo a resolução das imagens (o texto não perde qualidade), com o **tamanho final estimado** antes de comprimir
- **OCR** em PDFs escaneados: o texto passa a poder ser buscado e copiado, sem mudar a aparência

### 🖼️ Imagens

- **Comprimir imagens** JPG, PNG e WebP, uma ou várias de uma vez, com quatro níveis de compressão, tamanho máximo, troca de formato, remoção dos dados da foto (localização, câmera) e o tamanho final estimado
- **Converter imagens** entre PNG, JPG, JPEG e ICO (qualquer um para qualquer outro), uma ou várias de uma vez. Quem já está no formato pedido não é regravado; o JPG troca a transparência por fundo branco; o ICO sai quadrado, com vários tamanhos de até 256 px
- **Remover fundo** com IA, deixando só o objeto principal: fundo transparente, branco, preto ou de outra cor. A imagem mantém a resolução, as cores e os pixels originais do objeto, e sai sem perda (PNG ou WebP)
- Antes de baixar, uma **prévia editável** mostra com um véu vermelho o que foi removido, e **Ver como vai ficar** mostra o resultado final. Pinte por cima de uma parte apagada por engano (**Restaurar**) ou de um pedaço de fundo que ficou (**Apagar**): não precisa ser preciso, porque o app estende o traço pelas cores e bordas da imagem. Com a **Detecção inteligente** desligada, o pincel muda exatamente o que foi pintado

### ✏️ Editar e 🔒 Segurança

- **Marca d'água** em texto, na diagonal de todas as páginas
- **Numerar páginas** no rodapé (`1`, `1 / 10` ou `Página 1 de 10`)
- **Editar metadados**: título, autor, assunto, palavras-chave, aplicativo, produtor e datas, já preenchidos com os dados atuais, ou remover todos. O pacote XMP, que vários leitores de PDF mostram no lugar dos outros campos, é atualizado junto
- **Editar metadados de imagens** JPG, PNG e WebP: título, descrição, autor, direitos autorais, palavras-chave, software e data da foto, com a câmera e a localização à vista. Dá para **remover a localização (GPS)** ou todos os metadados (a orientação e o perfil de cor ficam). A imagem não é regravada: só os blocos de metadados mudam, e os dados da imagem ficam idênticos. EXIF, XMP e textos do PNG são atualizados juntos
- **Proteger** com senha (AES-256) e **remover senha** ou restrições de impressão e cópia
- **Validar assinatura digital** (a do gov.br): mostra quem assinou (nome e CPF mascarado), se o documento é o mesmo que foi assinado e se o certificado é do gov.br. Conferir se o certificado foi revogado é opcional e só baixa do gov.br a lista pública de revogados (cerca de 3 MB): o PDF nunca sai do computador. A data mostrada é a que o assinante declarou, porque o gov.br não carimba o tempo
- **Aviso de assinatura perdida:** as ferramentas que gravam o PDF de novo (juntar, girar, comprimir, OCR, senha…) avisam, antes de baixar, quando o original tem assinatura digital, que deixa de valer no arquivo gerado, e deixam cancelar o download

</td>
<td width="50%" valign="top">

### ➡️ Converter para PDF

- **Imagens** (JPG, PNG, WebP, GIF, TIFF…), uma por página A4, respeitando a orientação da foto, sem recomprimir e com todas as páginas de um TIFF
- **Word** (`.docx`, `.doc`, `.odt`, `.rtf`)
- **PowerPoint** (`.pptx`, `.ppt`, `.odp`)
- **Excel** (`.xlsx`, `.xls`, `.ods`, `.csv`)

### ⬅️ Converter de PDF

- **JPG**, uma imagem por página, em 72, 150 ou 300 DPI
- **Word** editável
- **PowerPoint**, com um slide por página e o texto editável
- **Excel**, com cada tabela do PDF numa aba (também as sem bordas, como as de extrato) e os valores e datas prontos para somar e ordenar

</td>
</tr>
</table>

## Começar

```bash
git clone https://github.com/GianBala/EuAmoPDF.git && cd EuAmoPDF
python3 -m venv venv
venv/bin/pip install -r requirements.txt
venv/bin/python app.py
```

No Windows, use `venv\Scripts\pip` e `venv\Scripts\python`. O navegador abre sozinho em `http://127.0.0.1:5000` (ou em outra porta, se a 5000 estiver ocupada). O app vive nesse terminal: para fechá-lo, feche o terminal ou aperte `Ctrl+C`.

## Executável (AppImage e .exe)

Para usar sem instalar Python nem nada do `pip`, baixe o arquivo do seu sistema na página de [Releases](https://github.com/GianBala/EuAmoPDF/releases). Tudo já vem dentro dele: o Python, as bibliotecas, os idiomas do OCR (português e inglês) e o modelo do Remover fundo, que então funciona offline desde a primeira vez.

- **Linux:** `chmod +x EuAmoPDF.AppImage && ./EuAmoPDF.AppImage`. Com dois cliques no arquivo ele abre um terminal sozinho (usa o terminal padrão do sistema, ou o `gnome-terminal`, `konsole`, `xfce4-terminal` ou `xterm`). Se ele reclamar do FUSE, rode com `--appimage-extract-and-run` ou instale o `libfuse2`.
- **Windows:** dê dois cliques em `EuAmoPDF.exe`. Como o arquivo não é assinado, o SmartScreen avisa: clique em **Mais informações** e depois em **Executar assim mesmo**. Ele leva alguns segundos para abrir, porque se descompacta na pasta temporária a cada vez.

Cada release traz também o `SHA256SUMS`, com a soma de verificação dos dois arquivos. Para conferir que o arquivo baixado é o que saiu do GitHub: `sha256sum -c SHA256SUMS --ignore-missing` no Linux, ou `certutil -hashfile EuAmoPDF.exe SHA256` no Windows, comparando com a linha dele.

O navegador abre sozinho. O app fica preso ao terminal (a janela preta, no Windows): fechá-lo encerra o processo, e `Ctrl+C` nele também.

O que **não** vem dentro é o Microsoft Office ou o LibreOffice, usados para converter Word, PowerPoint e Excel para PDF (veja [Programas opcionais](#programas-opcionais)); as demais ferramentas não precisam de nada.

Para gerar os arquivos, o PyInstaller precisa rodar em cada sistema: o AppImage se constrói no Linux e o `.exe` no Windows.

```bash
pip install -r requirements-build.txt
python packaging/build.py    # cria dist/EuAmoPDF.AppImage (Linux) ou dist/EuAmoPDF.exe (Windows)
```

No fim, o script abre o arquivo pronto e converte alguns documentos de teste, para o build falhar se faltar algo dentro dele. O workflow [Executáveis](.github/workflows/executaveis.yml) faz isso nos dois sistemas: uma tag `v*` publica os dois arquivos em Releases, e **Actions → Executáveis → Run workflow** os deixa como artefatos do run.

## Programas opcionais

A maior parte das ferramentas funciona só com o que o `pip` instala. Duas precisam de um programa a mais, e a ferramenta avisa quando ele estiver faltando:

| Ferramenta | Precisa de | Linux (Debian/Ubuntu) | Windows |
|---|---|---|---|
| Word, PowerPoint e Excel para PDF | Microsoft Office **ou** LibreOffice | `sudo apt install libreoffice` | Usa o Microsoft Office, se houver; senão, instale o [LibreOffice](https://pt-br.libreoffice.org/baixe-ja/) |
| OCR | Tesseract com o idioma português | `sudo apt install tesseract-ocr tesseract-ocr-por` | Instale o [Tesseract da UB Mannheim](https://github.com/UB-Mannheim/tesseract/wiki) e marque **Portuguese** em *Additional language data* |

No Windows, o LibreOffice e o Tesseract são encontrados na pasta padrão de instalação (`Program Files`), mesmo fora do `PATH`.

O **Remover fundo** não precisa de nada a instalar: na primeira vez, o app baixa sozinho o modelo de IA ([ISNet](https://github.com/xuebinqin/DIS), 170 MB) para `~/.cache/euamopdf` no Linux ou `%LOCALAPPDATA%\euamopdf` no Windows, e confere o arquivo pelo SHA-256. Depois disso funciona sem internet, e as imagens nunca saem do computador. No [executável](#executável-appimage-e-exe) o modelo já vem dentro. O modelo usa cerca de 800 MB de memória enquanto trabalha e leva por volta de 1 segundo por foto.

## Como funciona

```mermaid
flowchart LR
    N[Navegador] -- "envia o arquivo<br>(só de 127.0.0.1)" --> F[Flask em app.py]
    F --> T[(pasta temporária<br>da conversão)]
    T --> M[PyMuPDF<br>PDF, imagens, OCR, senha]
    T --> O[Office ou LibreOffice<br>Word, Excel, PowerPoint]
    T --> D[pdf2docx, openpyxl, python-pptx<br>PDF para Office]
    M & O & D -- resultado --> F
    F -- "download<br>(a pasta temporária é apagada)" --> N
```

- **Um servidor local.** O `app.py` é um app Flask que só escuta em `127.0.0.1` e recusa requisições cujo `Host` ou `Origin` não seja local. Assim, um site aberto em outra aba não consegue usar o app.
- **Nada fica no disco.** Cada conversão usa uma pasta temporária própria, grava os envios com nomes gerados pelo app (nunca com o nome que veio do navegador) e é apagada ao terminar. O resultado vai direto da memória para o download.
- **O PyMuPDF faz o trabalho pesado:** juntar, dividir, girar, gerar imagens das páginas, comprimir, criptografar, escrever marca d'água e números, extrair tabelas e rodar o OCR pelo Tesseract.
- **A validação de assinatura** usa o [pyHanko](https://github.com/MatthiasValvekens/pyHanko) e a cadeia do gov.br embutida em `certs/` (a raiz do governo federal, conferida pela impressão digital ao carregar). A internet só entra se você marcar a conferência de revogação, e só para três endereços fixos do `repo.iti.br`: o certificado que vem no PDF não escolhe aonde o app se conecta. Só a assinatura do gov.br é reconhecida; a de outra autoridade aparece como íntegra, mas com o certificado não comprovado.
- **Correspondência com o VALIDAR do ITI.** Verde equivale a *aprovada*, amarelo a *indeterminada* e vermelho a *reprovada*, seguindo a mesma norma (ETSI EN 319 102-1): certificado vencido sem carimbo de tempo, por exemplo, é amarelo nos dois. Foi comparado com o VALIDAR em 7 PDFs reais do gov.br, 11 assinaturas, e deu o mesmo resultado nas 11, inclusive PDFs com várias assinaturas, com referência híbrida e com certificado vencido. Não é uma cópia dele: o app não avalia a conformidade com o padrão de assinatura da ICP-Brasil e só reconhece a cadeia do gov.br. Em quatro pontos difere dele, sempre para o lado mais cauteloso: a revogação só entra se você pedir; num PDF que o leitor só consegue ler de forma tolerante (com avisos), não confirma o que mudou depois da assinatura; dados soltos depois do fim do arquivo (que o VALIDAR aprova) ficam amarelos; e um arquivo cortado ou regravado depois de assinado, que o VALIDAR chama de *assinatura desconhecida* por não conseguir processá-lo, fica vermelho, com a explicação. Outra assinatura depois da primeira, que é o fluxo do gov.br, continua verde. Uma letra trocada ou uma página acrescentada depois de assinar são reprovadas nos dois.
- **Contra adulteração.** O app confere que o certificado é de assinatura de pessoa (a política do gov.br, e não qualquer certificado da cadeia), que a data declarada não é anterior à emissão do certificado, que a certificação (DocMDP) permite o que mudou depois (uma certificação P=1 reprova até a troca de um título), e trata como ressalva os dados que ninguém assinou depois do fim do arquivo. Foi testado contra os ataques ISA, USF, SWA e \"hide\" do [pdf-insecurity.org](https://www.pdf-insecurity.org) e contra centenas de arquivos corrompidos. Limites conhecidos: o selo desenhado na página não é comparado com o assinante, o carimbo de tempo do documento não é analisado e um PDF que o leitor só lê de forma tolerante, com avisos, só tem o conteúdo confirmado quando a assinatura cobre o arquivo inteiro.
- **O remover fundo** roda o ISNet pelo `onnxruntime`: o modelo gera só a máscara do objeto, em 1024 × 1024, que é ampliada para o tamanho da imagem e vira o canal de transparência. Os pixels do objeto não são alterados, e os pixels totalmente transparentes são zerados, para o fundo removido não ficar escondido no arquivo. As correções da prévia usam o GrabCut do OpenCV num recorte em volta do traço: perto dele, parte do que foi pedido e decide pelas cores e bordas; longe dele, mantém a máscara do modelo onde ele teve certeza. Só muda a região ligada ao traço.
- **A interface** (`templates/index.html`, `static/`) é HTML, CSS e JavaScript simples, sem bibliotecas nem CDN, então funciona sem internet. Ela tem modo escuro automático e dá para usar pelo teclado.

## Testes

```bash
venv/bin/pip install -r requirements-dev.txt
venv/bin/pytest
```

Os testes geram os PDFs e as imagens na hora e cobrem todas as ferramentas, as mensagens de erro, a segurança (nomes de arquivo maliciosos, requisições de outros sites) e a limpeza dos arquivos temporários. Também provam que fechar o terminal encerra o app e que o `AppRun` do AppImage abre um terminal quando o arquivo é aberto sem nenhum. Os testes do Office e do OCR são pulados quando o LibreOffice ou o Tesseract não estão instalados. O [GitHub Actions](.github/workflows/tests.yml) roda tudo no Linux, com LibreOffice e Tesseract, e no Windows, com o OCR e o modelo de remover fundo; roda também com a versão mais antiga de cada dependência que o `requirements.txt` aceita, no Python 3.10.

## Licença

[AGPL-3.0](LICENSE), a mesma do [PyMuPDF](https://pymupdf.readthedocs.io/), do qual o projeto depende. O modelo ISNet, baixado no primeiro uso do Remover fundo, é do projeto [DIS](https://github.com/xuebinqin/DIS), sob a licença Apache-2.0. O [pyHanko](https://github.com/MatthiasValvekens/pyHanko), que valida as assinaturas, é MIT, e a cadeia de certificados do gov.br em `certs/` é pública, publicada pelo ITI.
