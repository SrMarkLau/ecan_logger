<img src="assets/ecan-logger.png" alt="ECAN Logger" width="88">

# ECAN Logger

**Monitor CAN de dois canais para o ECAN-U01, escrito em Rust.** Acompanhe as mensagens em tempo real, pressione F8 no instante de uma ação e dê nome ao evento depois. Exporte a captura inteira ou compare os quadros recebidos antes e depois de cada marco.

[Baixar uma versão](https://github.com/SrMarkLau/ecan_logger/releases) · [Guia ilustrado em PDF](docs/ECAN-Logger.pdf) · [Compilar no Linux](#linux) · [Publicar uma versão](#publicar)

![Monitor e transmissão do ECAN Logger com o marco Farol ligado](docs/rust/monitor.png)

As imagens deste guia foram geradas pelo simulador da versão Rust. Os dados são demonstrativos.

## Instalação

| Sistema | Arquivo na Release | Como abrir |
| --- | --- | --- |
| Windows x64 | `ECAN-Logger-windows-x64.zip` | Extraia e abra `ecan_logger.exe`. |
| macOS Intel e Apple Silicon | `ECAN-Logger-macos-universal.zip` | Extraia e mova `ECAN Logger.app` para Aplicativos. |
| Linux | Código-fonte da tag | [Compile localmente](#linux) com Cargo. |

Os pacotes desktop dispensam Python e Rust instalados. O executável Windows não tem assinatura de editor. O app macOS usa assinatura ad hoc, sem notarização da Apple. O sistema pode solicitar verificação adicional. Confira os arquivos com `SHA256SUMS.txt` na mesma Release.

## Comece pelo simulador

Abra um terminal na pasta do executável. No PowerShell, use `.\ecan_logger.exe --simulate`. No Linux, use `./ecan_logger --simulate`. No macOS, abra o Terminal e execute `open -na "ECAN Logger" --args --simulate` após instalar o app. A janela identifica a simulação. Ela não abre portas físicas.

1. Em **Dispositivo**, conecte o simulador e abra CAN1 e CAN2 a 500 kbit/s.
2. Em **Monitor e transmissão**, selecione CAN1, digite o ID `123`, DLC `2` e dados `AABB`. Clique em **Enviar quadro**.
3. Confira no Monitor o Tx de CAN1 e o Rx de CAN2. O simulador só entrega ao canal oposto quando ambos estão abertos com a mesma temporização.
4. Pressione **F8** e depois **F2** para dar nome ao marco. Exporte a captura com **Salvar buffer**.

## Conectar ao adaptador

Execute sem argumentos. Selecione a porta USB ou digite o caminho manualmente. Feche outros aplicativos que estejam usando a porta. Clique em **Conectar**, escolha a velocidade de cada canal e clique em **Aplicar e abrir**.

![Conexão e canais em simulação](docs/rust/device.png)

| Ajuste | Opções |
| --- | --- |
| Serial USB, 8N1 | 9600, 115200 ou 460800 baud |
| CAN1 e CAN2 independentes | 5, 10, 20, 50, 100, 125, 250, 500, 800 ou 1000 kbit/s |
| Personalizada | Informe a taxa desejada e clique em **Calcular** ou ajuste PRE, TBS1 e TBS2. A taxa efetiva e o ponto de amostragem aparecem somente nessa opção. |

A seleção inicial é 9600 baud e 500 kbit/s. A aplicação salva preferências próprias. Cada conexão começa com os canais fechados na interface. Para testes de transmissão, use uma bancada isolada.

**Aberto** indica escrita do comando de configuração. **Tx USB** registra a escrita local do pacote com identificador fixo `78 46 23 01`. O adaptador pode informar erro posteriormente em `FF 05`. Em operação física, **Rx** vem dos registros `FF 04` da porta. O aplicativo não espelha Tx em Rx durante o uso físico.

## Monitor e marcos

- **F8** adiciona um marco com anotação opcional. O atalho vale em qualquer aba com a janela ativa.
- Dê dois cliques no marco ou selecione a linha e use **F2**. Sem um marco selecionado, o editor abre o mais recente. O nome pode ser alterado após desconectar, enquanto o marco estiver no buffer. Editar preserva o instante e a posição.
- Os filtros por coluna são combinados e diferenciam maiúsculas de minúsculas. Marcos permanecem visíveis. Use Ctrl ou Cmd para seleção múltipla, Shift para um intervalo e Ctrl+C ou Cmd+C para copiar.
- **Pausar** congela a visualização. A captura continua. O buffer circular mantém até um milhão de registros, incluindo marcos. **Limpar** descarta os registros em memória.
- **Salvar buffer** exporta a captura em memória, inclusive linhas ocultas. **Salvar seleção** exporta as linhas selecionadas. No CSV os marcos têm tipo Marco, número M1, M2 etc. e anotação em Dados. No TXT cada marco começa com `# MARCO`.
- **Gravar em tempo real** escreve em CSV ou TXT. Alterações em nomes de marcos dessa gravação são consolidadas em **Encerrar gravação**. Arquivos já encerrados permanecem inalterados.
- **Trechos JSON…** usa os marcos selecionados ou todos os disponíveis. Escolha de 1 a 300 segundos antes e depois. O JSON inclui quadros, tempo relativo, diferenças nos quadros recebidos e indicação de janela incompleta. Uma associação temporal precisa ser confirmada em outros testes.

## Monitor e transmissão na mesma aba

O editor fica acima da captura. Clique em **− Quadro CAN** para recolher o editor e em **+ Quadro CAN** para reabrir. **Lista de transmissão** abre uma janela móvel com os quadros salvos.

![Editor de quadros e lista de transmissão](docs/rust/tx.png)

Os campos **ID hexadecimal** e **Dados** começam vazios. Para habilitar **Adicionar à lista**, preencha um quadro válido. Para **Enviar quadro**, conecte também o dispositivo e abra o canal escolhido.

- **ID** é obrigatório, inclusive em quadros remotos. O editor completa o ID com zeros e limita o valor a `7FF` (11 bits) ou `1FFFFFFF` (29 bits).
- **DLC** indica de 0 a 8 bytes. Em quadros de dados com DLC maior que zero, informe pelo menos um byte. Para enviar apenas zeros, digite `00` em HEX. Deixe Dados vazio para DLC 0 ou quadros remotos (RTR).
- **HEX** agrupa os dígitos em pares, acrescenta zero à direita de um dígito final isolado e corta o excesso pelo DLC. **DEC** aceita valores de 0 a 255 separados por espaços.
- Quando há menos bytes que o DLC, o editor completa o restante com zeros. Por exemplo, `AA BB` com DLC 4 resulta em `AA BB 00 00`. Confira o quadro antes de enviar.

A lista pode ser importada e exportada em JSON. Antes do primeiro envio, o app valida a sequência inteira e verifica se os canais usados estão abertos. Dois cliques carregam uma linha no editor. Configure repetições, intervalo e incrementos de ID ou dados. **Parar** interrompe a sequência. O intervalo é aplicado entre escritas, sem aguardar confirmação. O limite é um milhão de envios por sequência.

![Utilização dos dois canais na simulação](docs/rust/usage.png)

O painel **Utilização** mostra as estatísticas do adaptador por canal. O tempo ECAN é o contador bruto de recepção do equipamento. Sua unidade ainda não foi confirmada.

<a id="linux"></a>

## Linux

A distribuição para Linux é feita pelo código-fonte. Em Debian ou Ubuntu com ambiente gráfico, instale o [Rust estável com Cargo](https://rustup.rs/) e as dependências de compilação.

~~~bash
sudo apt update
sudo apt install -y git build-essential pkg-config libxkbcommon-dev libwayland-dev libx11-dev libgl1-mesa-dev libxcb1-dev
git clone https://github.com/SrMarkLau/ecan_logger.git
cd ecan_logger
cargo test --release --locked
cargo build --release --locked
./target/release/ecan_logger --simulate
~~~

Para usar uma versão específica, execute `git checkout v0.1.0` depois de clonar, substituindo a tag pela versão publicada que deseja usar. Para conectar o equipamento, inicie `./target/release/ecan_logger` sem argumentos. Confira a permissão de leitura e escrita da porta, por exemplo `/dev/ttyACM0`. Em sistemas que usam o grupo `dialout`, a conta precisa ter acesso a esse grupo. A janela de arquivos usa o portal do ambiente gráfico.

## Desenvolvimento

Use Rust estável e o arquivo Cargo.lock do projeto. No Windows, instale as ferramentas C++ do Visual Studio com MSVC e Windows SDK. No macOS, instale as ferramentas de linha de comando do Xcode.

~~~sh
cargo fmt --all -- --check
cargo clippy --locked --release --all-targets -- -D warnings
cargo test --release --locked
cargo build --release --locked
cargo run --release --locked -- --simulate
~~~

O executável fica em `target/release/`. O argumento `--smoke-test` percorre as três abas no simulador e fecha a janela. Defina `ECAN_PREVIEW_DIR` com o caminho de uma pasta existente para gerar as quatro capturas de tela.

<a id="publicar"></a>

## Publicar uma versão

O [workflow de release](.github/workflows/build.yml) permite testar os dois builds em **Actions → ECAN Logger release → Run workflow**. Pull requests para `main`, pushes nessa branch e execuções manuais verificam formatação, Clippy e testes, e geram artefatos temporários. Somente o envio de uma tag de versão publica uma Release.

1. Atualize a versão no Cargo.toml, sincronize o Cargo.lock com `cargo check` e envie o commit para a branch principal. A versão inicial deste código é `0.1.0`.
2. Crie a tag com o prefixo `v` e a mesma versão do Cargo.toml, no commit que contém o workflow.

~~~sh
git tag -a v0.1.0 -m "ECAN Logger 0.1.0"
git push origin v0.1.0
~~~

3. Acompanhe os testes e a compilação em **Actions**. Após o sucesso dos dois builds, o workflow publica os ZIPs de Windows e macOS, o PDF e as somas SHA-256. O GitHub oferece os arquivos de código-fonte da tag. A etapa de publicação usa um runner Ubuntu apenas para reunir os arquivos.

## Licença

[MIT](LICENSE) · [Avisos de terceiros](THIRD_PARTY_NOTICES.md). Projeto independente, sem vínculo oficial com o fabricante do adaptador.
