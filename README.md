# oglEngine

> Engine gráfica e de áudio **OpenGL 4.6** escrita em **Rust**, exposta como componente **COM** (DLL + TLB) para uso em **Excel/VBA**, **C#**, **VB.NET**, **C++** e **Rust**.

<!-- Coloque aqui um GIF ou print do UserForm rodando OpenGL no Excel. É o que mais chama atenção. 
![oglEngine rodando dentro do Excel](docs/img/demo.gif)
-->

**Gráficos 3D em tempo real e som 2D/3D dentro de UserForms do Office, sem sair do VBA.**

▶️ [Canal no YouTube](https://www.youtube.com/@claudineyribeiro518) · 📖 [Tutoriais](https://oglengine.github.io/oglEngine/) · ⬇️ [Baixar o instalador](../../releases/latest)

---

## O que é

A oglEngine permite criar gráficos acelerados por GPU e áudio espacial usando as ferramentas que você já conhece. Todas as chamadas OpenGL rodam **dentro do próprio Excel**, por meio de uma biblioteca COM que você referencia no editor VBA como qualquer outra.

## Recursos

- Renderização **OpenGL 4.6** em UserForms do Office 64 bits
- Áudio **2D e 3D** (posicionamento espacial)
- Componente COM com **DLL + TLB** (IntelliSense no VBA)
- Uso a partir de **VBA, C#, VB.NET, C++ e Rust**
- Texturas, modelos 3D (loader Assimp), shaders e iluminação
- Partículas 2D/3D, instancing e bake de malhas para muitos objetos
- Pós-processamento cinematográfico: HDR, bloom e tonemap

## Requisitos

| Item | Requisito |
|---|---|
| Sistema | Windows 10 ou 11, 64 bits |
| Office | Excel (ou outro aplicativo Office) **64 bits** |
| GPU | Placa com suporte a **OpenGL 4.6** e driver atualizado |
| GPU testada | NVIDIA GTX 1650 <!-- adicione outras que você testou --> |

> ⚠️ Office de 32 bits **não é suportado**. Para conferir: Excel > Arquivo > Conta > Sobre o Excel.

## Instalação

1. Baixe o instalador na página de [**Releases**](../../releases/latest).
2. *(Opcional)* Confira o hash SHA-256 informado na release:
   ```powershell
   Get-FileHash .\oglEngine_setup.exe -Algorithm SHA256
   ```
3. Execute o instalador. O Windows pode exibir um aviso do SmartScreen; clique em **Mais informações > Executar assim mesmo**.
4. Abra o Excel, vá ao editor VBA (`Alt+F11`) > **Ferramentas > Referências** e marque **oglEngine**.
5. Baixe o zip do tutorial correspondente ao vídeo na página de [Releases](../../releases), descompacte e siga o `LEIA-ME.txt` dentro dele.

### Planilhas bloqueadas pelo Windows

Arquivos `.xlsm` baixados da internet têm as macros bloqueadas. Antes de abrir:

**Botão direito no arquivo > Propriedades > marque "Desbloquear" > OK.**

## Primeiros passos

Exemplo mínimo em VBA:

```vb
Dim ogl As oglEngine.Engine
Set ogl = New oglEngine.Engine

ogl.InitInForm "Minha cena 3D", 0, 0    ' viewport dentro do UserForm
ogl.SetClearColor 0.02!, 0.04!, 0.12!, 1!
ogl.SetCamera 0!, 2.5!, 6.5!, 0!, 0!, 0!
ogl.SetCameraFov 45!

' desenhe sua cena (DrawMesh, DrawModel, ...) e feche o frame:
ogl.RenderFrame
```

Os tutoriais completos (HTML/PDF, código VBA e assets) são distribuídos em um `.zip` por tutorial na página de [Releases](../../releases) — o link direto de cada pacote fica na descrição do vídeo correspondente no YouTube.

## Licença de avaliação (trial)

Esta versão é uma **avaliação gratuita de 30 dias**, contados a partir do primeiro uso. Após esse prazo, a engine deixa de funcionar.

Gostou? Para adquirir uma licença ou tirar dúvidas, entre em contato: **cbribeiro1@gmail.com**

## Tutoriais

A série de tutoriais acompanha os vídeos do canal. Cada tutorial é um pacote
`.zip` próprio na página de [Releases](../../releases), contendo o passo a passo
em HTML/PDF, o código VBA pronto para importar (`.bas` + `.frm`/`.frx`) e todos
os arquivos do exemplo (texturas, modelos, shaders e, quando aplicável, sons).

1. Instale a engine (passo acima);
2. Baixe o zip do tutorial do vídeo (link direto na descrição);
3. Descompacte, abra o HTML/PDF e siga o `LEIA-ME.txt` — ele traz a lista de
   arquivos esperados e como importar tudo no VBE.

## Perguntas frequentes

**A tela do UserForm aparece preta.**
Confira se o Office é 64 bits e se o driver da GPU está atualizado. Em notebooks, defina o Excel como "Alto desempenho" em Configurações do Windows > Sistema > Vídeo > Gráficos.

**O antivírus bloqueou a DLL.**
Por ser um componente COM novo e ainda sem reputação, falsos positivos podem ocorrer. Confira o hash SHA-256 publicado na release e, se necessário, adicione a pasta de instalação às exceções.

**Funciona com Access, Word ou PowerPoint?**
Os tutoriais e os testes atuais são no **Excel 64 bits** (UserForms do Office). Outros aplicativos do Office não foram testados oficialmente.

## Suporte e contato

- Dúvidas e problemas: abra uma [Issue](../../issues) ou escreva para **cbribeiro1@gmail.com**
- Novidades e tutoriais: [canal no YouTube](https://www.youtube.com/@claudineyribeiro518)

## Termos de uso

O software é fornecido "no estado em que se encontra", sem garantias. A redistribuição do instalador e da DLL sem autorização não é permitida. Veja [TERMOS.md](TERMOS.md) para os detalhes.

© 2026 Claudiney Ribeiro. Todos os direitos reservados.
