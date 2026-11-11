# Validação de trajetória de furos

Como verificamos o levantamento de desvio (survey) dos boletins de sondagem, e por
que a checagem geométrica encontra erros que nenhuma regra de formato encontra.

## Os 6 passos

### 1. Traduzir cada campo para número

Rumo por quadrante vira azimute de 0 a 360. A letra inicial e a final definem o
quadrante; minuto e segundo são frações de 60, não decimais.

```
N x E -> x              N 43°02' E ->  43,03
S x E -> 180 - x        S 43°02' E -> 136,97
S x W -> 180 + x        S 43°02' W -> 223,03
N x W -> 360 - x        N 43°02' W -> 316,97
```

Inclinação vira graus a partir da horizontal, negativo descendo. Quando o boletim
escreve `Horizontal` por extenso, equivale a zero. Profundidade é convertida para
metros conforme a unidade declarada no cabeçalho do furo — o acervo mistura pés e
metros entre documentos e, em um deles, dentro do mesmo documento.

### 2. Reprovar o que é impossível por definição

Antes de qualquer cálculo, linha por linha: grau até 90, minuto e segundo abaixo de
60, inclinação entre -90 e +90, e as duas letras cardeais presentes (N ou S no
início, E ou W no fim). Sem as duas letras não existe quadrante — o furo não informa
para que lado aponta.

### 3. Reconstruir o caminho em 3D

Partindo da boca do furo (coordenada e elevação), o caminho desce estação por
estação pelo **método da mínima curvatura**: entre duas medições o furo é tratado
como um arco de círculo, não como dois segmentos retos. É o padrão da indústria e o
que o Leapfrog usa.

### 4. Medir o que está fora do possível

```
dogleg severity       quanto o furo girou por 30 m de avanço
salto de azimute      mudança brusca entre duas leituras vizinhas
fora da tendência     estação distante da interpolação das vizinhas
inversão de mergulho  o furo descia e passou a subir
```

Os limites não são fixos por decreto: o de dogleg foi calibrado na distribuição do
próprio acervo (mediana 11°/30m, p90 30°/30m), e o de tendência é relativo a cada
furo — um furo que curva de verdade tem desvio alto em todas as estações e não é
acusado; um furo liso com um salto isolado acusa só o salto.

### 5. Cruzar com as outras planilhas do mesmo furo

O levantamento não pode ultrapassar a profundidade do cabeçalho. As folhas de um
mesmo furo têm que concordar na elevação e na coordenada da boca. Divergências aqui
revelam erro de unidade, ponto decimal perdido e folhas de furos distintos agrupadas
por engano.

### 6. Propor o valor correto quando existe prova

Para uma estação fora da tendência, o sistema testa as falhas de transcrição
conhecidas — dígitos do grau trocados de ordem, letra final E<->W, letra inicial
N<->S — e só sugere o candidato que recai sobre a tendência do furo. Foi assim que o
mesmo erro de dígito foi identificado em dois furos diferentes.

## Como cada furo é classificado

A classificação do furo é a do seu **achado mais grave**.

| Nível | Significado | Exemplos | Quem resolve |
|---|---|---|---|
| **INVÁLIDO** | Impossível por definição | grau > 90, minuto > 59, falta letra cardeal, inclinação fora de -90..90, survey mais fundo que o furo | Conferência na imagem |
| **SUSPEITO** | Geometricamente improvável | dogleg acima do limite, salto de azimute, fora da tendência, inversão de mergulho | Pode ser erro *ou* o furo real — só a imagem decide |
| **OK** | Nenhum achado | — | — |
| **NOTA** | Transcrição fiel que precisa de conversão na carga | `Sul`/`Norte` por extenso (azimute 180 ou 0) | Não classifica o furo |

**Princípio que orienta tudo:** o sistema aponta, a pessoa decide. Nenhuma correção
de valor é aplicada automaticamente a partir do cabeçalho do boletim, porque o
cabeçalho é a parte que o escaneamento mais degrada — e um cabeçalho corrompido
continua passando em todas as validações. Toda correção de rumo deste acervo foi
lida na imagem da página por uma pessoa.

## O ciclo de revisão

Não é um relatório final; é um ciclo que fecha.

1. **O sistema aponta** — um achado por linha: furo, página, profundidade, campo, o
   valor da planilha, a regra violada, a explicação em português e, quando há prova,
   o valor sugerido com grau de confiança. Coluna `correcao` em branco.
2. **O revisor decide** — com a imagem da página ao lado, preenche a coluna
   `correcao` nas linhas que conferiu.
3. **O sistema revalida** — usa os valores do revisor, refaz toda a geometria e
   informa item a item se o problema `FECHOU` ou continua. O arquivo revisado nunca
   é sobrescrito.

O desenho acompanha cada rodada: planta, seção e 3D navegável, furos normais em
cinza e com achado em vermelho.
