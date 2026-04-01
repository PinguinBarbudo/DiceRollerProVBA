# DiceRollerProVBA
Um simulador de rolagens de dados desenvolvido em Excel/VBA, focado em sistemas de RPG que utilizam a mecânica de "Explosão" (Aces), como Savage Worlds.

Funcionalidades
Rolagem Múltipla: Permite rolar múltiplos dados simultaneamente (D4 até D100).

Mecânica de Explosão: Implementação lógica de dados que "explodem" (se tirar o valor máximo, rola-se novamente e soma-se o resultado).

Interface Otimizada: Design limpo e intuitivo, fugindo do aspecto padrão de planilhas.

Gestão de Dados: Funções para limpeza individual de resultados ou reset total do painel.

Segurança: Sistema de bloqueio/desbloqueio da interface para evitar edições acidentais nas fórmulas.

Tecnologias Utilizadas
Excel VBA: Lógica de sorteio, manipulação de strings e automação de interface.

Design de Interface: Customização visual utilizando formas e ícones para melhor UX.

Exemplo de Lógica (VBA)
O projeto utiliza abstração para processar diferentes tipos de dados em uma única rotina, facilitando a manutenção:

' Exemplo da lógica de explosão implementada
Do
    result = Sorteio(lados)
    somatoria = somatoria + result
    resultxt = resultxt & result & " "
    
    If result = lados And Planilha1.Range(celulaExplosao).Value = "Sim" Then
        continua = True
    Else
        continua = False
    End If
Loop While continua

