// Aplica o tema escolhido antes da página aparecer, para não piscar.
// Sem escolha salva, vale o tema do sistema (ver estilo.css).
try {
    const tema = localStorage.getItem('tema');
    if (tema === 'dark' || tema === 'light') document.documentElement.setAttribute('data-theme', tema);
} catch {
    // sem localStorage (janela privada, por exemplo): fica o tema do sistema
}
