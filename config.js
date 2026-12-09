// Configuração da app KPI Armasul.
// Estes valores NÃO são segredos: identificam a app no Microsoft 365, não dão acesso a nada sem iniciar sessão.
window.KPI_CONFIG = {
  // «ID da aplicação (cliente)» que aparece no registo da app em entra.microsoft.com
  clientId: "89fd677c-9900-428a-97b6-1402434a7be0",
  // «ID do diretório (inquilino)» que aparece no mesmo ecrã
  tenantId: "3a6fe00a-e3d3-49e0-bbd4-245988b1bf6b",
  // Pasta no OneDrive onde os painéis gravam (a partir da raiz de «Os meus ficheiros»)
  pasta: "KPI Telemovel",
  // Opcional: link de partilha da pasta, para colegas verem a pasta do OneDrive de outra pessoa.
  // Se ficar vazio, cada pessoa lê a pasta do seu próprio OneDrive. Com link, a app pede Files.Read.All.
  linkPartilha: "",
  // Atualiza sozinha de quantos em quantos segundos (com a app aberta)
  atualizarSeg: 60
};
