function processarEmailsSetor() {
  const remetente = 'juanzinho.rodrigues@hotmail.com';
  const destinatario = 'marceloschots@gmail.com';
  const copia = 'mellomatheuslima@gmail.com';
  const copiaOculta = 'juanrb34outlook@gmail.com';

  const resposta =
    'Prezados,\n\n' +
    'Confirmamos o recebimento da comunicação.\n\n' +
    'Informamos que a solicitação foi recebida e está sendo tratada internamente. Assim que houver um posicionamento, retornaremos com a devida resposta.\n\n' +
    'Atenciosamente.';

  const conversas = GmailApp.search(
    `from:${remetente} is:unread in:inbox`
  );

  for (const conversa of conversas) {
    const mensagens = conversa.getMessages();
    const ultimaMensagem = mensagens[mensagens.length - 1];

    ultimaMensagem.forward(destinatario, {
      cc: copia,
      bcc: copiaOculta
    });

    ultimaMensagem.reply(resposta);

    conversa.markRead();
    conversa.moveToArchive();
  }
}
