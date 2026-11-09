# TeamWeave

Analisi sociometrica da CSV, installabile come PWA e disponibile offline.


## Dominio pubblico

Sito: https://teamweave.davidaffo.com/

GitHub Pages pubblica dal branch `main`, cartella `/`, con Custom domain `teamweave.davidaffo.com`. Il file `CNAME` conserva il dominio nella sorgente pubblicata.

Su Cloudflare usare un CNAME `teamweave` verso `davidaffo.github.io`, in modalità DNS only. Abilitare Enforce HTTPS su GitHub quando il certificato è disponibile. I percorsi relativi degli asset supportano la radice del nuovo dominio.

Il nuovo sottodominio ha un archivio del browser separato. I dati del vecchio indirizzo non migrano automaticamente: esportare quelli ancora disponibili e importarli dalla nuova app, quando la funzione è disponibile. Per usare il nuovo indirizzo come PWA, installare l’app dal nuovo dominio.
