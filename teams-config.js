"use strict";

const status = document.querySelector("#status");
const appUrl = new URL("index.html", window.location.href).href;

async function configureTeamsTab() {
  if (!window.microsoftTeams) {
    status.textContent = "Teams SDK yüklenemedi. Sayfayı yenileyin veya Teams yöneticinize başvurun.";
    return;
  }

  try {
    await window.microsoftTeams.app.initialize();
    window.microsoftTeams.pages.config.setValidityState(true);
    window.microsoftTeams.pages.config.registerOnSaveHandler((saveEvent) => {
      window.microsoftTeams.pages.config.setConfig({
        entityId: "akts-defteri",
        contentUrl: appUrl,
        suggestedDisplayName: "AKTS Defteri"
      }).then(() => saveEvent.notifySuccess()).catch((error) => {
        console.error("Teams sekme yapılandırması kaydedilemedi.", error);
        saveEvent.notifyFailure("AKTS Defteri sekme yapılandırması kaydedilemedi.");
      });
    });
    status.textContent = "Bu kanal için AKTS Defteri sekmesini eklemeye hazırsınız.";
  } catch (error) {
    console.error("Teams sekme yapılandırması başlatılamadı.", error);
    status.textContent = "Teams bağlantısı kurulamadı. Bu sayfayı Teams içinden açın.";
  }
}

configureTeamsTab();
