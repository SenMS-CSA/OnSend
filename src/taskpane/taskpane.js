/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
    
    // Register ItemSend handler when taskpane opens
    registerItemSendHandler();
  }
});

function registerItemSendHandler() {
  const item = Office.context.mailbox.item;
  
  if (!item) {
    console.log("No item available");
    return;
  }
  
  if (item.addHandlerAsync) {
    console.log("Registering ItemSend handler from taskpane...");
    
    item.addHandlerAsync(
      Office.EventType.ItemSend,
      function(eventArgs) {
        console.log("ItemSend event triggered from taskpane!");
        
        item.subject.getAsync((result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            const subject = result.value;
            console.log("Checking subject:", subject);
            
            if (!subject || subject.trim() === "") {
              item.notificationMessages.replaceAsync("onSendError", {
                type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
                message: "Please provide a subject before sending.",
                icon: "Icon.80x80",
                persistent: true,
              });
              eventArgs.completed({ allowEvent: false });
            } else if (subject.toLowerCase().includes("test")) {
              item.notificationMessages.replaceAsync("onSendError", {
                type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
                message: "Subject contains 'test'. Please review before sending.",
                icon: "Icon.80x80",
                persistent: true,
              });
              eventArgs.completed({ allowEvent: false });
            } else {
              eventArgs.completed({ allowEvent: true });
            }
          } else {
            eventArgs.completed({ allowEvent: true });
          }
        });
      },
      function(result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          console.log("✓ ItemSend handler registered from taskpane!");
          document.getElementById("item-subject").innerHTML = 
            "<b>ItemSend Protection Active</b><br>The add-in will validate your email before sending.";
        } else {
          console.error("✗ Failed to register ItemSend:", result.error);
          document.getElementById("item-subject").innerHTML = 
            "<b>ItemSend Not Supported</b><br>Your Outlook version does not support the ItemSend event.";
        }
      }
    );
  } else {
    console.log("addHandlerAsync not available");
    document.getElementById("item-subject").innerHTML = 
      "<b>ItemSend Not Supported</b><br>Please upgrade Outlook to use this feature.";
  }
}

export async function run() {
  /**
   * Insert your Outlook code here
   */

  const item = Office.context.mailbox.item;
  let insertAt = document.getElementById("item-subject");
  let label = document.createElement("b").appendChild(document.createTextNode("Subject: "));
  insertAt.appendChild(label);
  insertAt.appendChild(document.createElement("br"));
  insertAt.appendChild(document.createTextNode(item.subject));
  insertAt.appendChild(document.createElement("br"));
}
