/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office */

let itemSendHandlerRegistered = false;

Office.onReady(() => {
  // If needed, Office.js is ready to be called.
  console.log("Office.js is ready - OnSend add-in loaded");
  
  // Try to register ItemSend handler at runtime
  if (Office.context.mailbox && Office.context.mailbox.item) {
    registerItemSendHandler();
  }
});

function registerItemSendHandler() {
  if (itemSendHandlerRegistered) {
    console.log("ItemSend handler already registered");
    return;
  }
  
  if (Office.context.mailbox.item.addHandlerAsync) {
    console.log("Attempting to register ItemSend handler at runtime...");
    
    Office.context.mailbox.item.addHandlerAsync(
      Office.EventType.ItemSend,
      function(eventArgs) {
        console.log("ItemSend handler called via runtime API!");
        validateItemSend(eventArgs);
      },
      function(result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          console.log("✓ ItemSend handler registered successfully via runtime API!");
          itemSendHandlerRegistered = true;
        } else {
          console.error("✗ Failed to register ItemSend handler:", result.error);
          console.log("ItemSend may not be supported in this Outlook version/configuration");
        }
      }
    );
  } else {
    console.log("addHandlerAsync not available - ItemSend not supported");
  }
}

/**
 * Shows a notification when the add-in command is executed.
 * @param event {Office.AddinCommands.Event}
 */
function action(event) {
  const message = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: "Performed action.",
    icon: "Icon.80x80",
    persistent: true,
  };

  // Show a notification message.
  Office.context.mailbox.item.notificationMessages.replaceAsync(
    "ActionPerformanceNotification",
    message
  );

  // Be sure to indicate when the add-in command function is complete.
  event.completed();
}

/**
 * Handles the ItemSend event to validate the message before sending.
 * @param event {Office.AddinCommands.Event}
 */
function validateItemSend(event) {
  console.log("validateItemSend called!");
  
  // Get subject synchronously if possible, otherwise use async
  try {
    Office.context.mailbox.item.subject.getAsync((result) => {
      console.log("getAsync callback executing");
      
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        console.log("Failed to get subject, allowing send");
        event.completed({ allowEvent: true });
        return;
      }
      
      const subject = result.value || "";
      console.log("Subject value:", subject);

      // Validation logic
      if (subject.trim() === "") {
        console.log("BLOCKING: Empty subject");
        event.completed({ allowEvent: false, errorMessage: "Please provide a subject before sending." });
      } else if (subject.toLowerCase().includes("test")) {
        console.log("BLOCKING: Contains 'test' - waiting for dialog");
        
        // Don't call event.completed() yet - wait for dialog response
        const dialogUrl = "https://localhost:3000/dialog.html?message=" + encodeURIComponent("Subject contains 'test'. Click 'Send Anyway' to proceed or 'Cancel' to stop.");
        
        Office.context.ui.displayDialogAsync(
          dialogUrl,
          { height: 50, width: 40, promptBeforeOpen: false },
          (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Failed) {
              console.error("Dialog failed:", asyncResult.error.message);
              // Dialog failed - block the send
              event.completed({ allowEvent: false, errorMessage: "Subject contains 'test'." });
              return;
            }
            
            const dialog = asyncResult.value;
            console.log("Dialog opened, waiting for user response...");
            
            // Handle user's choice from dialog
            dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
              console.log("User responded:", arg.message);
              dialog.close();
              
              try {
                const response = JSON.parse(arg.message);
                if (response.action === "send") {
                  console.log("User chose Send Anyway - allowing");
                  event.completed({ allowEvent: true });
                } else {
                  console.log("User chose Cancel - blocking");
                  event.completed({ allowEvent: false });
                }
              } catch (e) {
                console.error("Failed to parse dialog response:", e);
                event.completed({ allowEvent: false });
              }
            });
            
            // Handle dialog being closed without response
            dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
              console.log("Dialog closed/error:", arg);
              event.completed({ allowEvent: false });
            });
          }
        );
        return; // Don't continue - event.completed will be called in dialog handlers
      } else {
        console.log("ALLOWING send");
        event.completed({ allowEvent: true });
      }
    });
  } catch (error) {
    console.error("Exception in validateItemSend:", error);
    event.completed({ allowEvent: true });
  }
}
function processMessage(arg) {
    // Add code to process the message here.
    //window.location.replace("/newPage.html");
    // Alternatively, use the following:
    // window.location.href = "/newPage.html";
}
// Register the functions with Office.
Office.actions.associate("action", action);
Office.actions.associate("validateItemSend", validateItemSend);
