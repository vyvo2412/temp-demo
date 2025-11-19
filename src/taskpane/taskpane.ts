/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global console, document, Excel, Office */

// The initialize function must be run each time a new page is loaded
Office.onReady(() => {
  document.getElementById("sideload-msg").style.display = "none";
  document.getElementById("app-body").style.display = "flex";
  document.getElementById("run").onclick = run;
});

export async function run() {
  try {
    // Use your dialog page URL - adjust the path based on your build output
    const url = `${window.location.origin}/dialog.html`;

    var dialog = await new Promise<Office.Dialog>((resolve, reject) => {
      try {
        Office.context.ui.displayDialogAsync(
          url,
          {
            displayInIframe: true,
            height: 50,
            width: 50,
          },
          (result) => {
            //this callback handles the result of _opening_ the dialog window
            if (result.status === Office.AsyncResultStatus.Succeeded) {
              resolve(result.value);
            } else {
              reject(result.error);
            }
          }
        );
      } catch (error) {
        reject(error);
      }
    });

    dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args: any) => {
      console.log("Received message from dialog:", args.message);
      
      try {
        // Try to parse as JSON in case it's an object
        const data = JSON.parse(args.message);
        
        if (data.action === "close") {
          console.log("Dialog requested to close");
          dialog.close();
        }
      } catch {
        // Not JSON, handle as plain string
        console.log("Plain message:", args.message);
        
        // Send a message back TO the dialog
        dialog.messageChild("ready");
      }
    });

    dialog.addEventHandler(Office.EventType.DialogEventReceived, (args: any) => {
      // dialog was closed using the X button
      if (args.error === 12006) {
        console.log("Dialog was closed by user");
        return;
      } else {
        console.error(`Dialog closed with error: ${args.error}`);
      }
    });
  } catch (error) {
    console.error(error);
  }
}
