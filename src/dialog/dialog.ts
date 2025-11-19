/* global Office */

Office.onReady(() => {
  // Listen for messages FROM the parent task pane
  Office.context.ui.addHandlerAsync(
    Office.EventType.DialogParentMessageReceived,
    (arg) => {
      console.log("Message received from parent:", arg.message);
      
      if (arg.message === "ready") {
        console.log("Parent is ready!");
      }
    }
  );

  // Send a message TO the parent task pane when button is clicked
  document.getElementById("send-message").onclick = () => {
    Office.context.ui.messageParent("ready");
  };

  document.getElementById("close-dialog").onclick = () => {
    Office.context.ui.messageParent(JSON.stringify({ action: "close" }));
  };
});
