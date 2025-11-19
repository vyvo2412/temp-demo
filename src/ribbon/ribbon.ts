const showTaskpane = async (event: Office.AddinCommands.Event) => {
  try {
    let data: Office.RibbonUpdaterData = {
      tabs: [
        {
          id: "customTab",
          groups: [
            {
              id: "customGroup",
              controls: [
                {
                  id: "customButton",
                  enabled: false,
                },
              ],
            },
          ],
        },
      ],
    };

    await Office.ribbon.requestUpdate(data);

    
    data =  {
      tabs: [
        {
          id: "customTab",
          groups: [
            {
              id: "customGroup",
              controls: [
                {
                  id: "customButton",
                  enabled: true,
                },
              ],
            },
          ],
        },
      ],
    };

    await Office.ribbon.requestUpdate(data);
  } catch (error) {
    console.error("Error showing task pane:", error);
    event.completed();
  }
};