(function (window, undefined) {
    "use strict";

    window.Asc.plugin.init = function (data) {
        // Called when plugin is loaded. `data` depends on initDataType in config.json.
        document.getElementById("insertBtn").addEventListener("click", function () {
            insertSampleText("Hello from my OnlyOffice plugin!");
        });
    };

    window.Asc.plugin.button = function (id) {
        // Called when a button declared in config.json is clicked.
        // id === -1 means the window close/cancel button.
        if (id === -1) {
            this.executeCommand("close", "");
        }
    };

    function insertSampleText(text) {
        Asc.scope.pluginText = text;
        Asc.plugin.callCommand(
            function () {
                var oDocument = Api.GetDocument();
                var oParagraph = Api.CreateParagraph();
                oParagraph.AddText(Asc.scope.pluginText);
                oDocument.InsertContent([oParagraph]);
            },
            false,  // isClose
            true    // isCalc
        );
    }
})(window, undefined);
