const path = require("path");

module.exports = {
    mode: "production",

    entry: {
        autorun: "./src/autorun.js",
        taskpane: "./src/taskpane.js"
    },

    output: {
        filename: "[name].bundle.js",
        path: path.resolve(__dirname, "public"),
        clean: false
    },

    resolve: {
        extensions: [".js"]
    }
};
