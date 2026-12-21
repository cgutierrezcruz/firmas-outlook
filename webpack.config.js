const path = require("path");

module.exports = {
    mode: "production",

    entry: "./src/autorun.js",

    output: {
        filename: "autorun.bundle.js",
        path: path.resolve(__dirname, "public"),
        clean: false
    },

    resolve: {
        extensions: [".js"]
    }
};
