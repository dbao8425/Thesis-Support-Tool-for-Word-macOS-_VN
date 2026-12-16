/* eslint-disable no-undef */
const fs = require("fs");
const path = require("path");
const webpack = require("webpack");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const urlDev = "https://localhost:3000/";

function readManifestVersion() {
    try {
        const xml = fs.readFileSync(path.join(__dirname, "manifest.xml"), "utf8");
        const m = xml.match(/<Version>([^<]+)<\/Version>/);
        return m ? m[1].trim() : "1.0.0.0";
    } catch (e) {
        return "1.0.0.0";
    }
}

function makeBuildId() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}-${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}`;
}

module.exports = async (env, options) => {
    const isDev = options.mode === "development";
    const manifestVersion = readManifestVersion();
    const buildId = makeBuildId();

    const config = {
        devtool: "source-map",
        entry: {
            taskpane: "./src/taskpane/taskpane.js",
            hsk: "./src/hsk/hsk.js"
        },
        output: {
            clean: true
        },
        resolve: {
            extensions: [".html", ".js"]
        },
        plugins: [
            new webpack.DefinePlugin({
                __ADDIN_BUILD_ID__: JSON.stringify(buildId),
                __ADDIN_VERSION__: JSON.stringify(manifestVersion)
            }),
            {
                apply(compiler) {
                    compiler.hooks.thisCompilation.tap("EmitVersionJsonPlugin", (compilation) => {
                        compilation.hooks.processAssets.tap(
                            { name: "EmitVersionJsonPlugin", stage: webpack.Compilation.PROCESS_ASSETS_STAGE_ADDITIONAL },
                            () => {
                                const payload = JSON.stringify({
                                    version: manifestVersion,
                                    buildId,
                                    builtAt: new Date().toISOString()
                                }, null, 2) + "\n";
                                compilation.emitAsset("version.json", new webpack.sources.RawSource(payload));
                            }
                        );
                    });
                }
            },
            new HtmlWebpackPlugin({
                filename: "taskpane.html",
                template: "./src/taskpane/taskpane.html",
                chunks: ["taskpane"]
            }),
            new HtmlWebpackPlugin({
                filename: "hsk.html",
                template: "./src/hsk/hsk.html",
                chunks: ["hsk"]
            }),
            new CopyWebpackPlugin({
                patterns: [
                    {
                        from: "assets/*",
                        to: "assets/[name][ext]"
                    },
                    {
                        from: "src/taskpane/taskpane.css",
                        to: "taskpane.css"
                    },
                    {
                        from: "src/hsk/hsk.css",
                        to: "hsk.css"
                    },
                    {
                        from: "src/update/update-dialog.html",
                        to: "update-dialog.html"
                    },
                    {
                        from: "manifest*.xml",
                        to: "[name]" + "[ext]"
                    }
                ]
            })
        ],
        devServer: {
            hot: true,
            headers: {
                "Access-Control-Allow-Origin": "*"
            },
            server: {
                type: "https",
                options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await devCerts.getHttpsServerOptions()
            },
            port: process.env.npm_package_config_dev_server_port || 3000
        }
    };

    return config;
};
