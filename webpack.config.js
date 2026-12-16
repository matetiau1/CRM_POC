/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require("webpack");

const urlDev = "https://localhost:3000/";
// adres hostingu (Azure Static Web Apps albo wlasna domena) - ze zmiennej srodowiskowej, ukosnik na koncu
const urlProd = (process.env.CRM_URL_PROD || "https://www.contoso.com/").replace(/\/?$/, "/");

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    devtool: dev ? "source-map" : false,
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: ["./src/taskpane/taskpane.ts", "./src/taskpane/taskpane.html"],
      commands: "./src/commands/commands.ts",
      dialog: ["./src/dialog/dialog.ts", "./src/dialog/dialog.html"],
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader"
          },
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      // rejestracja aplikacji Entra podawana przy buildzie - patrz authConfig.ts
      new webpack.DefinePlugin({
        "process.env.CRM_CLIENT_ID": JSON.stringify(process.env.CRM_CLIENT_ID || ""),
        "process.env.CRM_AUTHORITY": JSON.stringify(process.env.CRM_AUTHORITY || ""),
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          // rejestr organizacji (tylko adresy witryn) i konfiguracja hostingu
          { from: "tenants/*.json", to: "tenants/[name][ext]", noErrorOnMissing: true },
          { from: "staticwebapp.config.json", to: "[name][ext]", noErrorOnMissing: true },
          // Azure Static Web Apps wymaga index.html w katalogu wdrozenia
          { from: "public/index.html", to: "index.html" },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                // AppDomain jest bez ukosnika na koncu - podmieniamy tez sam origin
                return content
                  .toString()
                  .replace(new RegExp(urlDev, "g"), urlProd)
                  .replace(new RegExp(urlDev.slice(0, -1), "g"), urlProd.slice(0, -1));
              }
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      new HtmlWebpackPlugin({
        filename: "dialog.html",
        template: "./src/dialog/dialog.html",
        chunks: ["polyfill", "dialog"],
      }),
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};