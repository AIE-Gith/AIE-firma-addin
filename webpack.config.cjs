/*
 * Empaqueta el complemento en dist/ para publicarlo en GitHub Pages.
 * Basado en el webpack.config.js del ejemplo oficial de Microsoft
 * "Outlook-Event-SSO-NAA": Babel transpila el codigo y MSAL para que
 * funcione en versiones antiguas de Outlook clasico de Windows.
 *
 * Salida:
 *   dist/autorun.js    -> unico fichero con todo (lo carga Outlook)
 *   dist/autorun.html  -> carga office.js y autorun.js (Outlook web/Mac/nuevo)
 */
const path = require("path");
const CopyWebpackPlugin = require("copy-webpack-plugin");

module.exports = {
  entry: { autorun: "./src/autorun.js" },
  output: {
    path: path.resolve(__dirname, "dist"),
    filename: "[name].js",
    clean: true
  },
  // El envoltorio que genera webpack tambien en ES5 (sin flechas).
  target: ["web", "es5"],
  devtool: false,
  performance: { hints: false },
  module: {
    rules: [
      {
        test: /\.m?js$/,
        include: [path.resolve(__dirname, "node_modules/@azure"), path.resolve(__dirname, "src")],
        use: {
          loader: "babel-loader",
          options: {
            presets: [["@babel/preset-env", { targets: { browsers: ["since 2015"] } }]]
          }
        }
      }
    ]
  },
  plugins: [
    new CopyWebpackPlugin({
      patterns: [{ from: "src/autorun.html", to: "autorun.html" }]
    })
  ]
};
