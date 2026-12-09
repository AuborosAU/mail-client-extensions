const devCerts = require("office-addin-dev-certs");
const { CleanWebpackPlugin } = require("clean-webpack-plugin");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const ExtractTextPlugin = require('extract-text-webpack-plugin');
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require('webpack');

module.exports = async (env, options)  => {
  const dev = options.mode === "development";
  let domain = "localhost:3000";
  if (env && env.DOMAIN) {
    // Optional: fixes the host (and path) of the add-in in the build. Without it
    // the add-in reads its own URL at runtime.
    domain = env.DOMAIN;
  }
  // Path (from the root of the domain) where the static files are served from.
  // When set, taskpane.html gets a <base href> so that its scripts and assets
  // load from there even if the page itself is served from another path.
  const staticPath = env && env.STATIC_PATH ? env.STATIC_PATH.replace(/\/+$/, "") + "/" : "";
  const config = {
    devtool: "source-map",
    output: {
      // the file name changes with the content: a cached page can never run
      // a script of another release
      filename: "[name].[contenthash].js"
    },
    entry: {
      vendor: [
        'react',
        'react-dom',
        'core-js',
        'office-ui-fabric-react'
    ],
    taskpane: [
        'react-hot-loader/patch',
        './src/taskpane/index.tsx',
        // bundled (and hashed) with the script instead of copied as is
        './src/taskpane/taskpane.css',
    ],
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"]
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          use: [
              'react-hot-loader/webpack',
              'ts-loader'
          ],
          exclude: /node_modules/
        },
        {
          test: /\.css$/,
          use: ['style-loader', 'css-loader']
        },
        {
          test: /\.(png|jpe?g|gif|svg|woff|woff2|ttf|eot|ico)$/,
          use: {
              loader: 'file-loader',
              query: {
                  name: 'assets/[name].[ext]'
                }
              }  
            }   
          ]
    },    
    plugins: [
      new CleanWebpackPlugin(),
      new CopyWebpackPlugin(
        {
          patterns: [
            {
              from: './assets',
              to: 'assets',
              globOptions: {
                ignore: ['*.scss'],
              }
            },
            {
              to: "manifest.xml",
              from: "./manifest.xml",
              transform(content) {
                return content
                  .toString()
                  .replace(/localhost:3000/g, domain);
              },
            },
          ]
        }
      ),
      new webpack.DefinePlugin({
        // empty: the add-in reads its own URL at runtime (see api.js)
        __DOMAIN__: JSON.stringify(env && env.DOMAIN ? domain : "")
      }),
      new ExtractTextPlugin('[name].[hash].css'),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
          template: './src/taskpane/taskpane.html',
          staticPath: staticPath,
          chunks: ['taskpane', 'vendor', 'polyfills']
      }),
      new HtmlWebpackPlugin({
        filename: "dialog.html",
        template: "./src/taskpane/components/Login/dialog.html",
        // the dialog only redirects: it needs none of the bundles
        inject: false
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"]
      })
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*"
      },      
      https: (options.https !== undefined) ? options.https : await devCerts.getHttpsServerOptions(),
      port: process.env.npm_package_config_dev_server_port || 3000
    }
  };

  return config;
};
