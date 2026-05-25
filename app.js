process.removeAllListeners("warning");

console.warn = () => {};

const express = require("express");
const fileUpload = require("express-fileupload");
const fs = require("fs");
const path = require("path");
const csv = require("csv-parser");
const { createObjectCsvWriter } = require("csv-writer");
const ExcelJS = require("exceljs");

const ytdlp = require("yt-dlp-exec");

const http = require("http");

const socketIo = require("socket.io");

const pLimit =
  require("p-limit");
const app = express();

const server = http.createServer(app);

const io = socketIo(server);

const PORT = 3000;

// ========================================
// VIEW ENGINE
// ========================================

app.set("view engine", "ejs");

app.use(express.static("public"));

app.use(
  fileUpload({
    useTempFiles: true,
    tempFileDir: "/tmp/",
  })
);

// ========================================
// FOLDERS
// ========================================

const uploadsDir = path.join(
  __dirname,
  "uploads"
);

const processedDir = path.join(
  __dirname,
  "processed"
);

if (!fs.existsSync(uploadsDir)) {
  fs.mkdirSync(uploadsDir);
}

if (!fs.existsSync(processedDir)) {
  fs.mkdirSync(processedDir);
}

// ========================================
// FORMAT DURATION
// ========================================

function formatDuration(seconds) {

  seconds = parseInt(seconds);

  if (!seconds || isNaN(seconds)) {
    return "Not Available";
  }

  const hrs =
    Math.floor(seconds / 3600);

  const mins =
    Math.floor(
      (seconds % 3600) / 60
    );

  const secs =
    seconds % 60;

  return [

    hrs
      .toString()
      .padStart(2, "0"),

    mins
      .toString()
      .padStart(2, "0"),

    secs
      .toString()
      .padStart(2, "0"),

  ].join(":");
}

// ========================================
// HOME
// ========================================

app.get("/", (req, res) => {

  res.render("index");
});

// ========================================
// YOUTUBE PROCESS
// ========================================

app.post(
  "/youtube-process",
  async (req, res) => {

    try {

      if (
        !req.files ||
        !req.files.csvFile
      ) {

        return res.send(
          "No CSV uploaded"
        );
      }

      const file =
        req.files.csvFile;

      const uploadPath =
        path.join(
          uploadsDir,
          file.name
        );

      await file.mv(uploadPath);

      const rows = [];

      fs.createReadStream(uploadPath)

        .pipe(csv())

        .on("data", (row) => {

          const cleanedRow = {};

          Object.keys(row).forEach(
            (key) => {

              cleanedRow[
                key.trim()
              ] = row[key];
            }
          );

          rows.push(cleanedRow);
        })

        .on("end", async () => {

          const limit =
            pLimit(5);

          let completed = 0;

          const promises =
            rows.map((row) =>

              limit(async () => {

                const courseId =
                  row["Course ID"] || "";

                const youtubeLink =
                  row[
                    "YouTube link"
                  ] || "";

                let title =
                  "Not Available";

                let channel =
                  "Not Available";

                let views =
                  "Not Available";

                let duration =
                  "Not Available";

                let thumbnail =
                  "";

                try {

                  const data =
                    await ytdlp(
                      youtubeLink,
                      {
                        dumpSingleJson: true,
                        skipDownload: true,
                        noWarnings: true,
                      }
                    );

                  title =
                    data.title ||
                    "Not Available";

                  channel =
                    data.channel ||
                    "Not Available";

                  views =
                    data.view_count ||
                    0;

                  duration =
                    formatDuration(
                      data.duration
                    );

                  thumbnail =
                    data.thumbnail ||
                    "";

                } catch (error) {

                  console.log(
                    "Error:",
                    youtubeLink
                  );
                }

                completed++;

                io.emit(
                  "progress",
                  {
                    completed,
                    total:
                      rows.length,
                    percent:
                      Math.round(
                        (
                          completed /
                          rows.length
                        ) * 100
                      ),
                  }
                );

                return {

                  "Course ID":
                    courseId,

                  "YouTube link":
                    youtubeLink,

                  Title:
                    title,

                  Channel:
                    channel,

                  Views:
                    views,

                  Duration:
                    duration,

                  Thumbnail:
                    thumbnail,
                };
              })
            );

          const results =
            await Promise.all(
              promises
            );

          // ====================================
          // COURSE ANALYTICS
          // ====================================

          const analytics = {};

          results.forEach((item) => {

            const course =
              item["Course ID"];

            if (!analytics[course]) {

              analytics[course] = {

                videos: 0,

                views: 0,
              };
            }

            analytics[
              course
            ].videos += 1;

            analytics[
              course
            ].views += parseInt(
              item.Views || 0
            );
          });

          // ====================================
          // CSV EXPORT
          // ====================================

          const csvWriter =
            createObjectCsvWriter({

              path: path.join(
                processedDir,
                "youtube_data.csv"
              ),

              header: [

                {
                  id:
                    "Course ID",

                  title:
                    "Course ID",
                },

                {
                  id:
                    "YouTube link",

                  title:
                    "YouTube link",
                },

                {
                  id: "Title",
                  title:
                    "Title",
                },

                {
                  id: "Channel",
                  title:
                    "Channel",
                },

                {
                  id: "Views",
                  title:
                    "Views",
                },

                {
                  id:
                    "Duration",

                  title:
                    "Duration",
                },
              ],
            });

          await csvWriter.writeRecords(
            results
          );

          // ====================================
          // EXCEL EXPORT
          // ====================================

          const workbook =
            new ExcelJS.Workbook();

          const sheet =
            workbook.addWorksheet(
              "YouTube Analytics"
            );

          sheet.columns = [

            {
              header:
                "Course ID",

              key:
                "Course ID",

              width: 20,
            },

            {
              header:
                "Title",

              key: "Title",

              width: 50,
            },

            {
              header:
                "Views",

              key: "Views",

              width: 15,
            },

            {
              header:
                "Duration",

              key:
                "Duration",

              width: 15,
            },
          ];

          results.forEach((row) => {
            sheet.addRow(row);
          });

          await workbook.xlsx.writeFile(
            path.join(
              processedDir,
              "youtube_data.xlsx"
            )
          );

          // ====================================
          // RENDER
          // ====================================

          res.render(
            "dashboard",
            {

              title:
                "Professional Dashboard",

              data:
                results,

              analytics:
                analytics,
            }
          );
        });

    } catch (error) {

      console.log(error);

      res.send(
        "Processing Error"
      );
    }
  }
);

// ========================================
// DOWNLOAD CSV
// ========================================

app.get(
  "/download-csv",
  (req, res) => {

    res.download(
      path.join(
        processedDir,
        "youtube_data.csv"
      )
    );
  }
);

// ========================================
// DOWNLOAD EXCEL
// ========================================

app.get(
  "/download-excel",
  (req, res) => {

    res.download(
      path.join(
        processedDir,
        "youtube_data.xlsx"
      )
    );
  }
);

// ========================================
// SOCKET
// ========================================

io.on(
  "connection",
  () => {

    console.log(
      "User Connected"
    );
  }
);

// ========================================
// SERVER
// ========================================

server.listen(PORT, () => {

  console.log(
    `Server running on http://localhost:${PORT}`
  );
});