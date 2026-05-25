const socket = io();

socket.on(
  "progress",
  (data) => {

    document.getElementById(
      "progressBar"
    ).style.width =
      data.percent + "%";

    document.getElementById(
      "progressText"
    ).innerText =

      `Processed ${data.completed}/${data.total} (${data.percent}%)`;
  }
);