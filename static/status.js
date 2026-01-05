const container = document.querySelector(".status");
const messageEl = document.querySelector(".status-message");
const rotationEl = document.querySelector(".status-rotation");
const progressBar = document.querySelector(".progress-bar");
const jobId = container?.dataset.jobId;

const rotatingMessages = [
  "Analyzing the input",
  "Drafting slide titles",
  "Shaping bullet points",
  "Designing backgrounds",
  "Finalizing deck layout",
];

let rotationIndex = 0;
setInterval(() => {
  rotationIndex = (rotationIndex + 1) % rotatingMessages.length;
  rotationEl.textContent = rotatingMessages[rotationIndex];
}, 2200);

async function pollStatus() {
  if (!jobId) {
    return;
  }
  try {
    const response = await fetch(`/api/status/${jobId}`);
    const data = await response.json();
    if (data.message) {
      messageEl.textContent = data.message;
    }
    if (typeof data.progress === "number") {
      progressBar.style.width = `${data.progress}%`;
    }
    if (data.status === "done") {
      window.location.href = `/done/${jobId}`;
      return;
    }
    if (data.status === "error") {
      messageEl.textContent = data.message || "Generation failed.";
      rotationEl.textContent = "Please go back and try again.";
      return;
    }
  } catch (error) {
    messageEl.textContent = "Connection issue. Retrying...";
  }
  setTimeout(pollStatus, 1500);
}

pollStatus();
