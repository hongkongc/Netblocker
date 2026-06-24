const params = new URLSearchParams(location.search);
const target = params.get("target");
const sirenEnabled = params.get("siren") !== "0";
const voiceEnabled = params.get("voice") !== "0";
const soundButton = document.getElementById("soundButton");
const targetText = document.getElementById("targetText");

if (target) {
  try {
    targetText.textContent = `已阻断访问：${decodeURIComponent(target)}`;
  } catch (error) {
    targetText.textContent = "当前浏览器故障模式已启用";
  }
}

let audioContext;
let sirenTimer;

function startSiren() {
  if (!sirenEnabled || sirenTimer) {
    return;
  }
  audioContext = audioContext || new AudioContext();
  let high = false;
  const playTone = () => {
    const osc = audioContext.createOscillator();
    const gain = audioContext.createGain();
    osc.type = "sawtooth";
    osc.frequency.value = high ? 1180 : 760;
    gain.gain.setValueAtTime(0.0001, audioContext.currentTime);
    gain.gain.exponentialRampToValueAtTime(0.16, audioContext.currentTime + 0.03);
    gain.gain.exponentialRampToValueAtTime(0.0001, audioContext.currentTime + 0.24);
    osc.connect(gain);
    gain.connect(audioContext.destination);
    osc.start();
    osc.stop(audioContext.currentTime + 0.26);
    high = !high;
  };
  playTone();
  sirenTimer = setInterval(playTone, 310);
}

function speakFault() {
  if (!voiceEnabled || !("speechSynthesis" in window)) {
    return;
  }
  const msg = new SpeechSynthesisUtterance("网络故障，网络故障");
  msg.lang = "zh-CN";
  msg.rate = 0.72;
  msg.pitch = 0.55;
  msg.volume = 1;
  speechSynthesis.cancel();
  speechSynthesis.speak(msg);
  setInterval(() => {
    const again = new SpeechSynthesisUtterance("网络故障，网络故障");
    again.lang = "zh-CN";
    again.rate = 0.72;
    again.pitch = 0.55;
    again.volume = 1;
    speechSynthesis.speak(again);
  }, 5600);
}

async function startAudio() {
  try {
    startSiren();
    if (audioContext && audioContext.state === "suspended") {
      await audioContext.resume();
    }
    speakFault();
    soundButton.hidden = true;
  } catch (error) {
    soundButton.hidden = false;
  }
}

soundButton.addEventListener("click", startAudio);
startAudio();
