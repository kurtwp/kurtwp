<p align="center">
  <a href="https://pasewaldt.com"><img src="assets/banner.svg" alt="Welcome to my home lab. A server rack with a UniFi gateway, UniFi switch, Synology NAS, two k3s nodes and an Ubuntu mini PC." width="100%"></a>
</p>

<p align="center">
  <a href="https://pasewaldt.com"><img src="https://img.shields.io/badge/take_the_tour-pasewaldt.com-E3B341?style=for-the-badge" alt="Take the tour at pasewaldt.com"></a>
  <a href="https://github.com/kurtwp/homelab/tree/main/docs"><img src="https://img.shields.io/badge/free_library-PDFs-3FB950?style=for-the-badge" alt="Free library of PDFs"></a>
  <a href="https://github.com/kurtwp/homelab/blob/main/certs/CCNA.md"><img src="https://img.shields.io/badge/Cisco-CCNA-1F4E79?style=for-the-badge" alt="Cisco CCNA"></a>
  <a href="https://github.com/kurtwp/homelab/blob/main/certs/JNCIA.md"><img src="https://img.shields.io/badge/Juniper-JNCIA-1F4E79?style=for-the-badge" alt="Juniper JNCIA"></a>
</p>

## 📺 New on the channel

<table>
  <tr>
    <td width="50%" valign="top"><a href="https://youtu.be/Jej3GBkAPfc"><img src="assets/videos/start-a-home-lab.jpg" alt="Watch on YouTube: Start a Home Lab. No rack. No problem."></a><br><b><a href="https://youtu.be/Jej3GBkAPfc">Start a Home Lab: No Rack, No Expensive Hardware, No Problem</a></b><br>A four-minute tour of this lab and three easy steps to start yours. <a href="https://github.com/kurtwp/homelab/tree/main/projects/start-a-home-lab">Gear list and links</a></td>
    <td width="50%" valign="top"><a href="https://youtu.be/qT7Fc8RAW0M"><img src="assets/videos/website-makeover.jpg" alt="Watch on YouTube: I Gave My Website an AI Makeover. The old page turns into the new one."></a><br><b><a href="https://youtu.be/qT7Fc8RAW0M">I Gave My Website an AI Makeover (No Coding by Me)</a></b><br>How this page and pasewaldt.com stopped reading like a resume, in plain English. <a href="https://github.com/kurtwp/claude-videos/tree/main/website-makeover">Prompts and before-and-after</a></td>
  </tr>
</table>

<p align="center"><a href="https://github.com/kurtwp/claude-videos"><img src="https://img.shields.io/badge/prompts%20%26%20files-Claude%20videos-D97757?style=for-the-badge" alt="Prompts and files for my Claude videos"></a> <a href="https://www.youtube.com/@kurtpasewaldt?sub_confirmation=1"><img src="https://img.shields.io/badge/subscribe-YouTube-E62117?style=for-the-badge&logo=youtube&logoColor=white" alt="Subscribe on YouTube"></a></p>

## 🖥️ What's running

Every tile is something you can open and use today.

<table>
  <tr>
    <td width="50%" valign="top">🟢 <b><a href="https://github.com/kurtwp/HomeLabManager">Home Lab Manager</a></b><br>Tracks every device and IP in your lab, and alerts you when one goes down.</td>
    <td width="50%" valign="top">🟢 <b><a href="https://github.com/kurtwp/homelab#start-here">Lab write-ups</a></b><br>Backups, my home network and a k3s cluster, step by step.</td>
  </tr>
  <tr>
    <td valign="top">🟢 <b><a href="https://github.com/kurtwp/homelab/tree/main/docs">Free library</a></b><br>Networking, Linux and security PDFs, sorted by topic.</td>
    <td valign="top">🟢 <b><a href="https://pasewaldt.com/template-generator-2d">1:1 Print Designer</a></b><br>Design templates in your browser and print them at true size.</td>
  </tr>
  <tr>
    <td valign="top">🟢 <b><a href="https://github.com/kurtwp/CutList-Web">Wood Cut Optimizer</a></b><br>Plan your cuts and waste less wood.</td>
    <td valign="top">🟢 <b><a href="https://github.com/kurtwp/markdown">Markdown Editor</a></b><br>Write lab notes with a live preview.</td>
  </tr>
  <tr>
    <td valign="top">🟢 <b>Network scripts</b><br>Everyday helpers in <a href="https://github.com/kurtwp/Python">Python</a>, <a href="https://github.com/kurtwp/Bash">Bash</a> and <a href="https://github.com/kurtwp/Perl">Perl</a>.</td>
    <td valign="top">🟢 <b><a href="https://github.com/kurtwp/homelab/blob/main/certs/CCNA.md">Cert study notes</a></b><br>How I passed the <a href="https://github.com/kurtwp/homelab/blob/main/certs/CCNA.md">CCNA</a> and the <a href="https://github.com/kurtwp/homelab/blob/main/certs/JNCIA.md">JNCIA</a>.</td>
  </tr>
</table>

## 🔌 How it's wired

The full story, with more diagrams, is in [the evolution of my home network](https://github.com/kurtwp/homelab/tree/main/projects/homeNetwork).

<p align="center">
  <img src="assets/network.svg" alt="Network diagram: Internet to UniFi gateway to UniFi switch, which connects the Synology NAS, k3s cluster, Ubuntu server and Wireshark capture station." width="100%">
</p>

## 🧰 The hardware

| Box | What it is | Job | Read how |
|---|---|---|---|
| Network | Ubiquiti UniFi | Routing, Wi-Fi, VLANs | [UniFi help](https://github.com/kurtwp/homelab/blob/main/docs/ubiquiti/communityResources.md) |
| Storage | Synology NAS | Files and backups | [Backup guide](https://github.com/kurtwp/homelab/tree/main/projects/ubuntu_synology_rsync) |
| Cluster | Mini PCs | k3s Kubernetes | [Cluster guide](https://github.com/kurtwp/homelab/tree/main/projects/kubernetes) |
| Server | Ubuntu | Home Lab Manager, scripts | [The app](https://github.com/kurtwp/HomeLabManager) |

## 📓 From the lab notebook

- `[guide]` [Move NAS data safely while you rebuild](https://github.com/kurtwp/homelab/tree/main/projects/nas)
- `[fix]` [Put WMIC back on Windows 11](https://github.com/kurtwp/homelab/tree/main/projects/wmicError)
- `[tool]` [Search many packet captures at once](https://github.com/kurtwp/homelab/tree/main/projects/Wireshark/pcapSearch)
- `[ai]` [Run AI models at home with Ollama](https://github.com/kurtwp/homelab/tree/main/projects/Ollama)

---

<p align="center">Network engineer, VoIP and data · Cisco CCNA · Juniper JNCIA · <a href="https://github.com/kurtwp/homelab/blob/main/resume/KurtPasewaldtResume.pdf">My resume</a> · More at <a href="https://pasewaldt.com">pasewaldt.com</a></p>
