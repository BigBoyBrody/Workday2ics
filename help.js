// Click (or press Enter on) any screenshot in the help page to enlarge it.
// Click anywhere or press Esc to close.
const box = document.createElement("dialog");
box.className = "lightbox";
const big = document.createElement("img");
box.append(big);
document.body.append(box);
box.addEventListener("click", () => box.close());

for (const img of document.querySelectorAll(".guide img")) {
  img.tabIndex = 0;
  img.setAttribute("role", "button");
  img.title = "Click to enlarge";
  const open = () => { big.src = img.src; big.alt = img.alt; box.showModal(); };
  img.addEventListener("click", open);
  img.addEventListener("keydown", e => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); open(); }
  });
}