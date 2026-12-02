(() => {
  const counter = document.getElementById("seatCounter");
  if (counter) {
    let seats = 8;
    const render = () => {
      counter.textContent = String(seats).padStart(2, "0");
    };
    render();

    // Soft ambient demo: seats gently fluctuate like a waiting board
    const tick = () => {
      const delta = Math.random() > 0.55 ? -1 : 1;
      const next = Math.min(8, Math.max(3, seats + delta));
      if (next !== seats) {
        seats = next;
        counter.style.transform = "translateY(4px)";
        counter.style.opacity = "0.55";
        requestAnimationFrame(() => {
          render();
          counter.style.transition = "transform 280ms ease, opacity 280ms ease";
          counter.style.transform = "translateY(0)";
          counter.style.opacity = "1";
        });
      }
      window.setTimeout(tick, 2200 + Math.random() * 1800);
    };
    window.setTimeout(tick, 1600);
  }

  const reveals = document.querySelectorAll(".reveal");
  if ("IntersectionObserver" in window) {
    const io = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            entry.target.classList.add("is-in");
            io.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.16, rootMargin: "0px 0px -8% 0px" }
    );
    reveals.forEach((el) => io.observe(el));
  } else {
    reveals.forEach((el) => el.classList.add("is-in"));
  }
})();
