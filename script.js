// script.js - Floating particles (same as before)
document.addEventListener("DOMContentLoaded", () => {
  const particlesContainer = document.getElementById('particles');
  const count = window.innerWidth < 768 ? 20 : 40;

  for (let i = 0; i < count; i++) {
    const p = document.createElement('div');
    p.classList.add('particle');
    const size = Math.random() * 6 + 2;
    const duration = Math.random() * 20 + 15;
    const delay = Math.random() * 10;
    const x = Math.random() * 100;

    p.style.width = `${size}px`;
    p.style.height = `${size}px`;
    p.style.left = `${x}vw`;
    p.style.animationDuration = `${duration}s`;
    p.style.animationDelay = `${delay}s`;
    particlesContainer.appendChild(p);
  }
});