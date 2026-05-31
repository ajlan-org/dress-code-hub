const form = document.querySelector("#login-form");
const message = document.querySelector("#auth-message");

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  message.textContent = "Checking credentials...";
  const response = await fetch("/api/admin/login", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      username: document.querySelector("#username").value.trim(),
      password: document.querySelector("#password").value
    })
  });

  if (!response.ok) {
    message.textContent = "Invalid username or password.";
    return;
  }

  window.location.href = "/admin";
});
