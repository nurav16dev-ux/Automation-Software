const button = document.getElementById("messageButton");
const message = document.getElementById("message");

button.addEventListener("click", () => {
  message.textContent = "Your HTML project is working!";
});
