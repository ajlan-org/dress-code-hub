const state = {
  products: [],
  categories: []
};

const message = document.querySelector("#admin-message");

async function api(path, options = {}) {
  const response = await fetch(path, {
    headers: { "Content-Type": "application/json", ...(options.headers || {}) },
    ...options
  });
  if (response.status === 401) {
    window.location.href = "/admin-login.html";
    return null;
  }
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Request failed");
  return data;
}

function setMessage(text) {
  message.textContent = text;
  setTimeout(() => {
    if (message.textContent === text) message.textContent = "";
  }, 3000);
}

async function boot() {
  const session = await api("/api/admin/session");
  if (!session) return;
  if (session.forcePasswordChange) {
    document.querySelector("#password-panel").hidden = false;
    document.querySelector("#dashboard").hidden = true;
    return;
  }
  document.querySelector("#password-panel").hidden = true;
  document.querySelector("#dashboard").hidden = false;
  await loadDashboard();
}

async function loadDashboard() {
  const [products, categories, homepage, inquiries] = await Promise.all([
    api("/api/products"),
    api("/api/categories"),
    api("/api/homepage"),
    api("/api/admin/inquiries")
  ]);
  state.products = products;
  state.categories = categories;
  renderCategories();
  renderProducts();
  renderInquiries(inquiries);
  document.querySelector("#categories").value = categories.join("\n");
  document.querySelector("#home-headline").value = homepage.headline || "";
  document.querySelector("#home-subheadline").value = homepage.subheadline || "";
  document.querySelector("#home-image").value = homepage.heroImage || "";
}

function renderCategories() {
  document.querySelector("#product-category").innerHTML = state.categories.map((category) => `<option>${category}</option>`).join("");
}

function renderProducts() {
  const list = document.querySelector("#product-list");
  list.innerHTML = state.products.length ? state.products.map((product) => `
    <div class="dashboard-item">
      <img src="${product.images?.[0] || "https://images.unsplash.com/photo-1516826957135-700dedea698c?auto=format&fit=crop&w=300&q=70"}" alt="${product.name}">
      <div>
        <h3>${product.name}</h3>
        <p>${product.category} | ${new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }).format(product.price)}</p>
      </div>
      <div class="inline-actions">
        <button class="btn btn-ghost" type="button" data-edit="${product.id}">Edit</button>
        <button class="btn btn-dark" type="button" data-delete="${product.id}">Delete</button>
      </div>
    </div>
  `).join("") : `<div class="empty-state">No products yet.</div>`;
}

function renderInquiries(inquiries) {
  document.querySelector("#inquiry-list").innerHTML = inquiries.length ? inquiries.map((inquiry) => `
    <article class="inquiry-item">
      <strong>${inquiry.name || "Customer"}</strong>
      <span>${inquiry.phone || "No phone"} | ${new Date(inquiry.createdAt).toLocaleString()}</span>
      <p>${inquiry.message || ""}</p>
    </article>
  `).join("") : `<div class="empty-state">No customer inquiries yet.</div>`;
}

function fileToDataUrl(file) {
  return new Promise((resolve) => {
    if (!file) return resolve("");
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.readAsDataURL(file);
  });
}

function clearProductForm() {
  document.querySelector("#product-form").reset();
  document.querySelector("#product-id").value = "";
}

document.querySelector("#password-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  await api("/api/admin/password", {
    method: "POST",
    body: JSON.stringify({
      currentPassword: document.querySelector("#current-password").value,
      newPassword: document.querySelector("#new-password").value
    })
  });
  setMessage("Password updated.");
  await boot();
});

document.querySelector("#logout").addEventListener("click", async () => {
  await api("/api/admin/logout", { method: "POST", body: "{}" });
  window.location.href = "/admin-login.html";
});

document.querySelector("#product-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const id = document.querySelector("#product-id").value;
  const imageData = await fileToDataUrl(document.querySelector("#product-image").files[0]);
  await api("/api/admin/products", {
    method: id ? "PUT" : "POST",
    body: JSON.stringify({
      id,
      imageData,
      name: document.querySelector("#product-name").value,
      category: document.querySelector("#product-category").value,
      price: document.querySelector("#product-price").value,
      badge: document.querySelector("#product-badge").value,
      sizes: document.querySelector("#product-sizes").value,
      description: document.querySelector("#product-desc").value
    })
  });
  clearProductForm();
  setMessage("Product saved.");
  await loadDashboard();
});

document.querySelector("#reset-product").addEventListener("click", clearProductForm);

document.querySelector("#product-list").addEventListener("click", async (event) => {
  const editId = event.target.dataset.edit;
  const deleteId = event.target.dataset.delete;
  if (editId) {
    const product = state.products.find((item) => item.id === editId);
    document.querySelector("#product-id").value = product.id;
    document.querySelector("#product-name").value = product.name;
    document.querySelector("#product-category").value = product.category;
    document.querySelector("#product-price").value = product.price;
    document.querySelector("#product-badge").value = product.badge || "";
    document.querySelector("#product-sizes").value = (product.sizes || []).join(",");
    document.querySelector("#product-desc").value = product.description;
  }
  if (deleteId) {
    await api("/api/admin/products", { method: "DELETE", body: JSON.stringify({ id: deleteId }) });
    setMessage("Product deleted.");
    await loadDashboard();
  }
});

document.querySelector("#category-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  await api("/api/admin/categories", {
    method: "POST",
    body: JSON.stringify({ categories: document.querySelector("#categories").value.split("\n") })
  });
  setMessage("Categories updated.");
  await loadDashboard();
});

document.querySelector("#homepage-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  await api("/api/admin/homepage", {
    method: "POST",
    body: JSON.stringify({
      headline: document.querySelector("#home-headline").value,
      subheadline: document.querySelector("#home-subheadline").value,
      heroImage: document.querySelector("#home-image").value
    })
  });
  setMessage("Homepage updated.");
});

boot().catch((error) => setMessage(error.message));
