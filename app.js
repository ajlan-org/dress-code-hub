const WHATSAPP_URL = "https://wa.me/918304975231?text=Hi%20Dress%20Code%20Hub,%20I%20am%20interested%20in%20your%20outfits.";
const INSTAGRAM_URL = "https://www.instagram.com/dress_code_hub_/";

const imageBank = [
  "https://images.unsplash.com/photo-1516826957135-700dedea698c?auto=format&fit=crop&w=900&q=82",
  "https://images.unsplash.com/photo-1506629905607-2f827e2669aa?auto=format&fit=crop&w=900&q=82",
  "https://images.unsplash.com/photo-1515886657613-9f3515b0c78f?auto=format&fit=crop&w=900&q=82",
  "https://images.unsplash.com/photo-1496747611176-843222e1e57c?auto=format&fit=crop&w=900&q=82",
  "https://images.unsplash.com/photo-1507680434567-5739c80be1ac?auto=format&fit=crop&w=900&q=82",
  "https://images.unsplash.com/photo-1529139574466-a303027c1d8b?auto=format&fit=crop&w=900&q=82"
];

const seedProducts = [
  {
    id: "royal-wedding-sherwani",
    name: "Royal Wedding Sherwani Set",
    category: "Wedding Outfits",
    price: 2499,
    badge: "Best Seller",
    description: "A polished wedding-ready set with a premium finish, styled for nikah, reception, and family functions.",
    sizes: ["S", "M", "L", "XL"],
    images: [imageBank[0], imageBank[1], imageBank[2]]
  },
  {
    id: "gold-trim-kurta",
    name: "Gold Trim Kurta Combo",
    category: "Wedding Outfits",
    price: 1499,
    badge: "Wedding Pick",
    description: "Lightweight festive kurta styling with gold detailing for a clean, confident occasion look.",
    sizes: ["S", "M", "L", "XL", "XXL"],
    images: [imageBank[1], imageBank[3], imageBank[0]]
  },
  {
    id: "brotherhood-matching-set",
    name: "Brotherhood Matching Set",
    category: "Matching Outfits",
    price: 1199,
    badge: "Group Look",
    description: "Coordinated sets for friends, cousins, and brothers who want the same event look without a big spend.",
    sizes: ["S", "M", "L", "XL"],
    images: [imageBank[2], imageBank[4], imageBank[1]]
  },
  {
    id: "black-gold-party-shirt",
    name: "Black Gold Party Shirt",
    category: "Occasion Wear",
    price: 899,
    badge: "New Drop",
    description: "A sharp shirt for birthdays, parties, college celebrations, and night-out styling.",
    sizes: ["S", "M", "L", "XL"],
    images: [imageBank[3], imageBank[5], imageBank[2]]
  },
  {
    id: "minimal-white-coord",
    name: "Minimal White Co-ord",
    category: "Matching Outfits",
    price: 1299,
    badge: "Trending",
    description: "Fresh matching outfit energy with a clean silhouette, made for reels, photos, and group entries.",
    sizes: ["S", "M", "L", "XL"],
    images: [imageBank[4], imageBank[0], imageBank[3]]
  },
  {
    id: "occasion-blazer-look",
    name: "Occasion Blazer Look",
    category: "Wedding Outfits",
    price: 2999,
    badge: "Premium",
    description: "A complete dress-up option for reception nights, engagement functions, and standout entrances.",
    sizes: ["M", "L", "XL"],
    images: [imageBank[5], imageBank[1], imageBank[4]]
  }
];

let categories = ["All", "Wedding Outfits", "Matching Outfits", "Occasion Wear"];
let homepageContent = {
  headline: "Affordable Fashion for Every Occasion",
  subheadline: "Wedding outfits, matching sets, and trendy occasion wear for young men who want premium style without premium pricing.",
  heroImage: "https://images.unsplash.com/photo-1516826957135-700dedea698c?auto=format&fit=crop&w=1800&q=82"
};
const app = document.querySelector("#app");
const header = document.querySelector(".site-header");
const menuToggle = document.querySelector(".menu-toggle");

async function hydrateStorefront() {
  try {
    const [serverProducts, serverCategories, serverHomepage] = await Promise.all([
      fetch("/api/products").then((response) => response.ok ? response.json() : []),
      fetch("/api/categories").then((response) => response.ok ? response.json() : []),
      fetch("/api/homepage").then((response) => response.ok ? response.json() : null)
    ]);
    if (serverProducts.length) saveProducts(serverProducts);
    if (serverCategories.length) categories = ["All", ...serverCategories];
    if (serverHomepage) homepageContent = serverHomepage;
  } catch {
    categories = ["All", "Wedding Outfits", "Matching Outfits", "Occasion Wear"];
  }
}

function getProducts() {
  const saved = localStorage.getItem("dressCodeHubProducts");
  const products = saved ? JSON.parse(saved) : seedProducts;
  return products.map((product) => ({
    ...product,
    category: product.category === "Casual Fashion" ? "Occasion Wear" : product.category
  }));
}

function saveProducts(products) {
  localStorage.setItem("dressCodeHubProducts", JSON.stringify(products));
}

function formatPrice(price) {
  return new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    maximumFractionDigits: 0
  }).format(price);
}

function waLink() {
  return WHATSAPP_URL;
}

function productCard(product) {
  return `
    <article class="product-card" data-product-card data-category="${product.category}">
      <a href="#product/${product.id}" aria-label="View ${product.name}">
        <figure><img src="${product.images[0]}" alt="${product.name}" loading="lazy"></figure>
      </a>
      <div class="product-card-body">
        <div class="meta-row">
          <span class="tag">${product.badge}</span>
          <span class="price">${formatPrice(product.price)}</span>
        </div>
        <h3>${product.name}</h3>
        <p>${product.category}</p>
        <div class="inline-actions">
          <a class="btn btn-dark" href="#product/${product.id}">View</a>
          <a class="btn btn-wa" href="${waLink()}" target="_blank" rel="noopener">Order Now on WhatsApp</a>
        </div>
      </div>
    </article>
  `;
}

function renderHome() {
  const products = getProducts();
  const wedding = products.filter((item) => item.category === "Wedding Outfits").slice(0, 3);
  const matching = products.filter((item) => item.category === "Matching Outfits").slice(0, 3);

  app.innerHTML = `
    <section class="hero">
      <style>.hero{background:linear-gradient(180deg, rgba(8, 8, 8, 0.16), rgba(8, 8, 8, 0.78)),url("${homepageContent.heroImage}") center 18% / cover;}</style>
      <div class="hero-content">
        <div class="hero-copy">
          <p class="eyebrow">Dress Code Hub | Pandikkad</p>
          <h1>${homepageContent.headline}</h1>
          <p>${homepageContent.subheadline}</p>
          <div class="hero-actions">
            <a class="btn btn-primary" href="#shop">Shop Latest Collection</a>
            <a class="btn btn-wa" href="${waLink()}" target="_blank" rel="noopener">View Wedding Collection</a>
          </div>
        </div>
        <div class="hero-stats" aria-label="Brand highlights">
          <div><strong>₹899+</strong><span>Starter looks</span></div>
          <div><strong>24h</strong><span>WhatsApp support</span></div>
          <div><strong>Kerala</strong><span>Pandikkad focus</span></div>
        </div>
      </div>
    </section>

    <section class="section">
      <div class="section-inner">
        <div class="section-head">
          <p class="eyebrow">Featured Wedding Outfits</p>
          <h2>Sharp looks for every function</h2>
          <p>Reception, nikah, engagement, or friends' wedding entry. Pick your look and order directly on WhatsApp.</p>
        </div>
        <div class="product-grid">${wedding.map(productCard).join("")}</div>
      </div>
    </section>

    <section class="section band-dark">
      <div class="section-inner split-feature">
        <div class="feature-media" role="img" aria-label="Young men's occasion fashion"></div>
        <div class="feature-copy">
          <p class="eyebrow">Featured Matching Outfits</p>
          <h2>Group looks that hit clean</h2>
          <p>Matching outfits for friends, brothers, cousins, and squads who want coordinated style for photos, reels, and special days.</p>
          <div class="product-grid">${matching.map(productCard).join("")}</div>
        </div>
      </div>
    </section>

    <section class="section">
      <div class="section-inner">
        <div class="section-head">
          <p class="eyebrow">Social Proof</p>
          <h2>Trusted by local style hunters</h2>
        </div>
        <div class="testimonial-grid">
          ${[
            ["Perfect wedding look", "Got a full outfit in my budget. The fit suggestions on WhatsApp were very helpful.", "Fasil, Pandikkad"],
            ["Matching set looked premium", "Our friends' group ordered matching outfits and the photos came out clean.", "Nihal, Manjeri"],
            ["Affordable and fast", "Good collection for college functions and family events. Easy WhatsApp ordering.", "Razin, Melattur"]
          ].map(([title, quote, name]) => `
            <article class="testimonial">
              <div class="stars">★★★★★</div>
              <h3>${title}</h3>
              <p>${quote}</p>
              <p><strong>${name}</strong></p>
            </article>
          `).join("")}
        </div>
      </div>
    </section>

    <section class="section">
      <div class="section-inner">
        <div class="section-head">
          <p class="eyebrow">Instagram Feed</p>
          <h2>Latest drops and outfit reels</h2>
          <p>Follow Dress Code Hub on Instagram for new arrivals, real customer looks, and quick styling ideas.</p>
        </div>
        <div class="instagram-grid">
          ${imageBank.slice(0, 4).map((img, index) => `
            <a class="instagram-tile" href="${INSTAGRAM_URL}" target="_blank" rel="noopener">
              <img src="${img}" alt="Dress Code Hub Instagram outfit ${index + 1}" loading="lazy">
              <span>@dress_code_hub_</span>
            </a>
          `).join("")}
        </div>
      </div>
    </section>

    <section class="section band-dark">
      <div class="section-inner section-head">
        <p class="eyebrow">Order Direct</p>
        <h2>Affordable Style Starts Here</h2>
        <p>Send your size, event date, and preferred look. Dress Code Hub will help you choose the right outfit on WhatsApp.</p>
        <div class="inline-actions">
          <a class="btn btn-primary" href="${waLink()}" target="_blank" rel="noopener">Order Now on WhatsApp</a>
          <a class="btn btn-ghost" href="#shop">Shop Latest Collection</a>
        </div>
      </div>
    </section>
  `;
}

function renderShop() {
  const products = getProducts();
  app.innerHTML = `
    <section class="section">
      <div class="section-inner">
        <div class="section-head">
          <p class="eyebrow">Shop</p>
          <h1>Latest collection</h1>
          <p>Search by style, filter by category, and order your favorite look directly on WhatsApp.</p>
        </div>
        <div class="filter-bar">
          <input class="search-box" id="shop-search" type="search" placeholder="Search wedding, matching, shirt..." aria-label="Search products">
          <select class="select-box" id="sort-products" aria-label="Sort products">
            <option value="featured">Featured</option>
            <option value="low">Price: low to high</option>
            <option value="high">Price: high to low</option>
          </select>
          <div class="category-pills" id="category-pills">
            ${categories.map((category) => `<button class="pill ${category === "All" ? "is-active" : ""}" type="button" data-category="${category}">${category}</button>`).join("")}
          </div>
        </div>
        <div class="product-grid" id="shop-grid">${products.map(productCard).join("")}</div>
      </div>
    </section>
  `;
  bindShopFilters(products);
}

function bindShopFilters(products) {
  const search = document.querySelector("#shop-search");
  const sort = document.querySelector("#sort-products");
  const pills = document.querySelectorAll(".pill");
  const grid = document.querySelector("#shop-grid");
  let activeCategory = "All";

  function applyFilters() {
    const query = search.value.trim().toLowerCase();
    let filtered = products.filter((product) => {
      const matchesCategory = activeCategory === "All" || product.category === activeCategory;
      const searchable = `${product.name} ${product.category} ${product.description}`.toLowerCase();
      return matchesCategory && searchable.includes(query);
    });

    if (sort.value === "low") filtered = filtered.sort((a, b) => a.price - b.price);
    if (sort.value === "high") filtered = filtered.sort((a, b) => b.price - a.price);

    grid.innerHTML = filtered.length ? filtered.map(productCard).join("") : `<div class="empty-state">No outfits matched your search.</div>`;
  }

  search.addEventListener("input", applyFilters);
  sort.addEventListener("change", applyFilters);
  pills.forEach((pill) => {
    pill.addEventListener("click", () => {
      pills.forEach((item) => item.classList.remove("is-active"));
      pill.classList.add("is-active");
      activeCategory = pill.dataset.category;
      applyFilters();
    });
  });
}

function renderProduct(productId) {
  const products = getProducts();
  const product = products.find((item) => item.id === productId) || products[0];
  const related = products.filter((item) => item.category === product.category && item.id !== product.id).slice(0, 3);
  app.innerHTML = `
    <section class="section">
      <div class="section-inner">
        <div class="product-detail">
          <div class="gallery">
            <div class="gallery-main"><img id="main-product-image" src="${product.images[0]}" alt="${product.name}"></div>
            <div class="gallery-thumbs">
              ${product.images.map((img, index) => `
                <button type="button" class="${index === 0 ? "is-active" : ""}" data-image="${img}" aria-label="View image ${index + 1}">
                  <img src="${img}" alt="${product.name} view ${index + 1}" loading="lazy">
                </button>
              `).join("")}
            </div>
          </div>
          <article class="product-info-panel">
            <span class="tag">${product.category}</span>
            <h1>${product.name}</h1>
            <p>${product.description}</p>
            <div class="price">${formatPrice(product.price)}</div>
            <div>
              <p class="eyebrow">Choose Size</p>
              <div class="size-options">
                ${product.sizes.map((size, index) => `<button class="${index === 1 ? "is-active" : ""}" type="button">${size}</button>`).join("")}
              </div>
            </div>
            <div class="inline-actions">
              <a class="btn btn-wa" id="product-wa" href="${waLink()}" target="_blank" rel="noopener">Order Now on WhatsApp</a>
              <a class="btn btn-ghost" href="#shop">Back to Shop</a>
            </div>
          </article>
        </div>
        <div class="section-head" style="margin-top: 52px">
          <p class="eyebrow">Related Products</p>
          <h2>Complete the look</h2>
        </div>
        <div class="related-grid product-grid">${related.map(productCard).join("")}</div>
      </div>
    </section>
  `;
  bindProduct(product);
}

function bindProduct(product) {
  const mainImage = document.querySelector("#main-product-image");
  document.querySelectorAll(".gallery-thumbs button").forEach((button) => {
    button.addEventListener("click", () => {
      document.querySelectorAll(".gallery-thumbs button").forEach((item) => item.classList.remove("is-active"));
      button.classList.add("is-active");
      mainImage.src = button.dataset.image;
    });
  });

  document.querySelectorAll(".size-options button").forEach((button) => {
    button.addEventListener("click", () => {
      document.querySelectorAll(".size-options button").forEach((item) => item.classList.remove("is-active"));
      button.classList.add("is-active");
    });
  });
}

function renderAbout() {
  app.innerHTML = `
    <section class="section">
      <div class="section-inner split-feature">
        <div class="feature-media" role="img" aria-label="Dress Code Hub fashion styling"></div>
        <div class="section-head">
          <p class="eyebrow">About Dress Code Hub</p>
          <h1>Affordable style, made local</h1>
          <p>Dress Code Hub was built for young men in Pandikkad and nearby Kerala areas who want modern fashion for weddings, matching group moments, and special occasions without overspending.</p>
          <p>Our mission is simple: bring trendy styles, reliable quality, and easy WhatsApp ordering together so every customer can get a confident outfit quickly.</p>
          <div class="inline-actions">
            <a class="btn btn-primary" href="#shop">Shop Latest Collection</a>
            <a class="btn btn-wa" href="${waLink()}" target="_blank" rel="noopener">Get Your Perfect Matching Outfit</a>
          </div>
        </div>
      </div>
    </section>
  `;
}

function renderContact() {
  app.innerHTML = `
    <section class="section">
      <div class="section-inner">
        <div class="section-head">
          <p class="eyebrow">Contact</p>
          <h1>Let's build your look</h1>
          <p>Message Dress Code Hub for size guidance, availability, matching outfit planning, and order updates.</p>
        </div>
        <div class="contact-layout">
          <div class="contact-card">
            <h2>Direct contacts</h2>
            <p>Pandikkad and nearby areas, Kerala, India</p>
            <div class="inline-actions" style="margin-top: 18px">
              <a class="btn btn-wa" href="${waLink()}" target="_blank" rel="noopener">Order Now on WhatsApp</a>
              <a class="btn btn-ghost" href="${INSTAGRAM_URL}" target="_blank" rel="noopener">Instagram</a>
            </div>
          </div>
          <form class="contact-card contact-form" id="contact-form">
            <h2>Customer inquiry</h2>
            <div class="form-field">
              <label for="name">Name</label>
              <input id="name" name="name" required placeholder="Your name">
            </div>
            <div class="form-field">
              <label for="phone">WhatsApp number</label>
              <input id="phone" name="phone" required placeholder="+91">
            </div>
            <div class="form-field">
              <label for="message">Message</label>
              <textarea id="message" name="message" required placeholder="Tell us your occasion, budget, and size"></textarea>
            </div>
            <button class="btn btn-dark" type="submit">Send Inquiry</button>
          </form>
        </div>
      </div>
    </section>
  `;
  document.querySelector("#contact-form").addEventListener("submit", (event) => {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    fetch("/api/inquiries", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        name: data.get("name"),
        phone: data.get("phone"),
        message: data.get("message")
      })
    }).catch(() => {});
    window.open(waLink(), "_blank", "noopener");
    showToast("Inquiry prepared in WhatsApp.");
    event.currentTarget.reset();
  });
}

function renderDashboard() {
  window.location.href = "/admin";
}

function showToast(message) {
  document.querySelector(".toast")?.remove();
  const toast = document.createElement("div");
  toast.className = "toast";
  toast.textContent = message;
  document.body.appendChild(toast);
  setTimeout(() => toast.remove(), 2600);
}

function updateActiveNav(page) {
  document.querySelectorAll(".nav-links a").forEach((link) => {
    const linkPage = link.getAttribute("href").replace("#", "");
    link.classList.toggle("is-active", page === linkPage || (page.startsWith("product") && linkPage === "shop"));
  });
}

function router() {
  const route = window.location.hash.replace("#", "") || "home";
  const [page, id] = route.split("/");
  header.classList.remove("nav-open");
  menuToggle.setAttribute("aria-expanded", "false");
  updateActiveNav(page);
  window.scrollTo(0, 0);

  if (page === "shop") return renderShop();
  if (page === "product") return renderProduct(id);
  if (page === "about") return renderAbout();
  if (page === "contact") return renderContact();
  if (page === "dashboard") return renderDashboard();
  return renderHome();
}

menuToggle.addEventListener("click", () => {
  const isOpen = header.classList.toggle("nav-open");
  menuToggle.setAttribute("aria-expanded", String(isOpen));
});

window.addEventListener("hashchange", router);
window.addEventListener("DOMContentLoaded", async () => {
  await hydrateStorefront();
  router();
});
