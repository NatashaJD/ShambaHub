// ShambaHub – Prototype JavaScript

// ── Screen Navigation ─────────────────────────────────────
function showScreen(screenId) {
  // Hide all screens
  document.querySelectorAll('.proto-screen').forEach(function (screen) {
    screen.classList.add('hidden');
  });

  // Show target screen
  var target = document.getElementById('screen-' + screenId);
  if (target) {
    target.classList.remove('hidden');
  }

  // Update sidebar active state
  document.querySelectorAll('.proto-screen-btn').forEach(function (btn) {
    btn.classList.remove('active-screen');
    if (btn.getAttribute('data-screen') === screenId) {
      btn.classList.add('active-screen');
    }
  });

  // Scroll prototype device to top
  var deviceFrame = document.querySelector('.proto-device-frame');
  if (deviceFrame) {
    deviceFrame.scrollTop = 0;
  }
}

// ── Order Confirmation ────────────────────────────────────
function showOrderConfirm() {
  var overlay = document.getElementById('orderConfirm');
  if (overlay) {
    overlay.classList.remove('hidden');
  }
}

// ── Visit Confirmation ────────────────────────────────────
function showVisitConfirm() {
  var overlay = document.getElementById('visitConfirm');
  if (overlay) {
    overlay.classList.remove('hidden');
  }
}

// ── Hide Confirmation Overlay ─────────────────────────────
function hideConfirm(overlayId) {
  var overlay = document.getElementById(overlayId);
  if (overlay) {
    overlay.classList.add('hidden');
  }
}

// ── Quantity Control (Product Screen) ────────────────────
document.addEventListener('DOMContentLoaded', function () {
  var qtyMinus = document.getElementById('qtyMinus');
  var qtyPlus = document.getElementById('qtyPlus');
  var qtyVal = document.getElementById('qtyVal');
  var totalPrice = document.getElementById('totalPrice');
  var pricePerUnit = 80; // Ksh per kg

  function updateTotal() {
    var qty = parseInt(qtyVal.textContent, 10);
    totalPrice.textContent = 'Ksh ' + (qty * pricePerUnit).toLocaleString();
  }

  if (qtyMinus && qtyPlus && qtyVal) {
    qtyMinus.addEventListener('click', function () {
      var current = parseInt(qtyVal.textContent, 10);
      if (current > 1) {
        qtyVal.textContent = current - 1;
        updateTotal();
      }
    });

    qtyPlus.addEventListener('click', function () {
      var current = parseInt(qtyVal.textContent, 10);
      if (current < 200) {
        qtyVal.textContent = current + 1;
        updateTotal();
      }
    });
  }

  // ── Sidebar Screen Buttons ────────────────────────────
  document.querySelectorAll('.proto-screen-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var screenId = btn.getAttribute('data-screen');
      if (screenId) {
        showScreen(screenId);
      }
    });
  });

  // ── Category Buttons ──────────────────────────────────
  document.querySelectorAll('.cat-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      document.querySelectorAll('.cat-btn').forEach(function (b) {
        b.classList.remove('active-cat');
      });
      btn.classList.add('active-cat');
    });
  });

  // ── Payment Buttons ───────────────────────────────────
  document.querySelectorAll('.payment-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      document.querySelectorAll('.payment-btn').forEach(function (b) {
        b.classList.remove('active-payment');
      });
      btn.classList.add('active-payment');

      // Show/hide M-Pesa input
      var mpesaInput = document.querySelector('.mpesa-input');
      if (mpesaInput) {
        mpesaInput.style.display = btn.textContent.includes('M-Pesa') ? 'block' : 'none';
      }
    });
  });

  // ── Time Slot Buttons ─────────────────────────────────
  document.querySelectorAll('.time-slot').forEach(function (btn) {
    btn.addEventListener('click', function () {
      document.querySelectorAll('.time-slot').forEach(function (b) {
        b.classList.remove('active-slot');
      });
      btn.classList.add('active-slot');
    });
  });

  // ── Calendar Day Selection ────────────────────────────
  document.querySelectorAll('.cal-day.available').forEach(function (day) {
    day.addEventListener('click', function () {
      document.querySelectorAll('.cal-day').forEach(function (d) {
        d.classList.remove('selected-day');
      });
      day.classList.add('selected-day');
    });
  });

  // ── Initialize first screen ───────────────────────────
  showScreen('home');
});
