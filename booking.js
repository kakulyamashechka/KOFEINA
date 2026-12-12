"use strict";

const form = document.querySelector("#booking-form");
const submit = form.querySelector('button[type="submit"]');
const feedback = document.querySelector("#booking-feedback");
const branch = document.querySelector("#branch");
let previousPayload = "";
let requestKey;

function showFeedback(message, state) {
    feedback.textContent = message;
    feedback.dataset.state = state;
}

async function loadBranches() {
    if (location.protocol === "file:") {
        showFeedback("Запустите start.cmd и откройте сайт по адресу из окна запуска.", "error");
        return;
    }

    try {
        const response = await fetch("branches.json");
        if (!response.ok) throw new Error();
        const addresses = await response.json();

        for (const address of addresses) {
            branch.add(new Option(address, address));
        }
        submit.disabled = false;
    } catch {
        showFeedback("Не удалось загрузить список кофеен. Обновите страницу.", "error");
    }
}

form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const fields = Object.fromEntries(new FormData(form));
    const payload = JSON.stringify(fields);

    if (payload !== previousPayload) {
        requestKey = crypto.randomUUID();
        previousPayload = payload;
    }

    submit.disabled = true;
    showFeedback("Сохраняем заявку…", "");

    try {
        const response = await fetch("api/bookings", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ ...fields, requestKey }),
        });
        const result = await response.json();
        if (!response.ok) {
            showFeedback(result.error, "error");
            return;
        }

        form.reset();
        previousPayload = "";
        showFeedback(`Заявка №${result.id} сохранена. Ожидайте подтверждения администратора.`, "success");
    } catch {
        showFeedback("Связь с сервером прервалась. Повторите отправку с теми же данными.", "error");
    } finally {
        submit.disabled = false;
    }
});

loadBranches();
