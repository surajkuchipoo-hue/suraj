const form = document.getElementById("uploadForm");

form.addEventListener("submit", async (e) => {
  e.preventDefault();

  const fileInput = document.querySelector('input[type="file"]');
  const file = fileInput.files[0];

  if (!file) {
    alert("Please select a file first.");
    return;
  }

  const formData = new FormData();
  formData.append("file", file);

  try {
    const response = await fetch("/api/payroll/upload", {
      method: "POST",
      body: formData
    });

    if (!response.ok) {
      // Check if response is JSON error
      const contentType = response.headers.get("content-type");
      if (contentType && contentType.includes("application/json")) {
        const errorData = await response.json();
        alert("Error: " + (errorData.message || "Failed to process payroll"));
      } else {
        alert("Error: Server returned status " + response.status);
      }
      return;
    }

    const blob = await response.blob();
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `payroll-output-${Date.now()}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.URL.revokeObjectURL(url);
    
    // Reset form after successful generation
    form.reset();
  } catch (err) {
    console.error(err);
    alert("An unexpected error occurred: " + err.message);
  }
});
