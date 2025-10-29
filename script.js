// Global variables for pagination
let currentPage = 1;
const rowsPerPage = 20;
let filteredData = [];

// Function to read Excel file and display data
async function loadExcelData() {
  try {
    // Show loading message
    document.getElementById("loadingMessage").style.display = "flex";
    document.getElementById("noResultsMessage").classList.add("hidden");

    // Fetch the Excel file
    const response = await fetch(
      "assets/Social Media Specialist OR Media Buyer.xlsx"
    );

    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }

    const arrayBuffer = await response.arrayBuffer();

    // Parse the Excel file using SheetJS
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    // Get the first worksheet
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    // Convert worksheet to JSON
    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    // Save original data for search functionality
    window.originalData = jsonData;

    // Initialize filtered data with all rows
    filteredData = [...jsonData];

    // Display data in table with pagination
    displayDataWithPagination(filteredData, currentPage);

    // Hide loading message
    document.getElementById("loadingMessage").style.display = "none";

    // Enable pagination controls
    updatePaginationControls();
  } catch (error) {
    console.error("Error loading Excel file:", error);
    document.getElementById(
      "tableBody"
    ).innerHTML = `<tr><td colspan="100">Error loading data: ${error.message}</td></tr>`;
    document.getElementById("loadingMessage").style.display = "none";
  }
}

// Function to convert URLs to clickable links
function convertUrlsToLinks(text) {
  if (typeof text !== "string") return text;

  // Regular expression to match URLs
  const urlRegex = /(https?:\/\/[^\s]+)/g;
  return text.replace(
    urlRegex,
    (url) => `<a href="${url}" target="_blank">${url}</a>`
  );
}

// Function to display data in HTML table with pagination
function displayDataWithPagination(data, page) {
  if (!data || data.length === 0) {
    document.getElementById("tableBody").innerHTML =
      '<tr><td colspan="100">No data available</td></tr>';
    updatePaginationInfo(0, 0, 0);
    return;
  }

  // Define the specific column headers in the correct order as provided
  const originalColumnHeaders = [
    "updatedBy",
    "createdBy",
    "updatedAt",
    "createdAt",
    "connectionDegree",
    "id",
    "linkedinProfileUrn",
    "linkedinCompanySlug",
    "linkedinProfileSlug",
    "linkedinMutualConnectionsUrl",
    "linkedinPreviousSchoolDateRange",
    "linkedinPreviousSchoolDegree",
    "linkedinPreviousSchoolName",
    "linkedinSchoolDateRange",
    "linkedinSchoolDegree",
    "linkedinSchoolName",
    "linkedinPreviousJobDateRange",
    "linkedinPreviousJobTitle",
    "linkedinPreviousCompanySlug",
    "linkedinPreviousCompanyUrl",
    "previousCompanyName",
    "location",
    "linkedinHeadline",
    "companyIndustry",
    "linkedinJobDateRange",
    "linkedinJobTitle",
    "linkedinCompanyUrl",
    "companyName",
    "lastName",
    "firstName",
    "fullName",
    "linkedinProfileUrl",
  ];

  // Reverse the column headers order
  const columnHeaders = [...originalColumnHeaders].reverse();

  // Create table header (in normal order for LTR, with details column first)
  const tableHead = document.getElementById("tableHead");
  let headerRow = "<tr>";
  headerRow += "<th style='color: #4a5568; background: #ebf8ff;'>Actions</th>"; // Details column header

  // Use the reversed column headers
  for (let i = 0; i < columnHeaders.length; i++) {
    headerRow += `<th data-col-index="${i}">${columnHeaders[i]}</th>`;
  }
  headerRow += "</tr>";
  tableHead.innerHTML = headerRow;

  // Calculate pagination values
  const startIndex = (page - 1) * rowsPerPage;
  const endIndex = Math.min(startIndex + rowsPerPage, data.length);
  const totalPages = Math.ceil(data.length / rowsPerPage);

  // Update pagination info
  updatePaginationInfo(startIndex + 1, endIndex, data.length);

  // Create table body
  const tableBody = document.getElementById("tableBody");
  tableBody.innerHTML = "";

  // Process data rows for current page (skip header row)
  let tableRowsHtml = "";
  for (let i = startIndex + 1; i <= endIndex; i++) {
    if (i >= data.length) break;

    const row = data[i];
    let tableRow = `<tr data-row-index="${i}" class="clickable">`;

    // Add details button column (fixed first column)
    tableRow += `<td><button class="details-btn" onclick="showDetailsModal(event, ${i})"><i class="fas fa-eye"></i> View</button></td>`;

    // Add cells in reversed order to match the reversed headers
    for (let j = 0; j < columnHeaders.length; j++) {
      // Map to the original data index (reversed)
      const originalIndex = columnHeaders.length - 1 - j;
      const cellData =
        row[originalIndex] !== undefined ? row[originalIndex] : "";

      // Handle empty cells
      if (cellData === "" || cellData === null || cellData === undefined) {
        tableRow += `<td><span class="empty-cell">No Data</span></td>`;
      } else {
        // Convert URLs to clickable links
        const formattedData = convertUrlsToLinks(cellData.toString());
        tableRow += `<td>${formattedData}</td>`;
      }
    }

    tableRow += "</tr>";
    tableRowsHtml += tableRow;
  }
  tableBody.innerHTML = tableRowsHtml;

  // Save headers for use in other functions
  window.columnHeaders = columnHeaders;

  // Add event listeners for row clicks (excluding details button)
  addRowClickListeners(data);

  // Add event listeners for header clicks (sorting)
  addHeaderClickListeners();
}

// Function to update pagination info text
function updatePaginationInfo(start, end, total) {
  const pageInfoElement = document.getElementById("pageInfo");
  if (pageInfoElement) {
    pageInfoElement.textContent = `Showing ${start} to ${end} of ${total} entries`;
  }
}

// Function to update pagination controls
function updatePaginationControls() {
  const totalPages = Math.ceil(filteredData.length / rowsPerPage);
  const prevButton = document.getElementById("prevPage");
  const nextButton = document.getElementById("nextPage");
  const currentPageElement = document.getElementById("currentPage");

  if (prevButton && nextButton && currentPageElement) {
    // Update current page display
    currentPageElement.textContent = currentPage;

    // Enable/disable buttons based on current page
    prevButton.disabled = currentPage <= 1;
    nextButton.disabled = currentPage >= totalPages || totalPages === 0;
  }
}

// Function to go to previous page
function goToPrevPage() {
  if (currentPage > 1) {
    currentPage--;
    displayDataWithPagination(filteredData, currentPage);
    updatePaginationControls();
  }
}

// Function to go to next page
function goToNextPage() {
  const totalPages = Math.ceil(filteredData.length / rowsPerPage);
  if (currentPage < totalPages) {
    currentPage++;
    displayDataWithPagination(filteredData, currentPage);
    updatePaginationControls();
  }
}

// Function to add row click listeners
function addRowClickListeners(data) {
  const rows = document.querySelectorAll("#tableBody tr");
  const headers = window.columnHeaders || data[0]; // Use defined headers if available

  rows.forEach((row) => {
    // Add click listener to row, but exclude the details button
    row.addEventListener("click", function (event) {
      // Check if the click was on the details button or a link
      if (
        event.target.classList.contains("details-btn") ||
        event.target.tagName === "A" ||
        event.target.closest(".details-btn")
      ) {
        return; // Let the button or link handle it
      }

      const rowIndex = parseInt(this.getAttribute("data-row-index"));
      const rowData = data[rowIndex];
      showModal(headers, rowData);
    });
  });
}

// Function to add header click listeners for sorting
function addHeaderClickListeners() {
  const headers = document.querySelectorAll("#tableHead th:not(:first-child)"); // Exclude details column
  headers.forEach((header) => {
    header.style.cursor = "pointer";
    header.addEventListener("click", function () {
      // Sorting functionality could be added here
    });
  });
}

// Function to show details modal (called from button onclick)
function showDetailsModal(event, rowIndex) {
  // Prevent row click event from firing
  event.stopPropagation();

  if (window.originalData && rowIndex < window.originalData.length) {
    const headers = window.columnHeaders || window.originalData[0]; // Use defined headers if available
    const rowData = window.originalData[rowIndex];
    showModal(headers, rowData);
  }
}

// Function to show modal with row details
function showModal(headers, rowData) {
  const modal = document.getElementById("detailsModal");
  const modalBody = document.getElementById("modalBody");

  // Clear modal body
  modalBody.innerHTML = "";

  // Create grid for details (in normal order for LTR)
  let detailsHtml = "";
  for (let i = 0; i < headers.length; i++) {
    const headerName = headers[i];
    // Map to the original data index (reversed)
    const originalIndex = headers.length - 1 - i;
    const data =
      rowData[originalIndex] !== undefined ? rowData[originalIndex] : "";

    // Convert URLs to clickable links in modal as well
    const formattedData =
      data === "" || data === null || data === undefined
        ? "No Data"
        : convertUrlsToLinks(data.toString());

    detailsHtml += `<div class="modal-label">${headerName}</div>`;
    detailsHtml += `<div class="modal-value">${formattedData}</div>`;
  }

  modalBody.innerHTML = detailsHtml;
  modal.style.display = "block";
}

// Function to close modal
function closeModal() {
  document.getElementById("detailsModal").style.display = "none";
}

// Optimized function to filter table based on search input
function filterTable() {
  const searchTerm = document.getElementById("searchInput").value.toLowerCase();
  const noResultsMessage = document.getElementById("noResultsMessage");

  if (!window.originalData || window.originalData.length <= 1) return;

  // Reset to first page when filtering
  currentPage = 1;

  // Get headers
  const headers = window.columnHeaders || window.originalData[0]; // Use defined headers if available

  // Filter data based on search term
  if (searchTerm === "") {
    // If no search term, use all data
    filteredData = [...window.originalData];
  } else {
    // Filter rows that contain the search term
    filteredData = [window.originalData[0]]; // Always include header row

    for (let i = 1; i < window.originalData.length; i++) {
      const row = window.originalData[i];
      let rowContainsSearchTerm = false;

      // Check if any cell in the row contains the search term
      for (let j = 0; j < row.length; j++) {
        const cellData =
          row[j] !== undefined ? row[j].toString().toLowerCase() : "";
        if (cellData.includes(searchTerm)) {
          rowContainsSearchTerm = true;
          break;
        }
      }

      if (rowContainsSearchTerm) {
        filteredData.push(row);
      }
    }
  }

  // Display filtered data with pagination
  displayDataWithPagination(filteredData, currentPage);

  // Update pagination controls
  updatePaginationControls();

  // Show/hide no results message
  if (searchTerm !== "" && filteredData.length <= 1) {
    noResultsMessage.classList.remove("hidden");
  } else {
    noResultsMessage.classList.add("hidden");
  }
}

// Load Excel data when page loads
document.addEventListener("DOMContentLoaded", () => {
  loadExcelData();

  // Add event listener for search input
  document.getElementById("searchInput").addEventListener("input", filterTable);

  // Add event listener for modal close button
  document.querySelector(".close").addEventListener("click", closeModal);

  // Add event listener for closing modal when clicking outside
  window.addEventListener("click", function (event) {
    const modal = document.getElementById("detailsModal");
    if (event.target === modal) {
      closeModal();
    }
  });

  // Add event listeners for pagination controls
  const prevButton = document.getElementById("prevPage");
  const nextButton = document.getElementById("nextPage");

  if (prevButton) {
    prevButton.addEventListener("click", goToPrevPage);
  }

  if (nextButton) {
    nextButton.addEventListener("click", goToNextPage);
  }
});
