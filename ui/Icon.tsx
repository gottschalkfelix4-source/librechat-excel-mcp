const paths = {
  workbook: "M5 3h11l4 4v14H5z M15 3v5h5 M8 12h9v6H8z M8 15h9 M11 12v6",
  save: "M4 3h13l4 4v14H3V3z M8 3v6h8V3 M7 21v-8h10v8",
  download: "M12 3v12 M6 9l6 6 6-6 M4 15v5h16v-5",
  refresh: "M20 10a8 8 0 1 0 0 5 M20 4v6h-6",
  add: "M5 12h14 M12 5v14",
  prev: "m15 6-6 6 6 6",
  next: "m9 6 6 6-6 6",
  trash: "M3 6h18 M9 6V3h6v3 M6 6l1 15h10l1-15 M10 10v7 M14 10v7",
  undo: "M4 10h10a6 6 0 0 1 0 12h-2 M10 4l-6 6 6 6",
  close: "M6 6l12 12 M18 6 6 18",
  freeze: "M3 4h18v16H3z M3 9h18 M8 9v11 M3 14h18",
};

export function Icon({ name }: { name: keyof typeof paths }) {
  return (
    <svg
      aria-hidden="true"
      width="17"
      height="17"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <path d={paths[name]} />
    </svg>
  );
}
