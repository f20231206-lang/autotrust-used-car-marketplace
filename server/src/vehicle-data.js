export const vehicleHistory = [
  {
    registration: "MH02AB1234",
    make: "Hyundai",
    model: "Creta SX",
    year: "2021",
    documents: [
      {
        id: "mh02-1",
        source: "Service record",
        date: "2025-09-14",
        text: "Hyundai Creta SX MH02AB1234 had scheduled service at 42,180 km. No accident repair or chassis damage was recorded."
      },
      {
        id: "mh02-2",
        source: "Insurance record",
        date: "2025-08-20",
        text: "Insurance policy for MH02AB1234 renewed with zero claims. The vehicle is insured for comprehensive cover."
      },
      {
        id: "mh02-3",
        source: "Ownership record",
        date: "2025-04-01",
        text: "MH02AB1234 has one previous owner and the current owner is the second registered owner."
      }
    ]
  },
  {
    registration: "DL8CAF8086",
    make: "Maruti Suzuki",
    model: "Baleno Alpha",
    year: "2020",
    documents: [
      {
        id: "dl8-1",
        source: "Service record",
        date: "2025-07-11",
        text: "Maruti Suzuki Baleno Alpha DL8CAF8086 completed service at 58,900 km. Front bumper replacement was recorded after a minor collision."
      },
      {
        id: "dl8-2",
        source: "Insurance record",
        date: "2025-06-28",
        text: "Insurance claim for DL8CAF8086 was settled for front bumper damage. No structural damage was reported."
      }
    ]
  }
];

export function findVehicle(registration) {
  const normalized = registration?.toUpperCase().replace(/[\s-]/g, "");
  return vehicleHistory.find((vehicle) =>
    vehicle.registration.replace(/[\s-]/g, "") === normalized
  );
}
