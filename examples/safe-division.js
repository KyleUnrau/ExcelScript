// Excel's IF evaluates only the branch it picks, so a zero in A1 never
// reaches the division.
const d = ref("A1");
return d === 0 ? 0 : 10 / d;
