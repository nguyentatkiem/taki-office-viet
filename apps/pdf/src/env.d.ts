declare module "*?url" {
  const url: string;
  export default url;
}
declare module "*?worker" {
  const W: { new (): Worker };
  export default W;
}
