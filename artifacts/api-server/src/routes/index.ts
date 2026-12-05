import { Router, type IRouter } from "express";
import healthRouter from "./health";
import accountingRouter from "./accounting";
import syncRouter from "./sync";

const router: IRouter = Router();

router.use(healthRouter);
router.use(accountingRouter);
router.use(syncRouter);

export default router;
