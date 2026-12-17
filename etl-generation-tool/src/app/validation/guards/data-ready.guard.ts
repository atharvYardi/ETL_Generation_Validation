import { inject } from '@angular/core';
import { CanActivateChildFn, Router } from '@angular/router';
import { WorkflowStatusService } from '../services/workflow-status.service';

/** Setup, validation and results need the Compliance Workbook (the Property Matrix is optional) — otherwise back to Data Setup. */
export const dataReadyGuard: CanActivateChildFn = () => {
  const ready = inject(WorkflowStatusService).dataReady();
  return ready ? true : inject(Router).createUrlTree(['/validation/data-setup']);
};
