import 'package:flutter/material.dart';
import 'package:frontend/l10n/l10n.dart';

enum GenerationMode { currentRoster, excelUpload }

class GenerationModeDialog extends StatelessWidget {
  const GenerationModeDialog({super.key});

  @override
  Widget build(BuildContext context) {
    final l10n = context.l10n;
    return AlertDialog(
      title: Text(l10n.selectGenerationMode),
      content: Column(
        mainAxisSize: MainAxisSize.min,
        children: [
          ListTile(
            leading: const Icon(Icons.people_alt_outlined),
            title: Text(l10n.currentDepartmentRoster),
            subtitle: Text(l10n.currentRosterDescription),
            shape: RoundedRectangleBorder(
              borderRadius: BorderRadius.circular(8),
            ),
            onTap: () {
              Navigator.of(context).pop(GenerationMode.currentRoster);
            },
          ),
          const SizedBox(height: 8),

          ListTile(
            leading: const Icon(Icons.upload_file_outlined),
            title: Text(l10n.importFromExcel),
            subtitle: Text(l10n.importFromExcelDescription),
            shape: RoundedRectangleBorder(
              borderRadius: BorderRadius.circular(8),
            ),
            onTap: () {
              Navigator.of(context).pop(GenerationMode.excelUpload);
            },
          ),
        ],
      ),
      actions: [
        TextButton(
          onPressed: () {
            Navigator.of(context).pop(); 
          },
          child: Text(l10n.cancel),
        ),
      ],
    );
  }
}
