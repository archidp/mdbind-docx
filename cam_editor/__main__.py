import sys

if sys.argv[1:2] == ["export"]:
    from .cli import export_command

    sys.exit(export_command(sys.argv[2:]))
else:
    from .window import main

    main()
