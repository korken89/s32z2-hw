{
  inputs = {
    nixpkgs.url = "github:NixOS/nixpkgs/nixos-unstable";
    ks-nix-utils = {
      url = "gitlab:kiteshield-ab/nix-utils";
      inputs.nixpkgs.follows = "nixpkgs";
    };
  };
  outputs =
    {
      nixpkgs,
      ks-nix-utils,
      ...
    }:
    let
      # forAllSystems follows this guide:
      # https://github.com/Misterio77/nix-starter-configs/issues/64#issuecomment-1941420712
      pkgsFor =
        system:
        let
          pkgs = import nixpkgs {
            inherit system;
          };
          ks-nix-utils-pkgs = ks-nix-utils.packages.${system};
        in
        {
          inherit system pkgs ks-nix-utils-pkgs;
        };

      systems = [
        "aarch64-linux"
        "x86_64-linux"
      ];

      forAllSystems = f: nixpkgs.lib.genAttrs systems (system: f (pkgsFor system));
    in
    {
      formatter = forAllSystems ({ pkgs, ... }: pkgs.nixfmt-tree);

      devShells = forAllSystems (
        {
          pkgs,
          ks-nix-utils-pkgs,
          ...
        }:

        {
          default = pkgs.mkShell {
            packages = [
              (pkgs.python3.withPackages (
                (
                  pp: with pp; [
                    kicad
                    qrcode
                    pillow
                    openpyxl
                    ks-nix-utils-pkgs.kipart
                  ]
                )
              ))
            ];
          };
        }
      );
    };
}
