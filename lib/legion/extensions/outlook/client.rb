# frozen_string_literal: true

module Legion
  module Extensions
    module Outlook
      # Top-level Client — the catalog-invocable entry point.
      #
      # Loaded AFTER all runner requires (see outlook.rb) so that including the
      # runner modules here registers their methods only once the full API is
      # ready.  This prevents 404-on-boot when the catalog reflects a partially
      # constructed surface.
      class Client
        include Helpers::Client
        include Runners::Messages
      end
    end
  end
end
